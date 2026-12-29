import 'dotenv/config';
import express from 'express';
import type { Request, Response } from 'express';
import http from 'node:http';
import multer from 'multer';
import path from 'node:path';
import fs from 'node:fs';
import dns from 'node:dns/promises';
import net from 'node:net';
import { GoogleGenAI } from '@google/genai';
import ExcelJS from 'exceljs';
import mammoth from 'mammoth';
import { PDFParse } from 'pdf-parse';
import * as cheerio from 'cheerio';
import type {
  CellStatus,
  MasterDatasetRecord,
  NarrativeReportDocument,
  ReportCell,
  ReportColumn,
  ReportRow,
  ReportSheetData,
  ReportSourceMeta,
  SynthesisEngineKind,
  SynthesizeResponse,
} from './src/types/report.ts';
import {
  mapStructuredTablesToSchemaTemplate,
  matchTemplateSheetFromStructuredTables,
  parseCsvToStructuredTables,
  parseExcelToStructuredTables,
  selectRelevantTextSnippets,
  shouldUsePureFastPath,
  vaultDatasetsToStructuredTables,
  type StructuredSourceTable,
} from './server/fastTableMatcher.ts';

const PORT = Number(process.env.PORT || 3000);
const isProd = process.env.NODE_ENV === 'production';

const ai = new GoogleGenAI({
  apiKey: process.env.GEMINI_API_KEY,
  httpOptions: { headers: { 'User-Agent': 'aistudio-build' } },
});

const upload = multer({
  storage: multer.memoryStorage(),
  limits: {
    fileSize: 20 * 1024 * 1024, // 20 MB per file
    fieldSize: 25 * 1024 * 1024, // 25 MB per non-file form field (e.g. masterVaultJson, existingReportJson)
    files: 25,
    fields: 50,
    parts: 75,
  },
});

// Check whether an IP address is private, loopback, link-local, or reserved
function isDisallowedIp(ip: string): boolean {
  if (net.isIPv4(ip)) {
    const parts = ip.split('.').map(Number);
    if (parts.length !== 4 || parts.some((p) => Number.isNaN(p))) return true;
    const [a, b] = parts;
    if (a === 0 || a === 10 || a === 127) return true;
    if (a === 169 && b === 254) return true;
    if (a === 172 && b >= 16 && b <= 31) return true;
    if (a === 192 && b === 168) return true;
    if (a === 100 && b >= 64 && b <= 127) return true; // CGNAT
    if (a >= 224) return true; // Multicast / reserved
    return false;
  }
  if (net.isIPv6(ip)) {
    const lower = ip.toLowerCase();
    if (
      lower === '::1' ||
      lower === '::' ||
      lower.startsWith('fc') ||
      lower.startsWith('fd') ||
      lower.startsWith('fe80') ||
      lower.startsWith('::ffff:127.') ||
      lower.startsWith('::ffff:10.') ||
      lower.startsWith('::ffff:192.168.') ||
      lower.startsWith('::ffff:169.254.')
    ) {
      return true;
    }
    return false;
  }
  return true;
}

async function validateAndFetchPublicUrl(rawUrl: string): Promise<{
  url: string;
  title: string;
  content: string;
}> {
  let parsed: URL;
  try {
    parsed = new URL(rawUrl.trim());
  } catch {
    throw new Error(`Liên kết không hợp lệ: ${rawUrl}`);
  }

  if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
    throw new Error(`Chỉ hỗ trợ giao thức HTTP/HTTPS: ${rawUrl}`);
  }

  const hostname = parsed.hostname.toLowerCase();
  if (
    hostname === 'localhost' ||
    hostname.endsWith('.localhost') ||
    hostname.endsWith('.local') ||
    hostname.endsWith('.internal')
  ) {
    throw new Error(`Không thể truy cập địa chỉ nội bộ: ${rawUrl}`);
  }

  if (net.isIP(hostname)) {
    if (isDisallowedIp(hostname)) {
      throw new Error(`Địa chỉ IP bị từ chối: ${rawUrl}`);
    }
  } else {
    const resolved = await dns.lookup(hostname, { all: true });
    if (!resolved.length || resolved.some((entry) => isDisallowedIp(entry.address))) {
      throw new Error(`Không thể phân giải hoặc địa chỉ IP nội bộ bị chặn: ${rawUrl}`);
    }
  }

  const response = await fetch(parsed.toString(), {
    method: 'GET',
    headers: {
      'User-Agent': 'HCMUE-PG-Report-Synthesizer/1.0',
      Accept: 'text/html,application/xhtml+xml,text/plain,text/csv,application/json',
    },
    redirect: 'follow',
    signal: AbortSignal.timeout(12000),
  });

  // Verify final redirected URL host as well
  if (response.url) {
    try {
      const finalUrl = new URL(response.url);
      if (net.isIP(finalUrl.hostname) && isDisallowedIp(finalUrl.hostname)) {
        throw new Error('Chuyển hướng đến địa chỉ nội bộ bị chặn');
      }
    } catch {
      // ignore parse issue
    }
  }

  if (!response.ok) {
    throw new Error(`HTTP ${response.status} khi tải ${rawUrl}`);
  }

  const contentType = response.headers.get('content-type') || '';
  const buffer = await response.arrayBuffer();
  if (buffer.byteLength > 2 * 1024 * 1024) {
    throw new Error(`Trang web vượt quá giới hạn 2MB: ${rawUrl}`);
  }

  const rawText = new TextDecoder('utf-8').decode(buffer);
  if (!contentType.includes('html')) {
    return {
      url: rawUrl,
      title: parsed.hostname,
      content: rawText.slice(0, 35000),
    };
  }

  const $ = cheerio.load(rawText);
  const title = $('title').first().text().trim() || parsed.hostname;
  $('script, style, noscript, iframe, svg').remove();

  const lines: string[] = [];
  $('table').each((idx, table) => {
    lines.push(`[Bảng HTML #${idx + 1}]`);
    $(table)
      .find('tr')
      .each((_, tr) => {
        const cells = $(tr)
          .find('th, td')
          .map((__, td) => $(td).text().replace(/\s+/g, ' ').trim())
          .get();
        if (cells.some(Boolean)) {
          lines.push(`| ${cells.join(' | ')} |`);
        }
      });
    $(table).remove();
  });

  const bodyText = $('body').text().replace(/[ \t]+/g, ' ').replace(/\n{3,}/g, '\n\n').trim();
  const combined = [...lines, '', bodyText].join('\n').trim().slice(0, 35000);

  return {
    url: rawUrl,
    title,
    content: combined,
  };
}

function getExcelCellString(cell: ExcelJS.Cell): string {
  const val = cell.value;
  if (val === null || val === undefined) return '';
  if (typeof val === 'string' || typeof val === 'number' || typeof val === 'boolean') {
    return String(val);
  }
  if (val instanceof Date) {
    return val.toISOString().slice(0, 10);
  }
  if (typeof val === 'object') {
    if ('error' in val) {
      return '';
    }
    if ('result' in val) {
      if (val.result !== undefined && val.result !== null) {
        if (val.result instanceof Date) {
          return val.result.toISOString().slice(0, 10);
        }
        if (typeof val.result === 'object' && 'error' in val.result) {
          return '';
        }
        return String(val.result);
      }
      return '';
    }
    if ('formula' in val || 'sharedFormula' in val) {
      return '';
    }
    if ('richText' in val && Array.isArray(val.richText)) {
      return val.richText.map((rt) => rt.text).join('');
    }
    if ('text' in val && typeof val.text === 'string') {
      return val.text;
    }
    if ('hyperlink' in val && typeof val.hyperlink === 'string') {
      return val.text || val.hyperlink;
    }
    return '';
  }
  return String(val);
}

function colIndexToLetter(col: number): string {
  let temp = col;
  let letter = '';
  while (temp > 0) {
    const rem = (temp - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    temp = Math.floor((temp - 1) / 26);
  }
  return letter || 'A';
}

function getMergedCellValue(sheet: ExcelJS.Worksheet, rowNum: number, colNum: number): string {
  const cell = sheet.getRow(rowNum).getCell(colNum);
  const target = cell.isMerged && cell.master ? cell.master : cell;
  return getExcelCellString(target).replace(/\s+/g, ' ').trim();
}

interface ExtractedTemplateRow {
  sheetName: string;
  excelRow: number;
  tt: string;
  label: string;
  cellsByColLetter: Record<string, string>;
}

interface ExtractedTemplateColMeta {
  col: number;
  letter: string;
  headerText: string;
  isEmptyTarget: boolean;
}

interface ExtractedTemplateSheet {
  sheetName: string;
  dataStartRow: number;
  maxCol: number;
  colLettersUsed: string[];
  allColHeaders: ExtractedTemplateColMeta[];
  emptyColCount: number;
  score: number;
  rows: ExtractedTemplateRow[];
  textBlock: string;
}

function normalizeMatchText(s: string): string {
  return s
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/[^a-z0-9]+/g, ' ')
    .trim();
}

function isTemplateCellNoise(s: string): boolean {
  const trimmed = s.trim();
  if (!trimmed) return true;
  if (/^[#*\-_=.]+$/.test(trimmed)) return true;
  if (/^#(REF|DIV\/0|VALUE|NAME|N\/A|NUM|NULL)!?$/i.test(trimmed)) return true;
  return false;
}

function isPureNumericText(s: string): boolean {
  return /^-?\d+([.,]\d+)?$/.test(s.trim());
}

function isYearToken(s: string): boolean {
  return /^(19|20)\d{2}$/.test(s.trim());
}

function scoreSheetRelevance(
  sheetName: string,
  emptyColCount: number,
  rowCount: number,
  contextHint: string,
  preferredSheetName?: string
): number {
  const normSheet = normalizeMatchText(sheetName);
  const normPref = preferredSheetName ? normalizeMatchText(preferredSheetName) : '';

  if (normPref && normSheet === normPref) {
    return 10000;
  }

  let score = 0;
  const normHint = normalizeMatchText(contextHint);

  if (normHint && normSheet) {
    // Count how often sheet name appears in hint (filename, reportType, source text)
    const escaped = normSheet.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const occurrences = (normHint.match(new RegExp(`\\b${escaped}\\b`, 'g')) || []).length;
    if (occurrences > 0) {
      score += 100 + Math.min(occurrences, 5) * 20;
    } else if (normHint.includes(normSheet)) {
      score += 100;
    } else {
      const tokens = normSheet.split(' ').filter((t) => t.length >= 2);
      const matches = tokens.filter((t) => normHint.includes(t)).length;
      if (matches > 0) score += matches * 30;
    }
  }

  if (emptyColCount > 0) score += 20;
  if (rowCount >= 5) score += 10;
  if (/phan cong|huong dan|ghi chu|danh muc/.test(normSheet) && !normHint.includes(normSheet)) {
    score -= 40;
  }
  return score;
}

async function parseExcelTemplateWithMeta(
  buffer: Buffer,
  fileName: string,
  contextHint = '',
  preferredSheetName?: string,
  columnFilterHint = ''
): Promise<{
  text: string;
  sheets: ExtractedTemplateSheet[];
  sheetsInOrder: ExtractedTemplateSheet[];
}> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer as unknown as ArrayBuffer);

  const extractedSheets: ExtractedTemplateSheet[] = [];
  const normPrefTarget = preferredSheetName ? normalizeMatchText(preferredSheetName) : '';
  const allWorksheets = workbook.worksheets;

  // If a specific sheet is requested, avoid spending time parsing unrelated tabs
  let sheetsToProcess = allWorksheets;
  if (normPrefTarget) {
    const exactMatch = allWorksheets.filter(
      (ws) => normalizeMatchText(ws.name) === normPrefTarget
    );
    if (exactMatch.length > 0) {
      sheetsToProcess = exactMatch;
    } else {
      const partialMatch = allWorksheets.filter((ws) => {
        const normWs = normalizeMatchText(ws.name);
        return normWs.includes(normPrefTarget) || normPrefTarget.includes(normWs);
      });
      if (partialMatch.length > 0) {
        sheetsToProcess = partialMatch;
      }
    }
  }

  for (const sheet of sheetsToProcess) {
    let maxRow = 0;
    let maxCol = 0;
    sheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      let rowHasValue = false;
      row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
        if (colNumber > 150) return;
        const str = getExcelCellString(cell).trim();
        if (str) {
          rowHasValue = true;
          if (colNumber > maxCol) maxCol = colNumber;
        }
      });
      if (rowHasValue && rowNumber > maxRow) maxRow = rowNumber;
    });

    if (maxRow === 0 || maxCol === 0) continue;

    const scanHeaderLimit = Math.min(maxRow, 15);
    let dataStartRow = 2;
    for (let r = 1; r <= scanHeaderLimit; r++) {
      const c1 = getMergedCellValue(sheet, r, 1);
      const c2 = maxCol >= 2 ? getMergedCellValue(sheet, r, 2) : '';
      if (/^1$/.test(c1) && c2 && !/^(19|20)\d{2}$/.test(c2.trim())) {
        dataStartRow = r;
        break;
      }
      if (/^\d{1,3}$/.test(c1) && Number(c1) <= 50 && c2 && !/^\d+$/.test(c2)) {
        dataStartRow = r;
        break;
      }
      let numericCount = 0;
      let yearCount = 0;
      for (let c = 1; c <= Math.min(maxCol, 20); c++) {
        const v = getExcelCellString(sheet.getRow(r).getCell(c)).trim();
        if (!v) continue;
        if (isYearToken(v)) {
          yearCount++;
        } else if (!Number.isNaN(Number(v.replace(/,/g, '.')))) {
          numericCount++;
        }
      }
      // Header rows often contain year labels (2021, 2022, ..., 2026); keep them inside headers
      if (yearCount >= 2 && numericCount === 0) {
        dataStartRow = r + 1;
        continue;
      }
      if (numericCount >= 3 && r >= 2 && yearCount < 2) {
        dataStartRow = r;
        break;
      }
      dataStartRow = r + 1;
    }
    const isHeaderOnlySheet = dataStartRow > maxRow;
    if (isHeaderOnlySheet) {
      dataStartRow = maxRow + 1;
    }

    const colHeaders: string[] = [];
    const allColHeaders: ExtractedTemplateColMeta[] = [];
    const colPopulatedCounts: number[] = [];
    const totalDataRows = isHeaderOnlySheet ? 0 : Math.max(1, maxRow - dataStartRow + 1);

    for (let c = 1; c <= maxCol; c++) {
      const parts: string[] = [];
      for (let r = 1; r < dataStartRow; r++) {
        const val = getMergedCellValue(sheet, r, c);
        if (val && parts[parts.length - 1] !== val) {
          parts.push(val);
        }
      }
      const letter = colIndexToLetter(c);
      const headerText = parts.join(' > ');
      colHeaders.push(headerText ? `${letter} (${headerText})` : `${letter}`);

      let popCount = 0;
      if (!isHeaderOnlySheet) {
        for (let r = dataStartRow; r <= maxRow; r++) {
          const raw = getExcelCellString(sheet.getRow(r).getCell(c)).trim();
          if (raw) popCount++;
        }
      }
      colPopulatedCounts.push(popCount);
      allColHeaders.push({
        col: c,
        letter,
        headerText: headerText || letter,
        isEmptyTarget: isHeaderOnlySheet || popCount <= totalDataRows * 0.35,
      });
    }

    const targetEmptyCols: number[] = [];
    for (let c = 1; c <= maxCol; c++) {
      if (isHeaderOnlySheet || colPopulatedCounts[c - 1] <= totalDataRows * 0.35) {
        targetEmptyCols.push(c);
      }
    }

    const colsToDump: number[] = [];
    if (maxCol <= 16) {
      for (let c = 1; c <= maxCol; c++) colsToDump.push(c);
    } else {
      // Keep core identifier columns (A, B, and C if non-numeric / major label)
      for (let c = 1; c <= Math.min(2, maxCol); c++) colsToDump.push(c);
      if (maxCol >= 3) {
        const c3Meta = allColHeaders[2];
        if (c3Meta && /\b(nganh|chuyen nganh|ten|ma|don vi|bac)\b/.test(normalizeMatchText(c3Meta.headerText))) {
          colsToDump.push(3);
        }
      }

      // Extract period/year tokens ONLY from directives + metadata (not body rows) to avoid matching 2020..2025 generic metric names
      const normColFilterHint = normalizeMatchText(columnFilterHint || contextHint.slice(0, 1200));
      const explicitPeriodSet = new Set<string>(
        normColFilterHint.match(/\b((?:19|20)\d{2}|k\d{2,3})\b/g) || []
      );
      const popCols: number[] = [];
      for (let c = 3; c <= maxCol; c++) {
        const pop = colPopulatedCounts[c - 1];
        const isEmptyTarget = pop <= totalDataRows * 0.35;
        const metaHeader = allColHeaders[c - 1];
        const normHdr = metaHeader ? normalizeMatchText(metaHeader.headerText) : '';
        const hdrPeriods = normHdr.match(/\b((?:19|20)\d{2}|k\d{2,3})\b/g) || [];

        if (!isEmptyTarget) popCols.push(c);

        if (isEmptyTarget) {
          if (!colsToDump.includes(c)) colsToDump.push(c);
        } else if (explicitPeriodSet.size > 0 && hdrPeriods.length > 0) {
          if (hdrPeriods.some((p) => explicitPeriodSet.has(p)) && !colsToDump.includes(c)) {
            colsToDump.push(c);
          }
        }
      }

      // Fallback context: if no target/period columns were selected, include the most recent populated columns
      if (colsToDump.length <= 4) {
        for (const c of popCols.slice(-8)) {
          if (!colsToDump.includes(c)) colsToDump.push(c);
        }
      } else if (colsToDump.length <= 8 && popCols.length > 0) {
        // Include up to 2 recent populated columns only when column list is very small
        for (const c of popCols.slice(-2)) {
          if (!colsToDump.includes(c)) colsToDump.push(c);
        }
      }

      colsToDump.sort((a, b) => a - b);
    }

    const lines: string[] = [];
    lines.push(`\n--- Sheet: "${sheet.name}" (${maxRow} dòng, ${maxCol} cột) ---`);
    lines.push(`Bản đồ cột mục tiêu của Sheet "${sheet.name}" (Dữ liệu bắt đầu từ dòng R${dataStartRow}):`);

    const colsToDumpSet = new Set(colsToDump);
    const omittedHistoryLetters: string[] = [];
    for (let c = 1; c <= maxCol; c++) {
      const pop = colPopulatedCounts[c - 1];
      if (!colsToDumpSet.has(c) && maxCol > 16) {
        omittedHistoryLetters.push(colIndexToLetter(c));
        continue;
      }
      const statusHint =
        pop === 0
          ? '[TRỐNG - CẦN ĐIỀN]'
          : pop < totalDataRows * 0.35
            ? '[THIẾU NHIỀU Ô]'
            : '[Đã có dữ liệu]';
      lines.push(`  - Cột ${colHeaders[c - 1]} ${statusHint}`);
    }
    if (omittedHistoryLetters.length > 0) {
      lines.push(
        `  - (Các cột năm/kỳ trước đã có sẵn số liệu trong Excel và giữ nguyên nguyên trạng, không cần xuất lại: ${omittedHistoryLetters[0]}..${omittedHistoryLetters[omittedHistoryLetters.length - 1]}, tổng ${omittedHistoryLetters.length} cột)`
      );
    }

    lines.push(
      isHeaderOnlySheet
        ? `\nSheet "${sheet.name}" là BIỂU MẪU CHỈ CÓ DÒNG TIÊU ĐỀ CỘT (0 dòng dữ liệu). GIỮ NGUYÊN 100% đúng ${colsToDump.length} cột [${colsToDump.map((c) => colIndexToLetter(c)).join(', ')}] và đổ ĐẦY ĐỦ tất cả các dòng/ngành thật từ nguồn dữ liệu vào đúng các cột này:`
        : `\nCác dòng dữ liệu cần đối chiếu & điền (R${dataStartRow}..R${maxRow}) theo ${colsToDump.length} cột [${colsToDump.map((c) => colIndexToLetter(c)).join(', ')}]:`
    );
    lines.push(`Header: | Dòng | ${colsToDump.map((c) => colHeaders[c - 1]).join(' | ')} |`);

    const structuredRows: ExtractedTemplateRow[] = [];
    for (let r = dataStartRow; r <= maxRow; r++) {
      const row = sheet.getRow(r);
      const cellsByColLetter: Record<string, string> = {};
      for (const c of colsToDump) {
        const v = getExcelCellString(row.getCell(c)).replace(/\s+/g, ' ').trim();
        if (v) {
          cellsByColLetter[colIndexToLetter(c)] = v;
        }
      }

      // Fallback to merged master cell value for identifier columns (A, B, C)
      const c1 = cellsByColLetter.A || (maxCol >= 1 ? getMergedCellValue(sheet, r, 1) : '');
      const c2 = cellsByColLetter.B || (maxCol >= 2 ? getMergedCellValue(sheet, r, 2) : '');
      const c3 = cellsByColLetter.C || (maxCol >= 3 ? getMergedCellValue(sheet, r, 3) : '');

      if (c1 && !cellsByColLetter.A) cellsByColLetter.A = c1;
      if (c2 && !cellsByColLetter.B) cellsByColLetter.B = c2;

      const vals = colsToDump.map((c) => cellsByColLetter[colIndexToLetter(c)] || '');
      if (vals.some(Boolean)) {
        lines.push(`R${r}: | R${r} | ${vals.join(' | ')} |`);
      }

      const hasNumberedRow = /^\d+$/.test(c1) && !isTemplateCellNoise(c2);
      const hasLabelInA = !isTemplateCellNoise(c1) && !/^\d+$/.test(c1);
      const hasLabelInB = !isTemplateCellNoise(c2) && !isPureNumericText(c2);
      const hasLabelInC = !c1 && !c2 && !isTemplateCellNoise(c3) && !isPureNumericText(c3);
      const hasTotalLabel = /\b(tong|tong cong|cong)\b/.test(normalizeMatchText(`${c1} ${c2}`));

      if (hasNumberedRow || hasLabelInA || hasLabelInB || hasLabelInC || hasTotalLabel) {
        const isMajorCodeInB = /^\d{5,10}$/.test(c2) && !isTemplateCellNoise(c3) && !isPureNumericText(c3);
        const rowLabel = isMajorCodeInB
          ? c3
          : hasNumberedRow
            ? c2
            : !isTemplateCellNoise(c2) && !isPureNumericText(c2)
              ? c2
              : !isTemplateCellNoise(c1)
                ? c1
                : c3;

        structuredRows.push({
          sheetName: sheet.name,
          excelRow: r,
          tt: /^\d+$/.test(c1) ? c1 : '',
          label: rowLabel,
          cellsByColLetter,
        });
      }
    }

    extractedSheets.push({
      sheetName: sheet.name,
      dataStartRow,
      maxCol,
      colLettersUsed: colsToDump.map((c) => colIndexToLetter(c)),
      allColHeaders,
      emptyColCount: targetEmptyCols.length,
      score: scoreSheetRelevance(
        sheet.name,
        targetEmptyCols.length,
        structuredRows.length,
        contextHint,
        preferredSheetName
      ),
      rows: structuredRows,
      textBlock: lines.join('\n'),
    });
  }

  // Sort most relevant sheets first so prompt never cuts off the target sheet
  const sorted = [...extractedSheets].sort((a, b) => b.score - a.score);
  const topScore = sorted[0]?.score ?? 0;
  const output: string[] = [
    `=== BIỂU MẪU EXCEL GỐC: ${fileName} (BẮT BUỘC giữ đủ 100% số dòng của sheet mục tiêu và ánh xạ đúng sheetName, excelRow, colLetter) ===`,
  ];

  const exactPreferred =
    preferredSheetName &&
    sorted.find((s) => {
      const normS = normalizeMatchText(s.sheetName);
      const normPref = normalizeMatchText(preferredSheetName);
      return normS === normPref || normS.includes(normPref) || normPref.includes(normS);
    });

  if (exactPreferred) {
    output.push(exactPreferred.textBlock);
  } else if (sorted.length > 1 && topScore >= 80) {
    // Focus Gemini cleanly on the matching sheet(s) and list other sheet names briefly
    const primarySheets = sorted.filter((s) => s.score >= 80);
    const otherSheets = sorted.filter((s) => s.score < 80);
    for (const s of primarySheets) output.push(s.textBlock);
    if (otherSheets.length > 0) {
      output.push(
        `\n(Các sheet phụ khác trong file không thuộc nội dung báo cáo hiện tại: ${otherSheets
          .map((s) => `"${s.sheetName}" (${s.rows.length} dòng)`)
          .join(', ')})`
      );
    }
  } else {
    for (const s of sorted) {
      output.push(s.textBlock);
    }
  }

  return {
    text: output.join('\n').slice(0, 95000),
    sheets: sorted,
    sheetsInOrder: extractedSheets,
  };
}

function hasNamedHeaders(sheet: ExtractedTemplateSheet): boolean {
  return sheet.allColHeaders.some(
    (h) => h.headerText.trim() !== '' && h.headerText.trim().toUpperCase() !== h.letter.trim().toUpperCase()
  );
}

function selectTargetSheetForCompletion(
  columns: ReportColumn[],
  aiRows: ReportRow[],
  templateSheets: ExtractedTemplateSheet[],
  preferredSheetName?: string
): ExtractedTemplateSheet | undefined {
  if (templateSheets.length === 0) return undefined;

  if (preferredSheetName) {
    const exact = templateSheets.find(
      (s) => normalizeMatchText(s.sheetName) === normalizeMatchText(preferredSheetName)
    );
    if (exact && (exact.rows.length > 0 || hasNamedHeaders(exact))) return exact;
  }

  const nameColIds = columns
    .filter(
      (c) =>
        c.colLetter === 'B' ||
        /nganh|ten|chuyen_nganh|chi_tieu_ten|noi_dung|hang_muc/i.test(c.id) ||
        (!c.isNumeric && c.colLetter !== 'A')
    )
    .map((c) => c.id);

  const aiLabels = aiRows
    .flatMap((r) => nameColIds.map((cid) => normalizeMatchText(r.cells[cid]?.value || '')))
    .filter((v) => v.length >= 3);

  const aiSheetNames = new Set(
    aiRows
      .map((r) => (r.sheetName ? normalizeMatchText(r.sheetName) : ''))
      .filter(Boolean)
  );

  let bestSheet: ExtractedTemplateSheet | undefined;
  let bestCombinedScore = -Infinity;

  for (const sheet of templateSheets) {
    const sheetHasHeaders = hasNamedHeaders(sheet);
    if (sheet.rows.length === 0 && !sheetHasHeaders) continue;
    const sheetLabels = sheet.rows.map((tr) => normalizeMatchText(tr.label)).filter(Boolean);
    let labelMatches = 0;
    for (const aiLbl of aiLabels) {
      const hit = sheetLabels.some(
        (sl) =>
          sl === aiLbl ||
          (aiLbl.length >= 6 && sl.length >= 6 && (sl.includes(aiLbl) || aiLbl.includes(sl)))
      );
      if (hit) labelMatches++;
    }

    const sheetNameBonus = aiSheetNames.has(normalizeMatchText(sheet.sheetName)) ? 50 : 0;
    const combined = labelMatches * 35 + sheetNameBonus + sheet.score;
    if (combined > bestCombinedScore) {
      bestCombinedScore = combined;
      bestSheet = sheet;
    }
  }

  return bestSheet || templateSheets.find((s) => s.rows.length > 0 || hasNamedHeaders(s)) || templateSheets[0];
}

function lockColumnsToTemplateSheet(
  columns: ReportColumn[],
  targetSheet: ExtractedTemplateSheet
): ReportColumn[] {
  const validLetters = new Map(
    targetSheet.allColHeaders.map((h) => [h.letter.toUpperCase(), h])
  );

  const matchedCols: ReportColumn[] = [];
  for (const col of columns) {
    const cleanLetter = col.colLetter?.trim().toUpperCase();
    if (cleanLetter && validLetters.has(cleanLetter)) {
      matchedCols.push({ ...col, colLetter: cleanLetter });
      continue;
    }

    // Try inferring colLetter from standard identifier columns or header label
    if (/^(tt|stt)$/i.test(col.id) || /^(tt|stt)$/i.test(normalizeMatchText(col.label))) {
      if (validLetters.has('A')) {
        matchedCols.push({ ...col, colLetter: 'A' });
        continue;
      }
    }
    if (
      /^(nganh|ten_nganh|chuyen_nganh)$/i.test(col.id) ||
      /^(nganh|chuyen nganh|ten nganh)$/.test(normalizeMatchText(col.label))
    ) {
      if (validLetters.has('B')) {
        matchedCols.push({ ...col, colLetter: 'B' });
        continue;
      }
    }

    const normColLabel = normalizeMatchText(col.label);
    const compactColLabel = normColLabel.replace(/\s+/g, '');
    if (normColLabel) {
      const matchedHeader = targetSheet.allColHeaders.find((h) => {
        const normH = normalizeMatchText(h.headerText);
        if (!normH) return false;
        const compactH = normH.replace(/\s+/g, '');
        if (normH === normColLabel || (compactColLabel.length >= 2 && compactH === compactColLabel)) return true;
        if (normColLabel.length >= 4 && (normH.includes(normColLabel) || normColLabel.includes(normH))) {
          return true;
        }
        if (compactColLabel.length >= 5 && compactH.length >= 5 && (compactH.includes(compactColLabel) || compactColLabel.includes(compactH))) {
          return true;
        }
        // Match year tokens (e.g. header "2026" vs label "Quy mô đào tạo 2026")
        const yearMatch = normH.match(/\b(202\d|k\d{2})\b/);
        if (yearMatch && normColLabel.includes(yearMatch[1])) {
          return true;
        }
        return false;
      });
      if (matchedHeader) {
        matchedCols.push({ ...col, colLetter: matchedHeader.letter });
        continue;
      }
    }
  }

  // Safety guard: never drop everything if AI failed to align column metadata
  return matchedCols.length >= 2 ? matchedCols : columns;
}

function alignRowsToExactTemplateColumns(
  targetSheet: ExtractedTemplateSheet,
  aiColumns: ReportColumn[],
  aiRows: ReportRow[],
  defaultSection: string,
  strictMode: boolean
): { columns: ReportColumn[]; rows: ReportRow[] } {
  const namedHeaders = targetSheet.allColHeaders.filter(
    (h) => h.headerText.trim() !== '' && h.headerText.trim().toUpperCase() !== h.letter.trim().toUpperCase()
  );
  const templateHeaders =
    namedHeaders.length >= 2 ? namedHeaders : targetSheet.allColHeaders;

  if (templateHeaders.length === 0) {
    return { columns: aiColumns, rows: aiRows };
  }

  // Prefer AI columns mapped cleanly to exact template headers, preserving exact template header text, colLetter, and order
  const usedAiColIds = new Set<string>();
  const mapping: Array<{ tplCol: ReportColumn; sourceColId?: string }> = templateHeaders.map((h, idx) => {
    const cleanLetter = h.letter.trim().toUpperCase();
    const normTplLabel = normalizeMatchText(h.headerText);
    const compactTplLabel = normTplLabel.replace(/\s+/g, '');

    let matchedAiCol = aiColumns.find(
      (c) => !usedAiColIds.has(c.id) && c.colLetter?.trim().toUpperCase() === cleanLetter
    );
    if (!matchedAiCol && normTplLabel) {
      matchedAiCol = aiColumns.find((c) => {
        if (usedAiColIds.has(c.id)) return false;
        const normAi = normalizeMatchText(c.label);
        return (
          normAi === normTplLabel ||
          (compactTplLabel.length >= 2 && normAi.replace(/\s+/g, '') === compactTplLabel)
        );
      });
    }
    if (!matchedAiCol && normTplLabel.length >= 3) {
      matchedAiCol = aiColumns.find((c) => {
        if (usedAiColIds.has(c.id)) return false;
        const normAi = normalizeMatchText(c.label);
        return (
          normAi.length >= 3 &&
          (normAi.includes(normTplLabel) || normTplLabel.includes(normAi))
        );
      });
    }
    if (!matchedAiCol && aiColumns.length === templateHeaders.length) {
      const positional = aiColumns[idx];
      if (positional && !usedAiColIds.has(positional.id)) {
        matchedAiCol = positional;
      }
    }
    if (matchedAiCol) {
      usedAiColIds.add(matchedAiCol.id);
    }

    const guessedNumeric =
      matchedAiCol?.isNumeric ??
      /^(stt|tt)$|\b(tong|diem|chi tieu|so luong|nam|khoa|ty le|nhap hoc|trung tuyen|du tuyen|cao nhat|thap nhat)\b/i.test(
        normTplLabel
      );
    const tplCol: ReportColumn = {
      id: matchedAiCol?.id || `tpl_${cleanLetter.toLowerCase()}_${idx}`,
      label: h.headerText.trim() || matchedAiCol?.label || cleanLetter,
      align: matchedAiCol?.align || (/^(stt|tt)$/i.test(normTplLabel) ? 'center' : guessedNumeric ? 'right' : 'left'),
      isNumeric: Boolean(guessedNumeric),
      colLetter: cleanLetter,
    };
    return { tplCol, sourceColId: matchedAiCol?.id };
  });

  const finalColumns = mapping.map((m) => m.tplCol);
  const alignedRows: ReportRow[] = aiRows.map((r, idx) => {
    const normalizedCells: Record<string, ReportCell> = {};
    for (const m of mapping) {
      const curCell = m.sourceColId ? r.cells[m.sourceColId] : undefined;
      if (curCell) {
        const normalizedNote =
          curCell.note?.trim() ||
          (curCell.status === 'matched'
            ? 'Khớp mẫu'
            : curCell.status === 'missing'
              ? '[Chưa tìm thấy dữ liệu]'
              : '');
        normalizedCells[m.tplCol.id] = {
          ...curCell,
          note: normalizedNote,
        };
      } else {
        normalizedCells[m.tplCol.id] = {
          value: '—',
          status: 'missing',
          note: '[Chưa tìm thấy dữ liệu]',
        };
      }
    }
    return {
      ...r,
      id: r.id || `row_ai_${idx + 1}`,
      section: strictMode ? defaultSection : r.section || defaultSection,
      sheetName: targetSheet.sheetName,
      cells: normalizedCells,
    };
  });

  return { columns: finalColumns, rows: alignedRows };
}

function rowHasMeaningfulData(row: ReportRow, columns: ReportColumn[]): boolean {
  let nonEmptyNonIndex = 0;
  for (const col of columns) {
    const val = row.cells[col.id]?.value?.trim() || '';
    if (!val || val === '—' || val === '-') continue;
    if (col.colLetter === 'A' || /^(tt|stt)$/i.test(col.id)) continue;
    nonEmptyNonIndex++;
  }
  return nonEmptyNonIndex >= 1;
}

function completeRowsFromExcelTemplate(
  columns: ReportColumn[],
  aiRows: ReportRow[],
  templateSheets: ExtractedTemplateSheet[],
  options?: { targetSheetName?: string; strictTemplateMode?: boolean }
): { columns: ReportColumn[]; rows: ReportRow[]; targetSheetName?: string } {
  if (templateSheets.length === 0) {
    return { columns, rows: aiRows };
  }

  const targetSheet = selectTargetSheetForCompletion(
    columns,
    aiRows,
    templateSheets,
    options?.targetSheetName
  );

  if (!targetSheet) {
    return { columns, rows: aiRows };
  }

  const strictMode = options?.strictTemplateMode !== false;
  const sheetHasHeaders = hasNamedHeaders(targetSheet);

  // Keep all valid labeled / numbered rows of the target sheet
  const majorRows = targetSheet.rows.filter(
    (tr) => Boolean(tr.tt) || (Boolean(tr.label) && !isTemplateCellNoise(tr.label))
  );

  const defaultSection = strictMode
    ? `Sheet ${targetSheet.sheetName}`
    : aiRows.find((r) => r.section)?.section || `Sheet ${targetSheet.sheetName}`;

  // Case 1: Header-only template (0 data rows) -> strictly lock exact template header columns and keep ALL source rows
  if (majorRows.length === 0) {
    if (!sheetHasHeaders) {
      return { columns, rows: aiRows, targetSheetName: targetSheet.sheetName };
    }
    const aligned = alignRowsToExactTemplateColumns(
      targetSheet,
      columns,
      aiRows,
      defaultSection,
      strictMode
    );
    console.info(
      `Header-only template detected on "${targetSheet.sheetName}" (${aligned.columns.length} cols, ${aligned.rows.length} source rows) — locked exact template columns and kept all rows.`
    );
    return {
      columns: aligned.columns,
      rows: aligned.rows,
      targetSheetName: targetSheet.sheetName,
    };
  }

  // Case 2: Sample/schema template (1-3 example rows) -> strictly lock exact template header columns and keep ALL source rows
  if (majorRows.length <= 3 && aiRows.length > majorRows.length) {
    const aligned = alignRowsToExactTemplateColumns(
      targetSheet,
      columns,
      aiRows,
      defaultSection,
      strictMode
    );
    console.info(
      `Sample schema template detected on "${targetSheet.sheetName}" (${majorRows.length} sample row(s), ${aligned.columns.length} cols, ${aligned.rows.length} extracted rows) — locked exact template columns and retained all real rows.`
    );
    return {
      columns: aligned.columns,
      rows: aligned.rows,
      targetSheetName: targetSheet.sheetName,
    };
  }

  const finalColumns = strictMode ? lockColumnsToTemplateSheet(columns, targetSheet) : columns;

  const matchedAiByExcelRow = new Map<number, ReportRow>();
  const usedAiIndices = new Set<number>();

  // Pass 1: Match by exact excelRow (prefer rows tagged with targetSheet or untagged)
  aiRows.forEach((r, idx) => {
    if (
      r.sheetName &&
      normalizeMatchText(r.sheetName) !== normalizeMatchText(targetSheet.sheetName)
    ) {
      return;
    }
    if (typeof r.excelRow === 'number') {
      const existsInSheet = majorRows.some((tr) => tr.excelRow === r.excelRow);
      if (existsInSheet && !matchedAiByExcelRow.has(r.excelRow)) {
        matchedAiByExcelRow.set(r.excelRow, {
          ...r,
          section: strictMode ? defaultSection : r.section || defaultSection,
          sheetName: targetSheet.sheetName,
        });
        usedAiIndices.add(idx);
      }
    }
  });

  // Pass 2: Match remaining AI rows by normalized major/indicator name
  const nameColIds = finalColumns
    .filter(
      (c) =>
        c.colLetter === 'B' ||
        /nganh|ten|chuyen_nganh|chi_tieu_ten|noi_dung|hang_muc/i.test(c.id) ||
        (!c.isNumeric && c.colLetter !== 'A')
    )
    .map((c) => c.id);

  aiRows.forEach((r, idx) => {
    if (usedAiIndices.has(idx)) return;
    const candidateNames = nameColIds
      .map((cid) => normalizeMatchText(r.cells[cid]?.value || ''))
      .filter(Boolean);
    if (candidateNames.length === 0) return;

    const foundTpl = majorRows.find((tr) => {
      if (matchedAiByExcelRow.has(tr.excelRow)) return false;
      const normTpl = normalizeMatchText(tr.label);
      return candidateNames.some(
        (cn) => cn === normTpl || (cn.length >= 6 && (normTpl.includes(cn) || cn.includes(normTpl)))
      );
    });

    if (foundTpl) {
      matchedAiByExcelRow.set(foundTpl.excelRow, {
        ...r,
        section: strictMode ? defaultSection : r.section || defaultSection,
        sheetName: targetSheet.sheetName,
        excelRow: foundTpl.excelRow,
      });
      usedAiIndices.add(idx);
    }
  });

  const completed: ReportRow[] = majorRows.map((tr) => {
    const existing = matchedAiByExcelRow.get(tr.excelRow);
    if (existing) {
      const patchedCells: Record<string, ReportCell> = {};
      for (const col of finalColumns) {
        const curCell = existing.cells[col.id];
        const letter =
          col.colLetter ||
          (/^(tt|stt)$/i.test(col.id)
            ? 'A'
            : /^(nganh|ten_nganh|chuyen_nganh)$/i.test(col.id)
              ? 'B'
              : undefined);
        const curVal = curCell?.value?.trim();
        if ((!curVal || curVal === '—') && letter && tr.cellsByColLetter[letter]) {
          patchedCells[col.id] = {
            value: tr.cellsByColLetter[letter],
            status: 'matched',
            note: 'Khớp mẫu',
          };
        } else if (curCell) {
          const normalizedNote =
            curCell.note?.trim() ||
            (curCell.status === 'matched'
              ? 'Khớp mẫu'
              : curCell.status === 'missing'
                ? '[Chưa tìm thấy dữ liệu]'
                : '');
          patchedCells[col.id] = {
            ...curCell,
            note: normalizedNote,
          };
        } else {
          patchedCells[col.id] = {
            value: '—',
            status: 'missing',
            note: '[Chưa tìm thấy dữ liệu]',
          };
        }
      }
      return {
        ...existing,
        section: strictMode ? defaultSection : existing.section,
        sheetName: targetSheet.sheetName,
        cells: patchedCells,
      };
    }

    const newCells: Record<string, ReportCell> = {};
    for (const col of finalColumns) {
      const letter =
        col.colLetter ||
        (/^(tt|stt)$/i.test(col.id)
          ? 'A'
          : /^(nganh|ten_nganh|chuyen_nganh)$/i.test(col.id)
            ? 'B'
            : undefined);
      const tplVal = letter ? tr.cellsByColLetter[letter] || '' : '';
      if (tplVal) {
        newCells[col.id] = {
          value: tplVal,
          status: 'matched',
          note: 'Khớp mẫu',
        };
      } else {
        newCells[col.id] = {
          value: '—',
          status: 'missing',
          note: '[Chưa tìm thấy dữ liệu]',
        };
      }
    }

    return {
      id: `row_tpl_${tr.excelRow}`,
      section: defaultSection,
      sheetName: targetSheet.sheetName,
      excelRow: tr.excelRow,
      cells: newCells,
      reconciliationNote: '[Chưa tìm thấy dữ liệu trong nguồn đã nạp]',
    };
  });

  // Append any additional real rows from sources using the exact locked template columns
  // (never discard genuine extra majors/records from the attached data sources)
  aiRows.forEach((r, idx) => {
    if (usedAiIndices.has(idx)) return;
    if (!rowHasMeaningfulData(r, finalColumns)) return;
    const filteredCells: Record<string, ReportCell> = {};
    for (const col of finalColumns) {
      filteredCells[col.id] = r.cells[col.id] || {
        value: '—',
        status: 'missing',
        note: '[Chưa tìm thấy dữ liệu]',
      };
    }
    completed.push({
      ...r,
      section: strictMode ? defaultSection : r.section || defaultSection,
      sheetName: targetSheet.sheetName,
      cells: filteredCells,
    });
  });

  return {
    columns: finalColumns,
    rows: completed,
    targetSheetName: targetSheet.sheetName,
  };
}

async function parseExcelBuffer(
  buffer: Buffer,
  fileName: string
): Promise<string> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer as unknown as ArrayBuffer);
  const output: string[] = [`=== NGUỒN EXCEL: ${fileName} ===`];

  workbook.eachSheet((sheet) => {
    let maxRow = 0;
    let maxCol = 0;
    sheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      let rowHasValue = false;
      row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
        const str = getExcelCellString(cell).trim();
        if (str) {
          rowHasValue = true;
          if (colNumber > maxCol) maxCol = colNumber;
        }
      });
      if (rowHasValue && rowNumber > maxRow) maxRow = rowNumber;
    });

    if (maxRow === 0 || maxCol === 0) return;

    output.push(`\n--- Sheet: "${sheet.name}" (${maxRow} dòng, ${maxCol} cột) ---`);

    const scanHeaderLimit = Math.min(maxRow, 15);
    let dataStartRow = 2;
    for (let r = 1; r <= scanHeaderLimit; r++) {
      const c1 = getMergedCellValue(sheet, r, 1);
      const c2 = maxCol >= 2 ? getMergedCellValue(sheet, r, 2) : '';
      if (/^1$/.test(c1) && c2 && !/^(19|20)\d{2}$/.test(c2.trim())) {
        dataStartRow = r;
        break;
      }
      if (/^\d{1,3}$/.test(c1) && Number(c1) <= 50 && c2 && !/^\d+$/.test(c2)) {
        dataStartRow = r;
        break;
      }
      let numericCount = 0;
      let yearCount = 0;
      for (let c = 1; c <= Math.min(maxCol, 20); c++) {
        const v = getExcelCellString(sheet.getRow(r).getCell(c)).trim();
        if (!v) continue;
        if (isYearToken(v)) {
          yearCount++;
        } else if (!Number.isNaN(Number(v.replace(/,/g, '.')))) {
          numericCount++;
        }
      }
      if (yearCount >= 2 && numericCount === 0) {
        dataStartRow = r + 1;
        continue;
      }
      if (numericCount >= 3 && r >= 2 && yearCount < 2) {
        dataStartRow = r;
        break;
      }
      dataStartRow = r + 1;
    }
    if (dataStartRow > maxRow) dataStartRow = Math.min(2, maxRow);

    const colHeaders: string[] = [];
    for (let c = 1; c <= maxCol; c++) {
      const parts: string[] = [];
      for (let r = 1; r < dataStartRow; r++) {
        const val = getMergedCellValue(sheet, r, c);
        if (val && parts[parts.length - 1] !== val) {
          parts.push(val);
        }
      }
      const letter = colIndexToLetter(c);
      colHeaders.push(parts.length > 0 ? `${letter} (${parts.join(' > ')})` : `${letter}`);
    }

    output.push(`Cột: | Dòng | ${colHeaders.join(' | ')} |`);
    for (let r = dataStartRow; r <= maxRow; r++) {
      const row = sheet.getRow(r);
      const vals: string[] = [];
      for (let c = 1; c <= maxCol; c++) {
        vals.push(getExcelCellString(row.getCell(c)).replace(/\s+/g, ' ').trim());
      }
      if (vals.some(Boolean)) {
        output.push(`R${r}: | R${r} | ${vals.join(' | ')} |`);
      }
    }
  });

  return output.join('\n').slice(0, 95000);
}

async function parseDocxBuffer(buffer: Buffer, fileName: string): Promise<string> {
  const htmlResult = await mammoth.convertToHtml({ buffer });
  const $ = cheerio.load(htmlResult.value || '');
  const parts: string[] = [`=== TỆP WORD: ${fileName} ===`];

  $('body')
    .children()
    .each((_, el) => {
      const tag = el.tagName?.toLowerCase();
      if (tag === 'table') {
        parts.push('\n[Bảng Word]');
        $(el)
          .find('tr')
          .each((__, tr) => {
            const cells = $(tr)
              .find('th, td')
              .map((___, td) => $(td).text().replace(/\s+/g, ' ').trim())
              .get();
            if (cells.some(Boolean)) {
              parts.push(`| ${cells.join(' | ')} |`);
            }
          });
      } else {
        const text = $(el).text().replace(/\s+/g, ' ').trim();
        if (text) parts.push(text);
      }
    });

  if (parts.length === 1) {
    const raw = await mammoth.extractRawText({ buffer });
    parts.push(raw.value);
  }

  return parts.join('\n').slice(0, 45000);
}

async function extractTextFromPdfBuffer(
  buffer: Buffer,
  fileName: string,
  maxChars = 65000
): Promise<{ text: string; isScanned: boolean; pageCount: number }> {
  let parser: PDFParse | null = null;
  let timeoutId: ReturnType<typeof setTimeout> | undefined;
  try {
    parser = new PDFParse({ data: buffer });
    const textPromise = parser.getText({
      cellSeparator: ' | ',
      pageJoiner: '\n--- Trang page_number / total_number ---\n',
    });
    const timeoutPromise = new Promise<never>((_, reject) => {
      timeoutId = setTimeout(
        () => reject(new Error(`PDF text extraction timeout for ${fileName}`)),
        15000
      );
    });
    const res = await Promise.race([textPromise, timeoutPromise]);
    const pageCount = res.total || res.pages?.length || 0;
    const raw = (res.text || '')
      .replace(/\r\n/g, '\n')
      .replace(/[ \t]+\n/g, '\n')
      .replace(/\n{3,}/g, '\n\n')
      .trim();

    const meaningfulChars = raw
      .replace(/---\s*Trang\s+\d+\s*\/\s*\d+\s*---/g, '')
      .replace(/\s+/g, '').length;

    if (meaningfulChars < 200) {
      return { text: '', isScanned: true, pageCount };
    }

    if (raw.length <= maxChars) {
      return { text: raw, isScanned: false, pageCount };
    }

    const headLen = Math.floor(maxChars * 0.56);
    const tailLen = Math.floor(maxChars * 0.42);
    const compact = `${raw.slice(0, headLen)}\n\n...[Đã lược bớt phần giữa để tối ưu tốc độ]...\n\n${raw.slice(-tailLen)}`;
    return { text: compact, isScanned: false, pageCount };
  } catch (err) {
    console.warn(
      `PDF local text extraction failed for "${fileName}", falling back to multimodal PDF:`,
      err instanceof Error ? err.message : String(err)
    );
    return { text: '', isScanned: true, pageCount: 0 };
  } finally {
    if (timeoutId) clearTimeout(timeoutId);
    if (parser) {
      await parser.destroy().catch(() => {});
    }
  }
}

function normalizeMimeType(file: Express.Multer.File): string {
  const ext = path.extname(file.originalname).toLowerCase();
  if (ext === '.pdf') return 'application/pdf';
  if (ext === '.png') return 'image/png';
  if (ext === '.jpg' || ext === '.jpeg') return 'image/jpeg';
  if (ext === '.webp') return 'image/webp';
  return file.mimetype || 'application/octet-stream';
}

function classifyFileKind(fileName: string): ReportSourceMeta['kind'] {
  const ext = path.extname(fileName).toLowerCase();
  if (ext === '.xlsx' || ext === '.xls' || ext === '.csv') return 'spreadsheet';
  if (ext === '.docx' || ext === '.doc') return 'document';
  if (ext === '.pdf') return 'pdf';
  return 'image';
}

function sanitizeDisplayName(name: string): string {
  let decoded = name;
  try {
    // Multer often interprets UTF-8 Content-Disposition filenames as latin1
    const candidate = Buffer.from(name, 'latin1').toString('utf8');
    if (!candidate.includes('\uFFFD') && /[^\x00-\x7F]/.test(candidate)) {
      decoded = candidate;
    }
  } catch {
    decoded = name;
  }
  return path.basename(decoded).replace(/[\r\n\t]/g, ' ').trim().slice(0, 120);
}

function extractJsonFromOutput(raw: string): string {
  let text = raw.replace(/^\uFEFF/, '').trim();
  const fenceMatch = text.match(/```(?:json)?\s*([\s\S]*?)\s*```/i);
  if (fenceMatch && fenceMatch[1]) {
    text = fenceMatch[1].trim();
  }
  const firstBrace = text.indexOf('{');
  const lastBrace = text.lastIndexOf('}');
  if (firstBrace !== -1 && lastBrace > firstBrace) {
    return text.slice(firstBrace, lastBrace + 1);
  }
  if (firstBrace !== -1) {
    return text.slice(firstBrace);
  }
  return text;
}

interface ParsedSynthesisPayload {
  executiveSummary: string;
  columns: ReportColumn[];
  rows: Array<{
    id: string;
    section: string;
    sheetName?: string;
    excelRow?: number;
    cells: Array<{
      columnId: string;
      value: string;
      status: CellStatus;
      note: string;
    }>;
    reconciliationNote: string;
  }>;
}

function sanitizeJsonStringSyntax(input: string): string {
  // Escape literal newlines/tabs/control chars inside JSON string literals
  let out = '';
  let inStr = false;
  let esc = false;
  for (let i = 0; i < input.length; i++) {
    const ch = input[i];
    const code = ch.charCodeAt(0);
    if (esc) {
      out += ch;
      esc = false;
      continue;
    }
    if (ch === '\\' && inStr) {
      out += ch;
      esc = true;
      continue;
    }
    if (ch === '"') {
      inStr = !inStr;
      out += ch;
      continue;
    }
    if (inStr) {
      if (ch === '\n' || ch === '\r') {
        out += ' ';
        continue;
      }
      if (ch === '\t') {
        out += ' ';
        continue;
      }
      if (code < 0x20) {
        out += ' ';
        continue;
      }
    } else if (code < 0x20 && ch !== '\n' && ch !== '\r' && ch !== '\t') {
      out += ' ';
      continue;
    }
    out += ch;
  }
  return out.replace(/,\s*([}\]])/g, '$1');
}

function salvageCompleteRowsFromJson(raw: string): ParsedSynthesisPayload | null {
  const cleaned = sanitizeJsonStringSyntax(extractJsonFromOutput(raw));

  // Extract executiveSummary if present
  let executiveSummary = '';
  const summaryMatch = cleaned.match(/"executiveSummary"\s*:\s*"((?:\\.|[^"\\])*)"/);
  if (summaryMatch) {
    try {
      executiveSummary = JSON.parse(`"${summaryMatch[1]}"`) as string;
    } catch {
      executiveSummary = summaryMatch[1];
    }
  }

  // Extract columns array cleanly using bracket depth tracking
  const colsMatch = cleaned.match(/"columns"\s*:\s*\[/);
  if (!colsMatch || colsMatch.index === undefined) return null;
  const colsArrayStart = colsMatch.index + colsMatch[0].length - 1;
  let inStr = false;
  let escaped = false;
  let bracketDepth = 0;
  let colsArrayEnd = -1;
  for (let i = colsArrayStart; i < cleaned.length; i++) {
    const ch = cleaned[i];
    if (escaped) {
      escaped = false;
      continue;
    }
    if (ch === '\\' && inStr) {
      escaped = true;
      continue;
    }
    if (ch === '"') {
      inStr = !inStr;
      continue;
    }
    if (inStr) continue;
    if (ch === '[') bracketDepth++;
    else if (ch === ']') {
      bracketDepth--;
      if (bracketDepth === 0) {
        colsArrayEnd = i;
        break;
      }
    }
  }
  if (colsArrayEnd === -1) return null;

  let columns: ReportColumn[];
  try {
    columns = JSON.parse(
      sanitizeJsonStringSyntax(cleaned.slice(colsArrayStart, colsArrayEnd + 1))
    ) as ReportColumn[];
  } catch {
    return null;
  }
  if (!Array.isArray(columns) || columns.length === 0) return null;

  // Walk "rows": [ ... ] and extract every complete top-level row object { ... }
  const rowsMatch = cleaned.match(/"rows"\s*:\s*\[/);
  if (!rowsMatch || rowsMatch.index === undefined) return null;
  const rowsStart = rowsMatch.index + rowsMatch[0].length;
  const recoveredRows: ParsedSynthesisPayload['rows'] = [];

  let rInStr = false;
  let rEsc = false;
  let braceDepth = 0;
  let objStart = -1;

  for (let i = rowsStart; i < cleaned.length; i++) {
    const ch = cleaned[i];
    if (rEsc) {
      rEsc = false;
      continue;
    }
    if (ch === '\\' && rInStr) {
      rEsc = true;
      continue;
    }
    if (ch === '"') {
      rInStr = !rInStr;
      continue;
    }
    if (rInStr) continue;

    if (ch === ']' && braceDepth === 0) {
      break;
    }
    if (ch === '{') {
      if (braceDepth === 0) objStart = i;
      braceDepth++;
    } else if (ch === '}') {
      braceDepth--;
      if (braceDepth === 0 && objStart !== -1) {
        const slice = sanitizeJsonStringSyntax(cleaned.slice(objStart, i + 1));
        try {
          const parsedRow = JSON.parse(slice) as ParsedSynthesisPayload['rows'][number];
          if (parsedRow && Array.isArray(parsedRow.cells)) {
            recoveredRows.push(parsedRow);
          }
        } catch {
          // Skip malformed single row object and keep scanning remaining complete rows
        }
        objStart = -1;
      }
    }
  }

  if (recoveredRows.length === 0) return null;
  return {
    executiveSummary,
    columns,
    rows: recoveredRows,
  };
}

function parseSynthesisJsonStrictOrSalvage(raw: string): {
  payload: ParsedSynthesisPayload;
  wasRepaired: boolean;
} {
  const cleanJsonText = sanitizeJsonStringSyntax(extractJsonFromOutput(raw));
  try {
    const parsed = JSON.parse(cleanJsonText) as ParsedSynthesisPayload;
    if (parsed && Array.isArray(parsed.columns) && Array.isArray(parsed.rows)) {
      return { payload: parsed, wasRepaired: false };
    }
  } catch (parseErr) {
    const salvaged = salvageCompleteRowsFromJson(raw);
    if (salvaged && salvaged.rows.length > 0) {
      return { payload: salvaged, wasRepaired: true };
    }
    throw parseErr;
  }
  throw new Error('Dữ liệu JSON AI trả về thiếu trường columns hoặc rows.');
}

let hydrogenRateLimitedUntil = 0;

function getErrorMessage(err: unknown): string {
  if (err instanceof Error) return err.message;
  if (typeof err === 'string') return err;
  try {
    return JSON.stringify(err);
  } catch {
    return String(err);
  }
}

function isRateLimit429Error(err: unknown): boolean {
  const msg = getErrorMessage(err);
  return /\b429\b|RESOURCE_EXHAUSTED|Rate limit exceeded|requests per day/i.test(msg);
}

function isServiceUnavailable503Error(err: unknown): boolean {
  const msg = getErrorMessage(err);
  return /\b(503|502|504)\b|high demand|UNAVAILABLE|overloaded/i.test(msg);
}

function parseRetryAfterMs(err: unknown): number {
  const msg = getErrorMessage(err);
  const match = msg.match(/retry in\s+(?:(\d+)h)?(?:(\d+)m)?(?:(\d+(?:\.\d+)?)s)?/i);
  if (match && (match[1] || match[2] || match[3])) {
    const hours = Number(match[1] || 0);
    const mins = Number(match[2] || 0);
    const secs = Number(match[3] || 0);
    const parsedMs = Math.round(((hours * 60 + mins) * 60 + secs) * 1000);
    if (parsedMs > 0) {
      return Math.min(Math.max(parsedMs, 60_000), 12 * 60 * 60 * 1000);
    }
  }
  if (/requests per day|Free Tier/i.test(msg)) {
    return 3 * 60 * 60 * 1000;
  }
  return 15 * 60 * 1000;
}

function markHydrogenRateLimitedIfNeeded(model: string, err: unknown): void {
  if (model !== 'gemini-4-hydrogen') return;
  if (isRateLimit429Error(err)) {
    const cooldownMs = parseRetryAfterMs(err);
    hydrogenRateLimitedUntil = Math.max(hydrogenRateLimitedUntil, Date.now() + cooldownMs);
    console.warn(
      `gemini-4-hydrogen hit 429 rate limit; routing subsequent calls directly to gemini-3.5-flash-lite for ${Math.round(cooldownMs / 60000)}m.`
    );
  } else if (isServiceUnavailable503Error(err)) {
    const cooldownMs = 5 * 60 * 1000;
    hydrogenRateLimitedUntil = Math.max(hydrogenRateLimitedUntil, Date.now() + cooldownMs);
    console.warn(
      'gemini-4-hydrogen hit 503 high demand; routing subsequent calls directly to gemini-3.5-flash-lite for 5m.'
    );
  }
}

function isHydrogenInCooldown(): boolean {
  return Date.now() < hydrogenRateLimitedUntil;
}

function computeGeminiRetryDelayMs(model: string, err: unknown, attemptIndex: number): number {
  if (isRateLimit429Error(err)) {
    return 350;
  }
  if (model === 'gemini-4-hydrogen' && isServiceUnavailable503Error(err)) {
    // Switching immediately to a different fallback model (gemini-3.5-flash-lite)
    return 500;
  }
  if (isServiceUnavailable503Error(err)) {
    const jitter = Math.floor(Math.random() * 600);
    return Math.min(2500 * Math.pow(1.8, Math.max(0, attemptIndex)), 14000) + jitter;
  }
  return 900;
}

interface GeminiAttemptConfig {
  model: string;
  thinking?: 'low' | 'minimal';
  stallTimeoutMs: number;
  maxTotalMs: number;
  useStream?: boolean;
  omitSchema?: boolean;
}

function buildGeminiAttempts(primaryTotalMs: number, fallbackTotalMs: number): GeminiAttemptConfig[] {
  const safeFallbackTotal = Math.max(fallbackTotalMs, 180000);
  if (isHydrogenInCooldown()) {
    return [
      { model: 'gemini-3.5-flash-lite', thinking: undefined, stallTimeoutMs: 55000, maxTotalMs: primaryTotalMs, useStream: true },
      { model: 'gemini-3.5-flash-lite', thinking: undefined, stallTimeoutMs: 65000, maxTotalMs: primaryTotalMs, useStream: true },
      { model: 'gemini-3.5-flash-lite', thinking: undefined, stallTimeoutMs: 75000, maxTotalMs: safeFallbackTotal, useStream: true, omitSchema: true },
      { model: 'gemini-3.5-flash-lite', thinking: undefined, stallTimeoutMs: 85000, maxTotalMs: safeFallbackTotal, useStream: true, omitSchema: true },
    ];
  }
  return [
    { model: 'gemini-4-hydrogen', thinking: 'low', stallTimeoutMs: 55000, maxTotalMs: primaryTotalMs, useStream: true },
    { model: 'gemini-3.5-flash-lite', thinking: undefined, stallTimeoutMs: 60000, maxTotalMs: primaryTotalMs, useStream: true },
    { model: 'gemini-3.5-flash-lite', thinking: undefined, stallTimeoutMs: 75000, maxTotalMs: safeFallbackTotal, useStream: true },
    { model: 'gemini-3.5-flash-lite', thinking: undefined, stallTimeoutMs: 85000, maxTotalMs: safeFallbackTotal, useStream: true, omitSchema: true },
  ];
}

function formatGeminiFriendlyError(rawMsg: string, context: 'vault' | 'synthesis'): string {
  if (/\b429\b|RESOURCE_EXHAUSTED|Rate limit exceeded|requests per day/i.test(rawMsg)) {
    return 'Đã chạm giới hạn lượt gọi AI miễn phí trong ngày (Free Tier, 20 lượt/ngày cho mô hình chính và giới hạn lượt dự phòng). Hệ thống đã tự động chuyển sang mô hình dự phòng; nếu vẫn báo giới hạn, Cô/Thầy vui lòng đợi đến khi hết thời gian chờ của Google hoặc nâng cấp khóa API trả phí trong Settings > Secrets (khi chạy nhiều sheet nên chọn từng sheet để tiết kiệm lượt).';
  }
  if (/503|high demand|UNAVAILABLE/i.test(rawMsg)) {
    return 'Hệ thống AI đang quá tải tạm thời (503). Cô/Thầy vui lòng thử lại sau vài giây.';
  }
  if (/timeout|stalled|ETIMEDOUT|timed out/i.test(rawMsg)) {
    return context === 'vault'
      ? 'Tài liệu/ảnh quá lớn khiến quá trình OCR vượt thời gian chờ. Vui lòng thử lại hoặc tách nhỏ tệp.'
      : 'Bảng mẫu hoặc tệp dữ liệu quá lớn khiến xử lý bị quá thời gian chờ. Cô/Thầy vui lòng thử lại hoặc chia nhỏ theo từng sheet/tệp.';
  }
  if (context === 'vault' && /JSON|Unexpected end|Unterminated string/i.test(rawMsg)) {
    return 'Tài liệu/bảng số liệu quá dài khiến dữ liệu trả về bị ngắt giữa chừng. Cô/Thầy vui lòng thử lại hoặc tách nhỏ từng phần/trang.';
  }
  return rawMsg;
}

function isRetryableGeminiError(err: unknown): boolean {
  const msg = getErrorMessage(err);
  return /\b(503|429|500|502|504)\b|high demand|UNAVAILABLE|RESOURCE_EXHAUSTED|Rate limit exceeded|requests per day|timeout|stalled|ETIMEDOUT|ECONNRESET|JSON|Unexpected token|Unexpected end|Expected ',' or '\]'|Expected ':'|Unterminated string|không trả về dữ liệu|empty/i.test(
    msg
  );
}

function extractTextFromInteractionObj(interaction: unknown): string {
  if (!interaction || typeof interaction !== 'object') return '';
  const obj = interaction as {
    output_text?: string;
    outputs?: Array<{ type?: string; text?: string }>;
    steps?: Array<{
      type?: string;
      content?: Array<{ type?: string; text?: string }>;
      text?: string;
    }>;
  };
  if (typeof obj.output_text === 'string' && obj.output_text.trim()) {
    return obj.output_text.trim();
  }
  if (Array.isArray(obj.outputs)) {
    const joined = obj.outputs
      .filter((o) => o && o.type === 'text' && typeof o.text === 'string')
      .map((o) => o.text || '')
      .join('');
    if (joined.trim()) return joined.trim();
  }
  if (Array.isArray(obj.steps)) {
    const parts: string[] = [];
    for (const s of obj.steps) {
      if (!s || s.type === 'thought') continue;
      if (typeof s.text === 'string') parts.push(s.text);
      if (Array.isArray(s.content)) {
        for (const c of s.content) {
          if (c && c.type === 'text' && typeof c.text === 'string') {
            parts.push(c.text);
          }
        }
      }
    }
    if (parts.join('').trim()) return parts.join('').trim();
  }
  return '';
}

async function runStreamingJsonInteraction(params: {
  model: string;
  systemInstruction: string;
  input: Array<
    | { type: 'text'; text: string }
    | { type: 'image'; mime_type: string; data: string }
    | { type: 'document'; mime_type: string; data: string }
  >;
  schema: Record<string, unknown>;
  maxOutputTokens: number;
  thinkingLevel?: 'low' | 'minimal';
  stallTimeoutMs: number;
  maxTotalMs: number;
  useStream?: boolean;
  omitSchema?: boolean;
}): Promise<{ rawOutput: string; timedOut: boolean; timeoutError?: Error }> {
  const responseFormat = params.omitSchema
    ? { type: 'text' as const, mime_type: 'application/json' as const }
    : {
        type: 'text' as const,
        mime_type: 'application/json' as const,
        schema: params.schema,
      };

  if (params.useStream === false) {
    let timer: ReturnType<typeof setTimeout> | undefined;
    try {
      const reqPromise = ai.interactions.create({
        model: params.model,
        system_instruction: params.systemInstruction,
        input: params.input,
        generation_config: {
          max_output_tokens: params.maxOutputTokens,
          ...(params.thinkingLevel ? { thinking_level: params.thinkingLevel } : {}),
        },
        response_format: responseFormat,
        store: false,
      });
      const timeoutPromise = new Promise<never>((_, reject) => {
        timer = setTimeout(
          () => reject(new Error(`AI timeout after ${params.maxTotalMs}ms`)),
          params.maxTotalMs
        );
      });
      const interaction = await Promise.race([reqPromise, timeoutPromise]);
      return {
        rawOutput: extractTextFromInteractionObj(interaction),
        timedOut: false,
      };
    } finally {
      if (timer) clearTimeout(timer);
    }
  }

  let accumulated = '';
  let fallbackOutputText = '';
  let stallTimer: ReturnType<typeof setTimeout> | undefined;
  let totalTimer: ReturnType<typeof setTimeout> | undefined;

  const streamPromise = ai.interactions.create({
    model: params.model,
    system_instruction: params.systemInstruction,
    input: params.input,
    generation_config: {
      max_output_tokens: params.maxOutputTokens,
      ...(params.thinkingLevel ? { thinking_level: params.thinkingLevel } : {}),
    },
    response_format: responseFormat,
    stream: true,
    store: false,
  });

  try {
    const rawOutput = await new Promise<string>((resolve, reject) => {
      let settled = false;

      const cleanupTimers = () => {
        if (stallTimer) {
          clearTimeout(stallTimer);
          stallTimer = undefined;
        }
        if (totalTimer) {
          clearTimeout(totalTimer);
          totalTimer = undefined;
        }
      };

      const finishErr = (err: Error) => {
        if (settled) return;
        settled = true;
        cleanupTimers();
        reject(err);
      };

      const finishOk = (txt: string) => {
        if (settled) return;
        settled = true;
        cleanupTimers();
        resolve(txt);
      };

      const resetStall = (ms: number) => {
        if (stallTimer) clearTimeout(stallTimer);
        stallTimer = setTimeout(
          () => finishErr(new Error(`AI stream stalled after ${ms}ms`)),
          ms
        );
      };

      totalTimer = setTimeout(
        () => finishErr(new Error(`AI timeout after ${params.maxTotalMs}ms`)),
        params.maxTotalMs
      );
      // Allow up to 135s for initial model response/thinking, then stallTimeoutMs between deltas
      resetStall(Math.max(params.stallTimeoutMs, 135000));

      (async () => {
        const seenEvents = new Set<string>();
        try {
          const stream = await streamPromise;
          for await (const event of stream) {
            if (settled) break;
            resetStall(params.stallTimeoutMs);
            const evAny = event as {
              event_type?: string;
              delta?: { type?: string; text?: string };
              error?: { message?: string; code?: string | number };
              interaction?: {
                status?: string;
                output_text?: string;
                error?: { message?: string };
              };
            };
            if (evAny.event_type) seenEvents.add(evAny.event_type);

            if (evAny.event_type === 'error') {
              const codeTag = evAny.error?.code ? `(${evAny.error.code}) ` : '';
              throw new Error(
                `${codeTag}${evAny.error?.message || 'Lỗi luồng phản hồi từ mô hình AI (500).'}`
              );
            }

            if (
              (evAny.event_type === 'step.delta' || evAny.event_type === 'content.delta') &&
              evAny.delta?.type === 'text' &&
              evAny.delta.text
            ) {
              accumulated += evAny.delta.text;
            } else if (evAny.event_type === 'interaction.completed') {
              const extracted = extractTextFromInteractionObj(evAny.interaction);
              if (extracted) fallbackOutputText = extracted;
              if (evAny.interaction?.status === 'failed' && !accumulated && !fallbackOutputText) {
                throw new Error(
                  evAny.interaction.error?.message || 'Mô hình AI không hoàn tất xử lý (failed).'
                );
              }
            }
          }
          const finalOut = (accumulated || fallbackOutputText).trim();
          if (!finalOut) {
            console.warn(
              `Empty streaming output from ${params.model}; events=${Array.from(seenEvents).join(',')}`
            );
          }
          finishOk(finalOut);
        } catch (err) {
          finishErr(err instanceof Error ? err : new Error(String(err)));
        }
      })();
    });

    return { rawOutput, timedOut: false };
  } catch (err) {
    const partial = (accumulated || fallbackOutputText).trim();
    const wrappedErr = err instanceof Error ? err : new Error(String(err));
    if (partial.length > 400 && /timeout|stalled/i.test(wrappedErr.message)) {
      return { rawOutput: partial, timedOut: true, timeoutError: wrappedErr };
    }
    throw wrappedErr;
  }
}

const SYNTHESIS_SCHEMA = {
  type: 'object',
  properties: {
    executiveSummary: {
      type: 'string',
      description:
        'Nhận xét tổng quan ngắn gọn, trang trọng bằng tiếng Việt hành chính về kết quả tổng hợp, đối chiếu và những điểm cần lưu ý.',
    },
    columns: {
      type: 'array',
      description:
        'Danh sách ĐẦY ĐỦ các cột của bảng báo cáo (không giới hạn số lượng cột; giữ đủ tất cả các cột cần điền của biểu mẫu gốc như TT, Ngành, Chỉ tiêu, Dự tuyển, Trúng tuyển, Tỷ lệ cạnh tranh, Nhập học, Điểm chuẩn trúng tuyển...). Không bao gồm cột Ghi chú đối chiếu.',
      items: {
        type: 'object',
        properties: {
          id: { type: 'string', description: 'Mã định danh cột không dấu, ví dụ: tt, nganh, chi_tieu, du_tuyen, trung_tuyen, ty_le_canh_tranh, nhap_hoc, diem_chuan' },
          label: { type: 'string', description: 'Tên hiển thị tiếng Việt có dấu của cột' },
          align: { type: 'string', enum: ['left', 'center', 'right'] },
          isNumeric: { type: 'boolean' },
          colLetter: {
            type: 'string',
            description: 'Chữ cái cột tương ứng trong file Excel biểu mẫu gốc (ví dụ: A, B, AO, AP, AQ, AR, AS, AT) nếu có biểu mẫu Excel.',
          },
        },
        required: ['id', 'label', 'align', 'isNumeric'],
      },
    },
    rows: {
      type: 'array',
      description:
        'TOÀN BỘ 100% các dòng dữ liệu/ngành trong biểu mẫu (tuyệt đối không rút gọn hay cắt bớt còn 5 dòng mẫu; nếu biểu mẫu có 29 ngành thì phải trả về đủ cả 29 ngành).',
      items: {
        type: 'object',
        properties: {
          id: { type: 'string' },
          section: {
            type: 'string',
            description: 'Tên mảng/sheet của dòng (ví dụ: Sheet Tuyển sinh — Năm 2026 (K37) hoặc I. Công tác Tuyển sinh Sau đại học)',
          },
          sheetName: {
            type: 'string',
            description: 'Tên chính xác của sheet trong file Excel biểu mẫu gốc (ví dụ: Tuyển sinh) nếu có.',
          },
          excelRow: {
            type: 'integer',
            description: 'Số thứ tự dòng thực tế trong sheet Excel biểu mẫu gốc (ví dụ: 6, 7, ..., 34) nếu có.',
          },
          cells: {
            type: 'array',
            description: 'Giá trị từng ô tương ứng với từng column id trong columns',
            items: {
              type: 'object',
              properties: {
                columnId: { type: 'string' },
                value: { type: 'string' },
                status: {
                  type: 'string',
                  enum: ['matched', 'synthesized', 'conflict', 'missing'],
                },
                note: { type: 'string' },
              },
              required: ['columnId', 'value', 'status'],
            },
          },
          reconciliationNote: {
            type: 'string',
            description:
              'Ghi chú đối chiếu ngắn gọn của dòng nếu có tổng hợp hoặc sai lệch.',
          },
        },
        required: ['id', 'section', 'cells'],
      },
    },
  },
  required: ['executiveSummary', 'columns', 'rows'],
};

const NARRATIVE_REPORT_SCHEMA = {
  type: 'object',
  properties: {
    baseYear: { type: 'string', description: 'Năm báo cáo hiện tại, ví dụ: 2026' },
    nextYear: { type: 'string', description: 'Năm phương hướng kế tiếp, ví dụ: 2027' },
    documentTitle: {
      type: 'string',
      description: 'Tiêu đề văn bản hành chính, ví dụ: Tổng kết thực hiện công tác năm 2026 và phương hướng nhiệm vụ trọng tâm năm 2027',
    },
    dateLine: {
      type: 'string',
      description: 'Dòng địa danh ngày tháng, ví dụ: Thành phố Hồ Chí Minh, ngày 18 tháng 12 năm 2026',
    },
    preambleParagraphs: {
      type: 'array',
      items: { type: 'string' },
      description: '1-2 đoạn mở đầu trang trọng (Thực hiện... / Trên cơ sở đó, Phòng Sau đại học...).',
    },
    part1ComplianceHeading: {
      type: 'string',
      description: 'Tiêu đề mục 1 Phần 1 (ví dụ: 1. Việc chấp hành chủ trương, đường lối, chính sách hoặc Tổng quan bối cảnh).',
    },
    part1ComplianceBullets: {
      type: 'array',
      items: { type: 'string' },
      description: 'Các gạch đầu dòng ngắn gọn, chuẩn hành chính cho mục 1.',
    },
    part1ResultsSections: {
      type: 'array',
      description: 'Các tiểu mục kết quả chuyên môn thực hiện (ví dụ: 2.1. Công tác tuyển sinh trình độ tiến sĩ, 2.2. Công tác tuyển sinh trình độ thạc sĩ, 2.3. Công tác tổ chức đào tạo / quy mô...). Dẫn chứng CHÍNH XÁC số liệu từ bảng.',
      items: {
        type: 'object',
        properties: {
          heading: { type: 'string' },
          paragraphs: { type: 'array', items: { type: 'string' } },
        },
        required: ['heading', 'paragraphs'],
      },
    },
    part1ContributionsHeading: {
      type: 'string',
      description: 'Tiêu đề mục 3 (ví dụ: 3. Đánh giá chung kết quả nổi bật và đóng góp của đơn vị).',
    },
    part1ContributionsBullets: {
      type: 'array',
      items: { type: 'string' },
      description: 'Các luận điểm tổng hợp đóng góp, kết quả nổi bật gắn với số liệu.',
    },
    part1Highlights: {
      type: 'array',
      description: 'Bảng các hoạt động, số liệu nổi bật thực hiện trong năm.',
      items: {
        type: 'object',
        properties: {
          tt: { type: 'string' },
          activity: { type: 'string' },
          metrics: { type: 'string' },
        },
        required: ['tt', 'activity', 'metrics'],
      },
    },
    part1Limitations: {
      type: 'array',
      items: { type: 'string' },
      description: 'II.1. Tồn tại, hạn chế rút ra từ số liệu (ngành thiếu chỉ tiêu, chênh lệch nhập học/trúng tuyển, tiến độ...).',
    },
    part1Causes: {
      type: 'array',
      items: { type: 'string' },
      description: 'II.2. Nguyên nhân khách quan và nguyên nhân chủ quan.',
    },
    part1Remedies: {
      type: 'array',
      items: { type: 'string' },
      description: 'II.3. Biện pháp khắc phục.',
    },
    part2DirectionsSections: {
      type: 'array',
      description: 'Phần 2 - I. Phương hướng, giải pháp & đề xuất kiến nghị cụ thể cho năm sau (tư duy ngược trực tiếp từ số liệu năm hiện tại: điều chỉnh phân bổ chỉ tiêu, giải pháp truyền thông ngành hụt chỉ tiêu, tối ưu nhập học, chuyển đổi số...).',
      items: {
        type: 'object',
        properties: {
          heading: { type: 'string' },
          paragraphs: { type: 'array', items: { type: 'string' } },
        },
        required: ['heading', 'paragraphs'],
      },
    },
    part2KeyTasks: {
      type: 'array',
      description: 'Phần 2 - II. Bảng các nhiệm vụ trọng tâm, chỉ tiêu và thời hạn hoàn thành (Quý I, II, III, IV năm sau).',
      items: {
        type: 'object',
        properties: {
          tt: { type: 'string' },
          taskAndTarget: { type: 'string' },
          deadline: { type: 'string' },
        },
        required: ['tt', 'taskAndTarget', 'deadline'],
      },
    },
    recommendationsSummary: {
      type: 'string',
      description: 'Tóm tắt 3-5 đề xuất, kiến nghị chiến lược quan trọng nhất cho năm sau để lãnh đạo xem nhanh.',
    },
  },
  required: [
    'baseYear',
    'nextYear',
    'documentTitle',
    'dateLine',
    'preambleParagraphs',
    'part1ComplianceHeading',
    'part1ComplianceBullets',
    'part1ResultsSections',
    'part1ContributionsHeading',
    'part1ContributionsBullets',
    'part1Highlights',
    'part1Limitations',
    'part1Causes',
    'part1Remedies',
    'part2DirectionsSections',
    'part2KeyTasks',
    'recommendationsSummary',
  ],
};

function inferBaseAndNextYears(
  reportTitle: string,
  academicYear: string,
  instructions: string
): { baseYear: string; nextYear: string } {
  const explicitYearMatch = `${reportTitle} ${instructions}`.match(/\b(202[0-9])\b/);
  if (explicitYearMatch) {
    const base = Number(explicitYearMatch[1]);
    return { baseYear: String(base), nextYear: String(base + 1) };
  }
  const rangeMatch = academicYear.match(/(\d{4})-(\d{4})/);
  if (rangeMatch) {
    const y2 = Number(rangeMatch[2]);
    return { baseYear: String(y2), nextYear: String(y2 + 1) };
  }
  const currentYear = new Date().getFullYear();
  return { baseYear: String(currentYear), nextYear: String(currentYear + 1) };
}

function serializeTablesForNarrativePrompt(params: {
  columns: ReportColumn[];
  rows: ReportRow[];
  sheets?: ReportSheetData[];
}): string {
  const sheetList =
    params.sheets && params.sheets.length > 0
      ? params.sheets
      : [{ sheetName: 'Bảng tổng hợp chính', columns: params.columns, rows: params.rows }];

  return sheetList
    .map((sp) => {
      const cols = sp.columns || [];
      const rows = (sp.rows || []).slice(0, 140);
      if (cols.length === 0 || rows.length === 0) return '';
      const header = `| Phân mục | ${cols.map((c) => c.label).join(' | ')} | Ghi chú |`;
      const body = rows
        .map((r) => {
          const vals = cols.map((c) => r.cells?.[c.id]?.value || '—');
          return `| ${r.section || ''} | ${vals.join(' | ')} | ${r.reconciliationNote || ''} |`;
        })
        .join('\n');
      return `=== BẢNG SỐ LIỆU: ${sp.sheetName} (${rows.length} dòng) ===\n${header}\n${body}`;
    })
    .filter(Boolean)
    .join('\n\n')
    .slice(0, 70000);
}

async function generateNarrativeReportViaGemini(params: {
  reportTitle: string;
  academicYear: string;
  semesterOrBatch: string;
  reportType: string;
  instructions: string;
  executiveSummary: string;
  columns: ReportColumn[];
  rows: ReportRow[];
  sheets?: ReportSheetData[];
  extraGuidance?: string;
  vaultDatasets?: MasterDatasetRecord[];
}): Promise<NarrativeReportDocument> {
  const { baseYear, nextYear } = inferBaseAndNextYears(
    params.reportTitle,
    params.academicYear,
    `${params.instructions} ${params.extraGuidance || ''}`
  );

  const today = new Date();
  const defaultDateLine = `Thành phố Hồ Chí Minh, ngày ${today.getDate()} tháng ${today.getMonth() + 1} năm ${today.getFullYear()}`;

  const tablesText = serializeTablesForNarrativePrompt({
    columns: params.columns,
    rows: params.rows,
    sheets: params.sheets,
  });

  const vaultText = (params.vaultDatasets || [])
    .map((ds) => {
      const headerLine = `| ${ds.columns.map((c) => c.label).join(' | ')} |`;
      const rowLines = ds.rows.slice(0, 120).map((r) => {
        const vals = ds.columns.map((c) => r.cells?.[c.id]?.value || '—');
        return `| ${vals.join(' | ')} |`;
      });
      return `=== KHO TỔNG (${ds.domain} — ${ds.title} — ${ds.academicYear}) ===\n${headerLine}\n${rowLines.join('\n')}`;
    })
    .join('\n\n')
    .slice(0, 35000);

  const systemInstruction = `Bạn là Trưởng phòng / Chuyên viên tổng hợp cấp cao của Phòng Sau đại học — Trường Đại học Sư phạm TP. Hồ Chí Minh (HCMUE).
Nhiệm vụ của bạn là thực hiện TƯ DUY NGƯỢC TỪ DỮ LIỆU THỰC TẾ được cung cấp để soạn thảo bản BÁO CÁO TỔNG KẾT CÔNG TÁC NĂM ${baseYear} VÀ PHƯƠNG HƯỚNG, NHIỆM VỤ TRỌNG TÂM NĂM ${nextYear} chuẩn mực hành chính Việt Nam (giống cấu trúc Báo cáo tổng kết thực tế của Phòng Sau đại học — ĐHSP TP.HCM).

CẤU TRÚC CHUẨN BẮT BUỘC:
1. Mở đầu trang trọng ("Thực hiện...", "Trên cơ sở kết quả thực hiện...").
2. Phần 1 — KẾT QUẢ THỰC HIỆN NHIỆM VỤ NĂM ${baseYear}:
   - I. KẾT QUẢ ĐẠT ĐƯỢC:
     + Mục 1: Việc chấp hành chủ trương, quy chế hoặc Tổng quan công tác chỉ đạo, điều hành (ngắn gọn, trang trọng).
     + Mục 2: Kết quả thực hiện nhiệm vụ công tác năm ${baseYear} — tách thành các tiểu mục 2.1, 2.2... tương ứng ĐÚNG với các mảng dữ liệu có thực trong bảng (ví dụ: 2.1. Công tác tuyển sinh trình độ tiến sĩ / thạc sĩ / liên kết / bổ sung kiến thức; 2.2. Công tác tổ chức đào tạo & quy mô; 2.3. Công tác bảo vệ / tốt nghiệp / kiểm định nếu có số liệu).
       * BẮT BUỘC dẫn chứng CHÍNH XÁC từng con số tổng hợp, số ngành, chỉ tiêu, đăng ký/dự thi, trúng tuyển, nhập học, tỷ lệ % đạt chỉ tiêu, tỷ lệ nhập học/trúng tuyển, phân hiệu (CSC, PHGL, PHLA nếu có) và nêu rõ các ngành dẫn đầu hoặc hụt chỉ tiêu từ dữ liệu!
     + Mục 3: Đánh giá tổng hợp đóng góp chung đối với Trường và ngành Giáo dục (rút ra từ số liệu).
     + Mục 4 (part1Highlights): Bảng các hoạt động, số liệu nổi bật năm ${baseYear} (TT | Hoạt động | Số liệu).
   - II. TỒN TẠI, HẠN CHẾ VÀ NGUYÊN NHÂN (phân tích sắc bén từ chính số liệu thực tế!):
     + 1. Tồn tại, hạn chế: chỉ rõ những điểm nghẽn có thật từ dữ liệu (ví dụ: những ngành tuyển dưới 70% chỉ tiêu, độ chênh giữa số trúng tuyển và nhập học thực tế / tỷ lệ ảo cao, hay tiến độ bảo vệ chậm...).
     + 2. Nguyên nhân: tách rõ Nguyên nhân khách quan và Nguyên nhân chủ quan.
     + 3. Biện pháp khắc phục.
3. Phần 2 — PHƯƠNG HƯỚNG, NHIỆM VỤ TRỌNG TÂM NĂM ${nextYear} (TƯ DUY NGƯỢC TỪ DỮ LIỆU ${baseYear}):
   - I. Phương hướng & Đề xuất, Kiến nghị cho năm ${nextYear}:
     + Dựa trực tiếp vào số liệu năm ${baseYear} để đề xuất chỉ tiêu phấn đấu cụ thể (ví dụ % đạt chỉ tiêu Thạc sĩ, Tiến sĩ), kiến nghị điều chỉnh tăng/giảm phân bổ chỉ tiêu giữa các ngành hút thí sinh và ngành thiếu nguồn tuyển, giải pháp truyền thông tuyển sinh, giải pháp giảm tỷ lệ trúng tuyển nhưng không nhập học, chuyển đổi số/UIS/AI, nâng cao tỷ lệ tốt nghiệp đúng hạn...
   - II. Các nhiệm vụ trọng tâm (part2KeyTasks): Lập bảng gồm các nhiệm vụ cụ thể gắn chỉ tiêu định lượng và thời hạn hoàn thành (Quý I/${nextYear}, Quý II/${nextYear}, Quý III/${nextYear}, Quý IV/${nextYear}, Theo các đợt tuyển sinh trong năm).
4. NGUYÊN TẮC CỐT LÕI:
   - TUYỆT ĐỐI KHÔNG BỊA ĐẶT SỐ LIỆU. Mọi con số đưa vào báo cáo PHẢI tính đúng hoặc trích trực tiếp từ bảng số liệu/Kho Tổng được cung cấp.
   - Nếu dữ liệu chỉ tập trung vào 1 mảng (ví dụ chỉ có Tuyển sinh SĐH năm ${baseYear}), hãy tập trung phân tích thật sâu mảng Tuyển sinh đó (tách theo từng bậc/ngành/cơ sở, nêu tên cụ thể các ngành tiêu biểu trong bảng), KHÔNG tự bịa số liệu của các mảng khác như khảo sát hay tốt nghiệp nếu không có trong nguồn.
   - Văn phong hành chính giáo dục đại học chuẩn mực, mạch lạc, trang trọng.`;

  const userPrompt = `THÔNG TIN ĐẦU VÀO:
- Tên báo cáo: ${params.reportTitle}
- Loại báo cáo: ${params.reportType}
- Năm học: ${params.academicYear} | Đợt/Học kỳ: ${params.semesterOrBatch}
- Mốc năm phân tích: Năm thực hiện = ${baseYear} → Phương hướng, kiến nghị năm = ${nextYear}
- Ngày lập gợi ý: ${defaultDateLine}
- Chỉ đạo gốc của chuyên viên/lãnh đạo: ${params.instructions || '(Không có)'}
- Yêu cầu bổ sung khi viết báo cáo: ${params.extraGuidance || '(Viết báo cáo tổng kết đầy đủ, phân tích sâu từ số liệu và đề xuất kiến nghị cụ thể cho năm ' + nextYear + ')'}
- Tóm tắt sơ bộ: ${params.executiveSummary || '(Chưa có)'}

--- BẢNG SỐ LIỆU ĐÃ TỔNG HỢP ---
${tablesText || '(Chưa có bảng chi tiết)'}

${vaultText ? `--- DỮ LIỆU THAM CHIẾU BỔ SUNG TỪ KHO TỔNG ---\n${vaultText}` : ''}

Hãy trả về JSON chuẩn theo đúng schema để dựng thành Báo cáo Word hoàn chỉnh trình Lãnh đạo Trường Đại học Sư phạm TP. Hồ Chí Minh.`;

  const attempts = buildGeminiAttempts(210000, 150000);
  let lastErr: unknown;

  for (let i = 0; i < attempts.length; i++) {
    const cfg = attempts[i];
    if (cfg.model === 'gemini-4-hydrogen' && isHydrogenInCooldown()) {
      continue;
    }
    try {
      const res = await runStreamingJsonInteraction({
        model: cfg.model,
        systemInstruction,
        input: [{ type: 'text', text: userPrompt }],
        schema: NARRATIVE_REPORT_SCHEMA,
        maxOutputTokens: 65536,
        thinkingLevel: cfg.thinking,
        stallTimeoutMs: cfg.stallTimeoutMs,
        maxTotalMs: cfg.maxTotalMs,
        useStream: cfg.useStream,
      });
      if (!res.rawOutput) {
        throw res.timeoutError || new Error('Mô hình AI không trả về nội dung báo cáo.');
      }
      const cleaned = sanitizeJsonStringSyntax(extractJsonFromOutput(res.rawOutput));
      const parsed = JSON.parse(cleaned) as Omit<NarrativeReportDocument, 'generatedAt'>;
      if (
        !parsed ||
        !parsed.documentTitle ||
        !Array.isArray(parsed.part1ResultsSections) ||
        !Array.isArray(parsed.part2DirectionsSections)
      ) {
        throw new Error('Dữ liệu báo cáo tổng kết trả về chưa đủ cấu trúc.');
      }
      return {
        ...parsed,
        baseYear: parsed.baseYear || baseYear,
        nextYear: parsed.nextYear || nextYear,
        dateLine: parsed.dateLine || defaultDateLine,
        preambleParagraphs: Array.isArray(parsed.preambleParagraphs) ? parsed.preambleParagraphs : [],
        part1ComplianceBullets: Array.isArray(parsed.part1ComplianceBullets) ? parsed.part1ComplianceBullets : [],
        part1ResultsSections: Array.isArray(parsed.part1ResultsSections) ? parsed.part1ResultsSections : [],
        part1ContributionsBullets: Array.isArray(parsed.part1ContributionsBullets) ? parsed.part1ContributionsBullets : [],
        part1Highlights: Array.isArray(parsed.part1Highlights) ? parsed.part1Highlights : [],
        part1Limitations: Array.isArray(parsed.part1Limitations) ? parsed.part1Limitations : [],
        part1Causes: Array.isArray(parsed.part1Causes) ? parsed.part1Causes : [],
        part1Remedies: Array.isArray(parsed.part1Remedies) ? parsed.part1Remedies : [],
        part2DirectionsSections: Array.isArray(parsed.part2DirectionsSections) ? parsed.part2DirectionsSections : [],
        part2KeyTasks: Array.isArray(parsed.part2KeyTasks) ? parsed.part2KeyTasks : [],
        generatedAt: new Date().toISOString(),
      };
    } catch (err) {
      lastErr = err;
      markHydrogenRateLimitedIfNeeded(cfg.model, err);
      if (i < attempts.length - 1 && isRetryableGeminiError(err)) {
        await new Promise((r) => setTimeout(r, computeGeminiRetryDelayMs(cfg.model, err, i)));
        continue;
      }
      throw err;
    }
  }

  throw lastErr instanceof Error
    ? lastErr
    : new Error('Không thể khởi tạo nội dung Báo cáo Tổng kết.');
}

const app = express();
app.use(express.json({ limit: '5mb' }));

app.get('/api/health', (_req: Request, res: Response) => {
  res.json({ ok: true });
});

app.post(
  '/api/inspect-template',
  upload.single('templateFile'),
  async (req: Request, res: Response) => {
    try {
      const file = req.file;
      if (!file) {
        res.status(400).json({ error: 'Chưa nhận được tệp biểu mẫu.' });
        return;
      }
      const cleanName = sanitizeDisplayName(file.originalname);
      const ext = path.extname(cleanName).toLowerCase();
      if (ext === '.xls') {
        res.status(400).json({
          error:
            'Định dạng Excel cũ (.xls) không đọc được danh sách sheet tự động. Cô/Thầy vui lòng mở bằng Excel và lưu lại dưới dạng .xlsx rồi tải lên lại.',
        });
        return;
      }
      if (ext !== '.xlsx') {
        res.json({ fileName: cleanName, isExcel: false, sheets: [] });
        return;
      }

      const parsed = await parseExcelTemplateWithMeta(file.buffer, cleanName);
      res.json({
        fileName: cleanName,
        isExcel: true,
        sheets: parsed.sheetsInOrder.map((s) => ({
          sheetName: s.sheetName,
          rowCount: s.rows.length,
          emptyColCount: s.emptyColCount,
        })),
      });
    } catch (err) {
      console.error('Inspect template error:', err);
      res.status(500).json({
        error:
          err instanceof Error
            ? `Không thể đọc danh sách sheet của biểu mẫu: ${err.message}`
            : 'Không thể đọc cấu trúc tệp biểu mẫu.',
      });
    }
  }
);

app.post(
  '/api/read-template-content',
  upload.single('templateFile'),
  async (req: Request, res: Response) => {
    try {
      const file = req.file;
      if (!file) {
        res.status(400).json({ error: 'Chưa nhận được tệp biểu mẫu.' });
        return;
      }
      const cleanName = sanitizeDisplayName(file.originalname);
      const ext = path.extname(cleanName).toLowerCase();

      // 1. Word Document (.docx, .doc)
      if (ext === '.docx' || ext === '.doc') {
        const result = await mammoth.convertToHtml({ buffer: file.buffer });
        const rawResult = await mammoth.extractRawText({ buffer: file.buffer });
        const $ = cheerio.load(result.value || '');

        // Enhance styling of elements in the document
        $('table').addClass('w-full border-collapse border border-slate-300 my-4 text-xs');
        $('th').addClass('border border-slate-300 bg-slate-100 p-2 font-semibold text-slate-800 text-left');
        $('td').addClass('border border-slate-300 p-2 text-slate-700');
        $('h1').addClass('text-lg font-bold text-slate-900 mt-5 mb-2.5 pb-1 border-b border-slate-200');
        $('h2').addClass('text-base font-bold text-slate-900 mt-4 mb-2');
        $('h3').addClass('text-sm font-semibold text-slate-800 mt-3 mb-1');
        $('p').addClass('mb-2.5 leading-relaxed text-slate-800 text-sm');
        $('ul').addClass('list-disc pl-5 mb-3 space-y-1 text-sm text-slate-800');
        $('ol').addClass('list-decimal pl-5 mb-3 space-y-1 text-sm text-slate-800');

        const html = $('body').html() || `<p>${rawResult.value}</p>`;
        res.json({
          kind: 'docx',
          fileName: cleanName,
          html,
          rawText: rawResult.value || '',
        });
        return;
      }

      // 2. Excel Document (.xlsx, .xls)
      if (ext === '.xlsx' || ext === '.xls') {
        const workbook = new ExcelJS.Workbook();
        await workbook.xlsx.load(file.buffer as unknown as ArrayBuffer);
        const sheets: Array<{
          name: string;
          headers: string[];
          rows: string[][];
        }> = [];

        workbook.eachSheet((sheet) => {
          let maxRow = 0;
          let maxCol = 0;
          sheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
            row.eachCell({ includeEmpty: false }, (_cell, colNumber) => {
              if (colNumber > maxCol) maxCol = colNumber;
            });
            if (rowNumber > maxRow) maxRow = rowNumber;
          });
          if (maxRow === 0 || maxCol === 0) return;

          const allRows: string[][] = [];
          for (let r = 1; r <= Math.min(maxRow, 250); r++) {
            const row = sheet.getRow(r);
            const vals: string[] = [];
            for (let c = 1; c <= Math.min(maxCol, 40); c++) {
              vals.push(getExcelCellString(row.getCell(c)).trim());
            }
            if (vals.some(Boolean)) {
              allRows.push(vals);
            }
          }

          if (allRows.length > 0) {
            sheets.push({
              name: sheet.name,
              headers: allRows[0],
              rows: allRows.slice(1),
            });
          }
        });

        res.json({
          kind: 'xlsx',
          fileName: cleanName,
          sheets,
        });
        return;
      }

      // 3. Plain text / CSV
      if (ext === '.csv' || ext === '.txt') {
        const text = file.buffer.toString('utf-8');
        res.json({
          kind: 'text',
          fileName: cleanName,
          text,
        });
        return;
      }

      // 4. Fallback / PDF
      res.json({
        kind: 'text',
        fileName: cleanName,
        text: 'Tài liệu định dạng PDF hoặc nhị phân. Vui lòng tải về máy hoặc dùng chức năng Tổng hợp để AI đọc trực tiếp từng trang.',
      });
    } catch (err) {
      console.error('Read template content error:', err);
      res.status(500).json({
        error:
          err instanceof Error
            ? `Lỗi đọc nội dung file mẫu: ${err.message}`
            : 'Không thể đọc nội dung file mẫu.',
      });
    }
  }
);

function parseCsvRowsSimple(text: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = '';
  let inQuotes = false;
  const clean = text.replace(/^\uFEFF/, '');
  for (let i = 0; i < clean.length; i++) {
    const ch = clean[i];
    const next = clean[i + 1];
    if (inQuotes) {
      if (ch === '"' && next === '"') {
        cell += '"';
        i++;
      } else if (ch === '"') {
        inQuotes = false;
      } else {
        cell += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === ',' || ch === ';') {
      row.push(cell.trim());
      cell = '';
    } else if (ch === '\r' && next === '\n') {
      row.push(cell.trim());
      if (row.some(Boolean)) rows.push(row);
      row = [];
      cell = '';
      i++;
    } else if (ch === '\n' || ch === '\r') {
      row.push(cell.trim());
      if (row.some(Boolean)) rows.push(row);
      row = [];
      cell = '';
    } else {
      cell += ch;
    }
  }
  row.push(cell.trim());
  if (row.some(Boolean)) rows.push(row);
  return rows;
}

const VAULT_EXTRACT_SCHEMA = {
  type: 'object',
  properties: {
    sheets: {
      type: 'array',
      description: 'Danh sách các bảng dữ liệu trích xuất được từ tài liệu/hình ảnh.',
      items: {
        type: 'object',
        properties: {
          sheetName: {
            type: 'string',
            description:
              'Tên chủ đề/bảng (ví dụ: Tuyển sinh, Quy mô đào tạo, Đào tạo, Bảo vệ, Nghỉ học, Tốt nghiệp).',
          },
          columns: {
            type: 'array',
            items: {
              type: 'object',
              properties: {
                id: { type: 'string' },
                label: { type: 'string' },
                isNumeric: { type: 'boolean' },
              },
              required: ['id', 'label', 'isNumeric'],
            },
          },
          rows: {
            type: 'array',
            items: {
              type: 'object',
              properties: {
                section: { type: 'string' },
                cells: {
                  type: 'array',
                  items: {
                    type: 'object',
                    properties: {
                      columnId: { type: 'string' },
                      value: { type: 'string' },
                    },
                    required: ['columnId', 'value'],
                  },
                },
              },
              required: ['section', 'cells'],
            },
          },
        },
        required: ['sheetName', 'columns', 'rows'],
      },
    },
  },
  required: ['sheets'],
};

interface VaultSheetPayload {
  sheetName: string;
  columns: ReportColumn[];
  rows: ReportRow[];
}

interface VaultParseJobState {
  status: 'pending' | 'done' | 'error';
  result?: { fileName: string; sheets: VaultSheetPayload[] };
  error?: string;
  createdAt: number;
}

const vaultParseJobs = new Map<string, VaultParseJobState>();

function pruneOldVaultJobs() {
  const cutoff = Date.now() - 25 * 60 * 1000;
  for (const [id, job] of vaultParseJobs.entries()) {
    if (job.createdAt < cutoff) {
      vaultParseJobs.delete(id);
    }
  }
}

async function extractDocxTablesDirect(
  buffer: Buffer,
  cleanName: string
): Promise<VaultSheetPayload[] | null> {
  const htmlResult = await mammoth.convertToHtml({ buffer });
  const $ = cheerio.load(htmlResult.value || '');
  const tables = $('table').toArray();
  if (tables.length === 0) return null;

  const sheets: VaultSheetPayload[] = [];
  tables.forEach((tbl, tIdx) => {
    const rawRows: string[][] = [];
    $(tbl)
      .find('tr')
      .each((_, tr) => {
        const cells = $(tr)
          .find('th, td')
          .map((__, td) => $(td).text().replace(/\s+/g, ' ').trim())
          .get();
        if (cells.some(Boolean)) rawRows.push(cells);
      });
    if (rawRows.length < 2) return;

    const maxCols = Math.max(...rawRows.map((r) => r.length));
    if (maxCols < 2) return;

    const headers = rawRows[0];
    const dataRows = rawRows.slice(1);
    const columns: ReportColumn[] = Array.from({ length: maxCols }, (_, idx) => {
      const nonEmpty = dataRows.map((r) => (r[idx] || '').trim()).filter(Boolean);
      const numCount = nonEmpty.filter((v) => /^[\d.,\s%-]+$/.test(v)).length;
      const isNumeric = idx > 0 && nonEmpty.length > 0 && numCount >= nonEmpty.length * 0.6;
      return {
        id: `col_${idx}`,
        label: headers[idx] || `Cột ${idx + 1}`,
        align: isNumeric ? 'right' : 'left',
        isNumeric,
        colLetter: colIndexToLetter(idx + 1),
      };
    });

    const baseTitle = cleanName.replace(/\.(docx|doc)$/i, '');
    const sheetName = tables.length > 1 ? `${baseTitle} - Bảng ${tIdx + 1}` : baseTitle;
    const rows: ReportRow[] = dataRows.map((r, rIdx) => {
      const cells: Record<string, ReportCell> = {};
      columns.forEach((col, cIdx) => {
        const val = (r[cIdx] || '').trim();
        cells[col.id] = {
          value: val || '—',
          status: val ? 'matched' : 'missing',
          note: '',
        };
      });
      return {
        id: `vault_docx_${tIdx}_${rIdx}`,
        section: sheetName,
        sheetName,
        cells,
        reconciliationNote: `Nạp từ tệp Word ${cleanName}`,
      };
    });
    sheets.push({ sheetName, columns, rows });
  });

  return sheets.length > 0 ? sheets : null;
}

async function extractVaultFromDocumentViaGemini(
  file: Express.Multer.File,
  cleanName: string
): Promise<{ fileName: string; sheets: VaultSheetPayload[] }> {
  if (!process.env.GEMINI_API_KEY) {
    throw new Error('Chưa cấu hình GEMINI_API_KEY trên máy chủ để OCR tài liệu PDF/ảnh.');
  }

  const ext = path.extname(cleanName).toLowerCase();
  const baseTitle = cleanName.replace(/\.[^.]+$/, '');
  const contentBlocks: Array<
    | { type: 'text'; text: string }
    | { type: 'image'; data: string; mime_type: string }
    | { type: 'document'; data: string; mime_type: string }
  > = [];

  const promptText = `Hãy đọc toàn bộ tệp "${cleanName}" đính kèm (hỗ trợ OCR tiếng Việt chính xác trên PDF/ảnh chụp và phân tích bảng trong Word) và trích xuất toàn bộ số liệu Sau đại học ĐHSP TP.HCM vào đúng cấu trúc JSON:
{ "sheets": [{ "sheetName": string, "columns": [{ "id": string, "label": string, "isNumeric": boolean }], "rows": [{ "section": string, "cells": [{ "columnId": string, "value": string }] }] }] }.
Quy tắc bắt buộc:
1. Mỗi bảng riêng biệt trong tài liệu tách thành 1 phần tử trong "sheets", đặt "sheetName" đúng chủ đề (ví dụ: Tuyển sinh, Quy mô đào tạo, Đào tạo, Bảo vệ, Nghỉ học, Tốt nghiệp hoặc tên tiêu đề bảng).
2. Giữ ĐẦY ĐỦ 100% các dòng (ngành/chuyên ngành/chỉ tiêu) và ĐẦY ĐỦ các cột số liệu.
3. Đặt tên cột "label" rõ ràng theo tiêu đề cột gốc; nếu bảng có tiêu đề phân tầng (ví dụ Năm 2024 > Trúng tuyển), hãy ghép bằng dấu ">" để giữ đầy đủ ngữ nghĩa phân loại chủ đề.
4. Tuyệt đối KHÔNG bịa số liệu; ô nào trống ghi "—".`;

  contentBlocks.push({ type: 'text', text: promptText });

  if (ext === '.docx') {
    const wordText = await parseDocxBuffer(file.buffer, cleanName);
    contentBlocks.push({ type: 'text', text: wordText });
  } else if (ext === '.doc') {
    contentBlocks.push({
      type: 'document',
      data: file.buffer.toString('base64'),
      mime_type: 'application/msword',
    });
  } else if (ext === '.pdf') {
    const pdfRes = await extractTextFromPdfBuffer(file.buffer, cleanName, 65000);
    if (!pdfRes.isScanned && pdfRes.text) {
      contentBlocks.push({
        type: 'text',
        text: `=== NỘI DUNG PDF (${pdfRes.pageCount} trang): ${cleanName} ===\n${pdfRes.text}`,
      });
    } else {
      contentBlocks.push({
        type: 'document',
        data: file.buffer.toString('base64'),
        mime_type: 'application/pdf',
      });
    }
  } else {
    contentBlocks.push({
      type: 'image',
      data: file.buffer.toString('base64'),
      mime_type: normalizeMimeType(file),
    });
  }

  interface ParsedVaultExtraction {
    sheets?: Array<{
      sheetName: string;
      columns: Array<{ id: string; label: string; isNumeric: boolean }>;
      rows: Array<{
        section: string;
        cells: Array<{ columnId: string; value: string }>;
      }>;
    }>;
  }

  const salvagePartialVaultSheet = (
    slice: string,
    fallbackName: string
  ): NonNullable<ParsedVaultExtraction['sheets']>[number] | null => {
    let sheetName = fallbackName;
    const nameMatch = slice.match(/"sheetName"\s*:\s*"((?:\\.|[^"\\])*)"/);
    if (nameMatch) {
      try {
        sheetName = JSON.parse(`"${nameMatch[1]}"`) as string;
      } catch {
        sheetName = nameMatch[1];
      }
    }

    const colsMatch = slice.match(/"columns"\s*:\s*\[/);
    if (!colsMatch || colsMatch.index === undefined) return null;
    const colsStart = colsMatch.index + colsMatch[0].length - 1;
    let inStr = false;
    let esc = false;
    let bDepth = 0;
    let colsEnd = -1;
    for (let i = colsStart; i < slice.length; i++) {
      const ch = slice[i];
      if (esc) {
        esc = false;
        continue;
      }
      if (ch === '\\' && inStr) {
        esc = true;
        continue;
      }
      if (ch === '"') {
        inStr = !inStr;
        continue;
      }
      if (inStr) continue;
      if (ch === '[') bDepth++;
      else if (ch === ']') {
        bDepth--;
        if (bDepth === 0) {
          colsEnd = i;
          break;
        }
      }
    }
    if (colsEnd === -1) return null;

    let columns: Array<{ id: string; label: string; isNumeric: boolean }>;
    try {
      columns = JSON.parse(sanitizeJsonStringSyntax(slice.slice(colsStart, colsEnd + 1)));
    } catch {
      return null;
    }
    if (!Array.isArray(columns) || columns.length === 0) return null;

    const rowsMatch = slice.match(/"rows"\s*:\s*\[/);
    if (!rowsMatch || rowsMatch.index === undefined) return null;
    const rowsStart = rowsMatch.index + rowsMatch[0].length;
    const recoveredRows: NonNullable<ParsedVaultExtraction['sheets']>[number]['rows'] = [];

    let rInStr = false;
    let rEsc = false;
    let rDepth = 0;
    let rowStart = -1;
    for (let i = rowsStart; i < slice.length; i++) {
      const ch = slice[i];
      if (rEsc) {
        rEsc = false;
        continue;
      }
      if (ch === '\\' && rInStr) {
        rEsc = true;
        continue;
      }
      if (ch === '"') {
        rInStr = !rInStr;
        continue;
      }
      if (rInStr) continue;
      if (ch === ']' && rDepth === 0) break;
      if (ch === '{') {
        if (rDepth === 0) rowStart = i;
        rDepth++;
      } else if (ch === '}') {
        rDepth--;
        if (rDepth === 0 && rowStart !== -1) {
          try {
            const parsedRow = JSON.parse(
              sanitizeJsonStringSyntax(slice.slice(rowStart, i + 1))
            ) as NonNullable<ParsedVaultExtraction['sheets']>[number]['rows'][number];
            if (parsedRow && Array.isArray(parsedRow.cells)) {
              recoveredRows.push(parsedRow);
            }
          } catch {
            // Skip incomplete row
          }
          rowStart = -1;
        }
      }
    }

    if (recoveredRows.length === 0) return null;
    return { sheetName, columns, rows: recoveredRows };
  };

  const parseVaultJsonStrictOrSalvage = (
    raw: string
  ): { payload: ParsedVaultExtraction; wasRepaired: boolean } => {
    const cleaned = sanitizeJsonStringSyntax(extractJsonFromOutput(raw));
    try {
      const obj = JSON.parse(cleaned) as ParsedVaultExtraction;
      if (obj && Array.isArray(obj.sheets) && obj.sheets.length > 0) {
        return { payload: obj, wasRepaired: false };
      }
    } catch (parseErr) {
      const sheetsMatch = cleaned.match(/"sheets"\s*:\s*\[/);
      if (sheetsMatch && sheetsMatch.index !== undefined) {
        const start = sheetsMatch.index + sheetsMatch[0].length;
        const recoveredSheets: NonNullable<ParsedVaultExtraction['sheets']> = [];
        let inStr = false;
        let esc = false;
        let depth = 0;
        let objStart = -1;
        for (let idx = start; idx < cleaned.length; idx++) {
          const ch = cleaned[idx];
          if (esc) {
            esc = false;
            continue;
          }
          if (ch === '\\' && inStr) {
            esc = true;
            continue;
          }
          if (ch === '"') {
            inStr = !inStr;
            continue;
          }
          if (inStr) continue;
          if (ch === ']' && depth === 0) break;
          if (ch === '{') {
            if (depth === 0) objStart = idx;
            depth++;
          } else if (ch === '}') {
            depth--;
            if (depth === 0 && objStart !== -1) {
              const sheetSlice = cleaned.slice(objStart, idx + 1);
              try {
                const candidate = JSON.parse(
                  sanitizeJsonStringSyntax(sheetSlice)
                ) as NonNullable<ParsedVaultExtraction['sheets']>[number];
                if (
                  candidate &&
                  Array.isArray(candidate.columns) &&
                  Array.isArray(candidate.rows) &&
                  candidate.rows.length > 0
                ) {
                  recoveredSheets.push(candidate);
                }
              } catch {
                const partial = salvagePartialVaultSheet(
                  sheetSlice,
                  `${baseTitle} (${recoveredSheets.length + 1})`
                );
                if (partial) recoveredSheets.push(partial);
              }
              objStart = -1;
            }
          }
        }
        // Also salvage a still-open trailing sheet object if JSON cut off mid-sheet
        if (depth > 0 && objStart !== -1) {
          const partial = salvagePartialVaultSheet(
            cleaned.slice(objStart),
            `${baseTitle} (${recoveredSheets.length + 1})`
          );
          if (partial) recoveredSheets.push(partial);
        }
        if (recoveredSheets.length > 0) {
          return { payload: { sheets: recoveredSheets }, wasRepaired: true };
        }
      }
      throw parseErr;
    }
    throw new Error('Không trích xuất được bảng dữ liệu hợp lệ từ tài liệu.');
  };

  const countVaultRows = (p: ParsedVaultExtraction | null): number =>
    (p?.sheets || []).reduce((acc, s) => acc + (s.rows?.length || 0), 0);

  const attempts = buildGeminiAttempts(180000, 140000);

  let parsed: ParsedVaultExtraction | null = null;
  let bestSalvaged: ParsedVaultExtraction | null = null;
  let lastErr: unknown;
  for (let i = 0; i < attempts.length; i++) {
    const cfg = attempts[i];
    if (cfg.model === 'gemini-4-hydrogen' && isHydrogenInCooldown()) {
      continue;
    }
    try {
      const res = await runStreamingJsonInteraction({
        model: cfg.model,
        systemInstruction:
          'Bạn là chuyên viên dữ liệu Phòng Sau đại học Trường Đại học Sư phạm TP. Hồ Chí Minh. Trích xuất bảng số liệu chính xác 100% từ tài liệu tiếng Việt sang JSON chuẩn. Giữ tên columnId thật ngắn gọn và không để ký tự xuống dòng thô bên trong chuỗi JSON.',
        input: contentBlocks,
        schema: VAULT_EXTRACT_SCHEMA,
        maxOutputTokens: 65536,
        thinkingLevel: cfg.thinking,
        stallTimeoutMs: cfg.stallTimeoutMs,
        maxTotalMs: cfg.maxTotalMs,
        useStream: cfg.useStream,
        omitSchema: cfg.omitSchema,
      });
      if (!res.rawOutput) {
        throw res.timeoutError || new Error('Mô hình AI không trả về dữ liệu văn bản hợp lệ.');
      }
      const parsedRes = parseVaultJsonStrictOrSalvage(res.rawOutput);
      if (!parsedRes.wasRepaired && !res.timedOut) {
        parsed = parsedRes.payload;
        break;
      }
      if (!bestSalvaged || countVaultRows(parsedRes.payload) > countVaultRows(bestSalvaged)) {
        bestSalvaged = parsedRes.payload;
      }
      if (i === attempts.length - 1) {
        parsed = bestSalvaged;
        break;
      }
    } catch (err) {
      lastErr = err;
      markHydrogenRateLimitedIfNeeded(cfg.model, err);
      if (i < attempts.length - 1 && isRetryableGeminiError(err)) {
        await new Promise((r) => setTimeout(r, computeGeminiRetryDelayMs(cfg.model, err, i)));
        continue;
      }
      if (bestSalvaged) {
        parsed = bestSalvaged;
        break;
      }
      throw err;
    }
  }

  if (!parsed) {
    throw lastErr instanceof Error
      ? lastErr
      : new Error('Không trích xuất được dữ liệu từ tài liệu.');
  }

  const sheets: VaultSheetPayload[] = (parsed.sheets || [])
    .filter((s) => Array.isArray(s.columns) && Array.isArray(s.rows) && s.rows.length > 0)
    .map((s, sIdx) => {
      const columns: ReportColumn[] = s.columns.map((c, cIdx) => ({
        id: c.id || `col_${cIdx}`,
        label: c.label || `Cột ${cIdx + 1}`,
        align: c.isNumeric ? 'right' : 'left',
        isNumeric: Boolean(c.isNumeric),
        colLetter: colIndexToLetter(cIdx + 1),
      }));
      const sheetName = (s.sheetName || baseTitle).trim();
      const rows: ReportRow[] = s.rows.map((r, rIdx) => {
        const cells: Record<string, ReportCell> = {};
        for (const col of columns) {
          const found = r.cells?.find((c) => c.columnId === col.id);
          const val = String(found?.value ?? '').trim();
          const hasData = Boolean(val && val !== '—');
          cells[col.id] = {
            value: val || '—',
            status: hasData ? 'matched' : 'missing',
            note: '',
          };
        }
        return {
          id: `vault_doc_${sIdx}_${rIdx}`,
          section: r.section || sheetName,
          sheetName,
          cells,
          reconciliationNote: `Trích xuất từ ${cleanName}`,
        };
      });
      return { sheetName, columns, rows };
    });

  return { fileName: cleanName, sheets };
}

app.get('/api/parse-vault-status/:jobId', (req: Request, res: Response) => {
  const jobId = String(req.params.jobId || '').trim();
  const job = vaultParseJobs.get(jobId);
  if (!job) {
    res.status(404).json({
      error: 'Phiên đọc tài liệu vào Kho Tổng đã hết hạn hoặc không tồn tại. Vui lòng thử lại.',
    });
    return;
  }
  if (job.status === 'pending') {
    res.json({ status: 'pending' });
    return;
  }
  if (job.status === 'error') {
    vaultParseJobs.delete(jobId);
    res.status(500).json({ status: 'error', error: job.error || 'Lỗi đọc tài liệu.' });
    return;
  }
  vaultParseJobs.delete(jobId);
  res.json({ status: 'done', result: job.result });
});

app.post(
  '/api/parse-vault-file',
  upload.single('vaultFile'),
  async (req: Request, res: Response) => {
    try {
      const file = req.file;
      if (!file) {
        res.status(400).json({ error: 'Chưa nhận được tệp dữ liệu.' });
        return;
      }
      const cleanName = sanitizeDisplayName(file.originalname);
      const ext = path.extname(cleanName).toLowerCase();

      if (ext === '.csv') {
        const csvRows = parseCsvRowsSimple(file.buffer.toString('utf8'));
        if (csvRows.length < 2) {
          res.status(400).json({ error: 'Tệp CSV không đủ dòng tiêu đề và dữ liệu.' });
          return;
        }
        const headers = csvRows[0];
        const dataRows = csvRows.slice(1);
        const columns: ReportColumn[] = headers.map((h, idx) => {
          const numericCount = dataRows.filter((r) =>
            /^[\d.,\s%-]+$/.test((r[idx] || '').trim())
          ).length;
          const isNumeric = dataRows.length > 0 && numericCount >= dataRows.length * 0.6;
          return {
            id: `col_${idx}`,
            label: h || `Cột ${idx + 1}`,
            align: isNumeric ? 'right' : 'left',
            isNumeric,
            colLetter: colIndexToLetter(idx + 1),
          };
        });
        const rows: ReportRow[] = dataRows.map((r, rIdx) => {
          const cells: Record<string, ReportCell> = {};
          columns.forEach((col, cIdx) => {
            const val = (r[cIdx] || '').trim();
            cells[col.id] = {
              value: val || '—',
              status: val ? 'matched' : 'missing',
              note: '',
            };
          });
          return {
            id: `vault_csv_${rIdx}`,
            section: cleanName,
            sheetName: cleanName.replace(/\.csv$/i, ''),
            cells,
            reconciliationNote: `Nạp từ tệp ${cleanName}`,
          };
        });
        res.json({
          fileName: cleanName,
          sheets: [{ sheetName: cleanName.replace(/\.csv$/i, ''), columns, rows }],
        });
        return;
      }

      if (ext === '.xlsx' || ext === '.xls') {
        const parsed = await parseExcelTemplateWithMeta(file.buffer, cleanName);
        const sheetsPayload = parsed.sheetsInOrder
          .filter((s) => s.rows.length > 0)
          .map((sheet, sheetIdx) => {
            const nonEmptyCols = sheet.allColHeaders.filter((h) =>
              sheet.rows.some((r) => Boolean(r.cellsByColLetter[h.letter]?.trim()))
            );
            const colsMeta = nonEmptyCols.length > 0 ? nonEmptyCols : sheet.allColHeaders;

            const firstSegs = colsMeta.map((h) => h.headerText.split(' > ')[0] || '');
            const commonBanner =
              colsMeta.length > 1 &&
              firstSegs[0].length > 12 &&
              firstSegs.every((seg) => seg === firstSegs[0])
                ? firstSegs[0]
                : '';

            const columns: ReportColumn[] = colsMeta.map((h) => {
              let label = h.headerText;
              if (commonBanner && label.startsWith(`${commonBanner} > `)) {
                label = label.slice(commonBanner.length + 3);
              }
              const nonEmptyVals = sheet.rows
                .map((r) => (r.cellsByColLetter[h.letter] || '').trim())
                .filter(Boolean);
              const numCount = nonEmptyVals.filter((v) => /^[\d.,\s%-]+$/.test(v)).length;
              const isNumeric =
                h.letter !== 'A' &&
                nonEmptyVals.length > 0 &&
                numCount >= nonEmptyVals.length * 0.6;
              return {
                id: `col_${h.letter.toLowerCase()}`,
                label: label || h.letter,
                align: isNumeric ? 'right' : 'left',
                isNumeric,
                colLetter: h.letter,
              };
            });

            const rows: ReportRow[] = sheet.rows.map((r, rIdx) => {
              const cells: Record<string, ReportCell> = {};
              for (const col of columns) {
                const letter = col.colLetter || '';
                const rawVal = (r.cellsByColLetter[letter] || '').trim();
                cells[col.id] = {
                  value: rawVal || '—',
                  status: rawVal ? 'matched' : 'missing',
                  note: '',
                };
              }
              return {
                id: `vault_${sheetIdx}_${rIdx}_${r.excelRow}`,
                section: sheet.sheetName,
                sheetName: sheet.sheetName,
                excelRow: r.excelRow,
                cells,
                reconciliationNote: `Nạp từ ${cleanName} (Sheet ${sheet.sheetName})`,
              };
            });

            return {
              sheetName: sheet.sheetName,
              columns,
              rows,
            };
          });

        res.json({
          fileName: cleanName,
          sheets: sheetsPayload,
        });
        return;
      }

      if (ext === '.docx') {
        const directSheets = await extractDocxTablesDirect(file.buffer, cleanName);
        if (directSheets && directSheets.length > 0) {
          res.json({
            fileName: cleanName,
            sheets: directSheets,
          });
          return;
        }
      }

      const isSupportedDocOrImage =
        ext === '.docx' ||
        ext === '.doc' ||
        ext === '.pdf' ||
        ext === '.jpg' ||
        ext === '.jpeg' ||
        ext === '.png' ||
        ext === '.webp';

      if (!isSupportedDocOrImage) {
        res.status(400).json({
          error:
            'Định dạng tệp chưa được hỗ trợ. Vui lòng chọn Excel (.xlsx, .xls), CSV, Word (.docx, .doc), PDF (.pdf) hoặc Ảnh (.jpg, .png, .webp).',
        });
        return;
      }

      const isAsync = String(req.query.async || '') === '1';
      if (isAsync) {
        pruneOldVaultJobs();
        const jobId = `vjob_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
        vaultParseJobs.set(jobId, { status: 'pending', createdAt: Date.now() });

        extractVaultFromDocumentViaGemini(file, cleanName)
          .then((result) => {
            vaultParseJobs.set(jobId, {
              status: 'done',
              result,
              createdAt: Date.now(),
            });
          })
          .catch((err) => {
            const rawMsg =
              err instanceof Error ? err.message : 'Lỗi không xác định khi đọc tài liệu.';
            console.warn('Async vault parse failed:', rawMsg);
            const friendlyMsg = formatGeminiFriendlyError(rawMsg, 'vault');
            vaultParseJobs.set(jobId, {
              status: 'error',
              error: friendlyMsg,
              createdAt: Date.now(),
            });
          });

        res.status(202).json({ jobId, status: 'pending' });
        return;
      }

      const result = await extractVaultFromDocumentViaGemini(file, cleanName);
      res.json(result);
    } catch (err) {
      console.warn('Parse vault file failed:', err);
      const rawMsg = err instanceof Error ? err.message : '';
      res.status(500).json({
        error: rawMsg
          ? formatGeminiFriendlyError(rawMsg, 'vault')
          : 'Không thể đọc tệp dữ liệu.',
      });
    }
  }
);

interface SynthesisJobState {
  status: 'pending' | 'done' | 'error';
  result?: SynthesizeResponse;
  error?: string;
  createdAt: number;
}

const synthesisJobs = new Map<string, SynthesisJobState>();

function pruneOldSynthesisJobs() {
  const cutoff = Date.now() - 25 * 60 * 1000;
  for (const [id, job] of synthesisJobs.entries()) {
    if (job.createdAt < cutoff) {
      synthesisJobs.delete(id);
    }
  }
}

type SynthesisContentBlock =
  | { type: 'text'; text: string }
  | { type: 'image'; mime_type: string; data: string }
  | { type: 'document'; mime_type: string; data: string };

interface ParsedSourceSnippet {
  name: string;
  domainHint?: string;
  text: string;
}

interface ParsedSourceBundle {
  id: string;
  createdAt: number;
  expiresAt: number;
  sourcesMeta: ReportSourceMeta[];
  sourceFileNames: string[];
  parsedTextBlocks: ParsedSourceSnippet[];
  sourceAttachmentBlocks: SynthesisContentBlock[];
  structuredTables: StructuredSourceTable[];
  hasUnstructuredSources: boolean;
  warnings: string[];
  templateFile?: {
    buffer: Buffer;
    originalname: string;
    size: number;
  };
  masterVaultDatasets: MasterDatasetRecord[];
}

const parsedSourceBundles = new Map<string, ParsedSourceBundle>();
const SOURCE_BUNDLE_TTL_MS = 45 * 60 * 1000;

function pruneOldSourceBundles() {
  const now = Date.now();
  for (const [id, bundle] of parsedSourceBundles.entries()) {
    if (bundle.expiresAt < now) {
      parsedSourceBundles.delete(id);
    }
  }
  while (parsedSourceBundles.size > 20) {
    const oldestKey = parsedSourceBundles.keys().next().value;
    if (!oldestKey) break;
    parsedSourceBundles.delete(oldestKey);
  }
}

app.post(
  '/api/synthesis-session/prepare',
  upload.fields([
    { name: 'templateFile', maxCount: 1 },
    { name: 'sourceFiles', maxCount: 20 },
  ]),
  async (req: Request, res: Response) => {
    try {
      pruneOldSourceBundles();
      const filesMap = (req.files || {}) as Record<string, Express.Multer.File[]>;
      const templateFile = filesMap.templateFile?.[0];
      const sourceFiles = filesMap.sourceFiles || [];

      let urls: string[] = [];
      if (req.body.urls) {
        try {
          const parsedUrls = JSON.parse(String(req.body.urls));
          if (Array.isArray(parsedUrls)) {
            urls = parsedUrls.map((u) => String(u).trim()).filter(Boolean).slice(0, 10);
          }
        } catch {
          urls = String(req.body.urls)
            .split(/[\n,]+/)
            .map((s) => s.trim())
            .filter(Boolean)
            .slice(0, 10);
        }
      }

      let masterVaultDatasets: MasterDatasetRecord[] = [];
      if (req.body.masterVaultJson) {
        try {
          const parsedVault = JSON.parse(String(req.body.masterVaultJson));
          if (Array.isArray(parsedVault)) {
            masterVaultDatasets = parsedVault as MasterDatasetRecord[];
          }
        } catch {
          // ignore malformed optional vault payload
        }
      }

      const sourcesMeta: ReportSourceMeta[] = [];
      const sourceFileNames: string[] = [];
      const parsedTextBlocks: ParsedSourceSnippet[] = [];
      const sourceAttachmentBlocks: SynthesisContentBlock[] = [];
      const structuredTables: StructuredSourceTable[] = [];
      const warnings: string[] = [];
      let hasUnstructuredSources = false;

      if (templateFile) {
        const cleanTplName = sanitizeDisplayName(templateFile.originalname);
        sourcesMeta.push({ name: cleanTplName, kind: 'template', size: templateFile.size });
      }

      // 1. Parse source files ONCE
      for (const file of sourceFiles) {
        const cleanName = sanitizeDisplayName(file.originalname);
        const ext = path.extname(cleanName).toLowerCase();
        const kind = classifyFileKind(cleanName);
        sourceFileNames.push(cleanName);
        sourcesMeta.push({ name: cleanName, kind, size: file.size });

        if (ext === '.xlsx' || ext === '.xls') {
          const [textOut, structTbls] = await Promise.all([
            parseExcelBuffer(file.buffer, cleanName),
            parseExcelToStructuredTables(file.buffer, cleanName).catch(() => []),
          ]);
          parsedTextBlocks.push({ name: cleanName, text: textOut });
          structuredTables.push(...structTbls);
          if (structTbls.length === 0) hasUnstructuredSources = true;
        } else if (ext === '.csv') {
          const csvText = file.buffer.toString('utf-8').replace(/^\uFEFF/, '').slice(0, 45000);
          parsedTextBlocks.push({ name: cleanName, text: `=== NGUỒN CSV: ${cleanName} ===\n${csvText}` });
          const csvTbls = parseCsvToStructuredTables(file.buffer, cleanName);
          structuredTables.push(...csvTbls);
          if (csvTbls.length === 0) hasUnstructuredSources = true;
        } else if (ext === '.docx') {
          hasUnstructuredSources = true;
          parsedTextBlocks.push({ name: cleanName, text: await parseDocxBuffer(file.buffer, cleanName) });
        } else if (ext === '.pdf') {
          hasUnstructuredSources = true;
          const pdfRes = await extractTextFromPdfBuffer(file.buffer, cleanName, 60000);
          if (!pdfRes.isScanned && pdfRes.text) {
            parsedTextBlocks.push({
              name: cleanName,
              text: `=== NGUỒN PDF (${pdfRes.pageCount} trang): ${cleanName} ===\n${pdfRes.text}`,
            });
          } else {
            sourceAttachmentBlocks.push({
              type: 'text',
              text: `\n[TỆP NGUỒN PDF SCAN CẦN OCR: ${cleanName}]`,
            });
            sourceAttachmentBlocks.push({
              type: 'document',
              mime_type: 'application/pdf',
              data: file.buffer.toString('base64'),
            });
          }
        } else if (ext === '.jpg' || ext === '.jpeg' || ext === '.png' || ext === '.webp') {
          hasUnstructuredSources = true;
          sourceAttachmentBlocks.push({
            type: 'text',
            text: `\n[ẢNH SCAN/CHỤP CẦN OCR TIẾNG VIỆT - NGUỒN: ${cleanName}]`,
          });
          sourceAttachmentBlocks.push({
            type: 'image',
            mime_type: normalizeMimeType(file),
            data: file.buffer.toString('base64'),
          });
        } else {
          hasUnstructuredSources = true;
          parsedTextBlocks.push({
            name: cleanName,
            text: `=== NGUỒN VĂN BẢN: ${cleanName} ===\n${file.buffer.toString('utf-8').slice(0, 35000)}`,
          });
        }
      }

      // 2. Fetch URLs ONCE
      for (const url of urls) {
        hasUnstructuredSources = true;
        sourcesMeta.push({ name: url, kind: 'url' });
        try {
          const fetched = await validateAndFetchPublicUrl(url);
          parsedTextBlocks.push({
            name: fetched.title || fetched.url,
            text: `=== NGUỒN LIÊN KẾT WEB: ${fetched.url} (Tiêu đề: ${fetched.title}) ===\n${fetched.content}`,
          });
        } catch (err) {
          const msg = err instanceof Error ? err.message : String(err);
          warnings.push(`Không thể trích xuất URL "${url}": ${msg}`);
        }
      }

      // 3. Convert Master Vault datasets ONCE
      if (masterVaultDatasets.length > 0) {
        const vaultTables = vaultDatasetsToStructuredTables(masterVaultDatasets);
        structuredTables.push(...vaultTables);
        for (const ds of masterVaultDatasets) {
          sourcesMeta.push({
            name: `[Kho Tổng - ${ds.domain}] ${ds.title} (${ds.academicYear})`,
            kind: 'vault',
          });
          const headerLine = `| ${ds.columns.map((c) => c.label).join(' | ')} |`;
          let lastSection = '';
          const rowLines = ds.rows.map((r) => {
            const vals = ds.columns.map((c) => r.cells[c.id]?.value || '—');
            const sec = (r.section || '').trim();
            const showSec = sec && sec !== lastSection && sec !== ds.domain;
            if (sec) lastSection = sec;
            return showSec ? `| ${vals.join(' | ')} | [${sec}]` : `| ${vals.join(' | ')} |`;
          });
          parsedTextBlocks.push({
            name: ds.title,
            domainHint: ds.domain,
            text: `=== NGUỒN TỪ KHO DỮ LIỆU TỔNG (${ds.domain} — ${ds.title} — NH ${ds.academicYear} | TỔNG CỘNG ${ds.rows.length} DÒNG DỮ LIỆU THẬT — BẮT BUỘC GIỮ ĐỦ ${ds.rows.length} DÒNG) ===\n${headerLine}\n${rowLines.join('\n')}`,
          });
        }
      }

      const bundleId = `bnd_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
      const now = Date.now();
      const bundle: ParsedSourceBundle = {
        id: bundleId,
        createdAt: now,
        expiresAt: now + SOURCE_BUNDLE_TTL_MS,
        sourcesMeta,
        sourceFileNames,
        parsedTextBlocks,
        sourceAttachmentBlocks,
        structuredTables,
        hasUnstructuredSources,
        warnings,
        templateFile: templateFile
          ? {
              buffer: templateFile.buffer,
              originalname: templateFile.originalname,
              size: templateFile.size,
            }
          : undefined,
        masterVaultDatasets,
      };
      parsedSourceBundles.set(bundleId, bundle);

      res.json({
        sourceBundleId: bundleId,
        expiresAt: bundle.expiresAt,
        sourcesMeta,
        warnings,
        hasUnstructuredSources,
        structuredTableCount: structuredTables.length,
        hasTemplate: Boolean(templateFile),
      });
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Không thể đọc trước bộ tệp nguồn.';
      res.status(500).json({ error: msg });
    }
  }
);

app.delete('/api/synthesis-session/:bundleId', (req: Request, res: Response) => {
  const bundleId = String(req.params.bundleId || '').trim();
  if (bundleId) {
    parsedSourceBundles.delete(bundleId);
  }
  res.json({ ok: true });
});

app.get('/api/synthesize-status/:jobId', (req: Request, res: Response) => {
  const jobId = String(req.params.jobId || '').trim();
  const job = synthesisJobs.get(jobId);
  if (!job) {
    res.status(404).json({
      error: 'Phiên xử lý tổng hợp đã hết hạn hoặc không tồn tại. Vui lòng bấm Tổng hợp lại.',
    });
    return;
  }
  if (job.status === 'pending') {
    res.json({ status: 'pending' });
    return;
  }
  if (job.status === 'error') {
    synthesisJobs.delete(jobId);
    res.status(500).json({ status: 'error', error: job.error || 'Lỗi tổng hợp báo cáo.' });
    return;
  }
  synthesisJobs.delete(jobId);
  res.json({ status: 'done', result: job.result });
});

app.post(
  '/api/synthesize',
  upload.fields([
    { name: 'templateFile', maxCount: 1 },
    { name: 'sourceFiles', maxCount: 20 },
  ]),
  async (req: Request, res: Response) => {
    try {
      if (!process.env.GEMINI_API_KEY) {
        res.status(500).json({
          error:
            'Chưa cấu hình GEMINI_API_KEY trên máy chủ. Vui lòng kiểm tra trong mục Settings > Secrets.',
        });
        return;
      }

      const filesMap = (req.files || {}) as Record<string, Express.Multer.File[]>;
      const sourceBundleId = String(req.body.sourceBundleId || '').trim();
      const cachedBundle = sourceBundleId ? parsedSourceBundles.get(sourceBundleId) : undefined;
      if (cachedBundle) {
        cachedBundle.expiresAt = Date.now() + SOURCE_BUNDLE_TTL_MS;
      }

      const uploadedTemplateFile = filesMap.templateFile?.[0];
      const templateFile = uploadedTemplateFile || (cachedBundle?.templateFile as unknown as Express.Multer.File | undefined);
      const sourceFiles = filesMap.sourceFiles || [];

      const academicYear = String(req.body.academicYear || '2025-2026').trim();
      const semesterOrBatch = String(req.body.semesterOrBatch || 'Cả năm học').trim();
      const reportType = String(req.body.reportType || 'Báo cáo Tổng kết năm học').trim();
      const reportTitle = String(req.body.reportTitle || reportType).trim();
      const instructions = String(req.body.instructions || '').trim();
      const rawTargetSheet = String(req.body.targetSheetName || '').trim();
      const targetSheetName =
        rawTargetSheet && rawTargetSheet !== '__AUTO__' ? rawTargetSheet : undefined;
      const strictTemplateMode =
        String(req.body.strictTemplateMode ?? 'true').toLowerCase() !== 'false';
      const generateNarrativeReport =
        String(req.body.generateNarrativeReport ?? 'false').toLowerCase() === 'true';

      let urls: string[] = [];
      if (req.body.urls) {
        try {
          const parsedUrls = JSON.parse(String(req.body.urls));
          if (Array.isArray(parsedUrls)) {
            urls = parsedUrls.map((u) => String(u).trim()).filter(Boolean).slice(0, 10);
          }
        } catch {
          urls = String(req.body.urls)
            .split(/[\n,]+/)
            .map((s) => s.trim())
            .filter(Boolean)
            .slice(0, 10);
        }
      }

      let masterVaultDatasets: MasterDatasetRecord[] = [];
      if (req.body.masterVaultJson) {
        try {
          const parsedVault = JSON.parse(String(req.body.masterVaultJson));
          if (Array.isArray(parsedVault)) {
            masterVaultDatasets = parsedVault as MasterDatasetRecord[];
          }
        } catch {
          // ignore malformed optional vault payload
        }
      }

      let existingReport: {
        title?: string;
        columns: ReportColumn[];
        rows: ReportRow[];
      } | null = null;
      if (req.body.existingReportJson) {
        try {
          const parsedExisting = JSON.parse(String(req.body.existingReportJson));
          if (parsedExisting && Array.isArray(parsedExisting.columns) && Array.isArray(parsedExisting.rows)) {
            existingReport = parsedExisting;
          }
        } catch {
          // ignore
        }
      }

      const hasCachedData = Boolean(
        cachedBundle &&
          (cachedBundle.parsedTextBlocks.length > 0 ||
            cachedBundle.sourceAttachmentBlocks.length > 0 ||
            cachedBundle.structuredTables.length > 0)
      );

      if (
        !hasCachedData &&
        sourceFiles.length === 0 &&
        urls.length === 0 &&
        masterVaultDatasets.length === 0
      ) {
        res.status(400).json({
          error:
            'Vui lòng cung cấp ít nhất một tệp nguồn dữ liệu, liên kết Web, hoặc chọn dữ liệu từ Kho Dữ liệu Tổng.',
        });
        return;
      }

      const executeSynthesisPipeline = async (): Promise<SynthesizeResponse> => {
        const templateAttachmentBlocks: SynthesisContentBlock[] = [];
        const sourceAttachmentBlocks: SynthesisContentBlock[] = cachedBundle
          ? [...cachedBundle.sourceAttachmentBlocks]
          : [];
        const sourcesMeta: ReportSourceMeta[] = [];
        const warnings: string[] = cachedBundle ? [...cachedBundle.warnings] : [];
        const sourceFileNames: string[] = cachedBundle ? [...cachedBundle.sourceFileNames] : [];
        const parsedTextBlocks: ParsedSourceSnippet[] = cachedBundle
          ? [...cachedBundle.parsedTextBlocks]
          : [];
        const structuredTables: StructuredSourceTable[] = cachedBundle
          ? [...cachedBundle.structuredTables]
          : [];
        let hasUnstructuredSources = Boolean(cachedBundle?.hasUnstructuredSources);

        if (cachedBundle) {
          for (const sm of cachedBundle.sourcesMeta) {
            if (sm.kind !== 'template') {
              sourcesMeta.push(sm);
            }
          }
        }

        const effectiveVaultDatasets =
          masterVaultDatasets.length > 0
            ? masterVaultDatasets
            : cachedBundle?.masterVaultDatasets || [];

        // 1. Parse newly uploaded source files (skipped when fully reused from cachedBundle)
        for (const file of sourceFiles) {
          const cleanName = sanitizeDisplayName(file.originalname);
          const ext = path.extname(cleanName).toLowerCase();
          const kind = classifyFileKind(cleanName);
          sourceFileNames.push(cleanName);
          sourcesMeta.push({ name: cleanName, kind, size: file.size });

          if (ext === '.xlsx' || ext === '.xls') {
            const [textOut, structTbls] = await Promise.all([
              parseExcelBuffer(file.buffer, cleanName),
              parseExcelToStructuredTables(file.buffer, cleanName).catch(() => []),
            ]);
            parsedTextBlocks.push({ name: cleanName, text: textOut });
            structuredTables.push(...structTbls);
            if (structTbls.length === 0) hasUnstructuredSources = true;
          } else if (ext === '.csv') {
            const csvText = file.buffer.toString('utf-8').replace(/^\uFEFF/, '').slice(0, 45000);
            parsedTextBlocks.push({ name: cleanName, text: `=== NGUỒN CSV: ${cleanName} ===\n${csvText}` });
            const csvTbls = parseCsvToStructuredTables(file.buffer, cleanName);
            structuredTables.push(...csvTbls);
            if (csvTbls.length === 0) hasUnstructuredSources = true;
          } else if (ext === '.docx') {
            hasUnstructuredSources = true;
            parsedTextBlocks.push({ name: cleanName, text: await parseDocxBuffer(file.buffer, cleanName) });
          } else if (ext === '.pdf') {
            hasUnstructuredSources = true;
            const pdfRes = await extractTextFromPdfBuffer(file.buffer, cleanName, 60000);
            if (!pdfRes.isScanned && pdfRes.text) {
              parsedTextBlocks.push({
                name: cleanName,
                text: `=== NGUỒN PDF (${pdfRes.pageCount} trang): ${cleanName} ===\n${pdfRes.text}`,
              });
            } else {
              sourceAttachmentBlocks.push({
                type: 'text',
                text: `\n[TỆP NGUỒN PDF SCAN CẦN OCR: ${cleanName}]`,
              });
              sourceAttachmentBlocks.push({
                type: 'document',
                mime_type: 'application/pdf',
                data: file.buffer.toString('base64'),
              });
            }
          } else if (ext === '.jpg' || ext === '.jpeg' || ext === '.png' || ext === '.webp') {
            hasUnstructuredSources = true;
            sourceAttachmentBlocks.push({
              type: 'text',
              text: `\n[ẢNH SCAN/CHỤP CẦN OCR TIẾNG VIỆT - NGUỒN: ${cleanName}]`,
            });
            sourceAttachmentBlocks.push({
              type: 'image',
              mime_type: normalizeMimeType(file),
              data: file.buffer.toString('base64'),
            });
          } else {
            hasUnstructuredSources = true;
            parsedTextBlocks.push({
              name: cleanName,
              text: `=== NGUỒN VĂN BẢN: ${cleanName} ===\n${file.buffer.toString('utf-8').slice(0, 35000)}`,
            });
          }
        }

        // 2. Fetch Public URLs Safely (only if not already fetched in cachedBundle)
        const cachedUrlNames = new Set(
          (cachedBundle?.sourcesMeta || []).filter((s) => s.kind === 'url').map((s) => s.name)
        );
        for (const url of urls) {
          if (cachedUrlNames.has(url)) continue;
          hasUnstructuredSources = true;
          sourcesMeta.push({ name: url, kind: 'url' });
          try {
            const fetched = await validateAndFetchPublicUrl(url);
            parsedTextBlocks.push({
              name: fetched.title || fetched.url,
              text: `=== NGUỒN LIÊN KẾT WEB: ${fetched.url} (Tiêu đề: ${fetched.title}) ===\n${fetched.content}`,
            });
          } catch (err) {
            const msg = err instanceof Error ? err.message : String(err);
            warnings.push(`Không thể trích xuất URL "${url}": ${msg}`);
          }
        }

        // 3. Format Master Data Vault datasets (only if not already included in cachedBundle)
        if (!cachedBundle && masterVaultDatasets.length > 0) {
          structuredTables.push(...vaultDatasetsToStructuredTables(masterVaultDatasets));
          for (const ds of masterVaultDatasets) {
            sourcesMeta.push({
              name: `[Kho Tổng - ${ds.domain}] ${ds.title} (${ds.academicYear})`,
              kind: 'vault',
            });
            const headerLine = `| ${ds.columns.map((c) => c.label).join(' | ')} |`;
            let lastSection = '';
            const rowLines = ds.rows.map((r) => {
              const vals = ds.columns.map((c) => r.cells[c.id]?.value || '—');
              const sec = (r.section || '').trim();
              const showSec = sec && sec !== lastSection && sec !== ds.domain;
              if (sec) lastSection = sec;
              return showSec ? `| ${vals.join(' | ')} | [${sec}]` : `| ${vals.join(' | ')} |`;
            });
            parsedTextBlocks.push({
              name: ds.title,
              domainHint: ds.domain,
              text: `=== NGUỒN TỪ KHO DỮ LIỆU TỔNG (${ds.domain} — ${ds.title} — NH ${ds.academicYear} | TỔNG CỘNG ${ds.rows.length} DÒNG DỮ LIỆU THẬT — BẮT BUỘC GIỮ ĐỦ ${ds.rows.length} DÒNG) ===\n${headerLine}\n${rowLines.join('\n')}`,
            });
          }
        }

        const parsedTextSources = parsedTextBlocks.map((b) => b.text);

        // 4. Parse Template File (if provided) AFTER source context is gathered
        const noTemplateGuideByType: Record<string, string> = {
          'Báo cáo Tuyển sinh SĐH':
            'KHÔNG CÓ TỆP BIỂU MẪU GỐC. Hãy tự thiết kế ĐÚNG FORM CHUẨN của một Báo cáo Chi tiết Tuyển sinh Sau đại học bám sát Yêu cầu/Chỉ đạo nhập vào và dữ liệu nguồn (ví dụ: TT, Mã ngành, Ngành/Chuyên ngành đào tạo, Bậc/Định hướng Thạc sĩ NC/Ứng dụng & Tiến sĩ, Chỉ tiêu, Dự tuyển, Trúng tuyển, Tỷ lệ cạnh tranh / Đạt chỉ tiêu %, Nhập học thực tế, Điểm chuẩn trúng tuyển, Ghi chú). TUYỆT ĐỐI KHÔNG rập khuôn hay chèn thêm các mảng khác như Quy mô đào tạo, Đào tạo, Bảo vệ, Nghỉ học, Tốt nghiệp nếu nguồn/yêu cầu không hỏi.',
          'Báo cáo Tiến độ Luận văn/Đề án tốt nghiệp':
            'KHÔNG CÓ TỆP BIỂU MẪU GỐC. Hãy tự thiết kế ĐÚNG FORM CHUẨN của Báo cáo Tiến độ Đề cương / Chuyên đề / Luận văn / Đề án / Luận án bám sát Yêu cầu/Chỉ đạo nhập vào và dữ liệu nguồn. TUYỆT ĐỐI KHÔNG rập khuôn chèn đủ 6 mảng công tác.',
          'Báo cáo Khảo sát người học':
            'KHÔNG CÓ TỆP BIỂU MẪU GỐC. Hãy tự thiết kế ĐÚNG FORM CHUẨN của Báo cáo Kết quả Khảo sát người học (Hạng mục/Đối tượng, Cỡ mẫu, Số phiếu thu, Tỷ lệ phản hồi %, Điểm trung bình hài lòng, Ghi chú) bám sát Yêu cầu/Chỉ đạo và dữ liệu nguồn.',
          'Báo cáo Kiểm định chất lượng':
            'KHÔNG CÓ TỆP BIỂU MẪU GỐC. Hãy tự thiết kế ĐÚNG FORM CHUẨN của Báo cáo Kiểm định chất lượng Chương trình đào tạo SĐH theo các tiêu chuẩn/chỉ số trong Yêu cầu/Chỉ đạo và dữ liệu nguồn.',
          'Tùy chỉnh':
            'KHÔNG CÓ TỆP BIỂU MẪU GỐC. Hãy tự thiết kế đúng cấu trúc bảng chi tiết theo Yêu cầu & Chỉ đạo nhập vào và cấu trúc tự nhiên của dữ liệu nguồn; KHÔNG rập khuôn theo bảng 6 mảng.',
        };
        let templateContext =
          noTemplateGuideByType[reportType] ||
          'KHÔNG CÓ TỆP BIỂU MẪU GỐC. Hãy thiết kế đúng form chuẩn phù hợp với Tên báo cáo, Loại báo cáo và Yêu cầu/Chỉ đạo nhập vào; chỉ tổ chức theo các mảng có thực trong dữ liệu nguồn/yêu cầu, KHÔNG rập khuôn máy móc.';
        let extractedTemplateSheets: ExtractedTemplateSheet[] = [];
        if (templateFile) {
          const cleanTemplateName = sanitizeDisplayName(templateFile.originalname);
          const ext = path.extname(cleanTemplateName).toLowerCase();
          sourcesMeta.unshift({ name: cleanTemplateName, kind: 'template', size: templateFile.size });

          const combinedScoringHint = [
            reportType,
            reportTitle,
            instructions,
            sourceFileNames.join(' '),
            parsedTextSources.join('\n').slice(0, 8000),
          ].join(' ');

          const columnFilterHint = [
            instructions,
            reportTitle,
            masterVaultDatasets.map((d) => `${d.title} ${d.academicYear}`).join(' '),
            sourceFileNames.join(' '),
            !instructions && masterVaultDatasets.length === 0 ? academicYear : '',
          ]
            .filter(Boolean)
            .join(' ');

          if (ext === '.xlsx' || ext === '.xls') {
            const parsedTpl = await parseExcelTemplateWithMeta(
              templateFile.buffer,
              cleanTemplateName,
              combinedScoringHint,
              targetSheetName,
              columnFilterHint
            );
            templateContext = parsedTpl.text;
            extractedTemplateSheets = parsedTpl.sheets;
          } else if (ext === '.csv') {
            templateContext = `=== BIỂU MẪU CSV: ${cleanTemplateName} ===\n${templateFile.buffer.toString('utf-8').replace(/^\uFEFF/, '').slice(0, 45000)}`;
          } else if (ext === '.docx') {
            templateContext = await parseDocxBuffer(templateFile.buffer, cleanTemplateName);
          } else if (ext === '.pdf') {
            const pdfTpl = await extractTextFromPdfBuffer(templateFile.buffer, cleanTemplateName, 65000);
            if (!pdfTpl.isScanned && pdfTpl.text) {
              templateContext = `=== BIỂU MẪU PDF (${pdfTpl.pageCount} trang): ${cleanTemplateName} ===\nBiểu mẫu gốc là văn bản/bảng trích xuất từ tệp PDF "${cleanTemplateName}" dưới đây. Hãy bám đúng cấu trúc các phần, các bảng/cột và các dòng chỉ tiêu trong biểu mẫu này để tổng hợp, điền số liệu và đối chiếu:\n${pdfTpl.text}`;
            } else {
              templateContext = `Biểu mẫu gốc là tệp PDF đính kèm bên dưới có tên "${cleanTemplateName}". Hãy trích xuất nguyên vẹn cấu trúc các cột, các phần và các dòng chỉ tiêu từ tệp biểu mẫu PDF đó để điền và đối chiếu dữ liệu.`;
              templateAttachmentBlocks.push({
                type: 'document',
                mime_type: 'application/pdf',
                data: templateFile.buffer.toString('base64'),
              });
            }
          } else {
            warnings.push(`Định dạng biểu mẫu "${cleanTemplateName}" chưa hỗ trợ tối ưu, hệ thống sẽ cố gắng đọc dưới dạng văn bản.`);
            templateContext = templateFile.buffer.toString('utf-8').slice(0, 30000);
          }
        }

        const contentBlocks: SynthesisContentBlock[] = [
          ...templateAttachmentBlocks,
          ...sourceAttachmentBlocks,
        ];

        // 4.5. Smart Algorithmic Fast-Path & Hybrid Pre-Fill (for structured Excel/CSV + Master Vault)
        let fastMatchBaselinePrompt = '';
        let synthesisEngine: SynthesisEngineKind = 'ai';
        let schemaTemplateFallback: ReturnType<typeof mapStructuredTablesToSchemaTemplate> = null;
        if (extractedTemplateSheets.length > 0 && structuredTables.length > 0) {
          const targetTplSheet =
            (targetSheetName
              ? extractedTemplateSheets.find(
                  (s) => normalizeMatchText(s.sheetName) === normalizeMatchText(targetSheetName)
                )
              : undefined) ||
            [...extractedTemplateSheets].sort((a, b) => b.score - a.score)[0];

          // Direct deterministic mapping for header-only or 1-3 row sample templates
          // (guarantees ALL years 2020-2026 and ALL 32+ majors fill in <20ms with zero truncation or 503s)
          if (targetTplSheet && targetTplSheet.rows.length <= 3) {
            const schemaMapped = mapStructuredTablesToSchemaTemplate({
              templateSheet: targetTplSheet,
              sourceTables: structuredTables,
            });
            if (schemaMapped && schemaMapped.rows.length > 0) {
              schemaTemplateFallback = schemaMapped;
              if (!hasUnstructuredSources && urls.length === 0) {
                console.info(
                  `Schema-template fast-path resolved sheet="${targetTplSheet.sheetName}" (${schemaMapped.rows.length} rows, ${schemaMapped.columns.length} cols, years=${schemaMapped.yearsFound.join(',') || 'n/a'}, sources=${schemaMapped.sourceTableCount}) in 0 AI calls`
                );
                let narrativeReport: NarrativeReportDocument | undefined;
                if (generateNarrativeReport && !existingReport) {
                  try {
                    narrativeReport = await generateNarrativeReportViaGemini({
                      reportTitle,
                      academicYear,
                      semesterOrBatch,
                      reportType,
                      instructions,
                      executiveSummary: schemaMapped.summaryText,
                      columns: schemaMapped.columns,
                      rows: schemaMapped.rows,
                      vaultDatasets: effectiveVaultDatasets,
                    });
                  } catch (narrErr) {
                    const rawNarrMsg = narrErr instanceof Error ? narrErr.message : String(narrErr);
                    warnings.push(
                      `Đã ghép đủ ${schemaMapped.rows.length} dòng số liệu thật nhưng phần soạn thảo Báo cáo Tổng kết tạm gặp lỗi: ${formatGeminiFriendlyError(rawNarrMsg, 'synthesis')}`
                    );
                  }
                }
                return {
                  executiveSummary: schemaMapped.summaryText,
                  columns: schemaMapped.columns,
                  rows: schemaMapped.rows,
                  sources: sourcesMeta,
                  hasTemplate: Boolean(templateFile),
                  templateName: templateFile ? sanitizeDisplayName(templateFile.originalname) : undefined,
                  warnings: warnings.length > 0 ? warnings : undefined,
                  engine: 'fast-algorithm',
                  ...(narrativeReport ? { narrativeReport } : {}),
                };
              }
            }
          }

          if (targetTplSheet && targetTplSheet.rows.length > 0) {
            const fastRes = matchTemplateSheetFromStructuredTables({
              templateSheet: targetTplSheet,
              sourceTables: structuredTables,
              targetHintText: `${academicYear} ${semesterOrBatch} ${reportTitle} ${instructions}`,
              strictTemplateMode,
            });

            if (
              targetTplSheet.rows.length > 3 &&
              shouldUsePureFastPath(fastRes.coverage, hasUnstructuredSources, Boolean(existingReport))
            ) {
              console.info(
                `Fast-path resolved sheet="${targetTplSheet.sheetName}" (${fastRes.coverage.matchedRows}/${fastRes.coverage.totalRows} rows, ${fastRes.coverage.filledCells}/${fastRes.coverage.fillableCells} cells) in 0 AI calls`
              );
              let narrativeReport: NarrativeReportDocument | undefined;
              if (generateNarrativeReport && !existingReport) {
                try {
                  narrativeReport = await generateNarrativeReportViaGemini({
                    reportTitle,
                    academicYear,
                    semesterOrBatch,
                    reportType,
                    instructions,
                    executiveSummary: fastRes.summaryText,
                    columns: fastRes.columns,
                    rows: fastRes.rows,
                    vaultDatasets: effectiveVaultDatasets,
                  });
                } catch (narrErr) {
                  const rawNarrMsg = narrErr instanceof Error ? narrErr.message : String(narrErr);
                  warnings.push(
                    `Đã ghép xong bảng số liệu bằng xử lý tự động nhanh nhưng phần soạn thảo Báo cáo Tổng kết tạm gặp lỗi: ${formatGeminiFriendlyError(rawNarrMsg, 'synthesis')}`
                  );
                }
              }
              return {
                executiveSummary: fastRes.summaryText,
                columns: fastRes.columns,
                rows: fastRes.rows,
                sources: sourcesMeta,
                hasTemplate: Boolean(templateFile),
                templateName: templateFile ? sanitizeDisplayName(templateFile.originalname) : undefined,
                warnings: warnings.length > 0 ? warnings : undefined,
                engine: 'fast-algorithm',
                ...(narrativeReport ? { narrativeReport } : {}),
              };
            }

            if (fastRes.coverage.filledCells > 0) {
              synthesisEngine = 'hybrid-ai';
              fastMatchBaselinePrompt = `\n--- NỀN SỐ LIỆU ĐÃ KHỚP TỰ ĐỘNG TỪ KHO TỔNG / EXCEL CHUẨN (${fastRes.coverage.filledCells}/${Math.max(1, fastRes.coverage.fillableCells)} ô trống) ---
Phần mềm đã đối chiếu sẵn các bảng chuẩn bên dưới. Hãy GIỮ NGUYÊN các ô [ĐÃ KHỚP] nếu không mâu thuẫn với PDF/Word/ảnh scan; CHỈ tập trung điền các ô [CHƯA CÓ] từ nguồn văn bản/PDF/ảnh ngoài và kiểm tra đối chiếu chéo nếu phát hiện chênh lệch (đặt status="conflict" kèm ghi chú rõ cả hai nguồn).
${fastRes.baselineMarkdown}\n`;
            }
          }
        }

        // 5. Format Existing Report if performing incremental update / merge
        const primaryVaultDs =
          !templateFile && effectiveVaultDatasets.length === 1 && effectiveVaultDatasets[0].rows.length >= 4
            ? effectiveVaultDatasets[0]
            : null;
        const primaryStructuredSourceTable =
          !templateFile &&
          !primaryVaultDs &&
          structuredTables.length === 1 &&
          structuredTables[0].rows.length >= 4 &&
          !hasUnstructuredSources &&
          urls.length === 0
            ? structuredTables[0]
            : null;
        const expectedSingleSourceRows =
          primaryVaultDs?.rows.length || primaryStructuredSourceTable?.rows.length || 0;
        const existingLooksIncompleteVsVault = Boolean(
          expectedSingleSourceRows >= 4 &&
            existingReport &&
            existingReport.rows.length < Math.max(3, Math.ceil(expectedSingleSourceRows * 0.7))
        );

        const activeTemplateSheetForPrompt =
          extractedTemplateSheets.length > 0
            ? (targetSheetName
                ? extractedTemplateSheets.find(
                    (s) => normalizeMatchText(s.sheetName) === normalizeMatchText(targetSheetName)
                  )
                : undefined) || [...extractedTemplateSheets].sort((a, b) => b.score - a.score)[0]
            : undefined;
        const templateLooksLikeSampleSchema = Boolean(
          activeTemplateSheetForPrompt && activeTemplateSheetForPrompt.rows.length <= 3
        );
        const templateIsHeaderOnly = Boolean(
          activeTemplateSheetForPrompt && activeTemplateSheetForPrompt.rows.length === 0
        );

        let existingReportContext = '';
        if (existingReport) {
          const colHeader = `| Dòng Excel | Phần | ${existingReport.columns.map((c) => `${c.label}${c.colLetter ? ` (${c.colLetter})` : ''}`).join(' | ')} | Ghi chú đối chiếu |`;
          const rowLines = existingReport.rows.map((r) => {
            const cellVals = existingReport!.columns.map((c) => {
              const cell = r.cells[c.id];
              return `${cell?.value ?? '—'} [${cell?.status ?? 'matched'}]`;
            });
            return `| ${r.excelRow ?? ''} | ${r.section} | ${cellVals.join(' | ')} | ${r.reconciliationNote} |`;
          });
          existingReportContext = existingLooksIncompleteVsVault && expectedSingleSourceRows >= 4
            ? `\n--- BẢNG BÁO CÁO HIỆN TẠI (CHƯA ĐỦ DÒNG — CẦN BỔ SUNG ĐỦ TỪ NGUỒN) ---\nLƯU Ý ĐẶC BIỆT: Bảng hiện tại chỉ có ${existingReport.rows.length} dòng nhưng nguồn dữ liệu "${primaryVaultDs?.title || primaryStructuredSourceTable?.sourceName}" có ĐÚNG ${expectedSingleSourceRows} dòng dữ liệu thật. Hãy GIỮ ĐÚNG các cột gốc của nguồn và BỔ SUNG / THAY THẾ ĐẦY ĐỦ 100% toàn bộ ${expectedSingleSourceRows} dòng thật từ nguồn, TUYỆT ĐỐI KHÔNG chỉ giữ lại ${existingReport.rows.length} dòng cũ hay bịa số liệu minh họa.\n${colHeader}\n${rowLines.join('\n')}\n`
            : templateLooksLikeSampleSchema && existingReport.rows.length <= 3
              ? `\n--- BẢNG BÁO CÁO HIỆN TẠI (CHỈ MỚI CÓ ${existingReport.rows.length} DÒNG MẪU — CẦN MỞ RỘNG ĐỦ TẤT CẢ CÁC DÒNG THẬT) ---\nLƯU Ý ĐẶC BIỆT: Biểu mẫu gốc ${templateIsHeaderOnly ? 'chỉ có dòng tiêu đề cột (0 dòng dữ liệu)' : `chỉ có ${activeTemplateSheetForPrompt?.rows.length ?? existingReport.rows.length} dòng minh họa định dạng cột`}. Hãy GIỮ NGUYÊN 100% cấu trúc cột tiêu đề (cùng tên cột, thứ tự, colLetter) của biểu mẫu, nhưng BẮT BUỘC ĐIỀN ĐẦY ĐỦ 100% TẤT CẢ các dòng/ngành thật có trong nguồn dữ liệu (Kho Tổng / tệp nguồn / liên kết web), TUYỆT ĐỐI KHÔNG chỉ dừng ở ${existingReport.rows.length} dòng mẫu!\n${colHeader}\n${rowLines.join('\n')}\n`
              : `\n--- BẢNG BÁO CÁO HIỆN TẠI CẦN NẠP THÊM / ĐỐI CHIẾU BỔ SUNG ---\nCHẾ ĐỘ CẬP NHẬT BỔ SUNG: Giữ nguyên cấu trúc cột (cùng id, colLetter) và giữ toàn bộ các dòng/ô đã có sẵn của bảng hiện tại (trạng thái matched giữ nguyên). Với các ô còn thiếu ("missing") hoặc có dữ liệu mới trong các nguồn vừa nạp thêm: điền giá trị mới với status="synthesized" và ghi chú "[Bổ sung từ nguồn mới: Tên_file]". Nếu nguồn mới lệch với số liệu đang có trong bảng hiện tại -> đặt status="conflict" và ghi "[Cần xem lại: Bảng cũ ghi X, Nguồn mới ghi Y]". Nếu nguồn mới có thêm ngành/chỉ tiêu/dòng mới chưa có -> bổ sung thêm dòng vào đúng các cột hiện có.\n${colHeader}\n${rowLines.join('\n')}\n`;
        }

        const systemInstruction = `Bạn là Chuyên viên Tổng hợp Dữ liệu & Kiểm soát Chất lượng Báo cáo cấp cao của Phòng Sau đại học — Trường Đại học Sư phạm TP. Hồ Chí Minh (HCMUE).
Nhiệm vụ của bạn là đọc, thực hiện OCR tiếng Việt chính xác (với hình ảnh scan/PDF), trích xuất và ĐỐI CHIẾU CHÉO toàn bộ nguồn dữ liệu được cung cấp để tạo bảng báo cáo tổng hợp chính xác tuyệt đối, không bịa đặt số liệu.

NGUYÊN TẮC NGHIỆP VỤ SAU ĐẠI HỌC (ĐHSP TP.HCM):
1. Luôn tách bạch rõ ràng giữa các bậc và định hướng khi nguồn có dữ liệu:
   - Thạc sĩ định hướng Nghiên cứu vs. Thạc sĩ định hướng Ứng dụng.
   - Luận văn Thạc sĩ (định hướng nghiên cứu) vs. Đề án tốt nghiệp Thạc sĩ (định hướng ứng dụng) vs. Đề cương / Chuyên đề / Luận án Tiến sĩ.
2. Đối với mảng Khảo sát người học: Tính toán và đối chiếu chính xác Tỷ lệ phản hồi (%) và Điểm hài lòng trung bình (thang điểm tương ứng trong tài liệu), tách rõ khảo sát học phần/giảng dạy, khảo sát học viên tốt nghiệp và cơ sở vật chất nếu có.
3. Nếu KHÔNG CÓ tệp biểu mẫu gốc (và không ở chế độ cập nhật bảng hiện có):
   - KHÔNG BAO GIỜ rập khuôn máy móc mọi báo cáo vào bảng 6 mảng công tác SĐH.
   - BẮT BUỘC GIỮ ĐẦY ĐỦ 100% TẤT CẢ CÁC DÒNG / NGÀNH ĐÀO TẠO có trong nguồn dữ liệu Kho Dữ liệu Tổng hoặc tệp nguồn (ví dụ nguồn có 32 ngành thì PHẢI xuất đủ cả 32 ngành + dòng Tổng cộng nếu có). TUYỆT ĐỐI KHÔNG ĐƯỢC rút gọn còn 2–5 dòng mẫu hay tự bịa số liệu minh họa (như 30, 15, 12, 10, 5.0)!
   - NẾU người dùng có nêu rõ danh sách cột hoặc cách phân loại trong "Yêu cầu & Chỉ đạo chi tiết" (ví dụ: "chỉ tiêu, đăng ký, trúng tuyển, nhập học", "tách theo từng ngành", "tính tỷ lệ %"): dựng đúng các cột đó theo yêu cầu.
   - NẾU người dùng KHÔNG yêu cầu đổi bộ cột (và không có biểu mẫu gốc): BẮT BUỘC LẤY NGUYÊN CÁC CỘT TIÊU ĐỀ CỦA NGUỒN DỮ LIỆU (tệp Excel/CSV hoặc Kho Dữ liệu Tổng được nạp — đúng tên cột, đúng thứ tự cột) và xuất đầy đủ 100% tất cả các dòng dữ liệu từ nguồn! TUYỆT ĐỐI KHÔNG tự chế/đổi tên lại thành bộ cột khác nếu nguồn đã có bảng cột sẵn.
   - Chỉ khi nguồn dữ liệu hoàn toàn là văn bản tự do/PDF/ảnh không có bảng cột sẵn (và người dùng không chỉ định cột) mới tự thiết kế cấu trúc cột phù hợp với "Loại báo cáo" và "Yêu cầu & Chỉ đạo chi tiết".
4. Nếu CÓ tệp biểu mẫu gốc (Excel, CSV, Word, PDF):
   - NGUYÊN TẮC BẮT BUỘC CHO MỌI BIỂU MẪU: **GIỮ NGUYÊN 100% CÁC CỘT TIÊU ĐỀ CỦA MẪU GỐC** (đúng tên cột, đúng thứ tự cột, đúng colLetter, không tự thêm/bớt/đổi tên cột mới).
   - **GẮN ĐẦY ĐỦ 100% TẤT CẢ DỮ LIỆU TỪ NGUỒN VÀO ĐÚNG CÁC CỘT CỦA MẪU**: nguồn có bao nhiêu dòng/ngành thì xuất đủ bấy nhiêu dòng/ngành (kể cả khi mẫu chỉ có dòng tiêu đề cột với 0 dòng dữ liệu, hoặc chỉ có 1–3 dòng ví dụ minh họa, hoặc mẫu có ít dòng hơn nguồn). TUYỆT ĐỐI KHÔNG rút gọn, cắt bỏ bớt dòng/ngành từ nguồn!
   - Với biểu mẫu Excel nhiều cột đã có dữ liệu năm cũ: chỉ đưa vào mảng columns các cột nhận diện (TT, Ngành/Chuyên ngành) VÀ các cột mục tiêu cần điền / thuộc năm-đợt được yêu cầu (và điền chính xác colLetter, sheetName, excelRow) để hệ thống giữ nguyên các cột năm cũ trong file Excel gốc.${
      templateFile && strictTemplateMode
        ? templateLooksLikeSampleSchema
          ? `
   - CHẾ ĐỘ BIỂU MẪU KHUNG CỘT (${templateIsHeaderOnly ? 'MẪU CHỈ CÓ DÒNG TIÊU ĐỀ CỘT' : `MẪU CHỈ CÓ ${activeTemplateSheetForPrompt?.rows.length ?? 1} DÒNG VÍ DỤ`}): GIỮ NGUYÊN 100% TẤT CẢ CÁC CỘT của mẫu gốc (đúng tên cột, thứ tự, colLetter — KHÔNG tự thêm/bớt/đổi tên cột). ĐỒNG THỜI BẮT BUỘC ĐỔ ĐẦY ĐỦ 100% TẤT CẢ CÁC DÒNG / NGÀNH THẬT từ nguồn dữ liệu (ví dụ nguồn có 32 ngành thì PHẢI xuất đủ cả 32 ngành, đánh STT liên tục 1..N).`
          : `
   - CHẾ ĐỘ BÁM SÁT CỘT MẪU GỐC: GIỮ NGUYÊN 100% CÁC CỘT của mẫu gốc (KHÔNG tự chế thêm cột mới, KHÔNG tự tạo các mục I, II, III tổng hợp khác nếu mẫu không có). Điền đối chiếu đầy đủ các dòng có sẵn trong mẫu VÀ nếu nguồn có thêm dòng/ngành thật chưa có trong mẫu thì bổ sung thêm ở cuối bảng theo đúng các cột của mẫu.`
        : ''
    }

QUY TẮC GÁN TRẠNG THÁI VÀ GHI CHÚ BẮT BUỘC CHO TỪNG Ô (status & note):
- "matched": Dữ liệu ĐÃ CÓ SẴN trong file biểu mẫu gốc (hoặc bảng hiện tại) VÀ KHỚP CHÍNH XÁC với nguồn dữ liệu. Giữ nguyên nội dung gốc. KHÔNG cần truyền trường note.
- "synthesized": Dữ liệu MỚI ĐƯỢC TỔNG HỢP / ĐIỀN THÊM từ các nguồn vào ô trống (hoặc tổng hợp từ Kho Dữ liệu Tổng / nguồn mới bổ sung). Ghi note ngắn: "[Nguồn: Tên]"
- "conflict": Dữ liệu có SỰ SAI LỆCH giữa các nguồn với nhau HOẶC lệch so với số liệu có sẵn. Ghi note rõ: "[Lệch: X vs Y]"
- "missing": Mục chỉ tiêu có trong biểu mẫu gốc nhưng KHÔNG TÌM THẤY DỮ LIỆU ở tất cả các nguồn. Đặt value là "—" và KHÔNG cần truyền trường note.

QUY TẮC ĐỊNH DẠNG JSON:
- Trả về đúng object JSON: { "executiveSummary": string, "columns": [{ "id", "label", "align": "left"|"center"|"right", "isNumeric": boolean, "colLetter"?: string }], "rows": [{ "id", "section", "sheetName"?: string, "excelRow"?: number, "cells": [{ "columnId", "value", "status": "matched"|"synthesized"|"conflict"|"missing", "note"?: string }], "reconciliationNote"?: string }] }.
- Mọi ô trong mảng cells của mỗi dòng PHẢI khớp đúng columnId đã khai báo trong mảng columns.
- KHÔNG truyền trường note trên ô matched/missing và giữ reconciliationNote thật ngắn gọn để phản hồi nhanh, không bị cắt ngang JSON.
- TUYỆT ĐỐI KHÔNG tự ý bịa số liệu nếu không có trong nguồn. Mọi số liệu không tìm thấy phải đặt status="missing".`;

        const strictTemplateNote =
          templateFile && strictTemplateMode
            ? templateLooksLikeSampleSchema
              ? `\n- CHẾ ĐỘ BIỂU MẪU KHUNG CỘT: Giữ nguyên 100% các cột tiêu đề của mẫu gốc${targetSheetName ? ` (sheet "${targetSheetName}")` : ''}; BẮT BUỘC xuất ĐẦY ĐỦ 100% tất cả các dòng/ngành thật có trong nguồn dữ liệu (${templateIsHeaderOnly ? 'mẫu không có dòng dữ liệu sẵn' : `không chỉ ${activeTemplateSheetForPrompt?.rows.length ?? 1} dòng ví dụ`}).`
              : `\n- CHẾ ĐỘ MẪU GỐC: Giữ nguyên 100% các cột của mẫu gốc${targetSheetName ? ` (chỉ điền sheet "${targetSheetName}")` : ''}; điền đủ các dòng có sẵn và thêm đủ các dòng/ngành mới nếu nguồn có thêm.`
            : !templateFile
              ? `\n- KHÔNG CÓ BIỂU MẪU: Lấy nguyên các cột tiêu đề của nguồn dữ liệu (trừ khi yêu cầu chi tiết chỉ định bộ cột khác) và xuất đầy đủ 100% tất cả các dòng dữ liệu thật.`
              : '';

        const maxSourcesChars =
          !templateFile
            ? 180000
            : templateLooksLikeSampleSchema
              ? 150000
              : templateContext.length > 35000
                ? 55000
                : 72000;
        const combinedSourcesText = selectRelevantTextSnippets(
          parsedTextBlocks,
          targetSheetName,
          `${reportType} ${instructions}`,
          maxSourcesChars
        );
        const completenessHint =
          expectedSingleSourceRows >= 3
            ? `\n- KIỂM TRA ĐỦ DÒNG BẮT BUỘC: Nguồn dữ liệu đang có ĐÚNG ${expectedSingleSourceRows} dòng dữ liệu. BẮT BUỘC giữ nguyên các cột của nguồn và xuất đủ toàn bộ ${expectedSingleSourceRows} dòng/ngành thật, TUYỆT ĐỐI KHÔNG xuất 2–3 dòng minh họa hay tự bịa số liệu!`
            : '';
        const userPromptText = `THÔNG TIN BÁO CÁO CẦN TỔNG HỢP:
- Tên báo cáo: ${reportTitle}
- Năm học: ${academicYear}
- Đợt / Học kỳ: ${semesterOrBatch}
- Loại báo cáo: ${reportType}${strictTemplateNote}${completenessHint}

YÊU CẦU & CHỈ ĐẠO CHI TIẾT TỪ LÃNH ĐẠO / CHUYÊN VIÊN:
${instructions || `(Không có chỉ đạo bổ sung — lập đúng form chuẩn chi tiết theo "${reportType}" và dữ liệu nguồn)`}
${existingReportContext}${fastMatchBaselinePrompt}
--- BIỂU MẪU GỐC ---
${templateContext}

--- CÁC NGUỒN DỮ LIỆU VĂN BẢN / BẢNG TÍNH / KHO TỔNG / WEB ---
${combinedSourcesText || '(Dữ liệu nguồn được đính kèm dưới dạng tệp PDF/Hình ảnh bên dưới)'}

Hãy phân tích, đối chiếu chéo toàn bộ các nguồn trên (bao gồm cả hình ảnh và PDF đính kèm nếu có). LƯU Ý QUAN TRỌNG: Xuất ĐỦ 100% các dòng/ngành thật từ biểu mẫu và/hoặc Kho Dữ liệu Tổng, KHÔNG cắt bớt dòng, KHÔNG bịa số liệu minh họa, KHÔNG tự chế cấu trúc mới nếu đã có mẫu cũ, và ánh xạ đúng sheetName, excelRow, colLetter.`;

        contentBlocks.unshift({ type: 'text', text: userPromptText });

        const attempts = buildGeminiAttempts(210000, 230000);

        let parsedJson: ParsedSynthesisPayload | null = null;
        let bestSalvaged: ParsedSynthesisPayload | null = null;
        let lastGeminiErr: unknown;

        const canDirectSourceTableFallback = Boolean(
          primaryStructuredSourceTable &&
            (!existingReport || existingLooksIncompleteVsVault) &&
            !hasUnstructuredSources &&
            urls.length === 0
        );
        const canDirectVaultFallback =
          !templateFile &&
          (!existingReport || existingLooksIncompleteVsVault) &&
          ((sourceFileNames.length === 0 &&
            urls.length === 0 &&
            effectiveVaultDatasets.length > 0 &&
            effectiveVaultDatasets.some((d) => d.rows.length > 0)) ||
            canDirectSourceTableFallback);
        const minExpectedVaultRows =
          primaryVaultDs && (!existingReport || existingLooksIncompleteVsVault) && sourceFileNames.length === 0 && urls.length === 0
            ? Math.max(3, Math.ceil(primaryVaultDs.rows.length * 0.7))
            : canDirectSourceTableFallback && primaryStructuredSourceTable
              ? Math.max(3, Math.ceil(primaryStructuredSourceTable.rows.length * 0.7))
              : 0;
        let usedDirectVaultFallback = false;

        const buildDirectVaultPayload = (): ParsedSynthesisPayload => {
          if (canDirectSourceTableFallback && primaryStructuredSourceTable) {
            const tbl = primaryStructuredSourceTable;
            const usedCols = tbl.columns.map((c, idx) => ({
              id: c.id || `col_${idx}`,
              label: c.label || `Cột ${idx + 1}`,
              align: (c.isNumeric ? 'right' : 'left') as 'left' | 'center' | 'right',
              isNumeric: Boolean(c.isNumeric),
              colLetter: colIndexToLetter(idx + 1),
            }));
            const directRows: ParsedSynthesisPayload['rows'] = tbl.rows.map((r, rIdx) => ({
              id: `src_row_${rIdx + 1}`,
              section: r.section || tbl.sheetName || tbl.sourceName || 'Dữ liệu nguồn',
              sheetName: tbl.sheetName,
              cells: usedCols.map((col) => {
                const rawVal = r.values[col.id] ?? r.values[col.label] ?? '';
                const val = String(rawVal ?? '—');
                const isMissing = !val.trim() || val.trim() === '—';
                return {
                  columnId: col.id,
                  value: isMissing ? '—' : val,
                  status: isMissing ? ('missing' as const) : ('synthesized' as const),
                  note: isMissing ? '' : `[Nguồn: ${tbl.sourceName}]`,
                };
              }),
              reconciliationNote: `Lấy nguyên cột & dòng từ "${tbl.sourceName}"`,
            }));
            return {
              executiveSummary: `Hệ thống đã giữ nguyên ${usedCols.length} cột gốc và trích xuất đầy đủ ${directRows.length} dòng dữ liệu thật từ nguồn "${tbl.sourceName}" để bảo đảm không mất ngành và không sai lệch số liệu.`,
              columns: usedCols,
              rows: directRows,
            };
          }

          const primaryDs = effectiveVaultDatasets[0];
          const usedCols = primaryDs.columns.map((c, idx) => ({
            id: c.id || `col_${idx}`,
            label: c.label || `Cột ${idx + 1}`,
            align: (c.align || (c.isNumeric ? 'right' : 'left')) as 'left' | 'center' | 'right',
            isNumeric: Boolean(c.isNumeric),
            colLetter: c.colLetter,
          }));
          const directRows: ParsedSynthesisPayload['rows'] = [];

          if (effectiveVaultDatasets.length === 1) {
            primaryDs.rows.forEach((r, rIdx) => {
              directRows.push({
                id: r.id || `row_${rIdx + 1}`,
                section: r.section || primaryDs.domain || 'Dữ liệu Kho Tổng',
                sheetName: r.sheetName,
                excelRow: r.excelRow,
                cells: usedCols.map((col) => {
                  const orig = r.cells[col.id];
                  const val = String(orig?.value ?? '—');
                  const isMissing = !val.trim() || val.trim() === '—';
                  return {
                    columnId: col.id,
                    value: isMissing ? '—' : val,
                    status: isMissing ? ('missing' as const) : ('synthesized' as const),
                    note: isMissing ? '' : `[Kho Tổng: ${primaryDs.title}]`,
                  };
                }),
                reconciliationNote: r.reconciliationNote || `Giữ nguyên từ Kho Tổng "${primaryDs.title}"`,
              });
            });
          } else {
            effectiveVaultDatasets.forEach((ds, dsIdx) => {
              ds.rows.forEach((r, rIdx) => {
                directRows.push({
                  id: `${ds.id}_${r.id || rIdx + 1}`,
                  section: `${ds.domain} — ${ds.title} (${ds.academicYear})`,
                  cells: usedCols.map((col, cIdx) => {
                    const matchedCol =
                      ds.columns.find((dc) => dc.label.trim().toLowerCase() === col.label.trim().toLowerCase()) ||
                      ds.columns[cIdx];
                    const val = matchedCol ? String(r.cells[matchedCol.id]?.value ?? '—') : '—';
                    const isMissing = !val.trim() || val.trim() === '—';
                    return {
                      columnId: col.id,
                      value: isMissing ? '—' : val,
                      status: isMissing ? ('missing' as const) : ('synthesized' as const),
                      note: isMissing ? '' : `[Kho Tổng: ${ds.title}]`,
                    };
                  }),
                  reconciliationNote: dsIdx >= 0 ? `Nguồn: Kho Tổng "${ds.title}"` : '',
                });
              });
            });
          }

          return {
            executiveSummary: `Hệ thống đã giữ nguyên ${usedCols.length} cột gốc và trích xuất trực tiếp đầy đủ ${directRows.length} dòng dữ liệu thật từ Kho Dữ liệu Tổng (${effectiveVaultDatasets.map((d) => `"${d.title}"`).join(', ')}) để bảo đảm không thiếu ngành và không sai lệch số liệu.`,
            columns: usedCols,
            rows: directRows,
          };
        };

        for (let i = 0; i < attempts.length; i++) {
          const cfg = attempts[i];
          if (cfg.model === 'gemini-4-hydrogen' && isHydrogenInCooldown()) {
            continue;
          }
          const startedAt = Date.now();
          try {
            const attemptBlocks: SynthesisContentBlock[] =
              minExpectedVaultRows > 0 && bestSalvaged && bestSalvaged.rows.length < minExpectedVaultRows
                ? [
                    {
                      type: 'text',
                      text: `${userPromptText}\n\n[CẢNH BÁO SỬA LỖI LẦN THỬ TRƯỚC]: Kết quả trước chỉ có ${bestSalvaged.rows.length} dòng trong khi nguồn có ${expectedSingleSourceRows} dòng! TUYỆT ĐỐI KHÔNG rút gọn hay bịa ví dụ — hãy giữ nguyên các cột gốc và xuất ĐỦ 100% toàn bộ ${expectedSingleSourceRows} dòng dữ liệu thật từ nguồn.`,
                    },
                    ...contentBlocks.slice(1),
                  ]
                : contentBlocks;

            const streamRes = await runStreamingJsonInteraction({
              model: cfg.model,
              systemInstruction,
              input: attemptBlocks,
              schema: SYNTHESIS_SCHEMA,
              maxOutputTokens: 65536,
              thinkingLevel: cfg.thinking,
              stallTimeoutMs: cfg.stallTimeoutMs,
              maxTotalMs: cfg.maxTotalMs,
              useStream: cfg.useStream,
              omitSchema: cfg.omitSchema,
            });
            const rawOutput = streamRes.rawOutput;
            if (!rawOutput) {
              throw streamRes.timeoutError || new Error('Mô hình AI không trả về dữ liệu văn bản hợp lệ.');
            }
            console.info(
              `Synthesis attempt ${i + 1} (${cfg.model}) ${streamRes.timedOut ? 'partial-timeout' : 'completed'} in ${Date.now() - startedAt}ms, sheet=${targetSheetName || 'auto'}, promptChars=${userPromptText.length}, outChars=${rawOutput.length}`
            );
            const parsedRes = parseSynthesisJsonStrictOrSalvage(rawOutput);
            const vaultTooShort =
              minExpectedVaultRows > 0 && parsedRes.payload.rows.length < minExpectedVaultRows;

            if (vaultTooShort) {
              console.warn(
                `Synthesis attempt ${i + 1} (${cfg.model}) dropped source rows: got ${parsedRes.payload.rows.length} / expected ${expectedSingleSourceRows}`
              );
              if (!bestSalvaged || parsedRes.payload.rows.length > bestSalvaged.rows.length) {
                bestSalvaged = parsedRes.payload;
              }
              lastGeminiErr = new Error(
                `AI chỉ trả về ${parsedRes.payload.rows.length}/${expectedSingleSourceRows} dòng từ nguồn.`
              );
              continue;
            }

            if (!parsedRes.wasRepaired && !streamRes.timedOut) {
              parsedJson = parsedRes.payload;
              break;
            }
            // Keep repaired partial payload as fallback, and retry if another attempt remains
            if (!bestSalvaged || parsedRes.payload.rows.length > bestSalvaged.rows.length) {
              bestSalvaged = parsedRes.payload;
            }
            if (i === attempts.length - 1) {
              parsedJson = bestSalvaged;
              warnings.push(
                'Bảng dữ liệu rất lớn khiến phản hồi AI dài bất thường; hệ thống đã tự động khôi phục các dòng hợp lệ.'
              );
              break;
            }
            if (streamRes.timedOut && streamRes.timeoutError) {
              lastGeminiErr = streamRes.timeoutError;
            }
          } catch (err) {
            lastGeminiErr = err;
            markHydrogenRateLimitedIfNeeded(cfg.model, err);
            if (i < attempts.length - 1 && isRetryableGeminiError(err)) {
              await new Promise((r) => setTimeout(r, computeGeminiRetryDelayMs(cfg.model, err, i)));
              continue;
            }
            if (bestSalvaged && (!minExpectedVaultRows || bestSalvaged.rows.length >= minExpectedVaultRows)) {
              parsedJson = bestSalvaged;
              warnings.push(
                'Bảng dữ liệu rất lớn khiến phản hồi AI dài bất thường; hệ thống đã tự động khôi phục các dòng hợp lệ.'
              );
              break;
            }
            if (canDirectVaultFallback) {
              break;
            }
            throw err;
          }
        }

        if (
          schemaTemplateFallback &&
          (!parsedJson || parsedJson.rows.length < Math.ceil(schemaTemplateFallback.rows.length * 0.7))
        ) {
          console.warn(
            `Gemini returned fewer rows (${parsedJson?.rows.length ?? 0}) than schemaTemplateFallback (${schemaTemplateFallback.rows.length}) — returning complete mapped table.`
          );
          warnings.push(
            `Hệ thống AI tạm trả thiếu dòng (${parsedJson?.rows.length ?? 0}/${schemaTemplateFallback.rows.length} dòng), nên phần mềm đã tự động ghép đủ ${schemaTemplateFallback.rows.length} dòng số liệu thật từ nguồn có cấu trúc vào đúng các cột của biểu mẫu.`
          );
          return {
            executiveSummary: schemaTemplateFallback.summaryText,
            columns: schemaTemplateFallback.columns,
            rows: schemaTemplateFallback.rows,
            sources: sourcesMeta,
            hasTemplate: Boolean(templateFile),
            templateName: templateFile ? sanitizeDisplayName(templateFile.originalname) : undefined,
            warnings: warnings.length > 0 ? warnings : undefined,
            engine: 'fast-algorithm',
          };
        }

        if (
          canDirectVaultFallback &&
          (!parsedJson || (minExpectedVaultRows > 0 && parsedJson.rows.length < minExpectedVaultRows))
        ) {
          parsedJson = buildDirectVaultPayload();
          usedDirectVaultFallback = true;
          synthesisEngine = 'fast-algorithm';
          const srcLabel =
            canDirectSourceTableFallback && primaryStructuredSourceTable
              ? `nguồn "${primaryStructuredSourceTable.sourceName}"`
              : 'Kho Dữ liệu Tổng';
          warnings.push(
            `Hệ thống AI tạm quá tải hoặc trả thiếu dòng so với ${srcLabel} (${expectedSingleSourceRows || parsedJson.rows.length} dòng), nên phần mềm đã tự động lấy trực tiếp nguyên các cột gốc và đầy đủ ${parsedJson.rows.length} dòng số liệu thật.`
          );
        }

        if (!parsedJson) {
          throw lastGeminiErr instanceof Error
            ? lastGeminiErr
            : new Error('Mô hình AI không trả về dữ liệu JSON hợp lệ. Vui lòng thử lại.');
        }

        const columns: ReportColumn[] = (parsedJson.columns || []).map((c, idx) => ({
          id: c.id || `col_${idx}`,
          label: c.label || `Cột ${idx + 1}`,
          align: c.align || (c.isNumeric ? 'right' : 'left'),
          isNumeric: Boolean(c.isNumeric),
          colLetter: c.colLetter ? c.colLetter.trim().toUpperCase() : undefined,
        }));

        let rows: ReportRow[] = (parsedJson.rows || []).map((r, rIdx) => {
          const cellRecord: Record<string, ReportCell> = {};
          for (const col of columns) {
            const found = r.cells?.find((c) => c.columnId === col.id);
            cellRecord[col.id] = found
              ? {
                  value: String(found.value ?? ''),
                  status: found.status || 'synthesized',
                  note: String(found.note ?? ''),
                }
              : {
                  value: '—',
                  status: 'missing',
                  note: '[Chưa tìm thấy dữ liệu]',
                };
          }
          return {
            id: r.id || `row_${rIdx + 1}`,
            section: r.section || 'Nội dung tổng hợp',
            sheetName: r.sheetName ? String(r.sheetName).trim() : undefined,
            excelRow: typeof r.excelRow === 'number' ? r.excelRow : undefined,
            cells: cellRecord,
            reconciliationNote: r.reconciliationNote || '',
          };
        });

        let finalColumns = columns;
        if (extractedTemplateSheets.length > 0) {
          const completed = completeRowsFromExcelTemplate(
            columns,
            rows,
            extractedTemplateSheets,
            { targetSheetName, strictTemplateMode }
          );
          finalColumns = completed.columns;
          rows = completed.rows;
        } else if (
          existingReport &&
          existingReport.rows.length > 0 &&
          !usedDirectVaultFallback &&
          !existingLooksIncompleteVsVault
        ) {
          const existingRowKeys = new Set(
            rows.map((r) => (typeof r.excelRow === 'number' ? `R${r.excelRow}` : r.id))
          );
          for (const prevRow of existingReport.rows) {
            const key = typeof prevRow.excelRow === 'number' ? `R${prevRow.excelRow}` : prevRow.id;
            if (!existingRowKeys.has(key)) {
              rows.push(prevRow);
            }
          }
        }

        let narrativeReport: NarrativeReportDocument | undefined;
        if (generateNarrativeReport && !existingReport) {
          try {
            narrativeReport = await generateNarrativeReportViaGemini({
              reportTitle,
              academicYear,
              semesterOrBatch,
              reportType,
              instructions,
              executiveSummary: parsedJson.executiveSummary || '',
              columns: finalColumns,
              rows,
              vaultDatasets: effectiveVaultDatasets,
            });
          } catch (narrErr) {
            const rawNarrMsg = narrErr instanceof Error ? narrErr.message : String(narrErr);
            warnings.push(
              `Đã tổng hợp xong bảng số liệu nhưng phần soạn thảo Báo cáo Tổng kết chi tiết tạm gặp lỗi: ${formatGeminiFriendlyError(rawNarrMsg, 'synthesis')} Cô/Thầy có thể bấm nút "Viết Báo cáo Tổng kết & Đề xuất năm sau" ngay trong màn hình kết quả để thử lại.`
            );
          }
        }

        return {
          executiveSummary: parsedJson.executiveSummary || '',
          columns: finalColumns,
          rows,
          sources: sourcesMeta,
          hasTemplate: Boolean(templateFile),
          templateName: templateFile ? sanitizeDisplayName(templateFile.originalname) : undefined,
          warnings: warnings.length > 0 ? warnings : undefined,
          engine: synthesisEngine,
          ...(narrativeReport ? { narrativeReport } : {}),
        };
      };

      const isAsyncMode = String(req.query.async || '') === '1';
      if (isAsyncMode) {
        pruneOldSynthesisJobs();
        const jobId = `job_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
        synthesisJobs.set(jobId, { status: 'pending', createdAt: Date.now() });

        void executeSynthesisPipeline()
          .then((payload) => {
            synthesisJobs.set(jobId, {
              status: 'done',
              result: payload,
              createdAt: Date.now(),
            });
          })
          .catch((err) => {
            const rawMsg =
              err instanceof Error ? err.message : 'Lỗi không xác định khi tổng hợp báo cáo.';
            console.warn('Async synthesis failed:', rawMsg);
            const friendlyMsg = formatGeminiFriendlyError(rawMsg, 'synthesis');
            synthesisJobs.set(jobId, {
              status: 'error',
              error: friendlyMsg,
              createdAt: Date.now(),
            });
          });

        res.status(202).json({ jobId, status: 'pending' });
        return;
      }

      const payload = await executeSynthesisPipeline();
      res.json(payload);
    } catch (err) {
      const rawMsg = err instanceof Error ? err.message : 'Lỗi không xác định khi tổng hợp báo cáo.';
      console.warn('Synthesis failed:', rawMsg);
      const friendlyMsg = formatGeminiFriendlyError(rawMsg, 'synthesis');
      res.status(500).json({ error: friendlyMsg });
    }
  }
);

interface NarrativeJobState {
  status: 'pending' | 'done' | 'error';
  result?: { narrativeReport: NarrativeReportDocument };
  error?: string;
  createdAt: number;
}

const narrativeJobs = new Map<string, NarrativeJobState>();

function pruneOldNarrativeJobs() {
  const cutoff = Date.now() - 25 * 60 * 1000;
  for (const [id, job] of narrativeJobs.entries()) {
    if (job.createdAt < cutoff) {
      narrativeJobs.delete(id);
    }
  }
}

app.get('/api/narrative-status/:jobId', (req: Request, res: Response) => {
  const jobId = String(req.params.jobId || '').trim();
  const job = narrativeJobs.get(jobId);
  if (!job) {
    res.status(404).json({
      error: 'Phiên soạn thảo Báo cáo Tổng kết đã hết hạn hoặc không tồn tại. Vui lòng thử lại.',
    });
    return;
  }
  if (job.status === 'pending') {
    res.json({ status: 'pending' });
    return;
  }
  if (job.status === 'error') {
    narrativeJobs.delete(jobId);
    res.status(500).json({ status: 'error', error: job.error || 'Lỗi soạn thảo Báo cáo Tổng kết.' });
    return;
  }
  narrativeJobs.delete(jobId);
  res.json({ status: 'done', result: job.result });
});

app.post('/api/generate-narrative-report', async (req: Request, res: Response) => {
  try {
    if (!process.env.GEMINI_API_KEY) {
      res.status(500).json({
        error:
          'Chưa cấu hình GEMINI_API_KEY trên máy chủ. Vui lòng kiểm tra trong mục Settings > Secrets.',
      });
      return;
    }

    const body = (req.body || {}) as {
      reportTitle?: string;
      academicYear?: string;
      semesterOrBatch?: string;
      reportType?: string;
      instructions?: string;
      executiveSummary?: string;
      columns?: ReportColumn[];
      rows?: ReportRow[];
      sheets?: ReportSheetData[];
      extraGuidance?: string;
      vaultDatasets?: MasterDatasetRecord[];
    };

    const hasRows =
      (Array.isArray(body.rows) && body.rows.length > 0) ||
      (Array.isArray(body.sheets) && body.sheets.some((s) => Array.isArray(s.rows) && s.rows.length > 0)) ||
      (Array.isArray(body.vaultDatasets) && body.vaultDatasets.length > 0);

    if (!hasRows) {
      res.status(400).json({
        error: 'Chưa có bảng số liệu hoặc dữ liệu Kho Tổng để phân tích viết Báo cáo Tổng kết.',
      });
      return;
    }

    const runJob = async () => {
      const narrativeReport = await generateNarrativeReportViaGemini({
        reportTitle: String(body.reportTitle || 'Báo cáo Tổng kết Sau đại học').trim(),
        academicYear: String(body.academicYear || '2026-2027').trim(),
        semesterOrBatch: String(body.semesterOrBatch || 'Cả năm học').trim(),
        reportType: String(body.reportType || 'Báo cáo Tổng kết năm học').trim(),
        instructions: String(body.instructions || '').trim(),
        executiveSummary: String(body.executiveSummary || '').trim(),
        columns: Array.isArray(body.columns) ? body.columns : [],
        rows: Array.isArray(body.rows) ? body.rows : [],
        sheets: Array.isArray(body.sheets) ? body.sheets : undefined,
        extraGuidance: body.extraGuidance ? String(body.extraGuidance).trim() : undefined,
        vaultDatasets: Array.isArray(body.vaultDatasets) ? body.vaultDatasets : undefined,
      });
      return { narrativeReport };
    };

    const isAsync = String(req.query.async || '') === '1';
    if (isAsync) {
      pruneOldNarrativeJobs();
      const jobId = `njob_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
      narrativeJobs.set(jobId, { status: 'pending', createdAt: Date.now() });

      void runJob()
        .then((result) => {
          narrativeJobs.set(jobId, { status: 'done', result, createdAt: Date.now() });
        })
        .catch((err) => {
          const rawMsg =
            err instanceof Error ? err.message : 'Lỗi không xác định khi viết Báo cáo Tổng kết.';
          console.warn('Async narrative generation failed:', rawMsg);
          narrativeJobs.set(jobId, {
            status: 'error',
            error: formatGeminiFriendlyError(rawMsg, 'synthesis'),
            createdAt: Date.now(),
          });
        });

      res.status(202).json({ jobId, status: 'pending' });
      return;
    }

    const result = await runJob();
    res.json(result);
  } catch (err) {
    const rawMsg = err instanceof Error ? err.message : 'Lỗi không xác định khi viết Báo cáo Tổng kết.';
    console.warn('Narrative generation failed:', rawMsg);
    res.status(500).json({ error: formatGeminiFriendlyError(rawMsg, 'synthesis') });
  }
});

app.post('/api/lifecycle-narrative', async (req: Request, res: Response) => {
  try {
    if (!process.env.GEMINI_API_KEY) {
      res.status(500).json({
        error:
          'Chưa cấu hình GEMINI_API_KEY trên máy chủ. Vui lòng kiểm tra trong mục Settings > Secrets.',
      });
      return;
    }

    const body = (req.body || {}) as {
      reportTitle?: string;
      groupBy?: 'academic_year' | 'cohort';
      scopeLabel?: string;
      periodLabel?: string;
      degreeLabel?: string;
      totalsMarkdown?: string;
      periodSummaryMarkdown?: string;
      majorsTableMarkdown?: string;
      anomaliesMarkdown?: string;
      missingStages?: string[];
      extraGuidance?: string;
    };

    if (!body.totalsMarkdown && !body.majorsTableMarkdown) {
      res.status(400).json({
        error: 'Chưa có bảng tổng hợp toàn trình Tuyển sinh – Bảo vệ để phân tích.',
      });
      return;
    }

    const runJob = async () => {
      const today = new Date();
      const defaultDateLine = `Thành phố Hồ Chí Minh, ngày ${today.getDate()} tháng ${today.getMonth() + 1} năm ${today.getFullYear()}`;
      const { baseYear, nextYear } = inferBaseAndNextYears(
        String(body.reportTitle || ''),
        String(body.periodLabel || String(today.getFullYear())),
        String(body.extraGuidance || '')
      );
      const groupLabel = body.groupBy === 'cohort' ? 'khóa tuyển sinh' : 'năm học';
      const missingNote =
        Array.isArray(body.missingStages) && body.missingStages.length > 0
          ? body.missingStages.join(', ')
          : 'Không có (đủ các giai đoạn cơ bản)';

      const systemInstruction = `Bạn là Trưởng phòng Sau đại học — Trường Đại học Sư phạm TP. Hồ Chí Minh (HCMUE).
Nhiệm vụ của bạn là đọc BẢNG SỐ LIỆU TOÀN TRÌNH ĐÃ TÍNH TOÁN SẴN (từ Đăng ký tuyển sinh → Chỉ tiêu → Trúng tuyển → Nhập học → Bảo vệ đúng hạn / trễ hạn / không bảo vệ) để viết một bản BÁO CÁO PHÂN TÍCH TOÀN TRÌNH VÀ ĐIỂM NHẤN CHÚ Ý CHO CÁC ${groupLabel.toUpperCase()} TIẾP THEO.

NGUYÊN TẮC BẮT BUỘC:
1. TOÀN BỘ số liệu trong bảng đã được thuật toán cộng/tính sẵn chính xác — TUYỆT ĐỐI trích dẫn đúng từng con số và tỷ lệ %, KHÔNG tự bịa đặt số liệu hay tự suy đoán cho các giai đoạn bị đánh dấu "—" / thiếu dữ liệu.
2. Nếu một giai đoạn chưa có dữ liệu trong Kho Tổng (liệt kê ở mục "Giai đoạn còn thiếu"), phải nêu rõ là "hiện chưa có dữ liệu trong Kho Tổng để đánh giá", KHÔNG tự tạo số liệu giả.
3. Cấu trúc chuẩn hành chính HCMUE (theo schema JSON):
   - Mở đầu (preambleParagraphs): tóm tắt mục đích báo cáo toàn trình theo ${groupLabel}, phạm vi (${body.scopeLabel || 'Tất cả chuyên ngành'}), bậc đào tạo (${body.degreeLabel || 'Tất cả bậc'}).
   - Phần 1 (part1ResultsSections): tách rõ các tiểu mục theo chuỗi quá trình thực tế:
     + 2.1. Tổng quan Tuyển sinh (Đăng ký → Chỉ tiêu → Trúng tuyển → tỷ lệ đạt chỉ tiêu).
     + 2.2. Chuyển đổi Nhập học (tỷ lệ nhập học / trúng tuyển, mức rơi rụng giữa trúng tuyển và thực nhập).
     + 2.3. Kết quả Bảo vệ & Tiến độ hoàn thành (tách rõ Bảo vệ đúng hạn, Bảo vệ trễ hạn, Không bảo vệ / Nghỉ học — nêu tên cụ thể các chuyên ngành nổi bật và các ngành cần lưu ý).
     + 2.4. So sánh xu hướng theo ${groupLabel} (nếu có nhiều mốc).
   - part1Highlights: Bảng các chỉ số và chuyên ngành nổi bật nhất.
   - II. Tồn tại, hạn chế (part1Limitations), Nguyên nhân (part1Causes), Biện pháp khắc phục (part1Remedies) — tập trung vào các điểm nghẽn toàn trình như tuyển hụt chỉ tiêu, tỷ lệ ảo cao, tỷ lệ trễ hạn cao, không bảo vệ / nghỉ học cao.
   - Phần 2 (part2DirectionsSections): ĐIỂM NHẤN CẦN CHÚ Ý & KIẾN NGHỊ CHO CÁC ${groupLabel.toUpperCase()} TIẾP THEO (phân bổ chỉ tiêu, chăm sóc thí sinh sau trúng tuyển, cảnh báo sớm học viên/NCS trễ hạn, hỗ trợ hoàn thành đúng hạn).
   - part2KeyTasks: Bảng nhiệm vụ trọng tâm cụ thể kèm mốc thời gian/chỉ tiêu theo dõi.
4. Văn phong chuẩn mực, sắc bén, súc tích, đúng thực tiễn quản lý Sau đại học.`;

      const userPrompt = `THÔNG TIN BÁO CÁO TOÀN TRÌNH:
- Tên báo cáo: ${body.reportTitle || 'Báo cáo Toàn trình Tuyển sinh – Bảo vệ'}
- Cách ghép nhóm: Theo ${groupLabel}
- Phạm vi chuyên ngành: ${body.scopeLabel || 'Tất cả chuyên ngành'}
- Mốc thời gian/khóa: ${body.periodLabel || 'Tất cả mốc có dữ liệu'}
- Bậc đào tạo: ${body.degreeLabel || 'Tất cả bậc'}
- Giai đoạn chưa có dữ liệu trong Kho Tổng: ${missingNote}
- Ngày lập gợi ý: ${defaultDateLine}
- Ghi chú bổ sung của Thầy/Cô: ${body.extraGuidance || '(Không có)'}

--- SỐ LIỆU TỔNG QUÁT TOÀN PHẠM VI ---
${body.totalsMarkdown || '(Trống)'}

${body.periodSummaryMarkdown ? `--- XU HƯỚNG THEO ${groupLabel.toUpperCase()} ---\n${body.periodSummaryMarkdown}\n` : ''}
--- CHI TIẾT THEO CHUYÊN NGÀNH (ĐÃ TÍNH SẴN) ---
${String(body.majorsTableMarkdown || '').slice(0, 38000)}

${body.anomaliesMarkdown ? `--- CÁC ĐIỂM NGHẼN ĐƯỢC CẢNH BÁO TỰ ĐỘNG ---\n${String(body.anomaliesMarkdown).slice(0, 12000)}` : ''}

Hãy trả về JSON chuẩn theo đúng schema để dựng ngay tab Báo cáo Phân tích Toàn trình và xuất file Word chuẩn Trường ĐHSP TP. Hồ Chí Minh.`;

      const attempts = buildGeminiAttempts(180000, 120000);
      let lastErr: unknown;
      for (let i = 0; i < attempts.length; i++) {
        const cfg = attempts[i];
        if (cfg.model === 'gemini-4-hydrogen' && isHydrogenInCooldown()) continue;
        try {
          const r = await runStreamingJsonInteraction({
            model: cfg.model,
            systemInstruction,
            input: [{ type: 'text', text: userPrompt }],
            schema: NARRATIVE_REPORT_SCHEMA,
            maxOutputTokens: 48000,
            thinkingLevel: cfg.thinking,
            stallTimeoutMs: cfg.stallTimeoutMs,
            maxTotalMs: cfg.maxTotalMs,
            useStream: cfg.useStream,
          });
          if (!r.rawOutput) {
            throw r.timeoutError || new Error('Mô hình AI không trả về nội dung nhận xét toàn trình.');
          }
          const cleaned = sanitizeJsonStringSyntax(extractJsonFromOutput(r.rawOutput));
          const parsed = JSON.parse(cleaned) as Omit<NarrativeReportDocument, 'generatedAt'>;
          if (
            !parsed ||
            !parsed.documentTitle ||
            !Array.isArray(parsed.part1ResultsSections) ||
            !Array.isArray(parsed.part2DirectionsSections)
          ) {
            throw new Error('Nội dung báo cáo toàn trình trả về chưa đủ cấu trúc.');
          }
          return {
            narrativeReport: {
              ...parsed,
              baseYear: parsed.baseYear || baseYear,
              nextYear: parsed.nextYear || nextYear,
              dateLine: parsed.dateLine || defaultDateLine,
              preambleParagraphs: Array.isArray(parsed.preambleParagraphs) ? parsed.preambleParagraphs : [],
              part1ComplianceBullets: Array.isArray(parsed.part1ComplianceBullets) ? parsed.part1ComplianceBullets : [],
              part1ResultsSections: Array.isArray(parsed.part1ResultsSections) ? parsed.part1ResultsSections : [],
              part1ContributionsBullets: Array.isArray(parsed.part1ContributionsBullets) ? parsed.part1ContributionsBullets : [],
              part1Highlights: Array.isArray(parsed.part1Highlights) ? parsed.part1Highlights : [],
              part1Limitations: Array.isArray(parsed.part1Limitations) ? parsed.part1Limitations : [],
              part1Causes: Array.isArray(parsed.part1Causes) ? parsed.part1Causes : [],
              part1Remedies: Array.isArray(parsed.part1Remedies) ? parsed.part1Remedies : [],
              part2DirectionsSections: Array.isArray(parsed.part2DirectionsSections) ? parsed.part2DirectionsSections : [],
              part2KeyTasks: Array.isArray(parsed.part2KeyTasks) ? parsed.part2KeyTasks : [],
              generatedAt: new Date().toISOString(),
            } as NarrativeReportDocument,
          };
        } catch (err) {
          lastErr = err;
          markHydrogenRateLimitedIfNeeded(cfg.model, err);
          if (i < attempts.length - 1 && isRetryableGeminiError(err)) {
            await new Promise((resWait) => setTimeout(resWait, computeGeminiRetryDelayMs(cfg.model, err, i)));
            continue;
          }
          throw err;
        }
      }
      throw lastErr instanceof Error
        ? lastErr
        : new Error('Không thể tạo nhận xét toàn trình lúc này.');
    };

    const isAsync = String(req.query.async || '') === '1';
    if (isAsync) {
      pruneOldNarrativeJobs();
      const jobId = `lcjob_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
      narrativeJobs.set(jobId, { status: 'pending', createdAt: Date.now() });
      void runJob()
        .then((result) => {
          narrativeJobs.set(jobId, { status: 'done', result, createdAt: Date.now() });
        })
        .catch((err) => {
          const rawMsg = err instanceof Error ? err.message : 'Lỗi khi viết nhận xét toàn trình.';
          console.warn('Async lifecycle narrative failed:', rawMsg);
          narrativeJobs.set(jobId, {
            status: 'error',
            error: formatGeminiFriendlyError(rawMsg, 'synthesis'),
            createdAt: Date.now(),
          });
        });
      res.status(202).json({ jobId, status: 'pending' });
      return;
    }

    const result = await runJob();
    res.json(result);
  } catch (err) {
    const rawMsg = err instanceof Error ? err.message : 'Lỗi không xác định khi viết nhận xét toàn trình.';
    console.warn('Lifecycle narrative failed:', rawMsg);
    res.status(500).json({ error: formatGeminiFriendlyError(rawMsg, 'synthesis') });
  }
});

const SURVEY_UNIT_COMMENTARY_SCHEMA = {
  type: 'object',
  properties: {
    summary: { type: 'string' },
    strengths: { type: 'array', items: { type: 'string' } },
    concerns: { type: 'array', items: { type: 'string' } },
    commentThemes: { type: 'array', items: { type: 'string' } },
    recommendations: { type: 'array', items: { type: 'string' } },
  },
  required: ['summary', 'strengths', 'concerns', 'commentThemes', 'recommendations'],
};

interface SurveyCommentaryJobRecord {
  status: 'pending' | 'done' | 'error';
  result?: {
    commentary: {
      summary: string;
      strengths: string[];
      concerns: string[];
      commentThemes: string[];
      recommendations: string[];
      generatedAt: string;
    };
  };
  error?: string;
  createdAt: number;
}

const surveyCommentaryJobs = new Map<string, SurveyCommentaryJobRecord>();

function pruneOldSurveyCommentaryJobs() {
  const cutoff = Date.now() - 25 * 60 * 1000;
  for (const [id, job] of surveyCommentaryJobs.entries()) {
    if (job.createdAt < cutoff) {
      surveyCommentaryJobs.delete(id);
    }
  }
}

app.get('/api/survey-commentary-status/:jobId', (req: Request, res: Response) => {
  pruneOldSurveyCommentaryJobs();
  const jobId = String(req.params.jobId || '');
  const job = surveyCommentaryJobs.get(jobId);
  if (!job) {
    res.status(404).json({ error: 'Không tìm thấy phiên phân tích khảo sát hoặc phiên đã hết hạn.' });
    return;
  }
  if (job.status === 'pending') {
    res.json({ status: 'pending' });
    return;
  }
  if (job.status === 'error') {
    res.json({ status: 'error', error: job.error || 'Lỗi khi viết nhận xét khảo sát.' });
    return;
  }
  res.json({ status: 'done', result: job.result });
});

app.post('/api/survey-commentary', async (req: Request, res: Response) => {
  try {
    pruneOldSurveyCommentaryJobs();
    if (!process.env.GEMINI_API_KEY) {
      res.status(500).json({
        error:
          'Chưa cấu hình GEMINI_API_KEY trên máy chủ. Vui lòng kiểm tra trong mục Settings > Secrets.',
      });
      return;
    }

    const body = (req.body || {}) as {
      surveyTitle?: string;
      unitName?: string;
      unitKind?: 'overall' | 'faculty' | 'cohort' | 'department';
      responseCount?: number;
      overallMean?: number | null;
      overallSatisfiedPct?: number | null;
      unitMean?: number | null;
      unitSatisfiedPct?: number | null;
      unitDissatisfiedPct?: number | null;
      unitYesPct?: number | null;
      statsMarkdown?: string;
      strengthsMarkdown?: string;
      alertsMarkdown?: string;
      commentsSample?: string[];
      extraGuidance?: string;
    };

    if (!body.unitName) {
      res.status(400).json({ error: 'Thiếu tên đơn vị / phạm vi khảo sát cần nhận xét.' });
      return;
    }

    const kindLabel =
      body.unitKind === 'faculty'
        ? 'Khoa chuyên môn'
        : body.unitKind === 'cohort'
          ? 'Khóa học'
          : body.unitKind === 'department'
            ? 'Phòng ban / Đơn vị chức năng'
            : 'Toàn Trường';

    const commentsBlock = Array.isArray(body.commentsSample) && body.commentsSample.length > 0
      ? body.commentsSample.slice(0, 120).map((c, i) => `${i + 1}. ${String(c).slice(0, 350)}`).join('\n')
      : '(Không có góp ý tự luận đáng chú ý)';

    const runJob = async () => {
      const systemInstruction = `Bạn là Trưởng phòng Sau đại học — Trường Đại học Sư phạm TP. Hồ Chí Minh (HCMUE).
Nhiệm vụ của bạn là đọc KẾT QUẢ THỐNG KÊ KHẢO SÁT NGƯỜI HỌC ĐÃ TÍNH SẴN (gồm câu hỏi thang điểm 1–5, câu hỏi Có/Không, và danh sách góp ý tự luận đã lọc) cho riêng 1 đối tượng (${kindLabel}: ${body.unitName}) để viết nhận xét ngắn gọn, khách quan, chuẩn văn phong hành chính đại học.

NGUYÊN TẮC:
1. Chỉ trích dẫn ĐÚNG số liệu đã cung cấp (ĐTB, % hài lòng, % chưa hài lòng, % Có/Không). TUYỆT ĐỐI không tự bịa số liệu.
2. Nếu là Khoa hoặc Khóa học, hãy so sánh ngắn gọn với mặt bằng chung Toàn Trường (nếu có số liệu đối chiếu).
3. Với danh sách góp ý tự luận, gom thành các chủ đề chính (kèm ước lượng số lượt nhắc nếu rõ ràng), KHÔNG chép nguyên văn lan man.
4. Các trường JSON:
   - summary: Đoạn nhận xét tổng quan 2–4 câu trang trọng, rõ trọng tâm.
   - strengths: 2–4 điểm mạnh nổi bật kèm con số minh chứng.
   - concerns: 0–4 điểm tồn tại / tiêu chí cần lưu ý kèm con số.
   - commentThemes: 0–4 cụm chủ đề từ ý kiến góp ý mở (để mảng rỗng nếu không có góp ý).
   - recommendations: 2–4 kiến nghị cải tiến cụ thể, thực tế gửi đúng đơn vị (${body.unitName}).`;

      const userPrompt = `BÁO CÁO KHẢO SÁT: ${body.surveyTitle || 'Khảo sát người học Sau đại học'}
ĐỐI TƯỢNG PHÂN TÍCH: ${kindLabel} — ${body.unitName}
Số phiếu phản hồi: ${body.responseCount ?? 0}
Mặt bằng Toàn Trường: ĐTB = ${body.overallMean ?? '—'}/5 | Hài lòng = ${body.overallSatisfiedPct ?? '—'}%
Chỉ số của ${body.unitName}: ĐTB = ${body.unitMean ?? '—'}/5 | Hài lòng = ${body.unitSatisfiedPct ?? '—'}% | Chưa HL = ${body.unitDissatisfiedPct ?? '—'}% | Tỷ lệ "Có" = ${body.unitYesPct ?? '—'}%
${body.extraGuidance ? `Ghi chú bổ sung: ${body.extraGuidance}\n` : ''}
--- BẢNG ĐIỂM CHI TIẾT (THANG 1-5 & CÓ/KHÔNG) ---
${String(body.statsMarkdown || '(Không có)').slice(0, 18000)}

--- ĐIỂM MẠNH TỰ ĐỘNG ---
${String(body.strengthsMarkdown || '(Chưa có tiêu chí vượt trội)')}

--- TIÊU CHÍ CẦN LƯU Ý / CẢNH BÁO ---
${String(body.alertsMarkdown || '(Không có tiêu chí dưới ngưỡng)')}

--- GÓP Ý TỰ LUẬN ĐÃ LỌC BỎ NHIỄU ---
${commentsBlock}

Trả về JSON đúng schema.`;

      const attempts = buildGeminiAttempts(90000, 75000);
      let lastErr: unknown;
      for (let i = 0; i < attempts.length; i++) {
        const cfg = attempts[i];
        if (cfg.model === 'gemini-4-hydrogen' && isHydrogenInCooldown()) continue;
        try {
          const r = await runStreamingJsonInteraction({
            model: cfg.model,
            systemInstruction,
            input: [{ type: 'text', text: userPrompt }],
            schema: SURVEY_UNIT_COMMENTARY_SCHEMA,
            maxOutputTokens: 16384,
            thinkingLevel: cfg.thinking,
            stallTimeoutMs: cfg.stallTimeoutMs,
            maxTotalMs: cfg.maxTotalMs,
            useStream: cfg.useStream,
          });
          if (!r.rawOutput) {
            throw r.timeoutError || new Error('AI không trả về nhận xét khảo sát.');
          }
          const cleaned = sanitizeJsonStringSyntax(extractJsonFromOutput(r.rawOutput));
          const parsed = JSON.parse(cleaned) as {
            summary?: string;
            strengths?: string[];
            concerns?: string[];
            commentThemes?: string[];
            recommendations?: string[];
          };
          return {
            commentary: {
              summary: String(parsed.summary || '').trim(),
              strengths: Array.isArray(parsed.strengths) ? parsed.strengths.map(String) : [],
              concerns: Array.isArray(parsed.concerns) ? parsed.concerns.map(String) : [],
              commentThemes: Array.isArray(parsed.commentThemes) ? parsed.commentThemes.map(String) : [],
              recommendations: Array.isArray(parsed.recommendations) ? parsed.recommendations.map(String) : [],
              generatedAt: new Date().toISOString(),
            },
          };
        } catch (err) {
          lastErr = err;
          markHydrogenRateLimitedIfNeeded(cfg.model, err);
          if (i < attempts.length - 1 && isRetryableGeminiError(err)) {
            await new Promise((resWait) => setTimeout(resWait, computeGeminiRetryDelayMs(cfg.model, err, i)));
            continue;
          }
          throw err;
        }
      }
      throw lastErr instanceof Error
        ? lastErr
        : new Error('Không thể tạo nhận xét khảo sát lúc này.');
    };

    const isAsync = String(req.query.async || '') === '1';
    if (isAsync) {
      const now = Date.now();
      for (const [k, v] of surveyCommentaryJobs.entries()) {
        if (now - v.createdAt > 30 * 60 * 1000) surveyCommentaryJobs.delete(k);
      }
      const jobId = `svjob_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
      surveyCommentaryJobs.set(jobId, { status: 'pending', createdAt: Date.now() });
      void runJob()
        .then((result) => {
          surveyCommentaryJobs.set(jobId, { status: 'done', result, createdAt: Date.now() });
        })
        .catch((err) => {
          const rawMsg = err instanceof Error ? err.message : 'Lỗi khi viết nhận xét khảo sát.';
          console.warn('Async survey commentary failed:', rawMsg);
          surveyCommentaryJobs.set(jobId, {
            status: 'error',
            error: formatGeminiFriendlyError(rawMsg, 'synthesis'),
            createdAt: Date.now(),
          });
        });
      res.status(202).json({ jobId, status: 'pending' });
      return;
    }

    const result = await runJob();
    res.json(result);
  } catch (err) {
    const rawMsg = err instanceof Error ? err.message : 'Lỗi không xác định khi viết nhận xét khảo sát.';
    console.warn('Survey commentary failed:', rawMsg);
    res.status(500).json({ error: formatGeminiFriendlyError(rawMsg, 'synthesis') });
  }
});

app.use(
  (
    err: unknown,
    _req: Request,
    res: Response,
    _next: (e?: unknown) => void
  ) => {
    console.error('API middleware error:', err);
    if (err instanceof multer.MulterError) {
      const msg =
        err.code === 'LIMIT_FILE_SIZE'
          ? 'Có tệp vượt quá giới hạn dung lượng 20MB.'
          : err.code === 'LIMIT_FILE_COUNT'
            ? 'Số lượng tệp tải lên vượt quá giới hạn 25 tệp.'
            : err.code === 'LIMIT_FIELD_VALUE'
              ? 'Dữ liệu gửi lên (như Kho Tổng hoặc bảng hiện tại) vượt quá giới hạn 25MB. Vui lòng chọn bớt bộ dữ liệu rồi thử lại.'
              : err.code === 'LIMIT_FIELD_COUNT' || err.code === 'LIMIT_PART_COUNT'
                ? 'Số lượng trường dữ liệu gửi lên vượt quá giới hạn cho phép.'
                : `Lỗi tải tệp: ${err.message}`;
      res.status(400).json({ error: msg });
      return;
    }
    const message = err instanceof Error ? err.message : 'Lỗi máy chủ không xác định.';
    res.status(500).json({ error: message });
  }
);

app.use('/api', (_req: Request, res: Response) => {
  res.status(404).json({ error: 'Không tìm thấy đường dẫn API yêu cầu.' });
});

async function startServer() {
  const httpServer = http.createServer(app);

  if (!isProd) {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: {
        middlewareMode: true,
        allowedHosts: true,
        ws: { server: httpServer },
        hmr: process.env.DISABLE_HMR === 'true' ? false : { server: httpServer },
        watch: process.env.DISABLE_HMR === 'true' ? null : {},
      },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(process.cwd(), 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      const indexHtml = path.join(distDir, 'index.html');
      if (fs.existsSync(indexHtml)) {
        res.sendFile(indexHtml);
      } else {
        res.status(404).send('Not found');
      }
    });
  }

  httpServer.listen(PORT, '0.0.0.0', () => {
    console.log(`Server listening on http://0.0.0.0:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});
