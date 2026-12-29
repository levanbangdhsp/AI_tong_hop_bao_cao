import ExcelJS from 'exceljs';
import {
  AlignmentType,
  BorderStyle,
  Document,
  Packer,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx';
import type {
  SurveyAnalysisResult,
  SurveyGroupBreakdown,
  SurveyUnitAiCommentary,
} from './surveyAnalyzer';
import { getVietnameseFormalDateLine } from './storage';

function triggerDownload(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

function safeSlug(text: string): string {
  return text
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .replace(/[^a-zA-Z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 60) || 'bao_cao';
}

function makeWordHeader(): Paragraph[] {
  return [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 40 },
      children: [
        new TextRun({ text: 'TRƯỜNG ĐẠI HỌC SƯ PHẠM TP. HỒ CHÍ MINH', size: 22, font: 'Times New Roman' }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 80 },
      children: [
        new TextRun({ text: 'PHÒNG SAU ĐẠI HỌC', bold: true, size: 24, font: 'Times New Roman' }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 180 },
      children: [
        new TextRun({
          text: getVietnameseFormalDateLine(),
          italics: true,
          size: 22,
          font: 'Times New Roman',
        }),
      ],
    }),
  ];
}

function makeBorderedCell(
  text: string,
  options?: { bold?: boolean; bg?: string; align?: (typeof AlignmentType)[keyof typeof AlignmentType]; widthPct?: number }
): TableCell {
  return new TableCell({
    width: options?.widthPct ? { size: options.widthPct, type: WidthType.PERCENTAGE } : undefined,
    shading: options?.bg ? { type: ShadingType.CLEAR, color: 'auto', fill: options.bg } : undefined,
    borders: {
      top: { style: BorderStyle.SINGLE, size: 4, color: '94A3B8' },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: '94A3B8' },
      left: { style: BorderStyle.SINGLE, size: 4, color: '94A3B8' },
      right: { style: BorderStyle.SINGLE, size: 4, color: '94A3B8' },
    },
    children: [
      new Paragraph({
        alignment: options?.align || AlignmentType.LEFT,
        spacing: { before: 40, after: 40 },
        children: [
          new TextRun({
            text,
            bold: options?.bold,
            size: 20,
            font: 'Times New Roman',
          }),
        ],
      }),
    ],
  });
}

function buildUnitDocSections(
  group: SurveyGroupBreakdown,
  comm: SurveyUnitAiCommentary | undefined,
  overallMean: number | null,
  overallSat: number | null
): Array<Paragraph | Table> {
  const blocks: Array<Paragraph | Table> = [];
  const kindTitle =
    group.kind === 'faculty'
      ? `KHOA / NGÀNH: ${group.name.toUpperCase()}`
      : group.kind === 'cohort'
        ? `KHÓA HỌC: ${group.name.toUpperCase()}`
        : group.kind === 'department'
          ? `PHÒNG BAN / ĐƠN VỊ: ${group.name.toUpperCase()}`
          : 'TỔNG HỢP TOÀN TRƯỜNG';

  blocks.push(
    new Paragraph({
      spacing: { before: 220, after: 80 },
      children: [
        new TextRun({ text: kindTitle, bold: true, size: 26, font: 'Times New Roman', color: '1E3A8A' }),
      ],
    })
  );

  const metaParts = [
    `Số phiếu: ${group.responseCount}`,
    group.likertMean !== null ? `ĐTB thang 1–5: ${group.likertMean.toFixed(2)}/5` : '',
    group.satisfiedPct !== null ? `Hài lòng (4–5): ${group.satisfiedPct.toFixed(1)}%` : '',
    group.dissatisfiedPct !== null ? `Chưa HL (1–2): ${group.dissatisfiedPct.toFixed(1)}%` : '',
    group.yesPct !== null ? `Tỷ lệ "Có": ${group.yesPct.toFixed(1)}%` : '',
    group.kind !== 'overall' && overallMean !== null ? `(Toàn trường: ${overallMean.toFixed(2)}/5 · ${overallSat?.toFixed(1) ?? '—'}% HL)` : '',
  ].filter(Boolean);

  blocks.push(
    new Paragraph({
      spacing: { after: 120 },
      children: [
        new TextRun({ text: metaParts.join('  |  '), italics: true, size: 21, font: 'Times New Roman' }),
      ],
    })
  );

  // Likert table if present
  const likerts = group.questionStats.filter((q) => q.kind === 'likert');
  if (likerts.length > 0) {
    blocks.push(
      new Paragraph({
        spacing: { before: 80, after: 60 },
        children: [
          new TextRun({ text: 'A. Thống kê câu hỏi thang điểm 1–5', bold: true, size: 22, font: 'Times New Roman' }),
        ],
      })
    );
    blocks.push(
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          new TableRow({
            children: [
              makeBorderedCell('Câu hỏi / Tiêu chí', { bold: true, bg: 'EEF2FF', widthPct: 48 }),
              makeBorderedCell('SL', { bold: true, bg: 'EEF2FF', align: AlignmentType.RIGHT, widthPct: 8 }),
              makeBorderedCell('ĐTB', { bold: true, bg: 'EEF2FF', align: AlignmentType.RIGHT, widthPct: 10 }),
              makeBorderedCell('% HL', { bold: true, bg: 'EEF2FF', align: AlignmentType.RIGHT, widthPct: 11 }),
              makeBorderedCell('% Chưa HL', { bold: true, bg: 'EEF2FF', align: AlignmentType.RIGHT, widthPct: 11 }),
              makeBorderedCell('Ghi chú', { bold: true, bg: 'EEF2FF', widthPct: 12 }),
            ],
          }),
          ...likerts.map(
            (q) =>
              new TableRow({
                children: [
                  makeBorderedCell(q.header),
                  makeBorderedCell(String(q.responseCount), { align: AlignmentType.RIGHT }),
                  makeBorderedCell(q.mean?.toFixed(2) ?? '—', {
                    align: AlignmentType.RIGHT,
                    bg: q.isAlert ? 'FEF3C7' : undefined,
                  }),
                  makeBorderedCell(q.satisfiedPct !== null ? `${q.satisfiedPct.toFixed(1)}%` : '—', {
                    align: AlignmentType.RIGHT,
                  }),
                  makeBorderedCell(q.dissatisfiedPct !== null ? `${q.dissatisfiedPct.toFixed(1)}%` : '—', {
                    align: AlignmentType.RIGHT,
                  }),
                  makeBorderedCell(q.alertReason || 'Ổn định'),
                ],
              })
          ),
        ],
      })
    );
  }

  // Yes/No table if present
  const yesNos = group.questionStats.filter((q) => q.kind === 'yes_no');
  if (yesNos.length > 0) {
    blocks.push(
      new Paragraph({
        spacing: { before: 120, after: 60 },
        children: [
          new TextRun({ text: 'B. Thống kê câu hỏi Có / Không', bold: true, size: 22, font: 'Times New Roman' }),
        ],
      })
    );
    blocks.push(
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          new TableRow({
            children: [
              makeBorderedCell('Câu hỏi', { bold: true, bg: 'EEF2FF', widthPct: 52 }),
              makeBorderedCell('SL', { bold: true, bg: 'EEF2FF', align: AlignmentType.RIGHT, widthPct: 10 }),
              makeBorderedCell('Có (%)', { bold: true, bg: 'EEF2FF', align: AlignmentType.RIGHT, widthPct: 19 }),
              makeBorderedCell('Không (%)', { bold: true, bg: 'EEF2FF', align: AlignmentType.RIGHT, widthPct: 19 }),
            ],
          }),
          ...yesNos.map(
            (q) =>
              new TableRow({
                children: [
                  makeBorderedCell(q.header),
                  makeBorderedCell(String(q.responseCount), { align: AlignmentType.RIGHT }),
                  makeBorderedCell(`${q.yesCount} (${q.yesPct?.toFixed(1) ?? '0.0'}%)`, {
                    align: AlignmentType.RIGHT,
                  }),
                  makeBorderedCell(`${q.noCount} (${q.noPct?.toFixed(1) ?? '0.0'}%)`, {
                    align: AlignmentType.RIGHT,
                    bg: q.isAlert ? 'FEF3C7' : undefined,
                  }),
                ],
              })
          ),
        ],
      })
    );
  }

  // AI commentary section
  if (comm) {
    blocks.push(
      new Paragraph({
        spacing: { before: 140, after: 60 },
        children: [
          new TextRun({ text: 'C. Nhận xét & Đề xuất cải tiến', bold: true, size: 22, font: 'Times New Roman' }),
        ],
      })
    );
    blocks.push(
      new Paragraph({
        spacing: { after: 80 },
        children: [new TextRun({ text: comm.summary, size: 22, font: 'Times New Roman' })],
      })
    );

    const addBullets = (label: string, items: string[]) => {
      if (items.length === 0) return;
      blocks.push(
        new Paragraph({
          spacing: { before: 60, after: 30 },
          children: [new TextRun({ text: label, bold: true, size: 21, font: 'Times New Roman' })],
        })
      );
      for (const item of items) {
        blocks.push(
          new Paragraph({
            spacing: { after: 30 },
            indent: { left: 320 },
            children: [new TextRun({ text: `• ${item}`, size: 21, font: 'Times New Roman' })],
          })
        );
      }
    };

    addBullets('Điểm mạnh nổi bật:', comm.strengths);
    addBullets('Điểm tồn tại / cần lưu ý:', comm.concerns);
    addBullets('Tổng hợp chủ đề góp ý mở của học viên:', comm.commentThemes);
    addBullets('Kiến nghị / giải pháp đề xuất:', comm.recommendations);
  }

  return blocks;
}

export async function exportSurveySingleUnitWord(params: {
  surveyTitle: string;
  group: SurveyGroupBreakdown;
  commentary?: SurveyUnitAiCommentary;
  overallMean: number | null;
  overallSat: number | null;
}): Promise<void> {
  const { surveyTitle, group, commentary, overallMean, overallSat } = params;
  const doc = new Document({
    sections: [
      {
        properties: {},
        children: [
          ...makeWordHeader(),
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 120 },
            children: [
              new TextRun({
                text: `BÁO CÁO PHẢN HỒI KHẢO SÁT NGƯỜI HỌC`,
                bold: true,
                size: 28,
                font: 'Times New Roman',
              }),
            ],
          }),
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 180 },
            children: [
              new TextRun({ text: surveyTitle, italics: true, size: 22, font: 'Times New Roman' }),
            ],
          }),
          ...buildUnitDocSections(group, commentary, overallMean, overallSat),
        ],
      },
    ],
  });

  const blob = await Packer.toBlob(doc);
  triggerDownload(blob, `KhaoSat_${safeSlug(group.name)}.docx`);
}

export async function exportSurveyCombinedWord(params: {
  surveyTitle: string;
  analysis: SurveyAnalysisResult;
  commentaries: Record<string, SurveyUnitAiCommentary>;
}): Promise<void> {
  const { surveyTitle, analysis, commentaries } = params;
  const children: Array<Paragraph | Table> = [
    ...makeWordHeader(),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 100 },
      children: [
        new TextRun({
          text: 'BÁO CÁO TỔNG HỢP KHẢO SÁT NGƯỜI HỌC SAU ĐẠI HỌC',
          bold: true,
          size: 28,
          font: 'Times New Roman',
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 180 },
      children: [
        new TextRun({ text: surveyTitle, italics: true, size: 22, font: 'Times New Roman' }),
      ],
    }),
    ...buildUnitDocSections(
      analysis.overall,
      commentaries['overall:all'],
      analysis.overall.likertMean,
      analysis.overall.satisfiedPct
    ),
  ];

  for (const fac of analysis.byFaculty) {
    children.push(
      ...buildUnitDocSections(
        fac,
        commentaries[`faculty:${fac.name}`],
        analysis.overall.likertMean,
        analysis.overall.satisfiedPct
      )
    );
  }
  for (const dept of analysis.byDepartment) {
    children.push(
      ...buildUnitDocSections(
        dept,
        commentaries[`department:${dept.name}`],
        analysis.overall.likertMean,
        analysis.overall.satisfiedPct
      )
    );
  }

  const doc = new Document({ sections: [{ properties: {}, children }] });
  const blob = await Packer.toBlob(doc);
  triggerDownload(blob, `BaoCao_TongHop_${safeSlug(surveyTitle)}.docx`);
}

export async function exportSurveyToExcel(params: {
  surveyTitle: string;
  analysis: SurveyAnalysisResult;
  commentaries: Record<string, SurveyUnitAiCommentary>;
}): Promise<void> {
  const { surveyTitle, analysis, commentaries } = params;
  const wb = new ExcelJS.Workbook();

  const styleHeader = (row: ExcelJS.Row) => {
    row.font = { bold: true, color: { argb: 'FF1E293B' } };
    row.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEF2FF' } };
  };

  if (analysis.likertQuestions.length > 0) {
    const ws = wb.addWorksheet('Thang điểm 1-5');
    styleHeader(
      ws.addRow([
        'Câu hỏi / Tiêu chí',
        'Phòng ban phụ trách',
        'Số phiếu',
        'ĐTB (/5)',
        'Độ lệch chuẩn',
        '% Hài lòng (4-5)',
        '% Chưa HL (1-2)',
        'Mức 1',
        'Mức 2',
        'Mức 3',
        'Mức 4',
        'Mức 5',
        'Cảnh báo',
      ])
    );
    for (const q of analysis.likertQuestions) {
      ws.addRow([
        q.header,
        q.department,
        q.responseCount,
        q.mean ?? '',
        q.stdDev ?? '',
        q.satisfiedPct !== null ? q.satisfiedPct / 100 : '',
        q.dissatisfiedPct !== null ? q.dissatisfiedPct / 100 : '',
        ...q.distribution,
        q.alertReason || 'Ổn định',
      ]);
    }
    ws.getColumn(6).numFmt = '0.0%';
    ws.getColumn(7).numFmt = '0.0%';
    ws.getColumn(1).width = 45;
    ws.getColumn(2).width = 24;
  }

  if (analysis.yesNoQuestions.length > 0) {
    const ws = wb.addWorksheet('Câu hỏi Có - Không');
    styleHeader(
      ws.addRow(['Câu hỏi', 'Phòng ban phụ trách', 'Số phiếu', 'Số Có', '% Có', 'Số Không', '% Không', 'Ghi chú'])
    );
    for (const q of analysis.yesNoQuestions) {
      ws.addRow([
        q.header,
        q.department,
        q.responseCount,
        q.yesCount,
        q.yesPct !== null ? q.yesPct / 100 : '',
        q.noCount,
        q.noPct !== null ? q.noPct / 100 : '',
        q.alertReason || 'Ổn định',
      ]);
    }
    ws.getColumn(5).numFmt = '0.0%';
    ws.getColumn(7).numFmt = '0.0%';
    ws.getColumn(1).width = 45;
    ws.getColumn(2).width = 24;
  }

  if (analysis.byFaculty.length > 0) {
    const ws = wb.addWorksheet('Theo Khoa');
    styleHeader(
      ws.addRow(['Khoa / Ngành', 'Số phiếu', 'ĐTB (/5)', '% Hài lòng', '% Có', 'Số cảnh báo', 'Số góp ý mở', 'Nhận xét'])
    );
    for (const f of analysis.byFaculty) {
      ws.addRow([
        f.name,
        f.responseCount,
        f.likertMean ?? '',
        f.satisfiedPct !== null ? f.satisfiedPct / 100 : '',
        f.yesPct !== null ? f.yesPct / 100 : '',
        f.alertItems.length,
        f.openComments.length,
        commentaries[`faculty:${f.name}`]?.summary || '',
      ]);
    }
    ws.getColumn(4).numFmt = '0.0%';
    ws.getColumn(5).numFmt = '0.0%';
    ws.getColumn(1).width = 28;
    ws.getColumn(8).width = 50;
  }

  if (analysis.byCohort.length > 0) {
    const ws = wb.addWorksheet('Theo Khóa học');
    styleHeader(
      ws.addRow(['Khóa học', 'Số phiếu', 'ĐTB (/5)', '% Hài lòng', '% Có', 'Số cảnh báo'])
    );
    for (const c of analysis.byCohort) {
      ws.addRow([
        c.name,
        c.responseCount,
        c.likertMean ?? '',
        c.satisfiedPct !== null ? c.satisfiedPct / 100 : '',
        c.yesPct !== null ? c.yesPct / 100 : '',
        c.alertItems.length,
      ]);
    }
    ws.getColumn(4).numFmt = '0.0%';
    ws.getColumn(5).numFmt = '0.0%';
    ws.getColumn(1).width = 22;
  }

  if (analysis.byDepartment.length > 0) {
    const ws = wb.addWorksheet('Theo Phòng ban');
    styleHeader(
      ws.addRow(['Phòng ban / Đơn vị', 'Số tiêu chí', 'ĐTB (/5)', '% Hài lòng', '% Có', 'Cảnh báo', 'Góp ý mở', 'Nhận xét gửi đơn vị'])
    );
    for (const d of analysis.byDepartment) {
      ws.addRow([
        d.name,
        d.questionStats.length,
        d.likertMean ?? '',
        d.satisfiedPct !== null ? d.satisfiedPct / 100 : '',
        d.yesPct !== null ? d.yesPct / 100 : '',
        d.alertItems.length,
        d.openComments.length,
        commentaries[`department:${d.name}`]?.summary || '',
      ]);
    }
    ws.getColumn(4).numFmt = '0.0%';
    ws.getColumn(5).numFmt = '0.0%';
    ws.getColumn(1).width = 28;
    ws.getColumn(8).width = 50;
  }

  if (analysis.overall.openComments.length > 0) {
    const ws = wb.addWorksheet('Góp ý mở (đã lọc)');
    styleHeader(ws.addRow(['Khoa', 'Khóa', 'Phòng ban phụ trách', 'Câu hỏi', 'Nội dung góp ý']));
    for (const cm of analysis.overall.openComments) {
      ws.addRow([cm.faculty, cm.cohort, cm.department, cm.question, cm.text]);
    }
    ws.getColumn(5).width = 60;
  }

  const outBuf = await wb.xlsx.writeBuffer();
  const blob = new Blob([outBuf], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  triggerDownload(blob, `TongHop_KhaoSat_${safeSlug(surveyTitle)}.xlsx`);
}
