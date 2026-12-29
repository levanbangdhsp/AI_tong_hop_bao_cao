import type { SurveyDatasetTable } from './surveyAnalyzer';

interface GoogleFormTextAnswer {
  value?: string;
}

interface GoogleFormAnswer {
  questionId?: string;
  textAnswers?: {
    answers?: GoogleFormTextAnswer[];
  };
}

interface GoogleFormResponseItem {
  responseId?: string;
  createTime?: string;
  lastSubmittedTime?: string;
  respondentEmail?: string;
  answers?: Record<string, GoogleFormAnswer>;
}

interface GoogleFormQuestion {
  questionId?: string;
  rowQuestion?: {
    title?: string;
  };
}

interface GoogleFormItem {
  itemId?: string;
  title?: string;
  description?: string;
  questionItem?: {
    question?: GoogleFormQuestion;
  };
  questionGroupItem?: {
    questions?: GoogleFormQuestion[];
  };
}

interface GoogleFormResource {
  formId?: string;
  info?: {
    title?: string;
    documentTitle?: string;
  };
  responderUri?: string;
  items?: GoogleFormItem[];
}

export class GoogleFormsApiError extends Error {
  status: number;
  constructor(status: number, message: string) {
    super(message);
    this.name = 'GoogleFormsApiError';
    this.status = status;
  }
}

export interface GoogleFormFetchResult {
  formId: string;
  title: string;
  responseCount: number;
  fetchedAt: string;
  responderUri?: string;
  table: SurveyDatasetTable;
}

export function extractGoogleFormId(rawInput: string): string {
  const input = String(rawInput || '').trim();
  if (!input) {
    throw new Error('Thầy vui lòng dán đường dẫn chỉnh sửa Google Forms hoặc mã biểu mẫu.');
  }

  // Detect public learner response URLs (/forms/d/e/...) which are NOT accepted by the Forms API
  if (/\/forms\/d\/e\//i.test(input)) {
    throw new Error(
      'Đường dẫn này là link gửi học viên điền (/d/e/...). Thầy vui lòng mở biểu mẫu ở chế độ chỉnh sửa và dán đường dẫn dạng https://docs.google.com/forms/d/.../edit.'
    );
  }

  const urlMatch = input.match(/\/forms\/d\/([a-zA-Z0-9_-]{12,})/);
  if (urlMatch?.[1]) {
    return urlMatch[1];
  }

  const bareMatch = input.match(/^([a-zA-Z0-9_-]{15,})$/);
  if (bareMatch?.[1]) {
    return bareMatch[1];
  }

  throw new Error(
    'Không nhận diện được mã Google Forms. Thầy vui lòng dán đường dẫn chỉnh sửa dạng https://docs.google.com/forms/d/.../edit.'
  );
}

function formatIsoTimestamp(iso?: string): string {
  if (!iso) return '';
  const dt = new Date(iso);
  if (Number.isNaN(dt.getTime())) return iso;
  return dt.toLocaleString('vi-VN');
}

function buildQuestionColumns(form: GoogleFormResource): Array<{
  questionId: string;
  header: string;
}> {
  const columns: Array<{ questionId: string; header: string }> = [];
  const usedHeaders = new Map<string, number>();

  const pushUnique = (questionId: string, rawHeader: string) => {
    const cleanBase = rawHeader.replace(/\s+/g, ' ').trim() || `Câu hỏi ${columns.length + 1}`;
    const count = usedHeaders.get(cleanBase) ?? 0;
    usedHeaders.set(cleanBase, count + 1);
    const finalHeader = count === 0 ? cleanBase : `${cleanBase} (${count + 1})`;
    columns.push({ questionId, header: finalHeader });
  };

  for (const item of form.items || []) {
    if (item.questionItem?.question?.questionId) {
      pushUnique(item.questionItem.question.questionId, item.title || 'Câu hỏi');
    } else if (item.questionGroupItem?.questions && Array.isArray(item.questionGroupItem.questions)) {
      const groupTitle = (item.title || '').replace(/\s+/g, ' ').trim();
      for (const q of item.questionGroupItem.questions) {
        if (!q.questionId) continue;
        const rowTitle = (q.rowQuestion?.title || '').replace(/\s+/g, ' ').trim();
        const combined =
          groupTitle && rowTitle
            ? `${groupTitle} [${rowTitle}]`
            : rowTitle || groupTitle || 'Câu hỏi bảng lưới';
        pushUnique(q.questionId, combined);
      }
    }
  }

  return columns;
}

function translateApiError(status: number, fallbackText: string): GoogleFormsApiError {
  if (status === 401) {
    return new GoogleFormsApiError(
      401,
      'Phiên kết nối Google Forms đã hết hạn. Thầy vui lòng bấm "Đăng nhập bằng Google" để kết nối lại.'
    );
  }
  if (status === 403) {
    return new GoogleFormsApiError(
      403,
      'Tài khoản Google này chưa có quyền xem hoặc chỉnh sửa biểu mẫu này (hoặc chưa cấp quyền đọc Google Forms). Thầy vui lòng kiểm tra lại quyền truy cập.'
    );
  }
  if (status === 404) {
    return new GoogleFormsApiError(
      404,
      'Không tìm thấy Google Forms theo đường dẫn này. Thầy vui lòng kiểm tra lại link chỉnh sửa (/forms/d/.../edit).'
    );
  }
  return new GoogleFormsApiError(
    status,
    fallbackText || `Không thể tải dữ liệu từ Google Forms (mã lỗi ${status}).`
  );
}

export async function fetchGoogleFormSurveyTable(
  formIdOrUrl: string,
  accessToken: string
): Promise<GoogleFormFetchResult> {
  const formId = extractGoogleFormId(formIdOrUrl);
  const safeFormId = encodeURIComponent(formId.trim());
  const headers = { Authorization: `Bearer ${accessToken}` };

  // 1. Fetch Form structure (questions & title)
  const formRes = await fetch(`https://forms.googleapis.com/v1/forms/${safeFormId}`, {
    method: 'GET',
    headers,
  });

  if (!formRes.ok) {
    let message = '';
    try {
      const errJson = (await formRes.json()) as { error?: { message?: string } };
      message = errJson.error?.message || '';
    } catch {
      message = '';
    }
    throw translateApiError(formRes.status, message);
  }

  const form = (await formRes.json()) as GoogleFormResource;
  const title =
    form.info?.title?.trim() ||
    form.info?.documentTitle?.trim() ||
    `Google Form ${formId.slice(0, 8)}`;

  // 2. Fetch all Form responses across pages
  const allResponses: GoogleFormResponseItem[] = [];
  let pageToken: string | undefined;
  const MAX_PAGES = 50; // up to ~10,000 responses safely

  for (let page = 0; page < MAX_PAGES; page++) {
    const query = new URLSearchParams({ pageSize: '200' });
    if (pageToken) query.set('pageToken', pageToken);

    const respRes = await fetch(
      `https://forms.googleapis.com/v1/forms/${safeFormId}/responses?${query.toString()}`,
      { method: 'GET', headers }
    );

    if (!respRes.ok) {
      let message = '';
      try {
        const errJson = (await respRes.json()) as { error?: { message?: string } };
        message = errJson.error?.message || '';
      } catch {
        message = '';
      }
      throw translateApiError(respRes.status, message);
    }

    const respData = (await respRes.json()) as {
      responses?: GoogleFormResponseItem[];
      nextPageToken?: string;
    };

    if (Array.isArray(respData.responses)) {
      allResponses.push(...respData.responses);
    }
    if (!respData.nextPageToken) break;
    pageToken = respData.nextPageToken;
  }

  // 3. Convert Form structure + responses into SurveyDatasetTable
  const questionCols = buildQuestionColumns(form);
  const seenQuestionIds = new Set(questionCols.map((c) => c.questionId));

  // In case responses contain questionIds not present in form.items (deleted/renamed old questions)
  for (const r of allResponses) {
    for (const qId of Object.keys(r.answers || {})) {
      if (!seenQuestionIds.has(qId)) {
        seenQuestionIds.add(qId);
        questionCols.push({ questionId: qId, header: `Câu hỏi (${qId})` });
      }
    }
  }

  const hasEmails = allResponses.some((r) => Boolean(r.respondentEmail?.trim()));
  const tableHeaders: string[] = [
    'Dấu thời gian',
    ...(hasEmails ? ['Email'] : []),
    ...questionCols.map((c) => c.header),
  ];

  const rows: string[][] = allResponses.map((r) => {
    const ts = formatIsoTimestamp(r.lastSubmittedTime || r.createTime);
    const base = [ts, ...(hasEmails ? [r.respondentEmail?.trim() || ''] : [])];
    const qVals = questionCols.map((col) => {
      const answers = r.answers?.[col.questionId]?.textAnswers?.answers;
      if (!answers || answers.length === 0) return '';
      return answers
        .map((a) => String(a.value ?? '').trim())
        .filter(Boolean)
        .join(', ');
    });
    return [...base, ...qVals];
  });

  return {
    formId,
    title,
    responseCount: rows.length,
    fetchedAt: new Date().toISOString(),
    responderUri: form.responderUri,
    table: {
      sourceName: `Google Forms: ${title}`,
      headers: tableHeaders,
      rows,
    },
  };
}
