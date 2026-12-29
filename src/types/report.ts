export type CellStatus = 'matched' | 'synthesized' | 'conflict' | 'missing';

export type ReportApprovalStatus = 'Cần rà soát' | 'Đã duyệt';

export type ReportType =
  | 'Báo cáo Tổng kết năm học'
  | 'Báo cáo Tuyển sinh SĐH'
  | 'Báo cáo Tiến độ Luận văn/Đề án tốt nghiệp'
  | 'Báo cáo Khảo sát người học'
  | 'Báo cáo Kiểm định chất lượng'
  | 'Tùy chỉnh';

export type ExportMode = 'review' | 'official';

export type ThemeId =
  | 'hcmue-blue'
  | 'emerald-campus'
  | 'warm-ivory'
  | 'indigo-plum';

export type MasterDomain =
  | 'Tuyển sinh'
  | 'Quy mô đào tạo'
  | 'Đào tạo'
  | 'Bảo vệ'
  | 'Nghỉ học'
  | 'Tốt nghiệp';

export const MASTER_DOMAINS: MasterDomain[] = [
  'Tuyển sinh',
  'Quy mô đào tạo',
  'Đào tạo',
  'Bảo vệ',
  'Nghỉ học',
  'Tốt nghiệp',
];

export interface ReportColumn {
  id: string;
  label: string;
  align?: 'left' | 'center' | 'right';
  isNumeric?: boolean;
  colLetter?: string;
}

export interface ReportCell {
  value: string;
  status: CellStatus;
  note?: string;
}

export interface ReportRow {
  id: string;
  section: string;
  sheetName?: string;
  excelRow?: number;
  cells: Record<string, ReportCell>;
  reconciliationNote: string;
}

export interface ReportSourceMeta {
  name: string;
  kind: 'template' | 'spreadsheet' | 'document' | 'pdf' | 'image' | 'url' | 'vault';
  size?: number;
}

export type SynthesisEngineKind = 'fast-algorithm' | 'hybrid-ai' | 'ai';

export interface ReportSheetData {
  sheetName: string;
  columns: ReportColumn[];
  rows: ReportRow[];
  executiveSummary?: string;
  engine?: SynthesisEngineKind;
}

export interface SheetBatchProgressItem {
  sheetName: string;
  status: 'pending' | 'running' | 'done' | 'error';
  engine?: SynthesisEngineKind;
  rowCount?: number;
  durationMs?: number;
  error?: string;
}

export type SynthesisControlState = 'idle' | 'running' | 'pausing' | 'paused';
export type SynthesisNarrativeStepStatus = 'none' | 'pending' | 'running' | 'done' | 'error';

export interface ReportPipelineState {
  totalPlannedSheets: number;
  pendingSheetNames: string[];
  failedSheets?: Array<{ sheetName: string; error: string }>;
  sourceBundleId?: string;
  hasUnstructuredSources?: boolean;
  generateNarrativeAfter?: boolean;
  updatedAt: string;
}

export interface NarrativeSectionBlock {
  heading: string;
  paragraphs: string[];
}

export interface NarrativeHighlightStat {
  tt: string;
  activity: string;
  metrics: string;
}

export interface NarrativeKeyTaskItem {
  tt: string;
  taskAndTarget: string;
  deadline: string;
}

export interface NarrativeReportDocument {
  baseYear: string;
  nextYear: string;
  documentTitle: string;
  dateLine: string;
  preambleParagraphs: string[];
  part1ComplianceHeading: string;
  part1ComplianceBullets: string[];
  part1ResultsSections: NarrativeSectionBlock[];
  part1ContributionsHeading: string;
  part1ContributionsBullets: string[];
  part1Highlights: NarrativeHighlightStat[];
  part1Limitations: string[];
  part1Causes: string[];
  part1Remedies: string[];
  part2DirectionsSections: NarrativeSectionBlock[];
  part2KeyTasks: NarrativeKeyTaskItem[];
  recommendationsSummary?: string;
  generatedAt: string;
}

export interface ReportRecord {
  id: string;
  title: string;
  academicYear: string;
  semesterOrBatch: string;
  reportType: ReportType;
  instructions: string;
  status: ReportApprovalStatus;
  createdAt: string;
  updatedAt: string;
  hasTemplate: boolean;
  templateName?: string;
  sources: ReportSourceMeta[];
  executiveSummary: string;
  columns: ReportColumn[];
  rows: ReportRow[];
  sheets?: ReportSheetData[];
  narrativeReport?: NarrativeReportDocument;
  /** Local-only checkpoint metadata for resuming incomplete multi-sheet batches */
  pipelineState?: ReportPipelineState;
}

export interface MasterDatasetRecord {
  id: string;
  domain: MasterDomain;
  title: string;
  academicYear: string;
  updatedAt: string;
  columns: ReportColumn[];
  rows: ReportRow[];
  sourceNote?: string;
}

export interface SavedReportTemplate {
  id: string;
  name: string;
  category: ReportType;
  fileName: string;
  mimeType: string;
  size: number;
  sheetNames?: string[];
  notes?: string;
  updatedAt: string;
}

export type CustomReportAccent = 'blue' | 'teal' | 'amber' | 'violet' | 'emerald' | 'rose';

export interface CustomReportPreset {
  id: string;
  title: string;
  unitName: string;
  accent: CustomReportAccent;
  defaultReportType: ReportType;
  defaultInstructions: string;
  linkedTemplateId?: string;
  linkedTemplateName?: string;
  createdAt: string;
  updatedAt: string;
}

export interface SynthesizeRequestMeta {
  academicYear: string;
  semesterOrBatch: string;
  reportType: ReportType;
  reportTitle: string;
  instructions: string;
  urls: string[];
  selectedVaultIds?: string[];
  targetSheetName?: string;
  targetSheetNames?: string[];
  strictTemplateMode?: boolean;
  generateNarrativeReport?: boolean;
}

export interface SynthesizeResponse {
  executiveSummary: string;
  columns: ReportColumn[];
  rows: ReportRow[];
  sources: ReportSourceMeta[];
  hasTemplate: boolean;
  templateName?: string;
  warnings?: string[];
  narrativeReport?: NarrativeReportDocument;
  engine?: SynthesisEngineKind;
}

export type SubmissionStatus = 'Đã nộp lên Trường' | 'Đã tiếp nhận' | 'Cần bổ sung';

export interface SubmittedReportRecord {
  id: string;
  sourceReportId: string;
  submittedByUid: string;
  submittedByEmail: string;
  submittedByName: string;
  unitName: string;
  submitterNote?: string;
  submissionStatus: SubmissionStatus;
  schoolNote?: string;
  reviewedByEmail?: string;
  reviewedAt?: string;
  title: string;
  academicYear: string;
  semesterOrBatch: string;
  reportType: ReportType;
  executiveSummary: string;
  sources: ReportSourceMeta[];
  columns: ReportColumn[];
  rows: ReportRow[];
  sheets?: ReportSheetData[];
  narrativeReport?: NarrativeReportDocument;
  hasTemplate: boolean;
  templateName?: string;
  isTruncated?: boolean;
  clientSubmittedAt: string;
}

export type SupportTicketCategory =
  | 'Báo lỗi kỹ thuật'
  | 'Hỗ trợ sử dụng'
  | 'Đề xuất cải tiến';

export type SupportTicketPriority = 'Bình thường' | 'Gấp';

export type SupportTicketStatus = 'Mới gửi' | 'Đang xử lý' | 'Đã giải quyết';

export interface SupportTicketRecord {
  id: string;
  createdByUid: string;
  createdByEmail: string;
  createdByName: string;
  unitName: string;
  category: SupportTicketCategory;
  priority: SupportTicketPriority;
  subject: string;
  description: string;
  pageContext: string;
  status: SupportTicketStatus;
  adminReply?: string;
  repliedByEmail?: string;
  repliedAt?: string;
  clientCreatedAt: string;
}

export type AccessUserStatus = 'Chờ duyệt' | 'Đang hoạt động' | 'Đã khóa';

export type AccessUserRole = 'admin' | 'unit';

export type AccessLogAction =
  | 'Đăng nhập'
  | 'Đăng xuất'
  | 'Yêu cầu cấp quyền'
  | 'Phê duyệt'
  | 'Khóa tài khoản'
  | 'Mở khóa'
  | 'Cập nhật đơn vị'
  | 'Duyệt sẵn email';

export type PreapprovedEmailStatus = 'Duyệt sẵn' | 'Đã kích hoạt';

export interface PreapprovedEmailRecord {
  id: string;
  email: string;
  unitName: string;
  note?: string;
  status: PreapprovedEmailStatus;
  addedByEmail: string;
  clientCreatedAt: string;
}

export interface AccessUserRecord {
  uid: string;
  email: string;
  displayName: string;
  unitName: string;
  requestNote?: string;
  status: AccessUserStatus;
  role: AccessUserRole;
  lockReason?: string;
  lastDevice?: string;
  lastLoginAt: string;
  lastLogoutAt?: string;
  approvedByEmail?: string;
  approvedAt?: string;
  loginCount: number;
}

export interface AccessLogRecord {
  id: string;
  userUid: string;
  userEmail: string;
  userName: string;
  unitName: string;
  action: AccessLogAction;
  deviceInfo: string;
  note?: string;
  clientTimestamp: string;
}
