export type LookupMode = 'fill_blanks' | 'overwrite';
export type SourcingMode = 'replace_all' | 'fill_blanks';
export type SplitMode = 'separate_files' | 'sheets_in_workbook';

export interface ExtraLookupItem {
  id: string;
  priority: number;
  file: File;
  keyCol: string;
  mode: LookupMode;
}

export interface SummaryRow {
  date: string;
  sourceType: string;
  totalGrand: number;
  totalBack: number;
  totalNew: number;
  priGrand: number;
  priBack: number;
  priNew: number;
}

export interface MonthlySummaryRow {
  date: string;
  month: string;
  total: number;
  backlogLc: number;
  backlogSrc: number;
  newAddLc: number;
  newAddSrc: number;
}

export interface SplitCounts {
  dsPl: number;
  needRun: number;
  csRun: number;
}

export interface StatusCounts {
  done: number;
  obs: number;
  outScope: number;
  notDoneOther: number;
  notDoneSite: number;
  unchanged: number;
}

export interface GeneratedArtifact {
  id: string;
  label: string;
  fileName: string;
  sizeBytes: number;
  rowCount?: number;
  kind: 'main' | 'split' | 'text' | 'zip';
}

export interface PreviewRow {
  rowIndex: number;
  partId: string;
  zPart: string;
  zCompany: string;
  latestCompany: string;
  flag: string;
  status: string;
  tool: string;
  side: string;
  mapping: string;
  moduleName: string;
  finalStatusPrev: string;
  finalStatusCurr: string;
  zlc: string;
  sourceType: string;
  lastCheckDate: string;
  pri: string;
}

export interface PipelineMetrics {
  mode: 'merge' | 'extract_new';
  elapsedSeconds: number;
  totalRows: number;
  backCount: number;
  newCount: number;
  uniqueNewPartIds?: number;
  masterMatched: number;
  missingInMasterCount: number;
  excludedDoneInSummary: number;
  monthlyMatched: number;
  monthlyNoDate: number;
  rangeLabel: string;
  statusCounts: StatusCounts;
  splitCounts: SplitCounts;
  summaryRows: SummaryRow[];
  monthlySummaryRows: MonthlySummaryRow[];
  artifacts: GeneratedArtifact[];
  previewRows: PreviewRow[];
}

export interface JobEvent {
  type: 'log' | 'progress' | 'done' | 'error';
  message?: string;
  progress?: number;
  metrics?: PipelineMetrics;
}
