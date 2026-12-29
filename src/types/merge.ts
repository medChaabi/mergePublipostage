export type SheetRelationType = 'lookup' | 'list';

export interface ParsedSheet {
  id: string;
  fileId: string;
  fileName: string;
  sheetName: string;
  rawRows: string[][];
  headerRowIndex: number; // 0-indexed row used as headers
  included: boolean;
  /** Key column used when CombineMode is 'join' or 'link' */
  joinKey: string;
  /** Optional prefix when joining secondary sheets to avoid column collisions */
  columnPrefix: string;
  /** How this secondary sheet relates to primary rows in 'link' mode */
  relationType: SheetRelationType;
  /** Short table name used in {{#alias}} loops and {{alias[1].Col}} selectors */
  tableAlias: string;
}

export interface UploadedWorkbook {
  id: string;
  fileName: string;
  fileSize: number;
  uploadedAt: string;
  isSample?: boolean;
  sheets: ParsedSheet[];
}

export type CombineMode = 'append' | 'join' | 'link';

export type GroupMode = 'none' | 'chunk' | 'column';

export interface GroupConfig {
  mode: GroupMode;
  chunkSize: number;
  groupByColumn: string;
}

export interface CombineConfig {
  mode: CombineMode;
  primarySheetId: string;
  primaryJoinKey: string;
  caseInsensitiveHeaders: boolean;
  includeSourceMeta: boolean;
  trimValues: boolean;
  deduplicateByKey: string; // empty string = no dedup
}

export type FieldMappings = Record<string, string>;

export interface LinkedTableInfo {
  alias: string;
  sheetName: string;
  fileName: string;
  columns: string[];
  joinKey: string;
}

export interface CombinedDataset {
  columns: string[];
  rows: Record<string, string>[];
  sourceMeta: Array<{ fileName: string; sheetName: string }>;
  unmatchedJoins: number;
  /** Secondary 1:many tables linked by key (available in 'link' mode) */
  linkedTablesByRow: Array<Record<string, Record<string, string>[]>>;
  linkedTableSchemas: LinkedTableInfo[];
}

export interface GroupedDocument {
  index: number;
  label: string;
  rows: Record<string, string>[];
  primaryRow: Record<string, string>;
  sourceFile: string;
  sourceSheet: string;
  rowRangeLabel: string;
  /** Deduplicated/matched 1:many rows per linked table alias for this document */
  linkedTables: Record<string, Record<string, string>[]>;
}

export type TokenKind = 'field' | 'conditional' | 'rowIndex' | 'linked' | 'meta';

export interface TemplateToken {
  raw: string;
  name: string;
  kind: TokenKind;
  fallback: string | null;
  whereColumn?: string;
  whereValue?: string;
  rowNumber?: number;
  tableAlias?: string;
}

export interface MergedRowResult {
  index: number;
  label: string;
  rowCount: number;
  rowRangeLabel: string;
  row: Record<string, string>;
  rows: Record<string, string>[];
  sourceFile: string;
  sourceSheet: string;
  markdown: string;
  plainText: string;
  html: string;
  highlightedHtml: string;
  missingFields: string[];
  usedFields: string[];
}

export interface StarterTemplate {
  id: string;
  name: string;
  description: string;
  content: string;
  dir?: 'ltr' | 'rtl';
}

export interface ExportOptions {
  fileName: string;
  includeOriginalColumns: boolean;
  includeMarkdown: boolean;
  includePlainText: boolean;
  includeHtml: boolean;
  includeSourceColumns: boolean;
  includeTemplateSheet: boolean;
  markdownColumnName: string;
  plainTextColumnName: string;
  htmlColumnName: string;
}

export type TextDirection = 'ltr' | 'rtl';
