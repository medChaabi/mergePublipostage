import { useMemo, useRef, useState } from 'react';
import {
  Download,
  FileSpreadsheet,
  GitMerge,
  Layers,
  Plus,
  RotateCcw,
  Search,
  Trash2,
  Upload,
} from 'lucide-react';
import type {
  CombineConfig,
  CombinedDataset,
  GroupConfig,
  GroupedDocument,
  ParsedSheet,
  UploadedWorkbook,
} from '../types/merge';
import {
  downloadWorkbookAsExcel,
  extractSheetHeaders,
  formatBytes,
  parseExcelFile,
} from '../utils/excelEngine';

interface SourcesViewProps {
  workbooks: UploadedWorkbook[];
  combineConfig: CombineConfig;
  groupConfig: GroupConfig;
  dataset: CombinedDataset;
  groups: GroupedDocument[];
  onAddWorkbooks: (newWorkbooks: UploadedWorkbook[]) => void;
  onRemoveWorkbook: (workbookId: string) => void;
  onUpdateSheet: (sheetId: string, patch: Partial<ParsedSheet>) => void;
  onUpdateCombineConfig: (patch: Partial<CombineConfig>) => void;
  onUpdateGroupConfig: (patch: Partial<GroupConfig>) => void;
  onResetSamples: () => void;
  onLoadArabicRolesDemo: () => void;
  onContinueToTemplate: () => void;
}

export function SourcesView({
  workbooks,
  combineConfig,
  groupConfig,
  dataset,
  groups,
  onAddWorkbooks,
  onRemoveWorkbook,
  onUpdateSheet,
  onUpdateCombineConfig,
  onUpdateGroupConfig,
  onResetSamples,
  onLoadArabicRolesDemo,
  onContinueToTemplate,
}: SourcesViewProps) {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [isParsing, setIsParsing] = useState(false);
  const [uploadError, setUploadError] = useState<string | null>(null);
  const [searchQuery, setSearchQuery] = useState('');

  const allSheets = useMemo(
    () => workbooks.flatMap((wb) => wb.sheets),
    [workbooks],
  );
  const includedSheets = useMemo(
    () => allSheets.filter((s) => s.included),
    [allSheets],
  );

  const primarySheet = useMemo(
    () =>
      includedSheets.find((s) => s.id === combineConfig.primarySheetId) ??
      includedSheets[0] ??
      null,
    [includedSheets, combineConfig.primarySheetId],
  );

  const primaryHeaders = useMemo(
    () => (primarySheet ? extractSheetHeaders(primarySheet) : []),
    [primarySheet],
  );

  // Map each row index to its group label for visual clarity in the preview table
  const rowGroupLabels = useMemo(() => {
    const labels: string[] = [];
    if (groupConfig.mode === 'none') return labels;
    if (groupConfig.mode === 'chunk') {
      const size = Math.max(1, Math.floor(groupConfig.chunkSize || 1));
      for (let i = 0; i < dataset.rows.length; i++) {
        labels.push(`Group ${Math.floor(i / size) + 1}`);
      }
      return labels;
    }
    if (groupConfig.mode === 'column' && groupConfig.groupByColumn) {
      for (let i = 0; i < dataset.rows.length; i++) {
        labels.push(dataset.rows[i][groupConfig.groupByColumn] || '(Empty)');
      }
    }
    return labels;
  }, [dataset.rows, groupConfig]);

  const filteredRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return dataset.rows
      .map((row, idx) => ({
        row,
        meta: dataset.sourceMeta[idx],
        groupLabel: rowGroupLabels[idx] ?? '',
        idx,
      }))
      .filter(({ row, meta, groupLabel }) => {
        if (!q) return true;
        const inValues = Object.values(row).some((val) =>
          val.toLowerCase().includes(q),
        );
        const inMeta =
          meta?.fileName.toLowerCase().includes(q) ||
          meta?.sheetName.toLowerCase().includes(q) ||
          groupLabel.toLowerCase().includes(q);
        return inValues || inMeta;
      });
  }, [dataset, rowGroupLabels, searchQuery]);

  async function handleFiles(fileList: FileList | File[]) {
    const files = Array.from(fileList).filter((file) =>
      /\.(xlsx|xls|csv|ods)$/i.test(file.name),
    );
    if (files.length === 0) {
      setUploadError('Select one or more .xlsx, .xls, .csv, or .ods files.');
      return;
    }

    setUploadError(null);
    setIsParsing(true);
    try {
      const parsed = await Promise.all(files.map((file) => parseExcelFile(file)));
      onAddWorkbooks(parsed);
    } catch (err) {
      setUploadError(
        err instanceof Error
          ? `Could not read Excel file: ${err.message}`
          : 'Could not read one of the selected files.',
      );
    } finally {
      setIsParsing(false);
    }
  }

  return (
    <div className="mx-auto w-full max-w-[1360px] px-6 py-8 space-y-8">
      {/* Intro & Actions */}
      <div className="flex flex-col gap-4 md:flex-row md:items-end md:justify-between">
        <div className="space-y-1">
          <h1 className="font-display text-2xl font-bold tracking-tight text-slate-900">
            Excel Sources
          </h1>
          <p className="text-sm text-slate-600 max-w-2xl">
            Add one or multiple spreadsheets, combine sheets, and group rows into documents (1 row per doc, every N rows, or by a shared column).
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={onLoadArabicRolesDemo}
            className="inline-flex items-center gap-2 rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
          >
            Load Clients Demo (EN)
          </button>
          <button
            type="button"
            onClick={onResetSamples}
            className="inline-flex items-center gap-2 rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
          >
            <RotateCcw className="h-3.5 w-3.5" />
            Reset Demo
          </button>
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="inline-flex items-center gap-2 rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-900 hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
          >
            <Plus className="h-3.5 w-3.5" />
            Add Excel Files
          </button>
          <button
            type="button"
            onClick={onContinueToTemplate}
            disabled={dataset.rows.length === 0}
            className="inline-flex items-center gap-2 rounded-lg bg-teal-700 px-4 py-2 text-xs font-medium text-white hover:bg-teal-800 disabled:opacity-50 disabled:cursor-not-allowed transition-colors whitespace-nowrap shrink-0"
          >
            Edit Template
          </button>
        </div>
      </div>

      {/* Multi-file Dropzone */}
      <div
        onDragOver={(e) => {
          e.preventDefault();
          setIsDragging(true);
        }}
        onDragLeave={() => setIsDragging(false)}
        onDrop={(e) => {
          e.preventDefault();
          setIsDragging(false);
          if (e.dataTransfer.files?.length) {
            void handleFiles(e.dataTransfer.files);
          }
        }}
        onClick={() => fileInputRef.current?.click()}
        role="button"
        tabIndex={0}
        onKeyDown={(e) => {
          if (e.key === 'Enter' || e.key === ' ') {
            e.preventDefault();
            fileInputRef.current?.click();
          }
        }}
        className={`flex flex-col items-center justify-center rounded-xl border border-dashed px-6 py-7 text-center transition-colors ${
          isDragging
            ? 'border-teal-700 bg-teal-50/60'
            : 'border-slate-300 bg-white hover:border-slate-400 hover:bg-slate-50/60'
        }`}
      >
        <input
          ref={fileInputRef}
          type="file"
          multiple
          accept=".xlsx,.xls,.csv,.ods"
          className="hidden"
          onChange={(e) => {
            if (e.target.files?.length) {
              void handleFiles(e.target.files);
              e.target.value = '';
            }
          }}
        />
        <Upload className="h-5 w-5 text-slate-500 mb-2" />
        <p className="text-sm font-medium text-slate-900">
          {isParsing
            ? 'Reading Excel files...'
            : 'Drop multiple Excel or CSV files here, or click to browse'}
        </p>
        <p className="mt-1 text-xs text-slate-500">
          Supports .xlsx, .xls, .csv, and multi-sheet workbooks. Files stay in your browser.
        </p>
        {uploadError && (
          <p className="mt-2 text-xs font-medium text-red-700">{uploadError}</p>
        )}
      </div>

      {/* Document Grouping Strip */}
      <div className="rounded-xl border border-slate-200 bg-white px-5 py-4 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex flex-wrap items-center gap-2">
            <h2 className="font-display text-sm font-semibold text-slate-900">
              Document Grouping
            </h2>
            <span className="text-slate-300" aria-hidden="true">·</span>
            <span className="text-xs text-slate-500 tabular-nums">
              {dataset.rows.length} rows → {groups.length} {groups.length === 1 ? 'document' : 'documents'}
            </span>
          </div>

          <div className="flex flex-wrap items-center gap-1 rounded-lg bg-slate-200/70 p-1">
            <button
              type="button"
              onClick={() => onUpdateGroupConfig({ mode: 'none' })}
              className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                groupConfig.mode === 'none'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              1 row = 1 doc
            </button>
            <button
              type="button"
              onClick={() => onUpdateGroupConfig({ mode: 'chunk' })}
              className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                groupConfig.mode === 'chunk'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Every N rows
            </button>
            <button
              type="button"
              onClick={() =>
                onUpdateGroupConfig({
                  mode: 'column',
                  groupByColumn:
                    groupConfig.groupByColumn &&
                    dataset.columns.includes(groupConfig.groupByColumn)
                      ? groupConfig.groupByColumn
                      : dataset.columns[0] ?? '',
                })
              }
              className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                groupConfig.mode === 'column'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              By column value
            </button>
          </div>
        </div>

        {groupConfig.mode !== 'none' && (
          <div className="flex flex-wrap items-center gap-x-6 gap-y-2 border-t border-slate-100 pt-3 text-xs text-slate-700">
            {groupConfig.mode === 'chunk' ? (
              <label className="flex items-center gap-2 whitespace-nowrap">
                <span className="font-medium text-slate-600">Rows per document</span>
                <input
                  type="number"
                  min={1}
                  max={500}
                  value={groupConfig.chunkSize}
                  onChange={(e) =>
                    onUpdateGroupConfig({
                      chunkSize: Math.max(1, Number(e.target.value) || 1),
                    })
                  }
                  className="w-20 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-xs font-mono text-slate-900 tabular-nums"
                />
              </label>
            ) : (
              <label className="flex items-center gap-2 whitespace-nowrap">
                <span className="font-medium text-slate-600">Group rows with same</span>
                <select
                  value={groupConfig.groupByColumn || dataset.columns[0] || ''}
                  onChange={(e) =>
                    onUpdateGroupConfig({ groupByColumn: e.target.value })
                  }
                  className="rounded-md border border-slate-200 bg-white px-2.5 py-1 text-xs text-slate-900"
                >
                  {dataset.columns.map((col) => (
                    <option key={col} value={col}>
                      {col}
                    </option>
                  ))}
                </select>
              </label>
            )}

            <span className="text-slate-500">
              In your template, use conditional role lookup (<code className="font-mono text-[11px] bg-slate-100 px-1 rounded">{'{{Col | where Role="Value"}}'}</code>), row position (<code className="font-mono text-[11px] bg-slate-100 px-1 rounded">{'{{row[1].Col}}'}</code>), or <code className="font-mono text-[11px] bg-slate-100 px-1 rounded">{'{{#rows}}'}</code> loops.
            </span>
          </div>
        )}
      </div>

      {/* Workbooks & Sheets Configuration */}
      <div className="space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-2 text-sm">
            <h2 className="font-display font-semibold text-slate-900">
              Loaded Workbooks
            </h2>
            <span className="text-slate-300" aria-hidden="true">·</span>
            <span className="text-xs text-slate-500 tabular-nums">
              {workbooks.length} {workbooks.length === 1 ? 'file' : 'files'} · {includedSheets.length} of {allSheets.length} sheets active
            </span>
          </div>

          {/* Combine Mode Segmented Control */}
          <div className="flex items-center gap-1 rounded-lg bg-slate-200/70 p-1">
            <button
              type="button"
              onClick={() => onUpdateCombineConfig({ mode: 'append' })}
              className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                combineConfig.mode === 'append'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <Layers className="h-3.5 w-3.5" />
              Append rows
            </button>
            <button
              type="button"
              onClick={() =>
                onUpdateCombineConfig({
                  mode: 'join',
                  primarySheetId:
                    combineConfig.primarySheetId || includedSheets[0]?.id || '',
                })
              }
              className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                combineConfig.mode === 'join'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <GitMerge className="h-3.5 w-3.5" />
              Join 1:1
            </button>
            <button
              type="button"
              onClick={() =>
                onUpdateCombineConfig({
                  mode: 'link',
                  primarySheetId:
                    combineConfig.primarySheetId || includedSheets[0]?.id || '',
                })
              }
              className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                combineConfig.mode === 'link'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <GitMerge className="h-3.5 w-3.5" />
              Link 1:many
            </button>
          </div>
        </div>

        {/* Combine Options Strip */}
        <div className="rounded-xl border border-slate-200 bg-white px-5 py-4 flex flex-wrap items-center gap-x-6 gap-y-3 text-xs text-slate-700">
          {combineConfig.mode === 'join' || combineConfig.mode === 'link' ? (
            <>
              <label className="flex items-center gap-2 whitespace-nowrap">
                <span className="font-medium text-slate-600">Primary sheet</span>
                <select
                  value={primarySheet?.id ?? ''}
                  onChange={(e) => {
                    const newPrimary = includedSheets.find((s) => s.id === e.target.value);
                    const newHeaders = newPrimary ? extractSheetHeaders(newPrimary) : [];
                    onUpdateCombineConfig({
                      primarySheetId: e.target.value,
                      primaryJoinKey: newHeaders[0] ?? '',
                    });
                  }}
                  className="rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-xs text-slate-900"
                >
                  {includedSheets.map((sheet) => (
                    <option key={sheet.id} value={sheet.id}>
                      {sheet.fileName} — {sheet.sheetName}
                    </option>
                  ))}
                </select>
              </label>

              <label className="flex items-center gap-2 whitespace-nowrap">
                <span className="font-medium text-slate-600">Primary key</span>
                <select
                  value={combineConfig.primaryJoinKey || primaryHeaders[0] || ''}
                  onChange={(e) =>
                    onUpdateCombineConfig({ primaryJoinKey: e.target.value })
                  }
                  className="rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-mono text-slate-900"
                >
                  {primaryHeaders.map((header) => (
                    <option key={header} value={header}>
                      {header}
                    </option>
                  ))}
                </select>
              </label>

              {dataset.linkedTableSchemas.length > 0 && (
                <span className="text-teal-800 font-medium">
                  Linked tables: {dataset.linkedTableSchemas.map((s) => `{{#${s.alias}}}`).join(', ')}
                </span>
              )}

              {dataset.unmatchedJoins > 0 && (
                <span className="text-amber-700 font-medium tabular-nums">
                  {dataset.unmatchedJoins} unmatched key lookup{dataset.unmatchedJoins === 1 ? '' : 's'}
                </span>
              )}
            </>
          ) : (
            <label className="flex items-center gap-2 cursor-pointer whitespace-nowrap">
              <input
                type="checkbox"
                checked={combineConfig.caseInsensitiveHeaders}
                onChange={(e) =>
                  onUpdateCombineConfig({
                    caseInsensitiveHeaders: e.target.checked,
                  })
                }
                className="h-3.5 w-3.5 accent-teal-700 rounded"
              />
              <span>Match column names ignoring case</span>
            </label>
          )}

          <label className="flex items-center gap-2 cursor-pointer whitespace-nowrap">
            <input
              type="checkbox"
              checked={combineConfig.trimValues}
              onChange={(e) =>
                onUpdateCombineConfig({ trimValues: e.target.checked })
              }
              className="h-3.5 w-3.5 accent-teal-700 rounded"
            />
            <span>Trim extra spaces</span>
          </label>

          <label className="flex items-center gap-2 whitespace-nowrap">
            <span className="font-medium text-slate-600">Deduplicate by</span>
            <select
              value={combineConfig.deduplicateByKey}
              onChange={(e) =>
                onUpdateCombineConfig({ deduplicateByKey: e.target.value })
              }
              className="rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-xs text-slate-900"
            >
              <option value="">None (keep all rows)</option>
              {dataset.columns.map((col) => (
                <option key={col} value={col}>
                  {col}
                </option>
              ))}
            </select>
          </label>
        </div>

        {/* Workbook Cards List */}
        {workbooks.length === 0 ? (
          <div className="rounded-xl border border-slate-200 bg-white px-6 py-12 text-center">
            <p className="text-sm font-medium text-slate-900">No Excel files loaded</p>
            <p className="mt-1 text-xs text-slate-500">
              Upload spreadsheets above or restore the sample workbooks to try it out.
            </p>
            <button
              type="button"
              onClick={onResetSamples}
              className="mt-4 inline-flex items-center gap-2 rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50"
            >
              Load Sample Workbooks
            </button>
          </div>
        ) : (
          <div className="space-y-3">
            {workbooks.map((workbook) => (
              <div
                key={workbook.id}
                className="rounded-xl border border-slate-200 bg-white overflow-hidden"
              >
                <div className="flex flex-wrap items-center justify-between gap-3 px-5 py-3.5 border-b border-slate-100 bg-slate-50/70">
                  <div className="flex items-center gap-2.5 min-w-0">
                    <FileSpreadsheet className="h-4 w-4 text-teal-700 shrink-0" />
                    <span className="text-sm font-semibold text-slate-900 truncate">
                      {workbook.fileName}
                    </span>
                    <span className="text-slate-300" aria-hidden="true">·</span>
                    <span className="text-xs text-slate-500 whitespace-nowrap tabular-nums">
                      {formatBytes(workbook.fileSize)} · {workbook.sheets.length} {workbook.sheets.length === 1 ? 'sheet' : 'sheets'}
                      {workbook.isSample ? ' · Sample' : ''}
                    </span>
                  </div>

                  <div className="flex items-center gap-2 shrink-0">
                    <button
                      type="button"
                      onClick={() => downloadWorkbookAsExcel(workbook)}
                      className="inline-flex items-center gap-1.5 rounded-md px-2.5 py-1 text-xs font-medium text-slate-600 hover:bg-slate-200/70 hover:text-slate-900 transition-colors whitespace-nowrap"
                    >
                      <Download className="h-3.5 w-3.5" />
                      Download .xlsx
                    </button>
                    <button
                      type="button"
                      onClick={() => onRemoveWorkbook(workbook.id)}
                      aria-label={`Remove ${workbook.fileName}`}
                      className="inline-flex items-center gap-1 rounded-md px-2 py-1 text-xs font-medium text-slate-500 hover:bg-red-50 hover:text-red-700 transition-colors"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </div>
                </div>

                <div className="divide-y divide-slate-100">
                  {workbook.sheets.map((sheet) => {
                    const headers = extractSheetHeaders(sheet);
                    const dataRowCount = Math.max(0, sheet.rawRows.length - sheet.headerRowIndex - 1);
                    const maxHeaderRowOptions = Math.min(sheet.rawRows.length, 6);
                    const isSecondaryInJoin =
                      (combineConfig.mode === 'join' || combineConfig.mode === 'link') &&
                      sheet.included &&
                      primarySheet &&
                      sheet.id !== primarySheet.id;

                    return (
                      <div
                        key={sheet.id}
                        className={`px-5 py-3.5 flex flex-col gap-3 lg:flex-row lg:items-center lg:justify-between transition-colors ${
                          sheet.included ? 'bg-white' : 'bg-slate-50/40'
                        }`}
                      >
                        <div className="flex items-start gap-3 min-w-0">
                          <input
                            type="checkbox"
                            checked={sheet.included}
                            onChange={(e) =>
                              onUpdateSheet(sheet.id, { included: e.target.checked })
                            }
                            aria-label={`Include sheet ${sheet.sheetName}`}
                            className="mt-1 h-4 w-4 accent-teal-700 rounded shrink-0"
                          />
                          <div className="min-w-0">
                            <div className="flex flex-wrap items-center gap-2">
                              <span className={`text-sm font-medium ${sheet.included ? 'text-slate-900' : 'text-slate-500'}`}>
                                {sheet.sheetName}
                              </span>
                              <span className="text-slate-300" aria-hidden="true">·</span>
                              <span className="text-xs text-slate-500 tabular-nums">
                                {dataRowCount} rows · {headers.length} columns
                              </span>
                              {primarySheet?.id === sheet.id && (combineConfig.mode === 'join' || combineConfig.mode === 'link') && (
                                <>
                                  <span className="text-slate-300" aria-hidden="true">·</span>
                                  <span className="text-xs font-medium text-teal-700">Primary</span>
                                </>
                              )}
                            </div>
                            <p className="mt-0.5 text-xs font-mono text-slate-500 truncate max-w-2xl">
                              {headers.join(', ')}
                            </p>
                          </div>
                        </div>

                        <div className="flex flex-wrap items-center gap-3 pl-7 lg:pl-0 shrink-0 text-xs">
                          <label className="flex items-center gap-1.5 text-slate-600 whitespace-nowrap">
                            <span>Header row</span>
                            <select
                              value={sheet.headerRowIndex}
                              onChange={(e) => {
                                const newIndex = Number(e.target.value);
                                const nextHeaders = extractSheetHeaders({
                                  ...sheet,
                                  headerRowIndex: newIndex,
                                });
                                onUpdateSheet(sheet.id, {
                                  headerRowIndex: newIndex,
                                  joinKey: nextHeaders[0] ?? '',
                                });
                              }}
                              className="rounded-md border border-slate-200 bg-white px-2 py-1 text-xs text-slate-900 tabular-nums"
                            >
                              {Array.from({ length: maxHeaderRowOptions }, (_, idx) => (
                                <option key={idx} value={idx}>
                                  Row {idx + 1}
                                </option>
                              ))}
                            </select>
                          </label>

                          {isSecondaryInJoin && (
                            <>
                              <label className="flex items-center gap-1.5 text-slate-600 whitespace-nowrap">
                                <span>Join on</span>
                                <select
                                  value={sheet.joinKey || headers[0] || ''}
                                  onChange={(e) =>
                                    onUpdateSheet(sheet.id, { joinKey: e.target.value })
                                  }
                                  className="rounded-md border border-slate-200 bg-white px-2 py-1 text-xs font-mono text-slate-900"
                                >
                                  {headers.map((header) => (
                                    <option key={header} value={header}>
                                      {header}
                                    </option>
                                  ))}
                                </select>
                              </label>

                              {combineConfig.mode === 'link' && (
                                <label className="flex items-center gap-1.5 text-slate-600 whitespace-nowrap">
                                  <span>Type</span>
                                  <select
                                    value={sheet.relationType}
                                    onChange={(e) =>
                                      onUpdateSheet(sheet.id, {
                                        relationType: e.target.value as 'lookup' | 'list',
                                      })
                                    }
                                    className="rounded-md border border-slate-200 bg-white px-2 py-1 text-xs text-slate-900"
                                  >
                                    <option value="lookup">1:1 columns</option>
                                    <option value="list">1:many table</option>
                                  </select>
                                </label>
                              )}

                              {combineConfig.mode === 'link' && sheet.relationType === 'list' ? (
                                <label className="flex items-center gap-1.5 text-slate-600 whitespace-nowrap">
                                  <span>Loop name</span>
                                  <input
                                    type="text"
                                    value={sheet.tableAlias}
                                    onChange={(e) =>
                                      onUpdateSheet(sheet.id, { tableAlias: e.target.value })
                                    }
                                    placeholder={sheet.sheetName}
                                    className="w-28 rounded-md border border-slate-200 bg-white px-2 py-1 text-xs font-mono text-slate-900"
                                  />
                                </label>
                              ) : (
                                <label className="flex items-center gap-1.5 text-slate-600 whitespace-nowrap">
                                  <span>Prefix</span>
                                  <input
                                    type="text"
                                    value={sheet.columnPrefix}
                                    onChange={(e) =>
                                      onUpdateSheet(sheet.id, { columnPrefix: e.target.value })
                                    }
                                    placeholder="Optional"
                                    className="w-24 rounded-md border border-slate-200 bg-white px-2 py-1 text-xs text-slate-900"
                                  />
                                </label>
                              )}
                            </>
                          )}
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            ))}
          </div>
        )}
      </div>

      {/* Combined Dataset Preview */}
      <div className="space-y-3">
        <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
          <div className="flex items-center gap-2 text-sm">
            <h2 className="font-display font-semibold text-slate-900">
              Combined Data Preview
            </h2>
            <span className="text-slate-300" aria-hidden="true">·</span>
            <span className="text-xs text-slate-500 tabular-nums">
              {filteredRows.length} rows · {dataset.columns.length} columns
            </span>
          </div>

          <div className="relative w-full sm:w-64">
            <Search className="pointer-events-none absolute left-3 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Filter rows..."
              className="w-full rounded-lg border border-slate-200 bg-white py-1.5 pl-8 pr-3 text-xs text-slate-900 placeholder:text-slate-400"
            />
          </div>
        </div>

        <div className="rounded-xl border border-slate-200 bg-white overflow-hidden">
          {dataset.columns.length === 0 ? (
            <div className="px-6 py-10 text-center text-xs text-slate-500">
              Enable at least one sheet above to see the combined rows.
            </div>
          ) : (
            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-left text-xs">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                    <th className="py-2.5 pl-4 pr-3 font-medium whitespace-nowrap w-10">#</th>
                    {groupConfig.mode !== 'none' && (
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap text-teal-800">
                        Group
                      </th>
                    )}
                    {dataset.columns.map((col) => (
                      <th key={col} className="py-2.5 px-3 font-mono font-medium whitespace-nowrap text-slate-700">
                        {col}
                      </th>
                    ))}
                    <th className="py-2.5 pl-3 pr-4 font-medium whitespace-nowrap text-slate-500">
                      Source
                    </th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 tabular-nums">
                  {filteredRows.slice(0, 100).map(({ row, meta, groupLabel, idx }) => (
                    <tr key={idx} className="hover:bg-slate-50/70 transition-colors">
                      <td className="py-2.5 pl-4 pr-3 text-slate-400 font-mono">
                        {idx + 1}
                      </td>
                      {groupConfig.mode !== 'none' && (
                        <td className="py-2.5 px-3 text-teal-800 font-medium whitespace-nowrap">
                          {groupLabel}
                        </td>
                      )}
                      {dataset.columns.map((col) => (
                        <td
                          key={col}
                          className="py-2.5 px-3 text-slate-800 whitespace-nowrap max-w-[260px] truncate"
                          title={row[col] ?? ''}
                        >
                          {row[col] || <span className="text-slate-300">—</span>}
                        </td>
                      ))}
                      <td className="py-2.5 pl-3 pr-4 text-slate-500 whitespace-nowrap">
                        {meta.sheetName}
                      </td>
                    </tr>
                  ))}
                  {filteredRows.length === 0 && (
                    <tr>
                      <td
                        colSpan={dataset.columns.length + (groupConfig.mode !== 'none' ? 3 : 2)}
                        className="py-8 text-center text-slate-500"
                      >
                        No rows match “{searchQuery}”.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          )}
          {filteredRows.length > 100 && (
            <div className="border-t border-slate-100 bg-slate-50/50 px-4 py-2 text-xs text-slate-500 tabular-nums">
              Showing first 100 of {filteredRows.length} combined rows. All rows are included in the merge and Excel export.
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
