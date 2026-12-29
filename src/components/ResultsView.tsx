import { useMemo, useState } from 'react';
import {
  Download,
  FileSpreadsheet,
  FileText,
  Printer,
  Search,
  X,
} from 'lucide-react';
import type { ExportOptions, MergedRowResult, TextDirection } from '../types/merge';
import {
  downloadMarkdownFile,
  exportResultsToCsv,
  exportResultsToExcel,
} from '../utils/excelEngine';

interface ResultsViewProps {
  results: MergedRowResult[];
  originalColumns: string[];
  totalSourceRows: number;
  template: string;
  textDir: TextDirection;
  exportOptions: ExportOptions;
  onUpdateExportOptions: (patch: Partial<ExportOptions>) => void;
}

export function ResultsView({
  results,
  originalColumns,
  totalSourceRows,
  template,
  textDir,
  exportOptions,
  onUpdateExportOptions,
}: ResultsViewProps) {
  const [searchQuery, setSearchQuery] = useState('');
  const [filterMode, setFilterMode] = useState<'all' | 'complete' | 'missing'>('all');
  const [selectedIndex, setSelectedIndex] = useState<number | null>(
    results.length > 0 ? 0 : null,
  );

  const hasGroupedDocs = results.some((r) => r.rowCount > 1);
  const missingCount = useMemo(
    () => results.filter((r) => r.missingFields.length > 0).length,
    [results],
  );
  const completeCount = results.length - missingCount;

  const filteredResults = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return results.filter((res) => {
      if (filterMode === 'complete' && res.missingFields.length > 0) return false;
      if (filterMode === 'missing' && res.missingFields.length === 0) return false;
      if (!q) return true;
      return (
        res.label.toLowerCase().includes(q) ||
        res.plainText.toLowerCase().includes(q) ||
        res.sourceFile.toLowerCase().includes(q) ||
        res.sourceSheet.toLowerCase().includes(q) ||
        Object.values(res.row).some((v) => v.toLowerCase().includes(q))
      );
    });
  }, [results, searchQuery, filterMode]);

  const previewColumns = hasGroupedDocs ? [] : originalColumns.slice(0, 3);
  const selectedResult =
    selectedIndex !== null
      ? results.find((r) => r.index === selectedIndex) ?? null
      : null;

  function handleExportAllMarkdown() {
    const combined = filteredResults
      .map(
        (res) =>
          `<!-- Document ${res.index + 1} · ${res.label} (${res.rowRangeLabel}) -->\n\n${res.markdown}`,
      )
      .join('\n\n---\n\n');
    downloadMarkdownFile(
      combined,
      `${exportOptions.fileName || 'mergemark-export'}-all.md`,
    );
  }

  return (
    <div className="mx-auto w-full max-w-[1360px] px-6 py-8 space-y-6">
      <div className="no-print space-y-6">
        {/* Header */}
        <div className="flex flex-col gap-4 md:flex-row md:items-end md:justify-between">
          <div className="space-y-1">
            <h1 className="font-display text-2xl font-bold tracking-tight text-slate-900">
              Merged Output & Export
            </h1>
            <p className="text-xs text-slate-500 tabular-nums">
              {results.length} {results.length === 1 ? 'document' : 'documents'} from {totalSourceRows} rows
              <span className="mx-2 text-slate-300" aria-hidden="true">·</span>
              {completeCount} complete
              <span className="mx-2 text-slate-300" aria-hidden="true">·</span>
              {missingCount} with unmatched fields
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={handleExportAllMarkdown}
              disabled={filteredResults.length === 0}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
            >
              <FileText className="h-3.5 w-3.5" />
              All .md
            </button>
            <button
              type="button"
              onClick={() => window.print()}
              disabled={filteredResults.length === 0}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
            >
              <Printer className="h-3.5 w-3.5" />
              Print All
            </button>
            <button
              type="button"
              onClick={() =>
                exportResultsToCsv(filteredResults, originalColumns, exportOptions)
              }
              disabled={filteredResults.length === 0}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
            >
              <Download className="h-3.5 w-3.5" />
              Export CSV
            </button>
            <button
              type="button"
              onClick={() =>
                exportResultsToExcel(
                  filteredResults,
                  originalColumns,
                  template,
                  exportOptions,
                )
              }
              disabled={filteredResults.length === 0}
              className="inline-flex items-center gap-1.5 rounded-lg bg-teal-700 px-4 py-2 text-xs font-medium text-white hover:bg-teal-800 disabled:opacity-50 whitespace-nowrap"
            >
              <FileSpreadsheet className="h-3.5 w-3.5" />
              Export Excel (.xlsx)
            </button>
          </div>
        </div>

        {/* Excel Export Settings Strip */}
        <div className="rounded-xl border border-slate-200 bg-white px-5 py-4 space-y-3">
          <div className="flex flex-wrap items-center gap-x-6 gap-y-3 text-xs text-slate-700">
            <label className="flex items-center gap-2 whitespace-nowrap">
              <span className="font-medium text-slate-600">File name</span>
              <input
                type="text"
                value={exportOptions.fileName}
                onChange={(e) =>
                  onUpdateExportOptions({ fileName: e.target.value })
                }
                placeholder="mergemark-export"
                className="w-44 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-xs text-slate-900"
              />
            </label>

            <label className="flex items-center gap-1.5 cursor-pointer whitespace-nowrap">
              <input
                type="checkbox"
                checked={exportOptions.includeOriginalColumns}
                onChange={(e) =>
                  onUpdateExportOptions({ includeOriginalColumns: e.target.checked })
                }
                className="h-3.5 w-3.5 accent-teal-700 rounded"
              />
              <span>Original Excel columns</span>
            </label>

            <label className="flex items-center gap-1.5 cursor-pointer whitespace-nowrap">
              <input
                type="checkbox"
                checked={exportOptions.includeMarkdown}
                onChange={(e) =>
                  onUpdateExportOptions({ includeMarkdown: e.target.checked })
                }
                className="h-3.5 w-3.5 accent-teal-700 rounded"
              />
              <span>Merged Markdown</span>
            </label>

            <label className="flex items-center gap-1.5 cursor-pointer whitespace-nowrap">
              <input
                type="checkbox"
                checked={exportOptions.includePlainText}
                onChange={(e) =>
                  onUpdateExportOptions({ includePlainText: e.target.checked })
                }
                className="h-3.5 w-3.5 accent-teal-700 rounded"
              />
              <span>Plain text</span>
            </label>

            <label className="flex items-center gap-1.5 cursor-pointer whitespace-nowrap">
              <input
                type="checkbox"
                checked={exportOptions.includeHtml}
                onChange={(e) =>
                  onUpdateExportOptions({ includeHtml: e.target.checked })
                }
                className="h-3.5 w-3.5 accent-teal-700 rounded"
              />
              <span>HTML</span>
            </label>

            <label className="flex items-center gap-1.5 cursor-pointer whitespace-nowrap">
              <input
                type="checkbox"
                checked={exportOptions.includeSourceColumns}
                onChange={(e) =>
                  onUpdateExportOptions({ includeSourceColumns: e.target.checked })
                }
                className="h-3.5 w-3.5 accent-teal-700 rounded"
              />
              <span>Source file & sheet</span>
            </label>

            <label className="flex items-center gap-1.5 cursor-pointer whitespace-nowrap">
              <input
                type="checkbox"
                checked={exportOptions.includeTemplateSheet}
                onChange={(e) =>
                  onUpdateExportOptions({ includeTemplateSheet: e.target.checked })
                }
                className="h-3.5 w-3.5 accent-teal-700 rounded"
              />
              <span>Template sheet</span>
            </label>
          </div>
        </div>

        {/* Filter & Search Bar */}
        <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
          <div className="flex items-center gap-1 rounded-lg bg-slate-200/70 p-1 w-fit">
            <button
              type="button"
              onClick={() => setFilterMode('all')}
              className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap tabular-nums ${
                filterMode === 'all'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              All ({results.length})
            </button>
            <button
              type="button"
              onClick={() => setFilterMode('complete')}
              className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap tabular-nums ${
                filterMode === 'complete'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Complete ({completeCount})
            </button>
            <button
              type="button"
              onClick={() => setFilterMode('missing')}
              className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap tabular-nums ${
                filterMode === 'missing'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Missing ({missingCount})
            </button>
          </div>

          <div className="relative w-full sm:w-72">
            <Search className="pointer-events-none absolute left-3 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Search merged output..."
              className="w-full rounded-lg border border-slate-200 bg-white py-1.5 pl-8 pr-3 text-xs text-slate-900 placeholder:text-slate-400"
            />
          </div>
        </div>

        {/* Table + Optional Side Inspector */}
        <div className={`grid gap-6 ${selectedResult ? 'lg:grid-cols-[1fr_440px]' : ''}`}>
          <div className="rounded-xl border border-slate-200 bg-white overflow-hidden">
            {filteredResults.length === 0 ? (
              <div className="px-6 py-12 text-center text-xs text-slate-500">
                {results.length === 0
                  ? 'No records available. Upload or enable a sheet in Sources.'
                  : 'No records match the current filter.'}
              </div>
            ) : (
              <div className="overflow-x-auto">
                <table className="w-full border-collapse text-left text-xs">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                      <th className="py-2.5 pl-4 pr-3 font-medium w-10">#</th>
                      {hasGroupedDocs && (
                        <>
                          <th className="py-2.5 px-3 font-medium whitespace-nowrap text-slate-700">
                            Group
                          </th>
                          <th className="py-2.5 px-3 font-medium whitespace-nowrap text-slate-700">
                            Rows
                          </th>
                        </>
                      )}
                      {previewColumns.map((col) => (
                        <th key={col} className="py-2.5 px-3 font-mono font-medium whitespace-nowrap text-slate-700">
                          {col}
                        </th>
                      ))}
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Merged Preview</th>
                      <th className="py-2.5 px-3 font-medium whitespace-nowrap">Source</th>
                      <th className="py-2.5 pl-3 pr-4 font-medium whitespace-nowrap">Status</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 tabular-nums">
                    {filteredResults.map((res) => {
                      const isSelected = selectedResult?.index === res.index;
                      return (
                        <tr
                          key={res.index}
                          onClick={() => setSelectedIndex(res.index)}
                          className={`cursor-pointer transition-colors ${
                            isSelected ? 'bg-teal-50/70' : 'hover:bg-slate-50/80'
                          }`}
                        >
                          <td className="py-2.5 pl-4 pr-3 font-mono text-slate-400">
                            {res.index + 1}
                          </td>
                          {hasGroupedDocs && (
                            <>
                              <td className="py-2.5 px-3 font-medium text-slate-900 whitespace-nowrap">
                                {res.label}
                              </td>
                              <td className="py-2.5 px-3 text-slate-600 whitespace-nowrap">
                                {res.rowRangeLabel} ({res.rowCount})
                              </td>
                            </>
                          )}
                          {previewColumns.map((col) => (
                            <td
                              key={col}
                              className="py-2.5 px-3 text-slate-800 whitespace-nowrap max-w-[160px] truncate"
                            >
                              {res.row[col] || <span className="text-slate-300">—</span>}
                            </td>
                          ))}
                          <td
                            dir={textDir}
                            className="py-2.5 px-3 text-slate-600 max-w-[260px] truncate"
                          >
                            {res.plainText.replace(/\s+/g, ' ').slice(0, 80)}
                          </td>
                          <td className="py-2.5 px-3 text-slate-500 whitespace-nowrap">
                            {res.sourceSheet}
                          </td>
                          <td className="py-2.5 pl-3 pr-4 whitespace-nowrap font-medium">
                            {res.missingFields.length === 0 ? (
                              <span className="text-teal-700">Complete</span>
                            ) : (
                              <span className="text-red-700">
                                {res.missingFields.length} missing
                              </span>
                            )}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            )}
          </div>

          {selectedResult && (
            <aside className="rounded-xl border border-slate-200 bg-white flex flex-col overflow-hidden max-h-[640px] lg:sticky lg:top-20">
              <div className="flex items-center justify-between gap-2 border-b border-slate-200 bg-slate-50/70 px-4 py-3">
                <div className="min-w-0">
                  <h2 className="text-xs font-semibold text-slate-900 truncate">
                    {selectedResult.label}
                  </h2>
                  <p className="text-[11px] text-slate-500 truncate">
                    {selectedResult.rowRangeLabel} · {selectedResult.sourceFile}
                  </p>
                </div>
                <div className="flex items-center gap-1 shrink-0">
                  <button
                    type="button"
                    onClick={() =>
                      downloadMarkdownFile(
                        selectedResult.markdown,
                        `document-${selectedResult.index + 1}.md`,
                      )
                    }
                    className="rounded-md px-2 py-1 text-xs font-medium text-slate-600 hover:bg-slate-200/70 hover:text-slate-900"
                  >
                    .md
                  </button>
                  <button
                    type="button"
                    onClick={() => setSelectedIndex(null)}
                    aria-label="Close record preview"
                    className="rounded-md p-1 text-slate-500 hover:bg-slate-200/70 hover:text-slate-900"
                  >
                    <X className="h-3.5 w-3.5" />
                  </button>
                </div>
              </div>

              <div className="flex-1 overflow-y-auto p-5" dir={textDir}>
                <article
                  className="md-preview text-sm"
                  dangerouslySetInnerHTML={{ __html: selectedResult.highlightedHtml }}
                />
              </div>
            </aside>
          )}
        </div>
      </div>

      {/* Hidden Print-All Container */}
      <div className="hidden print-only" dir={textDir}>
        {filteredResults.map((res, idx) => (
          <div
            key={res.index}
            className={idx < filteredResults.length - 1 ? 'print-page-break py-4' : 'py-4'}
          >
            <article
              className="md-preview"
              dangerouslySetInnerHTML={{ __html: res.html }}
            />
          </div>
        ))}
      </div>
    </div>
  );
}
