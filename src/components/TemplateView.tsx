import { useEffect, useMemo, useRef, useState } from 'react';
import {
  Check,
  ChevronLeft,
  ChevronRight,
  Copy,
  Download,
  Plus,
  Printer,
  Upload,
} from 'lucide-react';
import type {
  FieldMappings,
  GroupConfig,
  LinkedTableInfo,
  MergedRowResult,
  StarterTemplate,
  TemplateToken,
  TextDirection,
} from '../types/merge';
import { convertDocxToMarkdown } from '../utils/docxImport';
import { downloadMarkdownFile } from '../utils/excelEngine';
import { resolveFieldColumn } from '../utils/markdownMerge';

interface TemplateViewProps {
  template: string;
  columns: string[];
  allRows: Record<string, string>[];
  linkedTableSchemas: LinkedTableInfo[];
  results: MergedRowResult[];
  tokens: TemplateToken[];
  mappings: FieldMappings;
  groupConfig: GroupConfig;
  textDir: TextDirection;
  starterTemplates: StarterTemplate[];
  onTemplateChange: (value: string) => void;
  onUpdateMapping: (tokenName: string, columnName: string) => void;
  onTextDirChange: (dir: TextDirection) => void;
  onOpenResults: () => void;
}

type InsertTab = 'field' | 'condition' | 'row' | 'linked';

export function TemplateView({
  template,
  columns,
  allRows,
  linkedTableSchemas,
  results,
  tokens,
  mappings,
  groupConfig,
  textDir,
  starterTemplates,
  onTemplateChange,
  onUpdateMapping,
  onTextDirChange,
  onOpenResults,
}: TemplateViewProps) {
  const editorRef = useRef<HTMLTextAreaElement | null>(null);
  const templateInputRef = useRef<HTMLInputElement | null>(null);
  const [previewIndex, setPreviewIndex] = useState(0);
  const [previewMode, setPreviewMode] = useState<'rendered' | 'markdown'>('rendered');
  const [highlightFields, setHighlightFields] = useState(true);
  const [copied, setCopied] = useState(false);
  const [isDraggingTemplate, setIsDraggingTemplate] = useState(false);
  const [importNotice, setImportNotice] = useState<{ kind: 'ok' | 'error'; text: string } | null>(null);

  // Interactive insert helper state
  const [insertTab, setInsertTab] = useState<InsertTab>('field');
  const [condTargetCol, setCondTargetCol] = useState<string>('');
  const [condWhereCol, setCondWhereCol] = useState<string>('');
  const [condWhereVal, setCondWhereVal] = useState<string>('');
  const [condFallback, setCondFallback] = useState<string>('');
  const [pickRowNumber, setPickRowNumber] = useState<number>(1);
  const [pickRowCol, setPickRowCol] = useState<string>('');
  const [selectedLinkedAlias, setSelectedLinkedAlias] = useState<string>('');
  const [linkedRowNum, setLinkedRowNum] = useState<number>(1);
  const [linkedCol, setLinkedCol] = useState<string>('');

  const activeLinkedSchema = useMemo(
    () =>
      linkedTableSchemas.find((s) => s.alias === selectedLinkedAlias) ??
      linkedTableSchemas[0] ??
      null,
    [linkedTableSchemas, selectedLinkedAlias],
  );

  useEffect(() => {
    if (insertTab === 'linked' && linkedTableSchemas.length === 0) {
      setInsertTab('field');
    }
  }, [insertTab, linkedTableSchemas.length]);

  useEffect(() => {
    if (!activeLinkedSchema) return;
    if (selectedLinkedAlias !== activeLinkedSchema.alias) {
      setSelectedLinkedAlias(activeLinkedSchema.alias);
    }
    if (!activeLinkedSchema.columns.includes(linkedCol)) {
      const nonKeyCol =
        activeLinkedSchema.columns.find((c) => c !== activeLinkedSchema.joinKey) ??
        activeLinkedSchema.columns[0] ??
        '';
      setLinkedCol(nonKeyCol);
    }
  }, [activeLinkedSchema, selectedLinkedAlias, linkedCol]);

  // Keep picker defaults synced when columns change (e.g. uploading new Excel or loading AR demo)
  useEffect(() => {
    if (columns.length === 0) return;
    if (!columns.includes(condTargetCol)) {
      const preferredTarget =
        columns.find((c) => /name|الاسم|full/i.test(c)) ?? columns[0];
      setCondTargetCol(preferredTarget);
    }
    if (!columns.includes(condWhereCol)) {
      const preferredWhere =
        columns.find((c) => /role|صفة|الصفة|status|type/i.test(c)) ??
        columns[1] ??
        columns[0];
      setCondWhereCol(preferredWhere);
    }
    if (!columns.includes(pickRowCol)) {
      setPickRowCol(columns[0]);
    }
  }, [columns, condTargetCol, condWhereCol, pickRowCol]);

  const uniqueWhereValues = useMemo(() => {
    if (!condWhereCol || !columns.includes(condWhereCol)) return [];
    const seen = new Set<string>();
    const values: string[] = [];
    for (const row of allRows) {
      const val = (row[condWhereCol] ?? '').trim();
      if (val !== '' && !seen.has(val)) {
        seen.add(val);
        values.push(val);
      }
      if (values.length >= 60) break;
    }
    return values;
  }, [allRows, condWhereCol, columns]);

  useEffect(() => {
    if (uniqueWhereValues.length > 0 && !uniqueWhereValues.includes(condWhereVal)) {
      setCondWhereVal(uniqueWhereValues[0]);
    } else if (uniqueWhereValues.length === 0) {
      setCondWhereVal('');
    }
  }, [uniqueWhereValues, condWhereVal]);

  const maxRowsInGroup = useMemo(() => {
    if (results.length === 0) return 5;
    return Math.max(1, ...results.map((r) => r.rowCount));
  }, [results]);

  const safeIndex = results.length > 0 ? Math.min(previewIndex, results.length - 1) : 0;
  const activeResult = results[safeIndex] ?? null;

  // Only flag truly unmapped column names in the warning banner
  const unmatchedTokens = useMemo(() => {
    const seen = new Set<string>();
    const missing: TemplateToken[] = [];
    for (const token of tokens) {
      const columnToCheck =
        token.kind === 'conditional' ? token.whereColumn ?? token.name : token.name;
      const targetMissing =
        resolveFieldColumn(token.name, columns, mappings) === null;
      const whereMissing =
        token.kind === 'conditional' &&
        resolveFieldColumn(columnToCheck, columns, mappings) === null;

      if ((targetMissing || whereMissing) && !seen.has(token.name)) {
        seen.add(token.name);
        missing.push(token);
      }
    }
    return missing;
  }, [tokens, columns, mappings]);

  function insertAtCursor(snippet: string) {
    const textarea = editorRef.current;
    if (!textarea) {
      onTemplateChange(`${template}${snippet}`);
      return;
    }
    const start = textarea.selectionStart ?? template.length;
    const end = textarea.selectionEnd ?? template.length;
    const next = template.slice(0, start) + snippet + template.slice(end);
    onTemplateChange(next);
    requestAnimationFrame(() => {
      textarea.focus();
      const pos = start + snippet.length;
      textarea.setSelectionRange(pos, pos);
    });
  }

  function handleInsertCondition() {
    if (!condTargetCol || !condWhereCol || !condWhereVal) return;
    const fb = condFallback.trim();
    const snippet = fb
      ? `{{${condTargetCol} | where ${condWhereCol}="${condWhereVal}" | ${fb}}}`
      : `{{${condTargetCol} | where ${condWhereCol}="${condWhereVal}"}}`;
    insertAtCursor(snippet);
  }

  function handleInsertRowIndex() {
    if (!pickRowCol) return;
    const snippet = `{{row[${pickRowNumber}].${pickRowCol}}}`;
    insertAtCursor(snippet);
  }

  function handleInsertLoopBlock() {
    const col1 = columns[0] ?? 'Column1';
    const col2 = columns[1] ?? col1;
    const snippet = `\n{{#rows}}\n- **{{${col1}}}**: {{${col2}}}\n{{/rows}}\n`;
    insertAtCursor(snippet);
  }

  function handleInsertLinkedTable() {
    if (!activeLinkedSchema) return;
    const cols = activeLinkedSchema.columns.filter(
      (c) => c !== activeLinkedSchema.joinKey,
    );
    const displayCols = cols.length > 0 ? cols : activeLinkedSchema.columns;
    const header = `| ${displayCols.join(' | ')} |`;
    const divider = `| ${displayCols.map(() => '---').join(' | ')} |`;
    const rowLine = `| ${displayCols.map((c) => `{{${c}}}`).join(' | ')} |`;
    insertAtCursor(
      `\n${header}\n${divider}\n{{#${activeLinkedSchema.alias}}}\n${rowLine}\n{{/${activeLinkedSchema.alias}}}\n`,
    );
  }

  function handleInsertLinkedCell() {
    if (!activeLinkedSchema || !linkedCol) return;
    insertAtCursor(`{{${activeLinkedSchema.alias}[${linkedRowNum}].${linkedCol}}}`);
  }

  async function handleImportTemplateFile(file: File) {
    const isDocx = /\.docx$/i.test(file.name);
    const isText = /\.(md|markdown|txt)$/i.test(file.name);

    if (!isDocx && !isText) {
      setImportNotice({
        kind: 'error',
        text: 'Please choose a .docx, .md, .markdown, or .txt file.',
      });
      return;
    }

    try {
      let content = '';
      if (isDocx) {
        setImportNotice({
          kind: 'ok',
          text: `Converting ${file.name} to Markdown...`,
        });
        const converted = await convertDocxToMarkdown(file);
        content = converted.markdown;
      } else {
        content = await file.text();
      }

      if (!content.trim()) {
        setImportNotice({
          kind: 'error',
          text: 'The selected file appears to be empty.',
        });
        return;
      }

      onTemplateChange(content);
      if (/[\u0600-\u06FF]/.test(content)) {
        onTextDirChange('rtl');
      }
      setImportNotice({
        kind: 'ok',
        text: isDocx
          ? `Converted ${file.name} to Markdown. Exact Word styling/borders are simplified.`
          : `Imported ${file.name}`,
      });
      setTimeout(() => setImportNotice(null), 4000);
    } catch (err) {
      setImportNotice({
        kind: 'error',
        text:
          err instanceof Error
            ? `Could not import ${file.name}: ${err.message}`
            : 'Could not read the selected template file.',
      });
    }
  }

  async function handleCopy() {
    if (!activeResult) return;
    try {
      await navigator.clipboard.writeText(activeResult.markdown);
      setCopied(true);
      setTimeout(() => setCopied(false), 1600);
    } catch {
      // Clipboard unavailable in restricted context
    }
  }

  return (
    <div className="mx-auto w-full max-w-[1360px] px-6 py-8 space-y-6">
      <div className="no-print space-y-6">
        {/* Header Row */}
        <div className="flex flex-col gap-4 md:flex-row md:items-end md:justify-between">
          <div className="space-y-1">
            <h1 className="font-display text-2xl font-bold tracking-tight text-slate-900">
              Markdown Template
            </h1>
            <p className="text-sm text-slate-600 max-w-2xl">
              Insert fields directly, pick a cell by condition (<code className="font-mono text-xs bg-slate-200/70 px-1.5 py-0.5 rounded">{'{{Col | where Role="Value"}}'}</code>), by row number (<code className="font-mono text-xs bg-slate-200/70 px-1.5 py-0.5 rounded">{'{{row[1].Col}}'}</code>), or repeat rows with <code className="font-mono text-xs bg-slate-200/70 px-1.5 py-0.5 rounded">{'{{#rows}}'}</code>.
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <input
              ref={templateInputRef}
              type="file"
              accept=".docx,.md,.markdown,.txt"
              className="hidden"
              onChange={(e) => {
                const file = e.target.files?.[0];
                if (file) {
                  void handleImportTemplateFile(file);
                }
                e.target.value = '';
              }}
            />
            <button
              type="button"
              onClick={() => templateInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
            >
              <Upload className="h-3.5 w-3.5" />
              Import .docx / .md
            </button>
            <button
              type="button"
              onClick={() => downloadMarkdownFile(template, 'mergemark-template.md')}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
            >
              <Download className="h-3.5 w-3.5" />
              Save .md
            </button>
            <select
              aria-label="Load starter template"
              defaultValue=""
              onChange={(e) => {
                const found = starterTemplates.find((t) => t.id === e.target.value);
                if (found) {
                  onTemplateChange(found.content);
                  if (found.dir) onTextDirChange(found.dir);
                }
                e.target.value = '';
              }}
              className="rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-700"
            >
              <option value="" disabled>
                Starter templates...
              </option>
              {starterTemplates.map((tpl) => (
                <option key={tpl.id} value={tpl.id}>
                  {tpl.name}
                </option>
              ))}
            </select>

            <button
              type="button"
              onClick={onOpenResults}
              className="inline-flex items-center gap-2 rounded-lg bg-teal-700 px-4 py-2 text-xs font-medium text-white hover:bg-teal-800 transition-colors whitespace-nowrap shrink-0"
            >
              Review All Results
            </button>
          </div>
        </div>

        {importNotice && (
          <p
            className={`text-xs font-medium ${
              importNotice.kind === 'error' ? 'text-red-700' : 'text-teal-700'
            }`}
          >
            {importNotice.text}
          </p>
        )}

        {/* Field Mapping Panel for Unmatched Tokens */}
        {unmatchedTokens.length > 0 && columns.length > 0 && (
          <div className="rounded-xl border border-amber-200 bg-amber-50/60 px-5 py-4 space-y-3">
            <p className="text-xs font-medium text-amber-900">
              {unmatchedTokens.length} template {unmatchedTokens.length === 1 ? 'field does' : 'fields do'} not match an Excel column yet. Map {unmatchedTokens.length === 1 ? 'it' : 'them'} or keep fallback text.
            </p>
            <div className="grid gap-2.5 sm:grid-cols-2 lg:grid-cols-3">
              {unmatchedTokens.map((token) => (
                <label
                  key={token.raw}
                  className="flex items-center justify-between gap-2 rounded-lg border border-amber-200/80 bg-white px-3 py-2 text-xs"
                >
                  <span className="font-mono text-slate-800 truncate" title={token.name}>
                    {`{{${token.name}}}`}
                  </span>
                  <select
                    value={mappings[token.name] ?? ''}
                    onChange={(e) => onUpdateMapping(token.name, e.target.value)}
                    className="rounded border border-slate-200 bg-white px-2 py-1 text-xs text-slate-800 max-w-[140px]"
                  >
                    <option value="">
                      {token.fallback !== null ? `Use "${token.fallback}"` : 'Unmapped'}
                    </option>
                    {columns.map((col) => (
                      <option key={col} value={col}>
                        {col}
                      </option>
                    ))}
                  </select>
                </label>
              ))}
            </div>
          </div>
        )}

        {/* Split Editor & Preview */}
        <div className="grid gap-6 lg:grid-cols-2 items-stretch">
          {/* Left: Markdown Editor */}
          <section className="flex flex-col rounded-xl border border-slate-200 bg-white overflow-hidden min-h-[600px]">
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-slate-50/70 px-4 py-2.5">
              <div className="flex items-center gap-2 text-xs">
                <span className="font-display font-semibold text-slate-900">Editor</span>
                <span className="text-slate-300" aria-hidden="true">·</span>
                <span className="text-slate-500 tabular-nums">
                  {tokens.length} {tokens.length === 1 ? 'field' : 'fields'}
                  {groupConfig.mode === 'chunk' && ` · ${groupConfig.chunkSize} rows/doc`}
                  {groupConfig.mode === 'column' && ` · Grouped`}
                </span>
              </div>

              <div className="flex items-center gap-1">
                <button
                  type="button"
                  onClick={() => insertAtCursor('## Section Title\n')}
                  className="rounded px-2 py-1 text-xs font-medium text-slate-600 hover:bg-slate-200/70 hover:text-slate-900"
                >
                  Heading
                </button>
                <button
                  type="button"
                  onClick={() => insertAtCursor('**bold text**')}
                  className="rounded px-2 py-1 text-xs font-medium text-slate-600 hover:bg-slate-200/70 hover:text-slate-900"
                >
                  Bold
                </button>
                <button
                  type="button"
                  onClick={() =>
                    insertAtCursor('\n| Label | Value |\n| --- | --- |\n| Field | Value |\n')
                  }
                  className="rounded px-2 py-1 text-xs font-medium text-slate-600 hover:bg-slate-200/70 hover:text-slate-900"
                >
                  Table
                </button>
              </div>
            </div>

            {/* Interactive Insert Helper (Field / By Condition / By Row #) */}
            <div className="border-b border-slate-100 bg-white px-4 py-3 space-y-2.5">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-1 rounded-md bg-slate-100 p-0.5">
                  <button
                    type="button"
                    onClick={() => setInsertTab('field')}
                    className={`rounded px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap ${
                      insertTab === 'field'
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Field
                  </button>
                  <button
                    type="button"
                    onClick={() => setInsertTab('condition')}
                    className={`rounded px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap ${
                      insertTab === 'condition'
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    By Condition
                  </button>
                  <button
                    type="button"
                    onClick={() => setInsertTab('row')}
                    className={`rounded px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap ${
                      insertTab === 'row'
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    By Row #
                  </button>
                  {linkedTableSchemas.length > 0 && (
                    <button
                      type="button"
                      onClick={() => setInsertTab('linked')}
                      className={`rounded px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap ${
                        insertTab === 'linked'
                          ? 'bg-white text-slate-900 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      Linked Excel ({linkedTableSchemas.length})
                    </button>
                  )}
                </div>

                <button
                  type="button"
                  onClick={handleInsertLoopBlock}
                  className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2 py-1 text-[11px] font-medium text-slate-700 hover:border-teal-600 hover:text-teal-800 whitespace-nowrap"
                >
                  <Plus className="h-3 w-3" />
                  Row loop
                </button>
              </div>

              {insertTab === 'field' && (
                <div className="flex flex-wrap items-center gap-1.5">
                  {columns.length === 0 ? (
                    <span className="text-xs text-slate-400">No active columns</span>
                  ) : (
                    columns.map((col) => (
                      <button
                        key={col}
                        type="button"
                        onClick={() => insertAtCursor(`{{${col}}}`)}
                        className="rounded-md border border-slate-200 bg-slate-50 px-2 py-1 font-mono text-[11px] text-slate-700 hover:border-teal-600 hover:bg-teal-50 hover:text-teal-800 transition-colors whitespace-nowrap"
                      >
                        {col}
                      </button>
                    ))
                  )}
                  {groupConfig.mode !== 'none' && (
                    <>
                      <span className="mx-1 text-slate-300" aria-hidden="true">|</span>
                      <button
                        type="button"
                        onClick={() => insertAtCursor('{{_group_label}}')}
                        className="rounded-md border border-slate-200 bg-white px-2 py-1 font-mono text-[11px] text-slate-500 hover:border-teal-600 hover:text-teal-800 whitespace-nowrap"
                      >
                        _group_label
                      </button>
                      <button
                        type="button"
                        onClick={() => insertAtCursor('{{_row_count}}')}
                        className="rounded-md border border-slate-200 bg-white px-2 py-1 font-mono text-[11px] text-slate-500 hover:border-teal-600 hover:text-teal-800 whitespace-nowrap"
                      >
                        _row_count
                      </button>
                    </>
                  )}
                </div>
              )}

              {insertTab === 'condition' && (
                <div className="flex flex-wrap items-center gap-2 text-xs">
                  <label className="flex items-center gap-1.5 whitespace-nowrap">
                    <span className="text-slate-500">Get</span>
                    <select
                      value={condTargetCol}
                      onChange={(e) => setCondTargetCol(e.target.value)}
                      className="rounded-md border border-slate-200 bg-white px-2 py-1 text-xs text-slate-900 max-w-[130px]"
                    >
                      {columns.map((col) => (
                        <option key={col} value={col}>
                          {col}
                        </option>
                      ))}
                    </select>
                  </label>

                  <label className="flex items-center gap-1.5 whitespace-nowrap">
                    <span className="text-slate-500">where</span>
                    <select
                      value={condWhereCol}
                      onChange={(e) => setCondWhereCol(e.target.value)}
                      className="rounded-md border border-slate-200 bg-white px-2 py-1 text-xs text-slate-900 max-w-[130px]"
                    >
                      {columns.map((col) => (
                        <option key={col} value={col}>
                          {col}
                        </option>
                      ))}
                    </select>
                  </label>

                  <label className="flex items-center gap-1.5 whitespace-nowrap">
                    <span className="text-slate-500">=</span>
                    {uniqueWhereValues.length > 0 ? (
                      <select
                        value={condWhereVal}
                        onChange={(e) => setCondWhereVal(e.target.value)}
                        className="rounded-md border border-slate-200 bg-white px-2 py-1 text-xs text-slate-900 max-w-[150px]"
                      >
                        {uniqueWhereValues.map((val) => (
                          <option key={val} value={val}>
                            {val}
                          </option>
                        ))}
                      </select>
                    ) : (
                      <input
                        type="text"
                        value={condWhereVal}
                        onChange={(e) => setCondWhereVal(e.target.value)}
                        placeholder="Value"
                        className="w-28 rounded-md border border-slate-200 bg-white px-2 py-1 text-xs text-slate-900"
                      />
                    )}
                  </label>

                  <input
                    type="text"
                    value={condFallback}
                    onChange={(e) => setCondFallback(e.target.value)}
                    placeholder="Fallback (optional)"
                    className="w-32 rounded-md border border-slate-200 bg-white px-2 py-1 text-xs text-slate-900"
                  />

                  <button
                    type="button"
                    onClick={handleInsertCondition}
                    disabled={!condTargetCol || !condWhereCol || !condWhereVal}
                    className="inline-flex items-center gap-1 rounded-md bg-teal-700 px-3 py-1 text-xs font-medium text-white hover:bg-teal-800 disabled:opacity-40 whitespace-nowrap"
                  >
                    Insert
                  </button>
                </div>
              )}

              {insertTab === 'row' && (
                <div className="flex flex-wrap items-center gap-2 text-xs">
                  <label className="flex items-center gap-1.5 whitespace-nowrap">
                    <span className="text-slate-500">Row in group</span>
                    <select
                      value={pickRowNumber}
                      onChange={(e) => setPickRowNumber(Number(e.target.value))}
                      className="rounded-md border border-slate-200 bg-white px-2 py-1 text-xs font-mono text-slate-900 tabular-nums"
                    >
                      {Array.from({ length: Math.min(Math.max(maxRowsInGroup, 5), 25) }, (_, i) => (
                        <option key={i + 1} value={i + 1}>
                          Row {i + 1}
                        </option>
                      ))}
                    </select>
                  </label>

                  <label className="flex items-center gap-1.5 whitespace-nowrap">
                    <span className="text-slate-500">Column</span>
                    <select
                      value={pickRowCol}
                      onChange={(e) => setPickRowCol(e.target.value)}
                      className="rounded-md border border-slate-200 bg-white px-2 py-1 text-xs text-slate-900 max-w-[160px]"
                    >
                      {columns.map((col) => (
                        <option key={col} value={col}>
                          {col}
                        </option>
                      ))}
                    </select>
                  </label>

                  <button
                    type="button"
                    onClick={handleInsertRowIndex}
                    disabled={!pickRowCol}
                    className="inline-flex items-center gap-1 rounded-md bg-teal-700 px-3 py-1 text-xs font-medium text-white hover:bg-teal-800 disabled:opacity-40 whitespace-nowrap"
                  >
                    Insert
                  </button>
                </div>
              )}

              {insertTab === 'linked' && activeLinkedSchema && (
                <div className="flex flex-wrap items-center gap-2 text-xs">
                  <label className="flex items-center gap-1.5 whitespace-nowrap">
                    <span className="text-slate-500">Table</span>
                    <select
                      value={activeLinkedSchema.alias}
                      onChange={(e) => setSelectedLinkedAlias(e.target.value)}
                      className="rounded-md border border-slate-200 bg-white px-2 py-1 text-xs font-mono text-slate-900"
                    >
                      {linkedTableSchemas.map((schema) => (
                        <option key={schema.alias} value={schema.alias}>
                          {schema.alias} ({schema.fileName})
                        </option>
                      ))}
                    </select>
                  </label>

                  <button
                    type="button"
                    onClick={handleInsertLinkedTable}
                    className="inline-flex items-center gap-1 rounded-md bg-teal-700 px-3 py-1 text-xs font-medium text-white hover:bg-teal-800 whitespace-nowrap"
                  >
                    Insert Table Loop
                  </button>

                  <span className="text-slate-300" aria-hidden="true">|</span>

                  <select
                    aria-label="Linked row number"
                    value={linkedRowNum}
                    onChange={(e) => setLinkedRowNum(Number(e.target.value))}
                    className="rounded-md border border-slate-200 bg-white px-2 py-1 text-xs font-mono text-slate-900 tabular-nums"
                  >
                    {[1, 2, 3, 4, 5].map((n) => (
                      <option key={n} value={n}>
                        Row {n}
                      </option>
                    ))}
                  </select>

                  <select
                    aria-label="Linked column"
                    value={linkedCol}
                    onChange={(e) => setLinkedCol(e.target.value)}
                    className="rounded-md border border-slate-200 bg-white px-2 py-1 text-xs text-slate-900 max-w-[140px]"
                  >
                    {activeLinkedSchema.columns.map((c) => (
                      <option key={c} value={c}>
                        {c}
                      </option>
                    ))}
                  </select>

                  <button
                    type="button"
                    onClick={handleInsertLinkedCell}
                    className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1 text-xs font-medium text-slate-800 hover:border-teal-600 hover:text-teal-800 whitespace-nowrap"
                  >
                    Insert Cell
                  </button>
                </div>
              )}
            </div>

            <textarea
              ref={editorRef}
              dir={textDir}
              value={template}
              onChange={(e) => onTemplateChange(e.target.value)}
              onDragOver={(e) => {
                e.preventDefault();
                setIsDraggingTemplate(true);
              }}
              onDragLeave={() => setIsDraggingTemplate(false)}
              onDrop={(e) => {
                e.preventDefault();
                setIsDraggingTemplate(false);
                const file = e.dataTransfer.files?.[0];
                if (file) {
                  void handleImportTemplateFile(file);
                }
              }}
              spellCheck={false}
              placeholder="Write or drop a .docx or .md template file here. Click a field, condition, or row selector above to insert..."
              className={`flex-1 w-full resize-none p-5 font-mono text-[13px] leading-relaxed text-slate-900 placeholder:text-slate-400 focus:outline-none min-h-[420px] transition-colors ${
                isDraggingTemplate ? 'bg-teal-50/70' : 'bg-white'
              }`}
            />
          </section>

          {/* Right: Live Document Preview */}
          <section className="flex flex-col rounded-xl border border-slate-200 bg-white overflow-hidden min-h-[600px]">
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-slate-50/70 px-4 py-2.5">
              {/* Record/Group Navigation */}
              <div className="flex items-center gap-1.5 min-w-0">
                <button
                  type="button"
                  aria-label="Previous document"
                  disabled={safeIndex <= 0}
                  onClick={() => setPreviewIndex((i) => Math.max(0, i - 1))}
                  className="rounded-md border border-slate-200 bg-white p-1.5 text-slate-600 hover:bg-slate-100 disabled:opacity-40 disabled:cursor-not-allowed"
                >
                  <ChevronLeft className="h-3.5 w-3.5" />
                </button>
                <select
                  aria-label="Select document to preview"
                  value={safeIndex}
                  onChange={(e) => setPreviewIndex(Number(e.target.value))}
                  disabled={results.length === 0}
                  className="rounded-md border border-slate-200 bg-white px-2.5 py-1 text-xs text-slate-800 max-w-[190px] truncate"
                >
                  {results.length === 0 ? (
                    <option value={0}>No documents</option>
                  ) : (
                    results.map((res) => (
                      <option key={res.index} value={res.index}>
                        {res.index + 1}. {res.label}
                      </option>
                    ))
                  )}
                </select>
                <button
                  type="button"
                  aria-label="Next document"
                  disabled={safeIndex >= results.length - 1}
                  onClick={() =>
                    setPreviewIndex((i) => Math.min(results.length - 1, i + 1))
                  }
                  className="rounded-md border border-slate-200 bg-white p-1.5 text-slate-600 hover:bg-slate-100 disabled:opacity-40 disabled:cursor-not-allowed"
                >
                  <ChevronRight className="h-3.5 w-3.5" />
                </button>
                <span className="ml-1 text-xs text-slate-500 tabular-nums whitespace-nowrap">
                  {results.length > 0 ? `${safeIndex + 1} / ${results.length}` : '0 / 0'}
                </span>
              </div>

              <div className="flex items-center gap-2 shrink-0">
                {/* Direction toggle (LTR / RTL) */}
                <div className="flex items-center gap-0.5 rounded-md bg-slate-200/70 p-0.5">
                  <button
                    type="button"
                    onClick={() => onTextDirChange('ltr')}
                    className={`rounded px-2 py-1 text-[11px] font-medium transition-colors whitespace-nowrap ${
                      textDir === 'ltr'
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    LTR
                  </button>
                  <button
                    type="button"
                    onClick={() => onTextDirChange('rtl')}
                    className={`rounded px-2 py-1 text-[11px] font-medium transition-colors whitespace-nowrap ${
                      textDir === 'rtl'
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    RTL
                  </button>
                </div>

                {/* Mode Switch */}
                <div className="flex items-center gap-0.5 rounded-md bg-slate-200/70 p-0.5">
                  <button
                    type="button"
                    onClick={() => setPreviewMode('rendered')}
                    className={`rounded px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap ${
                      previewMode === 'rendered'
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Rendered
                  </button>
                  <button
                    type="button"
                    onClick={() => setPreviewMode('markdown')}
                    className={`rounded px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap ${
                      previewMode === 'markdown'
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Markdown
                  </button>
                </div>
              </div>
            </div>

            {/* Subtle Action Bar */}
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-100 px-4 py-2 text-xs text-slate-600">
              <div className="flex items-center gap-3">
                {previewMode === 'rendered' && (
                  <label className="flex items-center gap-1.5 cursor-pointer whitespace-nowrap">
                    <input
                      type="checkbox"
                      checked={highlightFields}
                      onChange={(e) => setHighlightFields(e.target.checked)}
                      className="h-3.5 w-3.5 accent-teal-700 rounded"
                    />
                    <span>Highlight inserted fields</span>
                  </label>
                )}
                {activeResult && (
                  <span className="text-slate-400 truncate max-w-[220px] tabular-nums">
                    {activeResult.rowRangeLabel} · {activeResult.sourceSheet}
                  </span>
                )}
              </div>

              <div className="flex items-center gap-1.5 shrink-0">
                <button
                  type="button"
                  onClick={() => void handleCopy()}
                  disabled={!activeResult}
                  className="inline-flex items-center gap-1 rounded-md px-2 py-1 text-xs font-medium text-slate-600 hover:bg-slate-100 hover:text-slate-900 disabled:opacity-40 whitespace-nowrap"
                >
                  {copied ? <Check className="h-3.5 w-3.5 text-teal-700" /> : <Copy className="h-3.5 w-3.5" />}
                  {copied ? 'Copied' : 'Copy'}
                </button>
                <button
                  type="button"
                  onClick={() =>
                    activeResult &&
                    downloadMarkdownFile(
                      activeResult.markdown,
                      `document-${activeResult.index + 1}.md`,
                    )
                  }
                  disabled={!activeResult}
                  className="inline-flex items-center gap-1 rounded-md px-2 py-1 text-xs font-medium text-slate-600 hover:bg-slate-100 hover:text-slate-900 disabled:opacity-40 whitespace-nowrap"
                >
                  <Download className="h-3.5 w-3.5" />
                  .md
                </button>
                <button
                  type="button"
                  onClick={() => window.print()}
                  disabled={!activeResult}
                  className="inline-flex items-center gap-1 rounded-md px-2 py-1 text-xs font-medium text-slate-600 hover:bg-slate-100 hover:text-slate-900 disabled:opacity-40 whitespace-nowrap"
                >
                  <Printer className="h-3.5 w-3.5" />
                  Print
                </button>
              </div>
            </div>

            {/* Preview Body */}
            <div className="flex-1 overflow-y-auto p-6 bg-white" dir={textDir}>
              {!activeResult ? (
                <div className="flex h-full items-center justify-center text-center text-xs text-slate-500">
                  Add or enable an Excel sheet in Sources to preview merged documents.
                </div>
              ) : previewMode === 'rendered' ? (
                <article
                  className="md-preview"
                  dangerouslySetInnerHTML={{
                    __html: highlightFields
                      ? activeResult.highlightedHtml
                      : activeResult.html,
                  }}
                />
              ) : (
                <pre className="font-mono text-[13px] leading-relaxed text-slate-800 whitespace-pre-wrap break-words">
                  {activeResult.markdown}
                </pre>
              )}
            </div>
          </section>
        </div>
      </div>

      {/* Print-only rendered active document */}
      {activeResult && (
        <div className="hidden print-only py-4" dir={textDir}>
          <article
            className="md-preview"
            dangerouslySetInnerHTML={{ __html: activeResult.html }}
          />
        </div>
      )}
    </div>
  );
}
