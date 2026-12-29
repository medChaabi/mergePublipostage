import { useEffect, useMemo, useState } from 'react';
import { ResultsView } from './components/ResultsView';
import { SourcesView } from './components/SourcesView';
import { TemplateView } from './components/TemplateView';
import {
  createBureauDecreeWorkbooks,
  createSampleWorkbooks,
  STARTER_TEMPLATES,
} from './data/samples';
import type {
  CombineConfig,
  ExportOptions,
  FieldMappings,
  GroupConfig,
  ParsedSheet,
  TextDirection,
  UploadedWorkbook,
} from './types/merge';
import {
  combineSheets,
  exportResultsToExcel,
  groupDataset,
} from './utils/excelEngine';
import { extractTemplateTokens, mergeTemplateForGroup } from './utils/markdownMerge';

type ActiveTab = 'sources' | 'template' | 'results';

const STORAGE_KEY_TEMPLATE = 'mergemark_template_v2';
const STORAGE_KEY_EXPORT = 'mergemark_export_options_v2';
const STORAGE_KEY_DIR = 'mergemark_dir_v2';

const DEFAULT_EXPORT_OPTIONS: ExportOptions = {
  fileName: 'bureau-decrees-export',
  includeOriginalColumns: true,
  includeMarkdown: true,
  includePlainText: true,
  includeHtml: false,
  includeSourceColumns: true,
  includeTemplateSheet: true,
  markdownColumnName: 'Merged_Markdown',
  plainTextColumnName: 'Merged_Text',
  htmlColumnName: 'Merged_HTML',
};

const DEFAULT_COMBINE_CONFIG: CombineConfig = {
  mode: 'link',
  primarySheetId: 'sample_sh_bureau_members',
  primaryJoinKey: 'رقم المكتب',
  caseInsensitiveHeaders: true,
  includeSourceMeta: true,
  trimValues: true,
  deduplicateByKey: '',
};

const DEFAULT_GROUP_CONFIG: GroupConfig = {
  mode: 'column',
  chunkSize: 5,
  groupByColumn: 'رقم المكتب',
};

const CLIENTS_COMBINE_CONFIG: CombineConfig = {
  mode: 'append',
  primarySheetId: 'sample_sh_emea',
  primaryJoinKey: 'Client_ID',
  caseInsensitiveHeaders: true,
  includeSourceMeta: true,
  trimValues: true,
  deduplicateByKey: '',
};

const CLIENTS_GROUP_CONFIG: GroupConfig = {
  mode: 'none',
  chunkSize: 5,
  groupByColumn: '',
};

function loadStoredTemplate(): string {
  try {
    const saved = localStorage.getItem(STORAGE_KEY_TEMPLATE);
    return saved !== null && saved.trim() !== '' ? saved : STARTER_TEMPLATES[0].content;
  } catch {
    return STARTER_TEMPLATES[0].content;
  }
}

function loadStoredExportOptions(): ExportOptions {
  try {
    const raw = localStorage.getItem(STORAGE_KEY_EXPORT);
    if (!raw) return DEFAULT_EXPORT_OPTIONS;
    return { ...DEFAULT_EXPORT_OPTIONS, ...JSON.parse(raw) };
  } catch {
    return DEFAULT_EXPORT_OPTIONS;
  }
}

function loadStoredDir(): TextDirection {
  try {
    const saved = localStorage.getItem(STORAGE_KEY_DIR);
    return saved === 'ltr' ? 'ltr' : 'rtl';
  } catch {
    return 'rtl';
  }
}

export default function App() {
  const [activeTab, setActiveTab] = useState<ActiveTab>('template');
  const [workbooks, setWorkbooks] = useState<UploadedWorkbook[]>(() =>
    createBureauDecreeWorkbooks(),
  );
  const [combineConfig, setCombineConfig] = useState<CombineConfig>(
    DEFAULT_COMBINE_CONFIG,
  );
  const [groupConfig, setGroupConfig] = useState<GroupConfig>(
    DEFAULT_GROUP_CONFIG,
  );
  const [template, setTemplate] = useState<string>(loadStoredTemplate);
  const [textDir, setTextDir] = useState<TextDirection>(loadStoredDir);
  const [mappings, setMappings] = useState<FieldMappings>({});
  const [exportOptions, setExportOptions] = useState<ExportOptions>(
    loadStoredExportOptions,
  );

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEY_TEMPLATE, template);
    } catch {
      // Ignore storage quota errors
    }
  }, [template]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEY_EXPORT, JSON.stringify(exportOptions));
    } catch {
      // Ignore storage quota errors
    }
  }, [exportOptions]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEY_DIR, textDir);
    } catch {
      // Ignore storage quota errors
    }
  }, [textDir]);

  const dataset = useMemo(
    () => combineSheets(workbooks, combineConfig),
    [workbooks, combineConfig],
  );

  const groups = useMemo(
    () => groupDataset(dataset, groupConfig),
    [dataset, groupConfig],
  );

  const tokens = useMemo(() => extractTemplateTokens(template), [template]);

  const results = useMemo(
    () =>
      groups.map((group) =>
        mergeTemplateForGroup(template, group, dataset.columns, mappings),
      ),
    [groups, template, dataset.columns, mappings],
  );

  function handleAddWorkbooks(newWorkbooks: UploadedWorkbook[]) {
    setWorkbooks((prev) => [...prev, ...newWorkbooks]);
  }

  function handleRemoveWorkbook(workbookId: string) {
    setWorkbooks((prev) => prev.filter((wb) => wb.id !== workbookId));
  }

  function handleUpdateSheet(sheetId: string, patch: Partial<ParsedSheet>) {
    setWorkbooks((prev) =>
      prev.map((wb) => ({
        ...wb,
        sheets: wb.sheets.map((sheet) =>
          sheet.id === sheetId ? { ...sheet, ...patch } : sheet,
        ),
      })),
    );
  }

  function handleUpdateCombineConfig(patch: Partial<CombineConfig>) {
    setCombineConfig((prev) => ({ ...prev, ...patch }));
  }

  function handleUpdateGroupConfig(patch: Partial<GroupConfig>) {
    setGroupConfig((prev) => ({ ...prev, ...patch }));
  }

  function handleResetDefaultDemo() {
    setWorkbooks(createBureauDecreeWorkbooks());
    setCombineConfig(DEFAULT_COMBINE_CONFIG);
    setGroupConfig(DEFAULT_GROUP_CONFIG);
    setTemplate(STARTER_TEMPLATES[0].content);
    setTextDir('rtl');
    setMappings({});
  }

  function handleLoadClientsDemo() {
    setWorkbooks(createSampleWorkbooks());
    setCombineConfig(CLIENTS_COMBINE_CONFIG);
    setGroupConfig(CLIENTS_GROUP_CONFIG);
    setTemplate(STARTER_TEMPLATES[1].content);
    setTextDir('ltr');
    setMappings({});
    setActiveTab('template');
  }

  function handleUpdateMapping(tokenName: string, columnName: string) {
    setMappings((prev) => {
      const next = { ...prev };
      if (!columnName) {
        delete next[tokenName];
      } else {
        next[tokenName] = columnName;
      }
      return next;
    });
  }

  function handleUpdateExportOptions(patch: Partial<ExportOptions>) {
    setExportOptions((prev) => ({ ...prev, ...patch }));
  }

  function handleQuickExport() {
    if (results.length === 0) return;
    exportResultsToExcel(results, dataset.columns, template, exportOptions);
  }

  return (
    <div className="min-h-screen flex flex-col bg-[#F8F9FA] text-[#0F172A]">
      {/* Top Bar Contract: Brand wordmark — nav links — 1 primary action */}
      <header className="no-print sticky top-0 z-20 h-14 border-b border-slate-200 bg-white/95 backdrop-blur-xs">
        <div className="mx-auto flex h-full w-full max-w-[1360px] items-center justify-between gap-8 px-6">
          <a
            href="#top"
            onClick={(e) => {
              e.preventDefault();
              setActiveTab('sources');
            }}
            className="font-display text-lg font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0"
          >
            MergeMark
          </a>

          <nav className="flex items-center gap-6 text-sm font-medium" aria-label="Workspace views">
            <button
              type="button"
              onClick={() => setActiveTab('sources')}
              className={`relative py-4 transition-colors whitespace-nowrap shrink-0 ${
                activeTab === 'sources'
                  ? 'text-slate-900 font-semibold'
                  : 'text-slate-500 hover:text-slate-900'
              }`}
            >
              Sources
              {activeTab === 'sources' && (
                <span className="absolute inset-x-0 bottom-0 h-0.5 bg-teal-700" />
              )}
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('template')}
              className={`relative py-4 transition-colors whitespace-nowrap shrink-0 ${
                activeTab === 'template'
                  ? 'text-slate-900 font-semibold'
                  : 'text-slate-500 hover:text-slate-900'
              }`}
            >
              Template
              {activeTab === 'template' && (
                <span className="absolute inset-x-0 bottom-0 h-0.5 bg-teal-700" />
              )}
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('results')}
              className={`relative py-4 transition-colors whitespace-nowrap shrink-0 ${
                activeTab === 'results'
                  ? 'text-slate-900 font-semibold'
                  : 'text-slate-500 hover:text-slate-900'
              }`}
            >
              Results
              {activeTab === 'results' && (
                <span className="absolute inset-x-0 bottom-0 h-0.5 bg-teal-700" />
              )}
            </button>
          </nav>

          <div className="flex items-center shrink-0">
            <button
              type="button"
              onClick={handleQuickExport}
              disabled={results.length === 0}
              className="rounded-lg bg-teal-700 px-4 py-2 text-xs font-medium text-white hover:bg-teal-800 disabled:opacity-50 disabled:cursor-not-allowed transition-colors whitespace-nowrap shrink-0"
            >
              Export Excel
            </button>
          </div>
        </div>
      </header>

      <main className="flex-1">
        {activeTab === 'sources' && (
          <SourcesView
            workbooks={workbooks}
            combineConfig={combineConfig}
            groupConfig={groupConfig}
            dataset={dataset}
            groups={groups}
            onAddWorkbooks={handleAddWorkbooks}
            onRemoveWorkbook={handleRemoveWorkbook}
            onUpdateSheet={handleUpdateSheet}
            onUpdateCombineConfig={handleUpdateCombineConfig}
            onUpdateGroupConfig={handleUpdateGroupConfig}
            onResetSamples={handleResetDefaultDemo}
            onLoadArabicRolesDemo={handleLoadClientsDemo}
            onContinueToTemplate={() => setActiveTab('template')}
          />
        )}

        {activeTab === 'template' && (
          <TemplateView
            template={template}
            columns={dataset.columns}
            allRows={dataset.rows}
            linkedTableSchemas={dataset.linkedTableSchemas}
            results={results}
            tokens={tokens}
            mappings={mappings}
            groupConfig={groupConfig}
            textDir={textDir}
            starterTemplates={STARTER_TEMPLATES}
            onTemplateChange={setTemplate}
            onUpdateMapping={handleUpdateMapping}
            onTextDirChange={setTextDir}
            onOpenResults={() => setActiveTab('results')}
          />
        )}

        {activeTab === 'results' && (
          <ResultsView
            results={results}
            originalColumns={dataset.columns}
            totalSourceRows={dataset.rows.length}
            template={template}
            textDir={textDir}
            exportOptions={exportOptions}
            onUpdateExportOptions={handleUpdateExportOptions}
          />
        )}
      </main>
    </div>
  );
}
