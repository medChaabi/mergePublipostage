import * as XLSX from 'xlsx';
import type {
  CombineConfig,
  CombinedDataset,
  ExportOptions,
  GroupConfig,
  GroupedDocument,
  LinkedTableInfo,
  MergedRowResult,
  ParsedSheet,
  UploadedWorkbook,
} from '../types/merge';

function generateId(prefix: string): string {
  return `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 7)}`;
}

export function guessHeaderRowIndex(rawRows: string[][]): number {
  const limit = Math.min(rawRows.length, 10);
  for (let i = 0; i < limit; i++) {
    const nonEmpty = (rawRows[i] || []).filter((cell) => String(cell ?? '').trim() !== '');
    if (nonEmpty.length >= 2) {
      return i;
    }
  }
  return 0;
}

export function makeSheetAlias(sheetName: string): string {
  const cleaned = sheetName.trim().replace(/\s+/g, '_').replace(/[{}.[\]|=]/g, '');
  return cleaned || 'table';
}

export function extractSheetHeaders(sheet: ParsedSheet): string[] {
  const headerRow = sheet.rawRows[sheet.headerRowIndex] ?? [];
  const used = new Map<string, number>();
  const headers: string[] = [];

  for (let i = 0; i < headerRow.length; i++) {
    const raw = String(headerRow[i] ?? '').trim();
    const base = raw !== '' ? raw : `Column_${i + 1}`;
    const count = used.get(base) ?? 0;
    used.set(base, count + 1);
    headers.push(count === 0 ? base : `${base}_${count + 1}`);
  }

  return headers;
}

export function extractSheetRecords(
  sheet: ParsedSheet,
  trimValues = true,
): { headers: string[]; records: Record<string, string>[] } {
  const headers = extractSheetHeaders(sheet);
  const records: Record<string, string>[] = [];

  for (let r = sheet.headerRowIndex + 1; r < sheet.rawRows.length; r++) {
    const raw = sheet.rawRows[r] ?? [];
    const hasValue = raw.some((cell) => String(cell ?? '').trim() !== '');
    if (!hasValue) continue;

    const record: Record<string, string> = {};
    for (let c = 0; c < headers.length; c++) {
      const value = String(raw[c] ?? '');
      record[headers[c]] = trimValues ? value.trim() : value;
    }
    records.push(record);
  }

  return { headers, records };
}

function normalizeHeader(name: string, caseInsensitive: boolean): string {
  const trimmed = name.trim();
  return caseInsensitive ? trimmed.toLowerCase() : trimmed;
}

export function combineSheets(
  workbooks: UploadedWorkbook[],
  config: CombineConfig,
): CombinedDataset {
  const activeSheets = workbooks
    .flatMap((wb) => wb.sheets)
    .filter((sheet) => sheet.included);

  if (activeSheets.length === 0) {
    return {
      columns: [],
      rows: [],
      sourceMeta: [],
      unmatchedJoins: 0,
      linkedTablesByRow: [],
      linkedTableSchemas: [],
    };
  }

  if (config.mode === 'append') {
    const canonicalMap = new Map<string, string>();
    const columns: string[] = [];
    const rows: Record<string, string>[] = [];
    const sourceMeta: Array<{ fileName: string; sheetName: string }> = [];

    for (const sheet of activeSheets) {
      const { headers, records } = extractSheetRecords(sheet, config.trimValues);

      const headerToCanonical = new Map<string, string>();
      for (const header of headers) {
        const key = normalizeHeader(header, config.caseInsensitiveHeaders);
        let canonical = canonicalMap.get(key);
        if (!canonical) {
          canonical = header;
          canonicalMap.set(key, canonical);
          columns.push(canonical);
        }
        headerToCanonical.set(header, canonical);
      }

      for (const record of records) {
        const row: Record<string, string> = {};
        for (const [origHeader, value] of Object.entries(record)) {
          const targetKey = headerToCanonical.get(origHeader) ?? origHeader;
          row[targetKey] = value;
        }
        rows.push(row);
        sourceMeta.push({ fileName: sheet.fileName, sheetName: sheet.sheetName });
      }
    }

    const normalizedRows = rows.map((row) => {
      const complete: Record<string, string> = {};
      for (const col of columns) {
        complete[col] = row[col] ?? '';
      }
      return complete;
    });

    return applyDeduplication(
      {
        columns,
        rows: normalizedRows,
        sourceMeta,
        unmatchedJoins: 0,
        linkedTablesByRow: normalizedRows.map(() => ({})),
        linkedTableSchemas: [],
      },
      config.deduplicateByKey,
    );
  }

  // 'join' (1:1 lookup) or 'link' (1:1 lookup + 1:many related list tables by key)
  const primary =
    activeSheets.find((s) => s.id === config.primarySheetId) ?? activeSheets[0];
  const secondarySheets = activeSheets.filter((s) => s.id !== primary.id);

  const primaryParsed = extractSheetRecords(primary, config.trimValues);
  const primaryKey =
    config.primaryJoinKey && primaryParsed.headers.includes(config.primaryJoinKey)
      ? config.primaryJoinKey
      : primaryParsed.headers[0] ?? '';

  const columns: string[] = [...primaryParsed.headers];
  const columnSet = new Set(columns);

  let rows: Record<string, string>[] = primaryParsed.records.map((r) => ({ ...r }));
  const sourceMeta: Array<{ fileName: string; sheetName: string }> = rows.map(() => ({
    fileName: primary.fileName,
    sheetName: primary.sheetName,
  }));
  const linkedTablesByRow: Array<Record<string, Record<string, string>[]>> = rows.map(
    () => ({}),
  );
  const linkedTableSchemas: LinkedTableInfo[] = [];

  let unmatchedJoins = 0;

  for (const sheet of secondarySheets) {
    const secondaryParsed = extractSheetRecords(sheet, config.trimValues);
    const secKey =
      sheet.joinKey && secondaryParsed.headers.includes(sheet.joinKey)
        ? sheet.joinKey
        : secondaryParsed.headers.find(
            (h) =>
              normalizeHeader(h, true) === normalizeHeader(primaryKey, true),
          ) ?? secondaryParsed.headers[0];

    if (!secKey) continue;

    const isListRelation = config.mode === 'link' && sheet.relationType === 'list';

    if (isListRelation) {
      // Group ALL matching rows per join key (1:many)
      const listLookup = new Map<string, Record<string, string>[]>();
      for (const rec of secondaryParsed.records) {
        const k = (rec[secKey] ?? '').trim().toLowerCase();
        if (k === '') continue;
        const arr = listLookup.get(k);
        if (arr) {
          arr.push(rec);
        } else {
          listLookup.set(k, [rec]);
        }
      }

      const alias = makeSheetAlias(sheet.tableAlias || sheet.sheetName);
      linkedTableSchemas.push({
        alias,
        sheetName: sheet.sheetName,
        fileName: sheet.fileName,
        columns: secondaryParsed.headers,
        joinKey: secKey,
      });

      for (let i = 0; i < rows.length; i++) {
        const joinVal = (rows[i][primaryKey] ?? '').trim().toLowerCase();
        const matches = joinVal !== '' ? (listLookup.get(joinVal) ?? []) : [];
        if (matches.length === 0) {
          unmatchedJoins += 1;
        }
        linkedTablesByRow[i][alias] = matches;
      }
      continue;
    }

    // 1:1 lookup join
    const lookup = new Map<string, Record<string, string>>();
    for (const rec of secondaryParsed.records) {
      const k = (rec[secKey] ?? '').trim().toLowerCase();
      if (k !== '' && !lookup.has(k)) {
        lookup.set(k, rec);
      }
    }

    const colMap = new Map<string, string>();
    for (const h of secondaryParsed.headers) {
      if (h === secKey) continue;
      const candidate = sheet.columnPrefix ? `${sheet.columnPrefix}${h}` : h;
      let target = candidate;
      if (columnSet.has(target)) {
        target = `${sheet.sheetName}_${h}`;
      }
      if (!columnSet.has(target)) {
        columnSet.add(target);
        columns.push(target);
      }
      colMap.set(h, target);
    }

    rows = rows.map((row) => {
      const joinVal = (row[primaryKey] ?? '').trim().toLowerCase();
      const matched = joinVal !== '' ? lookup.get(joinVal) : undefined;
      if (!matched) {
        unmatchedJoins += 1;
      }
      const merged: Record<string, string> = { ...row };
      for (const [srcCol, targetCol] of colMap.entries()) {
        merged[targetCol] = matched ? (matched[srcCol] ?? '') : (merged[targetCol] ?? '');
      }
      return merged;
    });
  }

  return applyDeduplication(
    {
      columns,
      rows,
      sourceMeta,
      unmatchedJoins,
      linkedTablesByRow,
      linkedTableSchemas,
    },
    config.deduplicateByKey,
  );
}

function applyDeduplication(dataset: CombinedDataset, key: string): CombinedDataset {
  if (!key || !dataset.columns.includes(key)) {
    return dataset;
  }
  const seen = new Set<string>();
  const rows: Record<string, string>[] = [];
  const sourceMeta: Array<{ fileName: string; sheetName: string }> = [];
  const linkedTablesByRow: Array<Record<string, Record<string, string>[]>> = [];

  for (let i = 0; i < dataset.rows.length; i++) {
    const val = (dataset.rows[i][key] ?? '').trim().toLowerCase();
    if (val === '' || !seen.has(val)) {
      if (val !== '') seen.add(val);
      rows.push(dataset.rows[i]);
      sourceMeta.push(dataset.sourceMeta[i]);
      linkedTablesByRow.push(dataset.linkedTablesByRow[i] ?? {});
    }
  }

  return { ...dataset, rows, sourceMeta, linkedTablesByRow };
}

export async function parseExcelFile(file: File): Promise<UploadedWorkbook> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array', raw: false });
  const fileId = generateId('wb');

  const sheets: ParsedSheet[] = workbook.SheetNames.map((sheetName) => {
    const worksheet = workbook.Sheets[sheetName];
    const aoa = XLSX.utils.sheet_to_json<unknown[]>(worksheet, {
      header: 1,
      defval: '',
      blankrows: false,
    });

    const maxCols = aoa.reduce((max, row) => Math.max(max, Array.isArray(row) ? row.length : 0), 0);
    const rawRows: string[][] = aoa.map((row) => {
      const normalized = new Array<string>(maxCols).fill('');
      if (Array.isArray(row)) {
        for (let c = 0; c < row.length; c++) {
          normalized[c] = String(row[c] ?? '');
        }
      }
      return normalized;
    });

    const headerRowIndex = guessHeaderRowIndex(rawRows);
    const headers = rawRows[headerRowIndex] ?? [];
    const defaultJoinKey = String(headers[0] ?? '').trim();

    return {
      id: generateId('sh'),
      fileId,
      fileName: file.name,
      sheetName,
      rawRows,
      headerRowIndex,
      included: true,
      joinKey: defaultJoinKey,
      columnPrefix: '',
      relationType: 'list',
      tableAlias: makeSheetAlias(sheetName),
    };
  });

  return {
    id: fileId,
    fileName: file.name,
    fileSize: file.size,
    uploadedAt: new Date().toISOString(),
    sheets,
  };
}

function mergeLinkedTablesForIndices(
  dataset: CombinedDataset,
  rowIndices: number[],
): Record<string, Record<string, string>[]> {
  const result: Record<string, Record<string, string>[]> = {};
  if (dataset.linkedTableSchemas.length === 0) return result;

  for (const schema of dataset.linkedTableSchemas) {
    const seen = new Set<string>();
    const combined: Record<string, string>[] = [];
    for (const idx of rowIndices) {
      const matched = dataset.linkedTablesByRow[idx]?.[schema.alias] ?? [];
      for (const row of matched) {
        const sig = JSON.stringify(row);
        if (!seen.has(sig)) {
          seen.add(sig);
          combined.push(row);
        }
      }
    }
    result[schema.alias] = combined;
  }

  return result;
}

export function groupDataset(
  dataset: CombinedDataset,
  config: GroupConfig,
): GroupedDocument[] {
  if (dataset.rows.length === 0) return [];

  if (config.mode === 'chunk') {
    const size = Math.max(1, Math.floor(config.chunkSize || 1));
    const groups: GroupedDocument[] = [];
    for (let start = 0; start < dataset.rows.length; start += size) {
      const end = Math.min(start + size, dataset.rows.length);
      const slice = dataset.rows.slice(start, end);
      const indices = Array.from({ length: end - start }, (_, i) => start + i);
      const firstMeta = dataset.sourceMeta[start] ?? { fileName: '', sheetName: '' };
      const rangeLabel = start + 1 === end ? `Row ${start + 1}` : `Rows ${start + 1}–${end}`;
      groups.push({
        index: groups.length,
        label: `Group ${groups.length + 1} (${rangeLabel})`,
        rows: slice,
        primaryRow: slice[0],
        sourceFile: firstMeta.fileName,
        sourceSheet: firstMeta.sheetName,
        rowRangeLabel: rangeLabel,
        linkedTables: mergeLinkedTablesForIndices(dataset, indices),
      });
    }
    return groups;
  }

  if (config.mode === 'column' && config.groupByColumn && dataset.columns.includes(config.groupByColumn)) {
    const buckets = new Map<
      string,
      { label: string; rows: Record<string, string>[]; indices: number[] }
    >();
    const col = config.groupByColumn;

    for (let i = 0; i < dataset.rows.length; i++) {
      const row = dataset.rows[i];
      const rawVal = (row[col] ?? '').trim();
      const key = rawVal.toLowerCase();
      const displayLabel = rawVal || '(Empty)';
      const existing = buckets.get(key);
      if (existing) {
        existing.rows.push(row);
        existing.indices.push(i);
      } else {
        buckets.set(key, { label: displayLabel, rows: [row], indices: [i] });
      }
    }

    const groups: GroupedDocument[] = [];
    for (const bucket of buckets.values()) {
      const firstIdx = bucket.indices[0];
      const firstMeta = dataset.sourceMeta[firstIdx] ?? { fileName: '', sheetName: '' };
      const oneBased = bucket.indices.map((i) => i + 1);
      const minR = Math.min(...oneBased);
      const maxR = Math.max(...oneBased);
      const rangeLabel =
        oneBased.length === 1
          ? `Row ${minR}`
          : maxR - minR + 1 === oneBased.length
            ? `Rows ${minR}–${maxR}`
            : `Rows ${oneBased.join(', ')}`;

      groups.push({
        index: groups.length,
        label: bucket.label,
        rows: bucket.rows,
        primaryRow: bucket.rows[0],
        sourceFile: firstMeta.fileName,
        sourceSheet: firstMeta.sheetName,
        rowRangeLabel: rangeLabel,
        linkedTables: mergeLinkedTablesForIndices(dataset, bucket.indices),
      });
    }
    return groups;
  }

  // Default: 1 row = 1 document
  return dataset.rows.map((row, idx) => {
    const meta = dataset.sourceMeta[idx] ?? { fileName: '', sheetName: '' };
    const fallbackLabel =
      row.Full_Name ||
      row.Company ||
      row.Client_ID ||
      Object.values(row).find((v) => v.trim() !== '') ||
      `Row ${idx + 1}`;

    return {
      index: idx,
      label: fallbackLabel,
      rows: [row],
      primaryRow: row,
      sourceFile: meta.fileName,
      sourceSheet: meta.sheetName,
      rowRangeLabel: `Row ${idx + 1}`,
      linkedTables: dataset.linkedTablesByRow[idx] ?? {},
    };
  });
}

function triggerDownload(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = fileName;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function buildExportRows(
  results: MergedRowResult[],
  originalColumns: string[],
  options: ExportOptions,
): Record<string, string>[] {
  const hasGroupedDocs = results.some((r) => r.rowCount > 1);

  return results.map((res) => {
    const row: Record<string, string> = {};

    if (hasGroupedDocs) {
      row.Group_Label = res.label;
      row.Rows_Range = res.rowRangeLabel;
      row.Row_Count = String(res.rowCount);
    }

    if (options.includeOriginalColumns) {
      for (const col of originalColumns) {
        row[col] = res.row[col] ?? '';
      }
    }

    if (options.includeSourceColumns) {
      row.Source_File = res.sourceFile;
      row.Source_Sheet = res.sourceSheet;
    }

    if (options.includeMarkdown) {
      row[options.markdownColumnName || 'Merged_Markdown'] = res.markdown;
    }

    if (options.includePlainText) {
      row[options.plainTextColumnName || 'Merged_Text'] = res.plainText;
    }

    if (options.includeHtml) {
      row[options.htmlColumnName || 'Merged_HTML'] = res.html;
    }

    return row;
  });
}

export function exportResultsToExcel(
  results: MergedRowResult[],
  originalColumns: string[],
  template: string,
  options: ExportOptions,
): void {
  const wb = XLSX.utils.book_new();
  const exportRows = buildExportRows(results, originalColumns, options);
  const ws = XLSX.utils.json_to_sheet(exportRows);

  const keys = exportRows.length > 0 ? Object.keys(exportRows[0]) : [];
  ws['!cols'] = keys.map((key) => {
    if (
      key === options.markdownColumnName ||
      key === options.plainTextColumnName ||
      key === options.htmlColumnName
    ) {
      return { wch: 52 };
    }
    return { wch: Math.max(14, Math.min(30, key.length + 6)) };
  });

  XLSX.utils.book_append_sheet(wb, ws, 'Merged Output');

  if (options.includeTemplateSheet) {
    const templateWs = XLSX.utils.aoa_to_sheet([
      ['Setting', 'Value'],
      ['Exported At', new Date().toISOString()],
      ['Total Documents', String(results.length)],
      ['Columns Used', originalColumns.join(', ')],
      [''],
      ['Markdown Template'],
      [template],
    ]);
    templateWs['!cols'] = [{ wch: 22 }, { wch: 80 }];
    XLSX.utils.book_append_sheet(wb, templateWs, 'Template');
  }

  const safeName = (options.fileName || 'mergemark-export').replace(/\.xlsx$/i, '');
  XLSX.writeFile(wb, `${safeName}.xlsx`);
}

export function exportResultsToCsv(
  results: MergedRowResult[],
  originalColumns: string[],
  options: ExportOptions,
): void {
  const exportRows = buildExportRows(results, originalColumns, options);
  const ws = XLSX.utils.json_to_sheet(exportRows);
  const csv = XLSX.utils.sheet_to_csv(ws);
  const safeName = (options.fileName || 'mergemark-export').replace(/\.csv$/i, '');
  triggerDownload(new Blob([csv], { type: 'text/csv;charset=utf-8;' }), `${safeName}.csv`);
}

export function downloadMarkdownFile(content: string, fileName: string): void {
  const safeName = fileName.endsWith('.md') ? fileName : `${fileName}.md`;
  triggerDownload(
    new Blob([content], { type: 'text/markdown;charset=utf-8;' }),
    safeName,
  );
}

export function downloadWorkbookAsExcel(workbook: UploadedWorkbook): void {
  const wb = XLSX.utils.book_new();
  for (const sheet of workbook.sheets) {
    const ws = XLSX.utils.aoa_to_sheet(sheet.rawRows);
    XLSX.utils.book_append_sheet(wb, ws, sheet.sheetName.slice(0, 31));
  }
  const safeName = workbook.fileName.replace(/\.(xlsx|xls|csv)$/i, '');
  XLSX.writeFile(wb, `${safeName}.xlsx`);
}

export function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}
