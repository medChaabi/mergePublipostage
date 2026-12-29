import DOMPurify from 'dompurify';
import { marked } from 'marked';
import type {
  FieldMappings,
  GroupedDocument,
  MergedRowResult,
  TemplateToken,
  TokenKind,
} from '../types/merge';

marked.setOptions({
  gfm: true,
  breaks: true,
});

// Matches {{#tableAlias}}...{{/tableAlias}} or {{#rows where Col="Val"}}...{{/rows}}
const NAMED_LOOP_REGEX =
  /\{\{#([^\s{}/]+)(?:\s+where\s+([^=|}]+?)\s*=\s*(?:"([^"]*)"|'([^']*)'|([^}]*?)))?\s*\}\}([\s\S]*?)\{\{\/\1\}\}/gi;

const TOKEN_REGEX = /\{\{\s*([^{}]+?)\s*\}\}/g;

const GROUP_META_KEYS = new Set([
  '_group_index',
  '_group_label',
  '_row_count',
  '_rows_range',
]);

function normalizeKey(value: string): string {
  return value.trim().toLowerCase().replace(/\s+/g, ' ');
}

function escapeHtml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function unquote(value: string): string {
  const trimmed = value.trim();
  if (
    (trimmed.startsWith('"') && trimmed.endsWith('"')) ||
    (trimmed.startsWith("'") && trimmed.endsWith("'"))
  ) {
    return trimmed.slice(1, -1).trim();
  }
  return trimmed;
}

interface ParsedPlaceholder {
  name: string;
  kind: TokenKind;
  fallback: string | null;
  whereColumn?: string;
  whereValue?: string;
  rowNumber?: number;
  tableAlias?: string;
}

function parsePlaceholderExpression(rawInner: string): ParsedPlaceholder {
  const parts = rawInner.split('|').map((p) => p.trim());
  const head = parts[0] ?? '';

  // Built-in group metadata tokens
  if (GROUP_META_KEYS.has(normalizeKey(head))) {
    return {
      name: normalizeKey(head),
      kind: 'meta',
      fallback: parts[1] !== undefined ? parts[1] : null,
    };
  }

  // Row index selector on primary group OR linked table:
  // row[1].ColumnName OR alias[1].ColumnName
  const indexedMatch = /^([^\s[\].]+)\s*\[\s*(\d+)\s*\]\s*\.\s*(.+)$/i.exec(head);
  if (indexedMatch) {
    const prefix = indexedMatch[1].trim();
    const rowNumber = Math.max(1, Number(indexedMatch[2]));
    const colName = indexedMatch[3].trim();
    const isPrimary = prefix.toLowerCase() === 'row' || prefix.toLowerCase() === 'rows';
    return {
      name: colName,
      kind: isPrimary ? 'rowIndex' : 'linked',
      rowNumber,
      tableAlias: isPrimary ? undefined : prefix,
      fallback: parts[1] !== undefined ? parts[1] : null,
    };
  }

  // Conditional lookup: TargetCol | where FilterCol="Value" [| fallback]
  if (parts.length >= 2 && /^where\s+/i.test(parts[1])) {
    const condText = parts[1].replace(/^where\s+/i, '').trim();
    const eqIndex = condText.indexOf('=');
    if (eqIndex > 0) {
      const whereColumn = condText.slice(0, eqIndex).trim();
      const whereValue = unquote(condText.slice(eqIndex + 1));
      return {
        name: head,
        kind: 'conditional',
        whereColumn,
        whereValue,
        fallback: parts[2] !== undefined ? parts[2] : null,
      };
    }
  }

  // Standard field: ColumnName [| fallback]
  return {
    name: head,
    kind: 'field',
    fallback: parts[1] !== undefined ? parts[1] : null,
  };
}

export function extractTemplateTokens(template: string): TemplateToken[] {
  const seen = new Set<string>();
  const tokens: TemplateToken[] = [];

  // Exclude loop blocks' own bodies for primary column warning checks
  const withoutLoops = template.replace(NAMED_LOOP_REGEX, '');

  let match: RegExpExecArray | null;
  TOKEN_REGEX.lastIndex = 0;

  while ((match = TOKEN_REGEX.exec(withoutLoops)) !== null) {
    const parsed = parsePlaceholderExpression(match[1]);
    if (parsed.kind === 'meta' || parsed.kind === 'linked') continue;

    const dedupKey =
      parsed.kind === 'field'
        ? `field:${normalizeKey(parsed.name)}`
        : parsed.kind === 'conditional'
          ? `cond:${normalizeKey(parsed.name)}:${normalizeKey(parsed.whereColumn ?? '')}:${normalizeKey(parsed.whereValue ?? '')}`
          : `row:${parsed.rowNumber}:${normalizeKey(parsed.name)}`;

    if (!seen.has(dedupKey)) {
      seen.add(dedupKey);
      tokens.push({
        raw: match[0],
        ...parsed,
      });
    }
  }

  return tokens;
}

export function resolveFieldColumn(
  tokenName: string,
  columns: string[],
  mappings: FieldMappings,
): string | null {
  if (GROUP_META_KEYS.has(normalizeKey(tokenName))) {
    return tokenName;
  }

  const mapped = mappings[tokenName];
  if (mapped && columns.includes(mapped)) {
    return mapped;
  }

  if (columns.includes(tokenName)) {
    return tokenName;
  }

  const normalizedToken = normalizeKey(tokenName);
  const found = columns.find((col) => normalizeKey(col) === normalizedToken);
  if (found) return found;

  const strippedToken = normalizedToken.replace(/[_-]+/g, ' ');
  const looseFound = columns.find(
    (col) => normalizeKey(col).replace(/[_-]+/g, ' ') === strippedToken,
  );
  return looseFound ?? null;
}

export function markdownToPlainText(markdown: string): string {
  return markdown
    .replace(/```[\s\S]*?```/g, (block) => block.replace(/```/g, '').trim())
    .replace(/`([^`]+)`/g, '$1')
    .replace(/!\[([^\]]*)\]\([^)]+\)/g, '$1')
    .replace(/\[([^\]]+)\]\(([^)]+)\)/g, '$1 ($2)')
    .replace(/^#{1,6}\s+/gm, '')
    .replace(/(\*\*|__)(.*?)\1/g, '$2')
    .replace(/(\*|_)(.*?)\1/g, '$2')
    .replace(/^>\s?/gm, '')
    .replace(/^[-*_]{3,}\s*$/gm, '---')
    .replace(/\|/g, ' ')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

export function renderSafeHtml(markdown: string): string {
  const rawHtml = marked.parse(markdown, { async: false });
  return DOMPurify.sanitize(typeof rawHtml === 'string' ? rawHtml : '', {
    ADD_ATTR: ['class', 'dir'],
  });
}

function getGroupMetaValue(name: string, group: GroupedDocument): string {
  switch (normalizeKey(name)) {
    case '_group_index':
      return String(group.index + 1);
    case '_group_label':
      return group.label;
    case '_row_count':
      return String(group.rows.length);
    case '_rows_range':
      return group.rowRangeLabel;
    default:
      return '';
  }
}

function findLinkedTableRows(
  group: GroupedDocument,
  alias: string,
): Record<string, string>[] | null {
  if (alias in group.linkedTables) {
    return group.linkedTables[alias];
  }
  const target = normalizeKey(alias);
  const foundKey = Object.keys(group.linkedTables).find(
    (k) => normalizeKey(k) === target,
  );
  return foundKey ? group.linkedTables[foundKey] : null;
}

function resolveExpression(
  expr: ParsedPlaceholder,
  rows: Record<string, string>[],
  primaryRow: Record<string, string>,
  columns: string[],
  mappings: FieldMappings,
  group: GroupedDocument,
): { value: string; matched: boolean; sourceHint: string; missingKey?: string } {
  if (expr.kind === 'meta') {
    return {
      value: getGroupMetaValue(expr.name, group),
      matched: true,
      sourceHint: `Group info: ${expr.name}`,
    };
  }

  // Linked 1:many table row selector: alias[1].Col
  if (expr.kind === 'linked' && expr.tableAlias) {
    const tableRows = findLinkedTableRows(group, expr.tableAlias);
    if (!tableRows) {
      if (expr.fallback !== null) {
        return { value: expr.fallback, matched: true, sourceHint: 'Default fallback' };
      }
      return {
        value: `{{${expr.tableAlias}[${expr.rowNumber}].${expr.name}}}`,
        matched: false,
        sourceHint: `Linked table "${expr.tableAlias}" not found`,
        missingKey: `${expr.tableAlias}[${expr.rowNumber}].${expr.name}`,
      };
    }

    const rowItem = tableRows[(expr.rowNumber ?? 1) - 1];
    if (rowItem) {
      const tableCols = Object.keys(rowItem);
      const col = resolveFieldColumn(expr.name, tableCols, mappings);
      if (col) {
        const val = rowItem[col] ?? '';
        if (val !== '') {
          return {
            value: val,
            matched: true,
            sourceHint: `${expr.tableAlias} row ${expr.rowNumber} · ${col}`,
          };
        }
      }
    }

    if (expr.fallback !== null) {
      return { value: expr.fallback, matched: true, sourceHint: 'Default fallback' };
    }
    return {
      value: '',
      matched: true,
      sourceHint: `${expr.tableAlias} row ${expr.rowNumber} (empty)`,
    };
  }

  if (expr.kind === 'rowIndex') {
    const col = resolveFieldColumn(expr.name, columns, mappings);
    const targetRow = rows[(expr.rowNumber ?? 1) - 1];
    if (col && targetRow) {
      const val = targetRow[col] ?? '';
      if (val !== '') {
        return {
          value: val,
          matched: true,
          sourceHint: `Row ${expr.rowNumber} · ${col}`,
        };
      }
      if (expr.fallback !== null) {
        return { value: expr.fallback, matched: true, sourceHint: 'Default fallback' };
      }
      return { value: '', matched: true, sourceHint: `Row ${expr.rowNumber} · ${col}` };
    }
    if (expr.fallback !== null) {
      return { value: expr.fallback, matched: true, sourceHint: 'Default fallback' };
    }
    return {
      value: `{{row[${expr.rowNumber}].${expr.name}}}`,
      matched: false,
      sourceHint: `Row ${expr.rowNumber} or column "${expr.name}" not found`,
      missingKey: `row[${expr.rowNumber}].${expr.name}`,
    };
  }

  if (expr.kind === 'conditional') {
    const targetCol = resolveFieldColumn(expr.name, columns, mappings);
    const whereCol = resolveFieldColumn(expr.whereColumn ?? '', columns, mappings);
    const expected = normalizeKey(expr.whereValue ?? '');

    if (!targetCol || !whereCol) {
      if (expr.fallback !== null) {
        return { value: expr.fallback, matched: true, sourceHint: 'Default fallback' };
      }
      const missingName = !whereCol ? (expr.whereColumn ?? expr.name) : expr.name;
      return {
        value: `{{${expr.name} | where ${expr.whereColumn}="${expr.whereValue}"}}`,
        matched: false,
        sourceHint: `Unmatched column: ${missingName}`,
        missingKey: missingName,
      };
    }

    const matchedRow = rows.find(
      (r) => normalizeKey(r[whereCol] ?? '') === expected,
    );
    if (matchedRow) {
      const val = matchedRow[targetCol] ?? '';
      if (val !== '') {
        return {
          value: val,
          matched: true,
          sourceHint: `${targetCol} where ${whereCol}="${expr.whereValue}"`,
        };
      }
    }
    if (expr.fallback !== null) {
      return { value: expr.fallback, matched: true, sourceHint: 'Default fallback' };
    }
    return {
      value: `{{${expr.name} | where ${expr.whereColumn}="${expr.whereValue}"}}`,
      matched: false,
      sourceHint: `No row matching ${whereCol}="${expr.whereValue}"`,
      missingKey: `${expr.whereColumn}=${expr.whereValue}`,
    };
  }

  // Standard field lookup (from current primary row)
  const col = resolveFieldColumn(expr.name, columns, mappings);
  if (col) {
    const value = primaryRow[col];
    if (value !== undefined && value !== '') {
      return { value, matched: true, sourceHint: `From column: ${col}` };
    }
    if (expr.fallback !== null) {
      return { value: expr.fallback, matched: true, sourceHint: 'Default fallback' };
    }
    return { value: '', matched: true, sourceHint: `From column: ${col}` };
  }

  if (expr.fallback !== null) {
    return { value: expr.fallback, matched: true, sourceHint: 'Default fallback' };
  }

  return {
    value: `{{${expr.name}}}`,
    matched: false,
    sourceHint: 'Unmatched field',
    missingKey: expr.name,
  };
}

function renderPass(
  template: string,
  group: GroupedDocument,
  columns: string[],
  mappings: FieldMappings,
  highlight: boolean,
  missingSet: Set<string>,
  usedSet: Set<string>,
): string {
  // Step 1: Expand {{#rows}} or {{#linkedTableAlias}} loop blocks
  const expanded = template.replace(
    NAMED_LOOP_REGEX,
    (
      _full,
      blockName: string,
      rawWhereCol: string | undefined,
      dblVal: string | undefined,
      sglVal: string | undefined,
      bareVal: string | undefined,
      body: string,
    ) => {
      const normalizedBlock = normalizeKey(blockName);
      const isPrimaryRows = normalizedBlock === 'rows' || normalizedBlock === 'row';

      let targetRows: Record<string, string>[] = [];
      let blockColumns: string[] = columns;

      if (isPrimaryRows) {
        targetRows = group.rows;
      } else {
        const linked = findLinkedTableRows(group, blockName);
        if (!linked) {
          missingSet.add(`#${blockName}`);
          return highlight
            ? `<span class="merge-missing" title="Linked table not found">No linked table "${escapeHtml(blockName)}"</span>`
            : '';
        }
        targetRows = linked;
        if (linked.length > 0) {
          blockColumns = Object.keys(linked[0]);
        }
      }

      if (rawWhereCol) {
        const whereCol = resolveFieldColumn(rawWhereCol.trim(), blockColumns, mappings);
        const expected = normalizeKey(dblVal ?? sglVal ?? bareVal ?? '');
        if (whereCol) {
          targetRows = targetRows.filter(
            (r) => normalizeKey(r[whereCol] ?? '') === expected,
          );
        } else {
          missingSet.add(rawWhereCol.trim());
          return '';
        }
      }

      if (targetRows.length === 0) return '';

      const cleanBody = body.replace(/^\n/, '').replace(/\n$/, '');
      return targetRows
        .map((rowItem, idx) =>
          cleanBody.replace(TOKEN_REGEX, (_tok, rawInner: string) => {
            if (normalizeKey(rawInner) === '_index') {
              return highlight
                ? `<span class="merge-highlight" title="Row number in loop">${idx + 1}</span>`
                : String(idx + 1);
            }
            const parsed = parsePlaceholderExpression(rawInner);
            const result = resolveExpression(
              parsed,
              [rowItem],
              rowItem,
              blockColumns,
              mappings,
              group,
            );
            if (result.matched) {
              usedSet.add(parsed.name);
              return highlight
                ? `<span class="merge-highlight" title="${escapeHtml(isPrimaryRows ? result.sourceHint : `${blockName} · ${result.sourceHint}`)}">${escapeHtml(result.value)}</span>`
                : result.value;
            }
            if (result.missingKey) missingSet.add(result.missingKey);
            return highlight
              ? `<span class="merge-missing" title="${escapeHtml(result.sourceHint)}">${escapeHtml(result.value)}</span>`
              : result.value;
          }),
        )
        .join('\n');
    },
  );

  // Step 2: Resolve document-level tokens
  return expanded.replace(TOKEN_REGEX, (_full, rawInner: string) => {
    const parsed = parsePlaceholderExpression(rawInner);
    const result = resolveExpression(
      parsed,
      group.rows,
      group.primaryRow,
      columns,
      mappings,
      group,
    );

    if (result.matched) {
      usedSet.add(parsed.name);
      if (result.value === '') return '';
      return highlight
        ? `<span class="merge-highlight" title="${escapeHtml(result.sourceHint)}">${escapeHtml(result.value)}</span>`
        : result.value;
    }

    if (result.missingKey) {
      missingSet.add(result.missingKey);
    }
    return highlight
      ? `<span class="merge-missing" title="${escapeHtml(result.sourceHint)}">${escapeHtml(result.value)}</span>`
      : result.value;
  });
}

export function mergeTemplateForGroup(
  template: string,
  group: GroupedDocument,
  columns: string[],
  mappings: FieldMappings,
): MergedRowResult {
  const missingSet = new Set<string>();
  const usedSet = new Set<string>();

  const markdown = renderPass(
    template,
    group,
    columns,
    mappings,
    false,
    missingSet,
    usedSet,
  );

  const highlightedMarkdown = renderPass(
    template,
    group,
    columns,
    mappings,
    true,
    new Set<string>(),
    new Set<string>(),
  );

  const html = renderSafeHtml(markdown);
  const highlightedHtml = renderSafeHtml(highlightedMarkdown);
  const plainText = markdownToPlainText(markdown);

  return {
    index: group.index,
    label: group.label,
    rowCount: group.rows.length,
    rowRangeLabel: group.rowRangeLabel,
    row: group.primaryRow,
    rows: group.rows,
    sourceFile: group.sourceFile,
    sourceSheet: group.sourceSheet,
    markdown,
    plainText,
    html,
    highlightedHtml,
    missingFields: Array.from(missingSet),
    usedFields: Array.from(usedSet),
  };
}
