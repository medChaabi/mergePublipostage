import mammoth from 'mammoth';
import TurndownService from 'turndown';
import { gfm } from 'turndown-plugin-gfm';

export interface DocxConvertResult {
  markdown: string;
  warnings: string[];
}

function buildTurndownService(): TurndownService {
  const service = new TurndownService({
    headingStyle: 'atx',
    bulletListMarker: '-',
    codeBlockStyle: 'fenced',
    emDelimiter: '*',
    strongDelimiter: '**',
  });

  service.use(gfm);

  // Word often wraps text inside table cells in <p> tags.
  // Flatten paragraph blocks inside <td>/<th> so Markdown table rows stay on one line.
  service.addRule('tableCellParagraph', {
    filter: (node) => {
      if (node.nodeName !== 'P') return false;
      const parent = node.parentNode;
      return (
        parent !== null &&
        (parent.nodeName === 'TD' || parent.nodeName === 'TH')
      );
    },
    replacement: (content, node) => {
      const hasNext = node.nextSibling !== null;
      return content.trim() + (hasNext ? ' ' : '');
    },
  });

  return service;
}

export async function convertDocxToMarkdown(file: File): Promise<DocxConvertResult> {
  const arrayBuffer = await file.arrayBuffer();
  const { value: html, messages } = await mammoth.convertToHtml({ arrayBuffer });

  const service = buildTurndownService();
  let markdown = service.turndown(html);

  // Clean up Word non-breaking spaces and excessive empty lines
  markdown = markdown
    .replace(/\u00a0/g, ' ')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();

  const warnings = messages
    .filter((m) => m.type === 'warning')
    .map((m) => m.message);

  return { markdown, warnings };
}
