import ExcelJS from 'exceljs';
import type { RenderResult } from '../types';

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
type RichTextRun = { text: string; [key: string]: unknown };

export async function renderExcelTemplate(
  templateBuffer: ArrayBuffer,
  data: Record<string, unknown>,
): Promise<RenderResult> {
  try {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(templateBuffer);
    for (const worksheet of workbook.worksheets) {
      worksheet.eachRow((row) => row.eachCell((cell) => {
        const richText = getRichTextRuns(cell.value);
        const source = typeof cell.value === 'string'
          ? cell.value
          : richText?.map((run) => run.text).join('');
        if (source === undefined) return;
        const wholeCell = source.match(/^\{([^{}]+)\}$/);
        if (wholeCell) {
          const value = data[wholeCell[1].trim()];
          const output = typeof value === 'number' ? value : formatValue(value);
          if (typeof output === 'string' && output.includes('\n')) {
            cell.alignment = { ...cell.alignment, wrapText: true };
          }
          cell.value = richText && typeof output === 'string'
            ? { richText: [{ ...styleForTag(richText, source, wholeCell.index ?? 0), text: output }] } as ExcelJS.CellValue
            : output;
          return;
        }
        const replaced = source.replace(/\{([^{}]+)\}/g, (_tag, rawName: string) => {
          const name = rawName.trim();
          return formatValue(data[name]);
        });
        if (replaced === source) return;
        if (replaced.includes('\n')) cell.alignment = { ...cell.alignment, wrapText: true };
        cell.value = richText
          ? { richText: replaceRichTextRuns(richText, source, data) } as ExcelJS.CellValue
          : replaced;
      }));
    }
    const output = await workbook.xlsx.writeBuffer();
    return { ok: true, blob: new Blob([output], { type: XLSX_MIME }) };
  } catch (error) {
    return {
      ok: false,
      errors: [{ message: `Excel 模板渲染失败：${error instanceof Error ? error.message : String(error)}` }],
    };
  }
}

function getRichTextRuns(value: unknown): RichTextRun[] | null {
  if (!value || typeof value !== 'object' || !('richText' in value)) return null;
  const runs = (value as { richText?: unknown }).richText;
  return Array.isArray(runs) && runs.every((run) => run && typeof run === 'object' && typeof (run as RichTextRun).text === 'string')
    ? runs as RichTextRun[]
    : null;
}

function replaceRichTextRuns(
  runs: RichTextRun[],
  source: string,
  data: Record<string, unknown>,
): RichTextRun[] {
  const result: RichTextRun[] = [];
  const appendRange = (start: number, end: number) => {
    let offset = 0;
    for (const run of runs) {
      const runEnd = offset + run.text.length;
      const from = Math.max(start, offset);
      const to = Math.min(end, runEnd);
      if (to > from) result.push({ ...run, text: run.text.slice(from - offset, to - offset) });
      offset = runEnd;
    }
  };
  let cursor = 0;
  for (const match of source.matchAll(/\{([^{}]+)\}/g)) {
    const start = match.index ?? 0;
    appendRange(cursor, start);
    const replacement = formatValue(data[match[1].trim()]);
    if (replacement) result.push({ ...styleForTag(runs, source, start), text: replacement });
    cursor = start + match[0].length;
  }
  appendRange(cursor, source.length);
  return result.length ? result : [{ text: '' }];
}

function styleForTag(runs: RichTextRun[], source: string, tagStart: number): RichTextRun {
  const charIndex = tagStart + 1;
  let offset = 0;
  for (const run of runs) {
    if (charIndex < offset + run.text.length) return run;
    offset += run.text.length;
  }
  return runs[0] ?? { text: source };
}

function formatValue(value: unknown): string {
  if (value === null || value === undefined) return '';
  if (typeof value === 'string' || typeof value === 'number') return String(value);
  if (typeof value === 'boolean') return value ? '是' : '否';
  if (Array.isArray(value)) {
    return value
      .map(formatValue)
      .filter(Boolean)
      .map((part) => part.replace(/^[\r\n]+|[\r\n]+$/g, ''))
      .filter(Boolean)
      .join('\n');
  }
  if (typeof value === 'object') {
    const object = value as Record<string, unknown>;
    return formatValue(object.text ?? object.name ?? object.value ?? object.content ?? '');
  }
  return String(value);
}
