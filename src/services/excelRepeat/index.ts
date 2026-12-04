import ExcelJS from 'exceljs';
import type { TemplateMeta, RecordRenderData } from '../../types';
import { buildEngineRecord } from './textRecord';
import { parseExcelRepeatConfig, validateStatic } from './validate';
import { planExcelRepeat, renderExcelRepeat } from './renderer';
import type { ExcelRepeatConfig, SheetLayout } from './types';

export { parseExcelRepeatConfig } from './validate';
export type { ExcelRepeatConfig, RepeatRegion } from './types';
export { planExcelRepeat } from './renderer';

export async function validateExcelRepeatTemplate(buffer: ArrayBuffer, config: ExcelRepeatConfig): Promise<string[]> {
  const workbook = new ExcelJS.Workbook();
  try { await workbook.xlsx.load(buffer); } catch (error) { return [`无法读取 Excel 模板：${error instanceof Error ? error.message : String(error)}`]; }
  return validateStatic(config, workbook.worksheets.map((sheet): SheetLayout => ({
    name: sheet.name,
    cells: sheetCells(sheet),
    merges: (sheet.model.merges ?? []).map((range) => ({ range, rect: rangeToRect(range) })).filter((item): item is { range: string; rect: NonNullable<ReturnType<typeof rangeToRect>> } => Boolean(item.rect)),
  })));
}

export async function renderExcelRepeatRecords(
  buffer: ArrayBuffer,
  records: RecordRenderData[],
  meta: TemplateMeta,
  config: ExcelRepeatConfig,
) {
  const json = typeof config === 'string' ? config : JSON.stringify(config);
  const parsed = parseExcelRepeatConfig(json);
  if (!parsed.ok) throw new Error(parsed.errors.join('\n'));
  const errors = await validateExcelRepeatTemplate(buffer, parsed.config);
  if (errors.length) throw new Error(errors.join('\n'));
  const result = await renderExcelRepeat(buffer, records.map((record) => buildEngineRecord(record, meta)), parsed.config, meta.name);
  return { ...result, warnings: [...parsed.warnings, ...result.warnings] };
}

export async function planExcelRepeatRecords(
  buffer: ArrayBuffer,
  records: RecordRenderData[],
  meta: TemplateMeta,
  config: ExcelRepeatConfig,
) {
  const parsed = parseExcelRepeatConfig(typeof config === 'string' ? config : JSON.stringify(config));
  if (!parsed.ok) throw new Error(parsed.errors.join('\n'));
  const result = await planExcelRepeat(buffer, records.map((record) => buildEngineRecord(record, meta)), parsed.config, meta.name);
  return { ...result, internal: undefined, warnings: [...parsed.warnings, ...result.warnings] };
}

function sheetCells(sheet: ExcelJS.Worksheet): SheetLayout['cells'] {
  const cells: SheetLayout['cells'] = [];
  sheet.eachRow({ includeEmpty: true }, (row) => row.eachCell({ includeEmpty: true }, (cell) => {
    if (cell.value !== null && cell.value !== undefined || Object.keys(cell.style ?? {}).length) cells.push({ address: cell.address, value: cell.value, style: cell.style });
  }));
  return cells;
}
function rangeToRect(range: string) {
  const match = range.match(/^\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/i);
  if (!match) return null;
  const col = (text: string) => [...text.toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
  return { top: Number(match[2]), left: col(match[1]), bottom: Number(match[4]), right: col(match[3]) };
}
