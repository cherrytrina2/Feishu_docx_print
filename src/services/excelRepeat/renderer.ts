import ExcelJS from 'exceljs';
import type { EngineRecord, ExcelRepeatConfig, RepeatRegion, Rect, SheetLayout } from './types';
import { evaluatePlaceholder } from './placeholder';
import { groupInstances, orderInstances, splitFiles } from './grouping';
import { offsetRect, parseRange, rectAddress, preflightRegions, validateStatic } from './validate';

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
type RegionPlan = { region: RepeatRegion; sheet: ExcelJS.Worksheet; sheetName: string; rect: Rect; instances: EngineRecord[][]; targets: Rect[] };
type FilePlan = { name: string; workbook: ExcelJS.Workbook; records: EngineRecord[]; plans: RegionPlan[]; snapshots: RegionSnapshot[] };
export interface ExcelRepeatPlan {
  files: Array<{ name: string; regions: Array<{ id: string; instanceCount: number; recordCount: number; titles: string[] }> }>;
  warnings: string[];
  errors: string[];
  internal: FilePlan[];
}

export async function planExcelRepeat(
  templateBuffer: ArrayBuffer,
  records: EngineRecord[],
  config: ExcelRepeatConfig,
  templateName: string,
): Promise<ExcelRepeatPlan> {
  const fileGroups = splitFiles(records, config.splitFileBy);
  const files: FilePlan[] = [];
  const summaries: ExcelRepeatPlan['files'] = [];
  const warnings: string[] = [];
  const usedNames = new Map<string, number>();
  for (let index = 0; index < fileGroups.length; index++) {
    const fileRecords = fileGroups[index];
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(templateBuffer);
    const layouts = workbook.worksheets.map(readLayout);
    const staticErrors = validateStatic(config, layouts);
    if (staticErrors.length) throw new Error(staticErrors.join('\n'));
    const plans = config.regions.map((region): RegionPlan => {
      const sheet = region.sheet ? workbook.getWorksheet(region.sheet)! : workbook.worksheets[0];
      const rect = parseRange(region.range)!;
      const groups = orderInstances(groupInstances(fileRecords, region), region.orderBy ?? []);
      const height = rect.bottom - rect.top + 1;
      const width = rect.right - rect.left + 1;
      const targets = groups.map((_, k) => k === 0 ? rect : offsetRect(rect,
        region.direction === 'down' ? k * height : 0,
        region.direction === 'right' ? k * (width + (region.gap ?? 0)) : 0));
      return { region, sheet, sheetName: sheet.name, rect, instances: groups.map((group) => group.records), targets };
    });
    const outputName = uniqueName(renderFileName(config.fileName, templateName, index + 1, fileRecords, warnings), usedNames);
    warnings.push(...preflightRegions(plans, layouts, index + 1, `${outputName}.xlsx`));
    const snapshots = plans.map(snapshotRegion);
    fillFileLevel(workbook, plans, fileRecords, warnings);
    for (let p = 0; p < plans.length; p++) writeRegion(plans[p], snapshots[p], fileRecords, warnings);
    files.push({ name: `${outputName}.xlsx`, workbook, records: fileRecords, plans, snapshots });
    summaries.push({ name: `${outputName}.xlsx`, regions: plans.map((plan) => ({
      id: plan.region.id,
      instanceCount: plan.instances.length,
      recordCount: plan.instances.reduce((count, instance) => count + instance.length, 0),
      titles: plan.targets.map((target) => firstText(plan.sheet, target)),
    })) });
  }
  return { files: summaries, warnings: [...new Set(warnings)], errors: [], internal: files };
}

function firstText(sheet: ExcelJS.Worksheet, rect: Rect): string {
  for (let row = rect.top; row <= rect.bottom; row++) for (let col = rect.left; col <= rect.right; col++) {
    const value = sheet.getCell(row, col).text.trim();
    if (value) return value;
  }
  return '';
}

export async function renderExcelRepeat(
  templateBuffer: ArrayBuffer,
  records: EngineRecord[],
  config: ExcelRepeatConfig,
  templateName: string,
): Promise<{ files: Array<{ name: string; blob: Blob }>; warnings: string[] }> {
  const plan = await planExcelRepeat(templateBuffer, records, config, templateName);
  const files: Array<{ name: string; blob: Blob }> = [];
  for (const file of plan.internal) {
    const output = await file.workbook.xlsx.writeBuffer();
    files.push({ name: file.name, blob: new Blob([output], { type: XLSX_MIME }) });
  }
  return { files, warnings: [...new Set(plan.warnings)] };
}

type CellSnapshot = { row: number; col: number; value: unknown; style: ExcelJS.Style; mergeAnchor: boolean };
type RegionSnapshot = { cells: CellSnapshot[]; merges: Rect[]; widths: Array<number | undefined>; heights: Array<number | undefined> };

function snapshotRegion(plan: RegionPlan): RegionSnapshot {
  const { rect, sheet } = plan;
  const cells: CellSnapshot[] = [];
  for (let row = rect.top; row <= rect.bottom; row++) for (let col = rect.left; col <= rect.right; col++) {
    const cell = sheet.getCell(row, col);
    const mergeAnchor = !cell.isMerged || cell.master.address === cell.address;
    cells.push({ row, col, value: cloneValue(cell.value), style: cloneValue(cell.style) as ExcelJS.Style, mergeAnchor });
  }
  const merges = (sheet.model.merges ?? []).map((merge) => parseRange(merge)).filter((merge): merge is Rect => Boolean(merge && containsRect(rect, merge)));
  const widths: Array<number | undefined> = [];
  for (let col = rect.left; col <= rect.right; col++) widths.push(sheet.getColumn(col).width);
  const heights: Array<number | undefined> = [];
  for (let row = rect.top; row <= rect.bottom; row++) heights.push(sheet.getRow(row).height);
  return { cells, merges, widths, heights };
}

function writeRegion(plan: RegionPlan, snapshot: RegionSnapshot, fileRecords: EngineRecord[], warnings: string[]): void {
  const { region, sheet, rect, instances } = plan;
  if (!instances.length) {
    clearRect(sheet, rect);
    return;
  }
  for (let k = 0; k < instances.length; k++) {
    const target = plan.targets[k];
    const rowOffset = target.top - rect.top;
    const colOffset = target.left - rect.left;
    for (const cell of snapshot.cells) {
      const dest = sheet.getCell(cell.row + rowOffset, cell.col + colOffset);
      dest.style = cloneValue(cell.style) as ExcelJS.Style;
      if (cell.mergeAnchor) dest.value = renderCellValue(cell.value, instances[k], fileRecords, instances.length, true, warnings) as ExcelJS.CellValue;
    }
    if (k > 0) for (const merge of snapshot.merges) {
      const shifted = offsetRect(merge, rowOffset, colOffset);
      sheet.mergeCells(rectAddress(shifted));
    }
  }
  copyDimensions(plan, snapshot);
  if (region.direction === 'down' && region.mergeDown?.length) mergeRepeatedValues(plan, snapshot);
}

function fillFileLevel(workbook: ExcelJS.Workbook, plans: RegionPlan[], fileRecords: EngineRecord[], warnings: string[]): void {
  for (const sheet of workbook.worksheets) sheet.eachRow({ includeEmpty: false }, (row) => row.eachCell({ includeEmpty: false }, (cell) => {
    if (plans.some((plan) => plan.sheet.name === sheet.name && inside(plan.rect, cell.fullAddress.row, cell.fullAddress.col))) return;
    if (typeof cell.value === 'string' && cell.value.includes('{') || getRichTextRuns(cell.value)?.some((run) => run.text.includes('{')))
      cell.value = renderCellValue(cell.value, fileRecords, fileRecords, 0, false, warnings) as ExcelJS.CellValue;
  }));
}

function renderCellValue(value: unknown, instance: EngineRecord[], fileRecords: EngineRecord[], count: number, inRegion: boolean, warnings: string[]): unknown {
  const runs = getRichTextRuns(value);
  const source = typeof value === 'string' ? value : runs?.map((run) => run.text).join('');
  if (source === undefined) return cloneValue(value);
  const whole = source.match(/^\{([^{}]+)\}$/);
  if (whole && !whole[1].includes('|')) {
    const field = whole[1].trim();
    const raw = instance[0]?.raw[field];
    if (typeof raw === 'number' && Number.isFinite(raw)) return raw;
  }
  if (runs) return { richText: replaceRichTextRuns(runs, source, (tag) => evaluatePlaceholder(tag, { records: instance, fileRecords, instanceCount: count, inRegion, warnings })) };
  return replaceText(source, instance, fileRecords, count, inRegion, warnings);
}

type RichRun = { text: string; [key: string]: unknown };
function getRichTextRuns(value: unknown): RichRun[] | null {
  if (!value || typeof value !== 'object' || !('richText' in value)) return null;
  const runs = (value as { richText?: unknown }).richText;
  return Array.isArray(runs) && runs.every((run) => run && typeof run === 'object' && typeof (run as RichRun).text === 'string') ? runs as RichRun[] : null;
}
function replaceRichTextRuns(runs: RichRun[], source: string, evaluate: (tag: string) => string): RichRun[] {
  const output: RichRun[] = [];
  const appendRange = (start: number, end: number) => {
    let offset = 0;
    for (const run of runs) {
      const runEnd = offset + run.text.length;
      const from = Math.max(start, offset);
      const to = Math.min(end, runEnd);
      if (to > from) output.push({ ...run, text: run.text.slice(from - offset, to - offset) });
      offset = runEnd;
    }
  };
  const styleAt = (index: number) => {
    let offset = 0;
    for (const run of runs) { if (index < offset + run.text.length) return run; offset += run.text.length; }
    return runs[0] ?? { text: '' };
  };
  let cursor = 0;
  for (const match of source.matchAll(/\{([^{}]+)\}/g)) {
    const start = match.index ?? 0;
    appendRange(cursor, start);
    const replacement = evaluate(match[0]);
    if (replacement) output.push({ ...styleAt(start + 1), text: replacement });
    cursor = start + match[0].length;
  }
  appendRange(cursor, source.length);
  return output.length ? output : [{ text: '' }];
}

function replaceText(source: string, records: EngineRecord[], fileRecords: EngineRecord[], count: number, inRegion: boolean, warnings: string[]): string {
  return source.replace(/\{([^{}]+)\}/g, (tag) => evaluatePlaceholder(tag, { records, fileRecords, instanceCount: count, inRegion, warnings }));
}

function mergeRepeatedValues(plan: RegionPlan, snapshot: RegionSnapshot): void {
  const { region, rect, sheet, instances } = plan;
  const fields = region.mergeDown ?? [];
  for (const field of fields) {
    const source = snapshot.cells.find((cell) => cell.value === `{${field}}`);
    if (!source) continue;
    let start = 0;
    while (start < instances.length) {
      const value = instances[start]?.[0]?.text[field] ?? '';
      let end = start + 1;
      while (end < instances.length && normalizeForMerge(instances[end]?.[0]?.text[field] ?? '') === normalizeForMerge(value)) end++;
      if (end - start > 1) {
        const top = source.row + start * (rect.bottom - rect.top + 1);
        const bottom = source.row + (end - 1) * (rect.bottom - rect.top + 1);
        sheet.mergeCells(top, source.col, bottom, source.col);
        sheet.getCell(top, source.col).value = value;
      }
      start = end;
    }
  }
}

function copyDimensions(plan: RegionPlan, snapshot: RegionSnapshot): void {
  const { region, sheet, targets } = plan;
  for (let k = 1; k < targets.length; k++) {
    const target = targets[k];
    if (region.direction === 'right') for (let i = 0; i < snapshot.widths.length; i++) {
      const column = sheet.getColumn(target.left + i);
      if (column.width === undefined && snapshot.widths[i] !== undefined) column.width = snapshot.widths[i];
    }
    else for (let i = 0; i < snapshot.heights.length; i++) {
      const row = sheet.getRow(target.top + i);
      const height = snapshot.heights[i];
      if (row.height === undefined && height !== undefined) row.height = height;
    }
  }
}

function readLayout(sheet: ExcelJS.Worksheet): SheetLayout {
  const cells: SheetLayout['cells'] = [];
  sheet.eachRow({ includeEmpty: true }, (row) => row.eachCell({ includeEmpty: true }, (cell) => {
    if (cell.value !== null && cell.value !== undefined || Object.keys(cell.style ?? {}).length) cells.push({ address: cell.address, value: cell.value, style: cell.style });
  }));
  const merges = (sheet.model.merges ?? []).map((range) => ({ range, rect: parseRange(range)! })).filter((merge) => merge.rect);
  const sheetModel = sheet.model as unknown as { dataValidations?: Record<string, unknown> };
  const validationRanges = Object.keys(sheetModel.dataValidations ?? {});
  const conditionalRanges = ((sheet as unknown as { conditionalFormattings?: Array<{ ref?: string }> }).conditionalFormattings ?? [])
    .map((item) => item.ref).filter((ref): ref is string => Boolean(ref));
  return { name: sheet.name, cells, merges, validationRanges, conditionalRanges };
}

function clearRect(sheet: ExcelJS.Worksheet, rect: Rect): void {
  for (const merge of [...(sheet.model.merges ?? [])]) {
    const mergeRect = parseRange(merge);
    if (mergeRect && inside(rect, mergeRect.top, mergeRect.left) && inside(rect, mergeRect.bottom, mergeRect.right)) sheet.unMergeCells(merge);
  }
  for (let row = rect.top; row <= rect.bottom; row++) for (let col = rect.left; col <= rect.right; col++) sheet.getCell(row, col).value = null;
}

function renderFileName(pattern: string | undefined, templateName: string, index: number, records: EngineRecord[], warnings: string[]): string {
  const source = pattern?.trim() || `${templateName}_${index}`;
  const rendered = source.replace(/\{([^{}]+)\}/g, (tag) => evaluatePlaceholder(tag, { records, fileRecords: records, instanceCount: 1, inRegion: false, warnings }));
  return sanitizeName(rendered) || `${templateName}_${index}`;
}
function uniqueName(name: string, used: Map<string, number>): string { const count = (used.get(name) ?? 0) + 1; used.set(name, count); return count === 1 ? name : `${name}_${count}`; }
function sanitizeName(name: string): string { return name.replace(/[\\/:*?"<>|]/g, '_').trim().replace(/\.xlsx$/i, ''); }
function cloneValue<T>(value: T): T { if (value instanceof Date) return new Date(value.getTime()) as T; if (value === undefined || value === null) return value; return JSON.parse(JSON.stringify(value)) as T; }
function inside(rect: Rect, row: number, col: number): boolean { return row >= rect.top && row <= rect.bottom && col >= rect.left && col <= rect.right; }
function containsRect(a: Rect, b: Rect): boolean { return a.top <= b.top && a.left <= b.left && a.bottom >= b.bottom && a.right >= b.right; }
function normalizeForMerge(value: string): string { return value.replace(/\r\n?/g, '\n').trim(); }
