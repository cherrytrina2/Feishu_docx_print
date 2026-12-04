import type { ExcelRepeatConfig, Rect, RepeatRegion, SheetLayout } from './types';

const MAX_ROW = 1_048_576;
const MAX_COL = 16_384;

export function parseExcelRepeatConfig(jsonText: string):
  | { ok: true; config: ExcelRepeatConfig; warnings: string[] }
  | { ok: false; errors: string[] } {
  let value: unknown;
  try { value = JSON.parse(jsonText); } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    const position = message.match(/position\s+(\d+)/i)?.[1];
    if (position) {
      const prefix = jsonText.slice(0, Number(position));
      const line = prefix.split('\n').length;
      const column = prefix.length - prefix.lastIndexOf('\n');
      return { ok: false, errors: [`JSON 格式错误（第 ${line} 行，第 ${column} 列）：${message}`] };
    }
    return { ok: false, errors: [`JSON 格式错误：${message}`] };
  }
  const errors: string[] = [];
  const warnings: string[] = [];
  if (!value || typeof value !== 'object' || Array.isArray(value)) return { ok: false, errors: ['配置必须是 JSON 对象'] };
  const config = value as Record<string, unknown>;
  const allowed = new Set(['version', 'splitFileBy', 'fileName', 'regions']);
  for (const key of Object.keys(config)) if (!allowed.has(key)) warnings.push(`忽略未知配置字段：${key}`);
  if (config.version !== 1) errors.push(`不支持的配置版本 ${String(config.version ?? '（缺失）')}，当前插件支持 1`);
  if (config.splitFileBy !== undefined && !stringArray(config.splitFileBy)) errors.push('splitFileBy 必须是字符串数组');
  if (config.fileName !== undefined && typeof config.fileName !== 'string') errors.push('fileName 必须是字符串');
  if (!Array.isArray(config.regions)) errors.push('regions 必须是数组');
  const ids = new Set<string>();
  if (Array.isArray(config.regions)) config.regions.forEach((value, index) => {
    const path = `regions[${index}]`;
    if (!value || typeof value !== 'object' || Array.isArray(value)) { errors.push(`${path} 必须是对象`); return; }
    const region = value as Record<string, unknown>;
    const allowedRegion = new Set(['id', 'sheet', 'range', 'direction', 'groupBy', 'orderBy', 'mergeDown', 'gap', 'strictStyle']);
    for (const key of Object.keys(region)) if (!allowedRegion.has(key)) warnings.push(`忽略未知配置字段：${path}.${key}`);
    if (typeof region.id !== 'string' || !region.id.trim()) errors.push(`${path}.id 必须是非空字符串`);
    else if (ids.has(region.id)) errors.push(`${path}.id 重复：${region.id}`); else ids.add(region.id);
    if (region.sheet !== undefined && typeof region.sheet !== 'string') errors.push(`${path}.sheet 必须是字符串`);
    if (typeof region.range !== 'string' || !parseRange(region.range)) errors.push(`${path}.range 不是有效的 A1 范围`);
    if (region.direction !== 'right' && region.direction !== 'down') errors.push(`${path}.direction 必须是 "right" 或 "down"`);
    for (const key of ['groupBy', 'orderBy', 'mergeDown']) if (region[key] !== undefined && !stringArray(region[key])) errors.push(`${path}.${key} 必须是字符串数组`);
    if (region.gap !== undefined && (!Number.isInteger(region.gap) || (region.gap as number) < 0)) errors.push(`${path}.gap 必须是非负整数`);
    if (region.strictStyle !== undefined && typeof region.strictStyle !== 'boolean') errors.push(`${path}.strictStyle 必须是布尔值`);
  });
  if (errors.length) return { ok: false, errors };
  return { ok: true, config: value as ExcelRepeatConfig, warnings };
}

export function parseRange(address: string): Rect | null {
  const match = address.trim().toUpperCase().match(/^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/);
  if (!match) return null;
  const left = columnNumber(match[1]);
  const top = Number(match[2]);
  const right = match[3] ? columnNumber(match[3]) : left;
  const bottom = match[4] ? Number(match[4]) : top;
  if (left < 1 || right > MAX_COL || top < 1 || bottom > MAX_ROW || right < left || bottom < top) return null;
  return { top, left, bottom, right };
}

export function validateStatic(config: ExcelRepeatConfig, sheets: SheetLayout[]): string[] {
  const errors: string[] = [];
  const ranges: Array<{ region: RepeatRegion; rect: Rect; sheet: SheetLayout }> = [];
  for (const region of config.regions) {
    if (region.gap !== undefined && region.direction !== 'right') errors.push(`区域 ${region.id} 的 gap 只能用于 right 方向`);
    const sheet = region.sheet ? sheets.find((candidate) => candidate.name === region.sheet) : sheets[0];
    if (!sheet) { errors.push(region.sheet ? `区域 ${region.id} 找不到工作表“${region.sheet}”；现有工作表：${sheets.map((item) => item.name).join('、')}` : `区域 ${region.id} 找不到默认工作表`); continue; }
    const rect = parseRange(region.range);
    if (!rect) { errors.push(`区域 ${region.id} 的范围 ${region.range} 无效`); continue; }
    for (const merge of sheet.merges) if (intersects(rect, merge.rect) && !contains(rect, merge.rect)) errors.push(`区域 ${region.id} 范围 ${region.range} 与合并区域 ${merge.range} 边界交叉`);
    if (region.mergeDown?.length) {
      if (region.direction !== 'down') errors.push(`区域 ${region.id} 的 mergeDown 只能用于 down 方向`);
      if (rect.bottom !== rect.top) errors.push(`区域 ${region.id} 使用 mergeDown 时样板范围必须只有一行`);
      for (const field of region.mergeDown) {
        const found = sheet.cells.filter((cell) => inside(rect, cell.address) && typeof cell.value === 'string' && cell.value.trim() === `{${field}}`);
        if (found.length !== 1) errors.push(`区域 ${region.id} 的 mergeDown 字段“${field}”必须在样板范围内且仅出现一次整格 {${field}} 占位符`);
        else {
          const cell = parseRange(found[0].address)!;
          const merged = sheet.merges.find((merge) => intersects(cell, merge.rect));
          if (merged) errors.push(`区域 ${region.id} 的 mergeDown 字段“${field}”所在单元格 ${found[0].address} 不能位于合并单元格 ${merged.range} 内`);
        }
      }
    }
    for (const previous of ranges.filter((item) => item.sheet.name === sheet.name)) if (intersects(rect, previous.rect)) errors.push(`区域 ${region.id} 与区域 ${previous.region.id} 的样板范围重叠`);
    ranges.push({ region, rect, sheet });
  }
  return errors;
}

export interface PlannedRegion {
  region: RepeatRegion;
  sheetName: string;
  rect: Rect;
  targets: Rect[];
}

export function preflightRegions(plans: PlannedRegion[], layouts: SheetLayout[], fileIndex: number, fileName: string): string[] {
  const errors: string[] = [];
  const warnings: string[] = [];
  for (const plan of plans) for (let k = 1; k < plan.targets.length; k++) {
    const target = plan.targets[k];
    if (target.bottom > MAX_ROW || target.right > MAX_COL) {
      errors.push(`文件 ${fileName}（第 ${fileIndex} 个），区域 ${plan.region.id} 生成范围 ${rectAddress(target)} 超出 Excel 行列上限`);
      continue;
    }
    for (const other of plans) if (intersects(target, other.rect)) {
      errors.push(`文件 ${fileName}（第 ${fileIndex} 个），区域 ${plan.region.id} 目标 ${rectAddress(target)} 与区域 ${other.region.id} 样板 ${rectAddress(other.rect)} 冲突`);
    }
    for (const other of plans) for (const otherTarget of other.targets.slice(1)) {
      if (other === plan && otherTarget === target) continue;
      if (intersects(target, otherTarget)) errors.push(`文件 ${fileName}（第 ${fileIndex} 个），区域 ${plan.region.id} 目标 ${rectAddress(target)} 与区域 ${other.region.id} 目标 ${rectAddress(otherTarget)} 冲突`);
    }
    const layout = layouts.find((item) => item.name === plan.sheetName);
    if (!layout) { errors.push(`文件 ${fileName}，区域 ${plan.region.id} 找不到工作表“${plan.sheetName}”`); continue; }
    const collisions: string[] = [];
    const styles: string[] = [];
    for (const cell of layout.cells) {
      const cellRect = parseRange(cell.address);
      if (!cellRect || !intersects(target, cellRect) || contains(plan.rect, cellRect)) continue;
      if (cell.value !== null && cell.value !== undefined && cell.value !== '') collisions.push(cell.address);
      else if (cell.style && Object.keys(cell.style as object).length > 0) styles.push(cell.address);
    }
    for (const merge of layout.merges) if (intersects(target, merge.rect)) collisions.push(merge.range);
    if (collisions.length) errors.push(`文件 ${fileName}（第 ${fileIndex} 个），区域 ${plan.region.id} 生成范围 ${rectAddress(target)} 与已有内容冲突：${collisions.slice(0, 5).join('、')}${collisions.length > 5 ? `等 ${collisions.length - 5} 处` : ''}`);
    if (styles.length && plan.region.strictStyle) errors.push(`文件 ${fileName}（第 ${fileIndex} 个），区域 ${plan.region.id} 目标区域含已有样式：${styles.slice(0, 5).join('、')}`);
    else if (styles.length) warnings.push(`文件 ${fileName}（第 ${fileIndex} 个），区域 ${plan.region.id} 将覆盖 ${styles.length} 个有样式的空单元格`);
    const ruleRanges = [...(layout.validationRanges ?? []), ...(layout.conditionalRanges ?? [])];
    if (ruleRanges.some((range) => rangeOverlaps(target, range))) warnings.push(`文件 ${fileName}（第 ${fileIndex} 个），区域 ${plan.region.id} 目标范围 ${rectAddress(target)} 与数据验证或条件格式相交；相关规则不会复制`);
  }
  if (errors.length) throw new Error(errors.join('\n'));
  return warnings;
}

export function rectAddress(rect: Rect): string {
  return `${columnName(rect.left)}${rect.top}:${columnName(rect.right)}${rect.bottom}`;
}
export function offsetRect(rect: Rect, rowOffset: number, colOffset: number): Rect {
  return { top: rect.top + rowOffset, bottom: rect.bottom + rowOffset, left: rect.left + colOffset, right: rect.right + colOffset };
}
export function intersects(a: Rect, b: Rect): boolean { return a.top <= b.bottom && a.bottom >= b.top && a.left <= b.right && a.right >= b.left; }
export function contains(a: Rect, b: Rect): boolean { return a.top <= b.top && a.left <= b.left && a.bottom >= b.bottom && a.right >= b.right; }
function inside(rect: Rect, address: string): boolean { const cell = parseRange(address); return Boolean(cell && contains(rect, cell)); }
function rangeOverlaps(rect: Rect, address: string): boolean {
  return address.split(/\s+/).filter(Boolean).some((part) => {
    const range = parseRange(part);
    return Boolean(range && intersects(rect, range));
  });
}
function stringArray(value: unknown): value is string[] { return Array.isArray(value) && value.every((item) => typeof item === 'string'); }
function columnNumber(value: string): number { return [...value].reduce((number, char) => number * 26 + char.charCodeAt(0) - 64, 0); }
function columnName(value: number): string { let name = ''; while (value) { const remainder = (value - 1) % 26; name = String.fromCharCode(65 + remainder) + name; value = Math.floor((value - 1) / 26); } return name; }
