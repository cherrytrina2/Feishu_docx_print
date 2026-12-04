import { useEffect, useState } from 'react';
import ExcelJS from 'exceljs';
import type { ExcelRepeatConfig, Rect } from '../services/excelRepeat/types';
import { parseRange } from '../services/excelRepeat/validate';

interface Props { buffer?: ArrayBuffer; config: ExcelRepeatConfig; activeIndex: number; onChange: (index: number, patch: { sheet: string; range?: string }) => void; onMergeCandidates?: (fields: string[]) => void }
const MAX_ROWS = 200;
const MAX_COLS = 60;

export function ExcelRepeatPreview({ buffer, config, activeIndex, onChange, onMergeCandidates }: Props) {
  const [model, setModel] = useState<ExcelJS.Workbook | null>(null);
  const [sheetName, setSheetName] = useState('');
  const [start, setStart] = useState<{ row: number; col: number } | null>(null);
  const [end, setEnd] = useState<{ row: number; col: number } | null>(null);
  useEffect(() => {
    if (!buffer) { setModel(null); return; }
    let active = true;
    const workbook = new ExcelJS.Workbook();
    void workbook.xlsx.load(buffer).then(() => { if (active) { setModel(workbook); setSheetName(workbook.worksheets[0]?.name ?? ''); } }).catch(() => { if (active) setModel(null); });
    return () => { active = false; };
  }, [buffer]);
  useEffect(() => {
    const preferred = config.regions[activeIndex]?.sheet;
    if (model && preferred && model.getWorksheet(preferred)) setSheetName(preferred);
  }, [activeIndex, model, config.regions]);
  const sheet = model?.getWorksheet(sheetName);
  useEffect(() => {
    const region = config.regions[activeIndex];
    const rect = region && parseRange(region.range);
    const fields = new Set<string>();
    if (sheet && rect) for (let row = rect.top; row <= rect.bottom; row++) for (let col = rect.left; col <= rect.right; col++) {
      const match = String(sheet.getCell(row, col).value ?? '').trim().match(/^\{([^{}|]+)\}$/);
      if (match) fields.add(match[1].trim());
    }
    onMergeCandidates?.([...fields]);
  }, [sheet, activeIndex, config.regions, onMergeCandidates]);
  const rows = Math.min(Math.max((sheet?.actualRowCount ?? 1) + 2, 1), MAX_ROWS);
  const cols = Math.min(Math.max((sheet?.actualColumnCount ?? 1) + 2, 1), MAX_COLS);
  const selected = start && end ? `${columnName(Math.min(start.col, end.col))}${Math.min(start.row, end.row)}:${columnName(Math.max(start.col, end.col))}${Math.max(start.row, end.row)}` : '';
  const commit = () => {
    if (selected) onChange(activeIndex, { sheet: sheetName, range: expandMerges(selected, sheet) });
    setStart(null); setEnd(null);
  };
  return <div className="excel-repeat-preview">
    <label>工作表 <select className="mapping-select" value={sheetName} onChange={(event) => { setSheetName(event.target.value); onChange(activeIndex, { sheet: event.target.value }); }}>
      {(model?.worksheets ?? []).map((item) => <option key={item.id} value={item.name}>{item.name}</option>)}
    </select></label>
    {!buffer ? <div className="mapping-hint">正在读取模板预览…</div> : !sheet ? <div className="mapping-hint">无法读取 Excel 工作表</div> : <>
      <div className="excel-grid-scroll"><table className="excel-grid"><thead><tr><th></th>{Array.from({ length: cols }, (_, i) => <th key={i}>{columnName(i + 1)}</th>)}</tr></thead><tbody>
        {Array.from({ length: rows }, (_, ri) => <tr key={ri}><th>{ri + 1}</th>{Array.from({ length: cols }, (_, ci) => {
          const row = ri + 1, col = ci + 1, cell = sheet.getCell(row, col);
          const merged = cell.isMerged && cell.master.address !== cell.address;
          if (merged) return null;
          const regionIndexes = config.regions.map((region, index) => ({ region, index })).filter(({ region }) => (!region.sheet || region.sheet === sheetName) && rangeHas(region.range, row, col)).map(({ index }) => index);
          const inDrag = Boolean(start && end && row >= Math.min(start.row, end.row) && row <= Math.max(start.row, end.row) && col >= Math.min(start.col, end.col) && col <= Math.max(start.col, end.col));
          const value = cell.text || (typeof cell.value === 'string' || typeof cell.value === 'number' ? String(cell.value) : '');
          const merge = cell.isMerged ? (sheet.model.merges ?? []).map(parseRange).find((rect) => Boolean(rect && row >= rect.top && row <= rect.bottom && col >= rect.left && col <= rect.right)) : null;
          return <td key={ci} colSpan={merge ? merge.right - merge.left + 1 : 1} rowSpan={merge ? merge.bottom - merge.top + 1 : 1} title={`${cell.address}${regionIndexes.length ? ` · ${regionIndexes.map((index) => config.regions[index].id).join('、')}` : ''}`} className={`${regionIndexes.map((index) => `excel-grid-region-${index % 6}`).join(' ')} ${inDrag ? 'excel-grid-selection' : ''}`} onMouseDown={(event) => { event.preventDefault(); setStart({ row, col }); setEnd({ row, col }); }} onMouseEnter={() => { if (start) setEnd({ row, col }); }} onMouseUp={commit}>{value}</td>;
        })}</tr>)}
      </tbody></table></div>
      {(sheet.actualRowCount > rows || sheet.actualColumnCount > cols) && <div className="mapping-hint">预览最多显示 {rows} 行 × {cols} 列。</div>}
      {selected && <button type="button" className="btn-secondary btn-sm" onClick={commit}>应用范围 {selected}</button>}
    </>}
  </div>;
}

function rangeHas(range: string, row: number, col: number): boolean { const rect = parseRange(range); return Boolean(rect && row >= rect.top && row <= rect.bottom && col >= rect.left && col <= rect.right); }
function expandMerges(range: string, sheet?: ExcelJS.Worksheet): string {
  const parsed = parseRange(range);
  if (!parsed || !sheet) return range;
  let rect: Rect = parsed;
  let changed = true;
  const merges = (sheet.model.merges ?? []).map(parseRange).filter((item): item is Rect => Boolean(item));
  while (changed) {
    changed = false;
    for (const merge of merges) if (rect.top <= merge.bottom && rect.bottom >= merge.top && rect.left <= merge.right && rect.right >= merge.left) {
      const next = { top: Math.min(rect.top, merge.top), left: Math.min(rect.left, merge.left), bottom: Math.max(rect.bottom, merge.bottom), right: Math.max(rect.right, merge.right) };
      if (next.top !== rect.top || next.left !== rect.left || next.bottom !== rect.bottom || next.right !== rect.right) { rect = next; changed = true; }
    }
  }
  return `${columnName(rect.left)}${rect.top}:${columnName(rect.right)}${rect.bottom}`;
}
function columnName(number: number): string { let name = ''; while (number) { const remainder = (number - 1) % 26; name = String.fromCharCode(65 + remainder) + name; number = Math.floor((number - 1) / 26); } return name; }
