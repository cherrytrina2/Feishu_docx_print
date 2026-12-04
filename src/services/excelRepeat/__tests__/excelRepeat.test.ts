import { describe, expect, it } from 'vitest';
import ExcelJS from 'exceljs';
import { readFileSync } from 'node:fs';
import { FieldType } from '@lark-base-open/js-sdk';
import { groupInstances, orderInstances, splitFiles } from '../grouping';
import { evaluatePlaceholder } from '../placeholder';
import { parseExcelRepeatConfig, validateStatic } from '../validate';
import { planExcelRepeat, renderExcelRepeat } from '../renderer';
import { buildEngineRecord } from '../textRecord';
import { renderExcelTemplate } from '../../excelTemplateRenderer';
import { DOCKET_REPEAT_PRESET } from '../../../config/docketRepeat';
import { applyDateOnly } from '../../../core/dateOnly';
import { resolveFileNamePattern } from '../../../core/fileNamePattern';
import type { EngineRecord, ExcelRepeatConfig } from '../types';

const record = (text: Record<string, string>, raw: Record<string, unknown> = {}): EngineRecord => ({ text, raw });

describe('grouping', () => {
  it('keeps first-seen order and groups normalized blank values', () => {
    const records = [record({ Key: ' A ' }), record({ Key: '' }), record({ Key: 'A' }), record({})];
    expect(splitFiles(records, ['Key']).map((group) => group.length)).toEqual([2, 2]);
  });

  it('reorders nested keys by first occurrence, without lexical sorting', () => {
    const items = [
      { records: [record({ A: 'A1', B: 'B2' })] },
      { records: [record({ A: 'A2', B: 'B1' })] },
      { records: [record({ A: 'A1', B: 'B1' })] },
      { records: [record({ A: 'A2', B: 'B2' })] },
    ];
    expect(orderInstances(items, ['A', 'B']).map((item) => `${item.records[0].text.A}-${item.records[0].text.B}`))
      .toEqual(['A1-B2', 'A1-B1', 'A2-B1', 'A2-B2']);
  });

  it('groups region instances with empty values', () => {
    const config = { id: 'r', range: 'A1', direction: 'down' as const, groupBy: ['Group'] };
    expect(groupInstances([record({ Group: '' }), record({}), record({ Group: 'x' })], config).map((group) => group.records.length)).toEqual([2, 1]);
  });
});

describe('placeholders', () => {
  it('joins unique values and adds prefixes only when the file has multiple prefix values', () => {
    const records = [record({ H: 'H1', M: 'M1' }), record({ H: 'H2', M: 'M2' }), record({ H: 'H1', M: 'M1' })];
    const context = { records, fileRecords: records, instanceCount: 2, inRegion: true, warnings: [] as string[] };
    expect(evaluatePlaceholder('{H|join:sep=/,prefix=M|ifMulti}', context)).toBe('M1-H1/M2-H2');
    expect(evaluatePlaceholder('{H|join|ifMulti}', { ...context, instanceCount: 1 })).toBe('');
  });

  it('parses field names containing punctuation without filters', () => {
    const records = [record({ 'GW/kg': '12.5' })];
    expect(evaluatePlaceholder('{GW/kg}', { records, fileRecords: records, instanceCount: 1, inRegion: false, warnings: [] })).toBe('12.5');
  });
});

describe('record text model', () => {
  it('applies dateOnly before mapping and uses the same text for grouping and output', () => {
    const built = buildEngineRecord({
      recordId: 'r1', label: 'r1', data: { When: '2025-02-03 10:30' },
      fields: [{ name: 'When', type: FieldType.DateTime, fieldId: 'f1', isImage: false, placeholder: '{When}', displayValue: '' }],
    }, { id: 't', name: 't', isBuiltin: false, createdAt: 0, dateOnly: true, fieldMappings: { Alias: 'When' } });
    expect(built.raw.Alias).toBe('2025/02/03');
    expect(built.text.Alias).toBe('2025/02/03');
  });

  it('formats date, created time, and modified time only when enabled', () => {
    const fields = [FieldType.DateTime, FieldType.CreatedTime, FieldType.ModifiedTime].map((type, index) => ({ name: `d${index}`, type }));
    const data = Object.fromEntries(fields.map((field) => [field.name, '2026-12-04 15:30']));
    expect(applyDateOnly(data, fields, true)).toEqual({ d0: '2026/12/04', d1: '2026/12/04', d2: '2026/12/04' });
    expect(applyDateOnly(data, fields, false)).toEqual(data);
  });
});

describe('configuration', () => {
  it('uses the saved export name rule for repeat exports and preserves legacy repeat patterns', () => {
    expect(resolveFileNamePattern('batch-{MAWB}', { fileName: 'old-{HAWB}' })).toBe('batch-{MAWB}');
    expect(resolveFileNamePattern('运费发票-{主单号}-{分单号}', { fileName: '制单信息_{MAWB}' })).toBe('制单信息_{MAWB}');
    expect(resolveFileNamePattern(undefined, { fileName: 'custom_{Key}' })).toBe('custom_{Key}');
  });

  it('reports JSON and version errors', () => {
    expect(parseExcelRepeatConfig('{')).toMatchObject({ ok: false });
    expect(parseExcelRepeatConfig('{"version":2,"regions":[]}')).toMatchObject({ ok: false, errors: [expect.stringContaining('版本')] });
  });

  it('checks sample overlap and mergeDown placeholders', () => {
    const config: ExcelRepeatConfig = { version: 1, regions: [
      { id: 'one', range: 'A1:B1', direction: 'down', mergeDown: ['Missing'] },
      { id: 'two', range: 'B1:C1', direction: 'right' },
    ] };
    const errors = validateStatic(config, [{ name: 'Sheet1', cells: [{ address: 'A1', value: '{Group}' }], merges: [] }]);
    expect(errors.join(' ')).toContain('mergeDown');
    expect(errors.join(' ')).toContain('重叠');
  });

  it('keeps unknown fields through JSON parsing for visual-editor round trips', () => {
    const parsed = parseExcelRepeatConfig(JSON.stringify({ version: 1, futureOption: { enabled: true }, regions: [{ id: 'r1', range: 'A1', direction: 'down', futureRegionOption: 7 }] }));
    expect(parsed.ok).toBe(true);
    if (parsed.ok) expect(parsed.config).toMatchObject({ futureOption: { enabled: true }, regions: [{ futureRegionOption: 7 }] });
  });
});

describe('ExcelJS renderer', () => {
  it('builds the same no-download plan summary used by the renderer', async () => {
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet('Sheet1').getCell('A1').value = '{Name}';
    const template = await workbook.xlsx.writeBuffer();
    const planned = await planExcelRepeat(template as ArrayBuffer, [record({ Name: 'First' }), record({ Name: 'Second' })], {
      version: 1, regions: [{ id: 'items', range: 'A1', direction: 'down', groupBy: ['Name'] }],
    }, 'sample');
    expect(planned.files).toHaveLength(1);
    expect(planned.files[0].regions[0]).toMatchObject({ id: 'items', instanceCount: 2, recordCount: 2, titles: ['First', 'Second'] });
    expect(planned.files[0]).not.toHaveProperty('blob');
  });

  it('renders the built-in docket template across files, right blocks, and merged cargo rows', async () => {
    const source = readFileSync(new URL('../../../../public/templates/docket-template.xlsx', import.meta.url));
    const template = source.buffer.slice(source.byteOffset, source.byteOffset + source.byteLength) as ArrayBuffer;
    const data = [
      { MAWB: 'M1', HAWB: 'H1', MS: 'ms1', MC: 'mc1', Sender: 's1', Receiver: 'c1' },
      { MAWB: 'M2', HAWB: 'H1', MS: 'ms1', MC: 'mc1', Sender: 's1', Receiver: 'c1' },
      { MAWB: 'M1', HAWB: 'H2', MS: 'ms1', MC: 'mc1', Sender: 's1', Receiver: 'c1' },
      { MAWB: 'M3', HAWB: 'H3', MS: 'ms1', MC: 'mc1', Sender: 's2', Receiver: 'c2' },
      { MAWB: 'M4', HAWB: 'H4', MS: 'ms2', MC: 'mc2', Sender: 's3', Receiver: 'c3' },
    ];
    const records = data.map((item) => record({
      MAWB: item.MAWB, HAWB: item.HAWB, '主单发货人-打单': item.MS, '末端代理-打单': item.MC,
      发货人: item.Sender, 收货人: item.Receiver, 通知人: '', '航班号': 'FL1', ETD: '', ETA: '', POL: '', POD: '',
      客户订单号: '', 中文品名: '', 英文品名: '', HS: '', Pallets: '', Cartons: '', 'GW/kg': '', '客服提供计重': '', 'Vol./CBM': '', 尺寸: '',
    }));
    const result = await renderExcelRepeat(template, records, DOCKET_REPEAT_PRESET, '制单信息');
    expect(result.files.map((file) => file.name)).toEqual(['制单信息_M1_M2_M3.xlsx', '制单信息_M4.xlsx']);
    const output = new ExcelJS.Workbook();
    await output.xlsx.load(await result.files[0].blob.arrayBuffer());
    const sheet = output.getWorksheet('制单信息')!;
    expect(sheet.getCell('J1').value).toBe('M1-H1/M2-H1/M1-H2');
    expect(sheet.getCell('S1').value).toBe('M3-H3');
    expect(sheet.getCell('A7').value).toBe('M1');
    expect(sheet.getCell('B7').value).toBe('H1');
    expect(sheet.getCell('B8').value).toBe('H2');
    expect(sheet.getCell('A9').value).toBe('M2');
    expect(sheet.model.merges).toContain('A7:A8');
  });

  it('keeps legacy whole-cell numbers numeric after extracting shared text conversion', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Sheet1');
    sheet.getCell('A1').value = '{Count}';
    sheet.getCell('A1').numFmt = '0.00';
    sheet.getCell('A2').value = 'Item {Name}';
    const input = await workbook.xlsx.writeBuffer();
    const result = await renderExcelTemplate(input as ArrayBuffer, { Count: 4.5, Name: 'Box' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const output = new ExcelJS.Workbook();
    await output.xlsx.load(await result.blob.arrayBuffer());
    const rendered = output.getWorksheet('Sheet1')!;
    expect(rendered.getCell('A1').value).toBe(4.5);
    expect(rendered.getCell('A1').numFmt).toBe('0.00');
    expect(rendered.getCell('A2').value).toBe('Item Box');
  });

  it('replaces placeholders in rich text while retaining run formatting', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Sheet1');
    sheet.getCell('A1').value = { richText: [{ text: 'Name: ', font: { bold: true } }, { text: '{Name}', font: { italic: true } }] };
    const input = await workbook.xlsx.writeBuffer();
    const result = await renderExcelRepeat(input as ArrayBuffer, [record({ Name: 'Box' })], {
      version: 1, regions: [{ id: 'row', range: 'A1:A1', direction: 'down' }],
    }, 'sample');
    const output = new ExcelJS.Workbook();
    await output.xlsx.load(await result.files[0].blob.arrayBuffer());
    const richText = output.getWorksheet('Sheet1')!.getCell('A1').value as ExcelJS.CellRichTextValue;
    expect(richText.richText.map((run) => run.text).join('')).toBe('Name: Box');
    expect(richText.richText[0].font?.bold).toBe(true);
    expect(richText.richText[1].font?.italic).toBe(true);
  });

  it('copies a down region, preserves numeric cells, and merges repeated values', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Sheet1');
    sheet.getCell('A1').value = '{Group}';
    sheet.getCell('B1').value = '{Value}';
    sheet.getCell('A1').style = { font: { bold: true }, border: { bottom: { style: 'thin' } } };
    const input = await workbook.xlsx.writeBuffer();
    const config: ExcelRepeatConfig = { version: 1, regions: [{ id: 'rows', range: 'A1:B1', direction: 'down', mergeDown: ['Group'] }] };
    const result = await renderExcelRepeat(input as ArrayBuffer, [
      record({ Group: 'g1', Value: '3' }, { Group: 'g1', Value: 3 }),
      record({ Group: 'g1', Value: '4' }, { Group: 'g1', Value: 4 }),
    ], config, 'sample');
    const output = new ExcelJS.Workbook();
    await output.xlsx.load(await result.files[0].blob.arrayBuffer());
    const rendered = output.getWorksheet('Sheet1')!;
    expect(rendered.getCell('B1').value).toBe(3);
    expect(rendered.getCell('B2').value).toBe(4);
    expect(rendered.getCell('A1').value).toBe('g1');
    expect(rendered.model.merges).toContain('A1:A2');
    expect(rendered.getCell('A2').font.bold).toBe(true);
  });

  it('aborts when a generated range would overwrite content', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Sheet1');
    sheet.getCell('A1').value = '{Value}';
    sheet.getCell('A2').value = 'footer';
    const input = await workbook.xlsx.writeBuffer();
    const config: ExcelRepeatConfig = { version: 1, regions: [{ id: 'rows', range: 'A1:A1', direction: 'down' }] };
    await expect(renderExcelRepeat(input as ArrayBuffer, [record({ Value: '1' }), record({ Value: '2' })], config, 'sample'))
      .rejects.toThrow('A2');
  });

  it('warns about styled empty destinations unless strictStyle is enabled', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Sheet1');
    sheet.getCell('A1').value = '{Value}';
    sheet.getCell('A2').border = { bottom: { style: 'thin' } };
    const input = await workbook.xlsx.writeBuffer();
    const records = [record({ Value: 'one' }), record({ Value: 'two' })];
    const base = { version: 1 as const, regions: [{ id: 'rows', range: 'A1:A1', direction: 'down' as const }] };
    const soft = await renderExcelRepeat(input as ArrayBuffer, records, base, 'sample');
    expect(soft.warnings.some((warning) => warning.includes('覆盖'))).toBe(true);
    await expect(renderExcelRepeat(input as ArrayBuffer, records, {
      ...base, regions: [{ ...base.regions[0], strictStyle: true }],
    }, 'sample')).rejects.toThrow('已有样式');
  });

  it('copies rightward groups and splits output files in stable order', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Sheet1');
    sheet.getCell('A1').value = '{Account}';
    sheet.getCell('B1').value = '{Item|join:sep=/|ifMulti}';
    const input = await workbook.xlsx.writeBuffer();
    const config: ExcelRepeatConfig = {
      version: 1, splitFileBy: ['FileGroup'], fileName: 'pack_{FileGroup}',
      regions: [{ id: 'blocks', range: 'A1:B1', direction: 'right', groupBy: ['Account'] }],
    };
    const result = await renderExcelRepeat(input as ArrayBuffer, [
      record({ FileGroup: 'x', Account: 'a', Item: 'one' }),
      record({ FileGroup: 'x', Account: 'b', Item: 'two' }),
      record({ FileGroup: 'y', Account: 'c', Item: 'three' }),
    ], config, 'sample');
    expect(result.files.map((file) => file.name)).toEqual(['pack_x.xlsx', 'pack_y.xlsx']);
    const output = new ExcelJS.Workbook();
    await output.xlsx.load(await result.files[0].blob.arrayBuffer());
    expect(output.getWorksheet('Sheet1')!.getCell('A1').value).toBe('a');
    expect(output.getWorksheet('Sheet1')!.getCell('C1').value).toBe('b');
  });
});
