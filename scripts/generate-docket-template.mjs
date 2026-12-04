import ExcelJS from 'exceljs';
import { copyFileSync, mkdirSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const source = resolve(root, 'public/templates/docket-template.xlsx');
const output = resolve(root, 'public-runtime/templates/docket-template.xlsx');
const workbook = new ExcelJS.Workbook();
const sheet = workbook.addWorksheet('制单信息');
sheet.views = [{ state: 'frozen', ySplit: 6 }];

for (let column = 1; column <= 18; column++) sheet.getColumn(column).width = column <= 9 ? 14 : 13;
sheet.getColumn(1).width = 18;
sheet.getRow(1).height = 28;
sheet.getRow(6).height = 34;
sheet.getRow(7).height = 26;

sheet.getCell('J1').value = '{HAWB|join:sep=/,prefix=MAWB|ifMulti}';
sheet.mergeCells('B2:I2');
sheet.mergeCells('B3:I3');
sheet.mergeCells('B4:I4');
sheet.mergeCells('K2:R2');
sheet.mergeCells('K3:R3');
sheet.mergeCells('K4:R4');
for (const [cell, value] of Object.entries({
  A2: '主单发货人', B2: '{主单发货人-打单}',
  A3: '主单收货人', B3: '{末端代理-打单}',
  A4: '主单通知人', B4: '',
  J2: '分单发货人', K2: '{发货人}',
  J3: '分单收货人', K3: '{收货人}',
  J4: '分单通知人', K4: '{通知人}',
})) sheet.getCell(cell).value = value;

const headers = ['主单号', '分单号', '航班号', 'ETD', 'ETA', '起运港', '目的港', 'Shipment No.', '品名', '英文品名', 'HS code', '件数\nPallets', '箱数\nCartonQty', '货物毛重\nKG', '计费重', '体积\nCMB', '尺寸\nCM'];
const fields = ['MAWB', 'HAWB', '航班号', 'ETD', 'ETA', 'POL', 'POD', '客户订单号', '中文品名', '英文品名', 'HS', 'Pallets', 'Cartons', 'GW/kg', '客服提供计重', 'Vol./CBM', '尺寸'];
headers.forEach((header, index) => { sheet.getCell(6, index + 1).value = header; });
fields.forEach((field, index) => { sheet.getCell(7, index + 1).value = `{${field}}`; });

const border = { style: 'thin', color: { argb: 'FF9CA3AF' } };
for (let row = 1; row <= 7; row++) for (let col = 1; col <= 18; col++) {
  const cell = sheet.getCell(row, col);
  cell.font = { name: 'Arial', size: row === 6 ? 10 : 11, bold: row === 1 || row === 6 || col === 1 || col === 10 };
  cell.alignment = { vertical: 'middle', horizontal: row === 1 ? 'center' : 'left', wrapText: true };
  if (row >= 2 && row <= 4 || row >= 6) cell.border = { top: border, left: border, bottom: border, right: border };
  if (row === 6) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8EEF5' } };
}
sheet.getCell('J1').alignment = { horizontal: 'center', vertical: 'middle' };
sheet.getCell('J1').font = { bold: true, size: 12 };

await workbook.xlsx.writeFile(source);
mkdirSync(dirname(output), { recursive: true });
copyFileSync(source, output);
console.log(`制单信息示例模板已生成：${source}`);
