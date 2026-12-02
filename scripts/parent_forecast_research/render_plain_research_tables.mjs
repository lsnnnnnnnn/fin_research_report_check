import fs from 'node:fs/promises';
import path from 'node:path';
import {constants} from 'node:fs';
import {createHash} from 'node:crypto';
import {Workbook, SpreadsheetFile} from '@oai/artifact-tool';

const [source, target, previews] = process.argv.slice(2);
if (!source || !target) throw new Error('Usage: node --max-old-space-size=12288 render_plain_research_tables.mjs tables.json output.xlsx [preview_dir]');
const document = JSON.parse(await fs.readFile(source, 'utf8'));
const tables = Array.isArray(document) ? document : document.tables;
if (!Array.isArray(tables) || !tables.length) throw new Error('Expected tables [{name, headers, rows}].');
const previewRowLimit = Number(process.env.ARTIFACT_PREVIEW_ROWS || 0);
if (previewRowLimit > 0) tables.forEach(table => {table.rows = table.rows.slice(0, previewRowLimit);});
const workbook = Workbook.create();
const localLinks = new Set();
let hyperlinkCount = 0;
let checkedCells = 0;
let currentColumnWidths = {};

function columnWidth(header) {
  if (Object.hasOwn(currentColumnWidths, header)) return currentColumnWidths[header];
  if (/年度归母预测|采用依据|使用限制|计算|关系式|推定|连接依据|序列比较/.test(header)) return 460;
  if (/原件.*(入口|路径|链接)|本地原件|pdf.*(path|link)/i.test(header)) return 300;
  if (/说明|问题|原因|异常|证据|备注|处理|口径|含义|原句|限定|研究假设/.test(header)) return 460;
  if (/标题/.test(header)) return 380;
  if (/原行|原标签|行名|归属/.test(header)) return 260;
  if (/署名|作者/.test(header)) return 260;
  if (/代码|报告ID|编号|财年|年度|期间|原年|页码|物理页|币种/.test(header)) return 120;
  if (/日期/.test(header)) return 115;
  if (/公司|券商/.test(header)) return 150;
  return 185;
}
function dateSerial(value, header) {
  if (typeof value !== 'string' || !/日期$|_date$/i.test(header) || !/^\d{4}-\d{2}-\d{2}$/.test(value)) return null;
  const milliseconds = Date.parse(`${value}T00:00:00Z`);
  if (!Number.isFinite(milliseconds) || new Date(milliseconds).toISOString().slice(0, 10) !== value) return null;
  return (milliseconds - Date.UTC(1899, 11, 30)) / 86400000;
}
function isLink(header, value) {
  return typeof value === 'string' && !value.includes('\n') && /\.pdf(?:#.*)?$/i.test(value)
    && /原件|本地.*PDF|pdf.*(path|link)|^PDF$/i.test(header);
}
for (const table of tables) {
  currentColumnWidths = table.columnWidths || {};
  if (!table.name || !Array.isArray(table.headers) || !Array.isArray(table.rows)) throw new Error('Invalid table metadata.');
  const sheet = workbook.worksheets.add(table.name);
  sheet.showGridLines = true;
  const converted = table.rows.map((row, rowIndex) => {
    if (!Array.isArray(row) || row.length !== table.headers.length) throw new Error(`${table.name} row ${rowIndex + 2}: wrong cell count`);
    return row.map((value, col) => {
      if (value !== null && typeof value === 'object') throw new Error(`${table.name} row ${rowIndex + 2}: cell must be scalar`);
      if (typeof value === 'string' && value.length > 32767) throw new Error(`${table.name} row ${rowIndex + 2}: Excel cell text limit exceeded; no truncation applied`);
      checkedCells += 1;
      if (value === null || value === undefined) return '';
      const day = dateSerial(value, table.headers[col]);
      if (day !== null) return day;
      if (/代码|报告ID|编号|identifier|_id$/i.test(table.headers[col])) return String(value);
      return value; // Printed amounts and six-digit codes supplied as strings stay strings.
    });
  });
  const values = [table.headers, ...converted];
  for (let start = 0; start < values.length; start += 250) {
    const batch = values.slice(start, start + 250);
    sheet.getRangeByIndexes(start, 0, batch.length, table.headers.length).values = batch;
  }
  for (let col = 0; col < table.headers.length; col += 1) {
    const header = table.headers[col];
    if (table.rows.length && /证券代码/.test(header)) sheet.getRangeByIndexes(1, col, table.rows.length, 1).setNumberFormat('000000');
    if (table.rows.length && /^(原印数|原印单位|参考值|读取单位)$/.test(header)) sheet.getRangeByIndexes(1, col, table.rows.length, 1).setNumberFormat('@');
    const formula = value => `=HYPERLINK("${value.replaceAll('"', '""')}","${value.replaceAll('"', '""')}")`;
    for (let start = 0; start < table.rows.length; start += 250) {
      const rows = table.rows.slice(start, start + 250);
      const active = rows.map(row => isLink(header, row[col]));
      if (!active.some(Boolean)) continue;
      if (active.every(Boolean)) sheet.getRangeByIndexes(start + 1, col, rows.length, 1).formulas = rows.map(row => [formula(row[col])]);
      else rows.forEach((row, offset) => {if (active[offset]) sheet.getRangeByIndexes(start + offset + 1, col, 1, 1).formulas = [[formula(row[col])]];});
      rows.forEach((row, offset) => {
        if (!active[offset]) return;
        hyperlinkCount += 1;
        if (!/^https?:/i.test(row[col])) localLinks.add(path.resolve(path.dirname(target), row[col].split('#', 1)[0]));
      });
    }
  }
  const used = sheet.getRangeByIndexes(0, 0, values.length, table.headers.length);
  used.format.font = {name: 'Arial', size: 10, color: '#000000'};
  used.format.wrapText = true;
  used.format.verticalAlignment = 'top';
  const bodyHeight = table.compactRows ? 20 : (/全库/.test(table.name) ? 90 : 80);
  used.format.rowHeight = bodyHeight;
  const header = sheet.getRangeByIndexes(0, 0, 1, table.headers.length);
  header.format.font = {name: 'Arial', size: 10, bold: true, color: '#000000'};
  header.format.horizontalAlignment = 'center';
  header.format.verticalAlignment = 'center';
  header.format.rowHeight = 44;
  table.headers.forEach((name, col) => {
    sheet.getRangeByIndexes(0, col, 1, 1).format.columnWidthPx = columnWidth(name);
    if (table.rows.length && table.rows.some(row => dateSerial(row[col], name) !== null)) {
      sheet.getRangeByIndexes(1, col, table.rows.length, 1).setNumberFormat('yyyy-mm-dd');
      sheet.getRangeByIndexes(1, col, table.rows.length, 1).format.horizontalAlignment = 'center';
    } else if (table.rows.length && !/代码|报告ID|编号|identifier|_id$/i.test(name) && table.rows.some(row => typeof row[col] === 'number')) {
      const numericValues = table.rows.map(row => row[col]).filter(value => typeof value === 'number');
      const format = numericValues.every(Number.isInteger) ? '#,##0' : (/百分比/.test(name) ? '0.00' : '0.################');
      sheet.getRangeByIndexes(1, col, table.rows.length, 1).setNumberFormat(format);
    }
  });
  table.rows.forEach((row, index) => {
    const lines = Math.max(1, ...row.map((v, c) => String(v ?? '').split('\n')
      .reduce((sum, line) => sum + Math.max(1, Math.ceil(line.length / Math.max(8, columnWidth(table.headers[c]) / 10))), 0)));
    const height = Math.min(400, Math.max(bodyHeight, lines * 14 + 12));
    if (height > bodyHeight) sheet.getRangeByIndexes(index + 1, 0, 1, table.headers.length).format.rowHeight = height;
  });
  sheet.freezePanes.freezeRows(1);
  console.log(JSON.stringify({sheet: table.name, rows: table.rows.length, columns: table.headers.length}));
}
// Validate distinct local files once; repeated annual rows do not multiply file reads.
const targets = [...localLinks];
for (let start = 0; start < targets.length; start += 250) await Promise.all(targets.slice(start, start + 250).map(file => fs.access(file, constants.R_OK)));
workbook.recalculate();
console.log((await workbook.inspect({kind: 'table', range: `'${tables[0].name}'!A1:F3`, include: 'values,formulas', tableMaxRows: 3, tableMaxCols: 6, tableMaxCellChars: 100, maxChars: 1500})).ndjson);
await fs.mkdir(path.dirname(target), {recursive: true});
await (await SpreadsheetFile.exportXlsx(workbook)).save(target);
if (previews) {
  await fs.mkdir(previews, {recursive: true});
  for (const table of tables) {
    const lastColumn = String.fromCharCode(64 + Math.min(table.headers.length, 14));
    const lastRow = Math.min(table.rows.length + 1, 4);
    const png = await workbook.render({sheetName: table.name, range: `A1:${lastColumn}${lastRow}`, scale: 1, format: 'png'});
    await fs.writeFile(path.join(previews, `${table.name}.png`), new Uint8Array(await png.arrayBuffer()));
  }
}
const bytes = await fs.readFile(target);
await fs.writeFile(`${target}.build.json`, JSON.stringify({sheets: tables.map(table => ({name: table.name, rows: table.rows.length, columns: table.headers.length})), dataCells: checkedCells, hyperlinkCount, distinctReadableLocalPDFs: targets.length, stringValuesPreserved: true, backgroundFillsAdded: false, frozenHeaderRows: 1, sha256: createHash('sha256').update(bytes).digest('hex')}, null, 2));
