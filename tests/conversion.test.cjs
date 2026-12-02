const test = require('node:test');
const assert = require('node:assert/strict');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');
const { readDocument } = require('../src/import.cjs');
const { exportDocument } = require('../src/export.cjs');
const { defaults, styleOf } = require('../src/model.cjs');

async function workbook() {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('实验数据');
  sheet.addRows([['样本', '比率', '四舍五入'], ['样本一', 0.123, { formula: 'ROUND(B2,2)', result: 0.12 }]]);
  sheet.getCell('B2').numFmt = '0.0%';
  sheet.getCell('C2').numFmt = '0.00';
  book.addWorksheet('备注').addRows([['审核人'], ['李文']]);
  return readDocument('试验.xlsx', Buffer.from(await book.xlsx.writeBuffer()));
}

test('Excel 至 Word 保留工作表、百分比、公式缓存与 Word 表格结构', async () => {
  const original = await workbook();
  const word = await exportDocument(original, styleOf({ font: '宋体', header: 'three', orientation: 'landscape' }), 'docx');
  const body = (await readDocument('试验.docx', word)).sections[0].blocks;
  const tables = body.filter(block => block.type === 'table');
  assert.equal(tables.length, 2);
  assert.deepEqual(tables[0].rows[1], ['样本一', '12.3%', '0.12']);
  assert.equal(tables[0].headers, true);
  const zip = await JSZip.loadAsync(word);
  const xml = await zip.file('word/document.xml').async('string');
  assert.match(xml, /w:eastAsia="宋体"/);
  assert.match(xml, /w:orient="landscape"/);
  assert.match(xml, /w:insideV w:val="nil"/);
});

test('Excel 输出保留公式与数字格式', async () => {
  const original = await workbook();
  const excel = await exportDocument(original, defaults, 'xlsx');
  const converted = new ExcelJS.Workbook();
  await converted.xlsx.load(excel);
  assert.equal(converted.getWorksheet('实验数据').getCell('C2').formula, 'ROUND(B2,2)');
  assert.equal(converted.getWorksheet('实验数据').getCell('B2').numFmt, '0.0%');
  assert.equal(converted.getWorksheet('备注').getCell('A2').text, '李文');
});

test('PowerPoint 表格续页重复表头并保留最后一行', async () => {
  const source = await workbook();
  const rows = source.sections[0].blocks[0].rows;
  for (let i = 1; i <= 45; i++) rows.push(['样本 ' + i, i, '']);
  const slides = (await readDocument('试验.pptx', await exportDocument(source, defaults, 'pptx'))).sections;
  const firstTables = slides.slice(0, -1).flatMap(slide => slide.blocks.filter(block => block.type === 'table'));
  assert.ok(firstTables.length > 1);
  assert.ok(firstTables.every(block => block.rows[0][0] === '样本'));
  assert.equal(firstTables.at(-1).rows.at(-1)[0], '样本 45');
});

test('CSV 导出保护用户输入的公式式文本，保留中文、引号与换行', async () => {
  const bytes = Buffer.from('名称,文本\n样本,"甲,乙\n丙"\n样本二,"=SUM(A1)"');
  const doc = await readDocument('试验.csv', bytes);
  const csv = await exportDocument(doc, defaults, 'csv');
  assert.match(csv.toString(), /'=SUM/);
  const again = await readDocument('试验.csv', csv);
  assert.equal(again.sections[0].blocks[0].rows[1][1], '甲,乙\n丙');
});

test('跨格式转换保留 Excel 日期与时间的显示格式', async () => {
  const book = new ExcelJS.Workbook();
  book.properties.date1904 = true;
  const sheet = book.addWorksheet('时间');
  sheet.getCell('A1').value = new Date('2026-12-02T08:45:00.000Z');
  sheet.getCell('A1').numFmt = 'yyyy-mm-dd hh:mm';
  const source = await readDocument('时间.xlsx', Buffer.from(await book.xlsx.writeBuffer()));
  assert.equal(source.sections[0].blocks[0].rows[0][0].label, '2026-12-02 08:45');
  const excel = new ExcelJS.Workbook();
  await excel.xlsx.load(await exportDocument(source, defaults, 'xlsx'));
  assert.equal(excel.getWorksheet('时间').getCell('A1').value.toISOString(), '2026-12-02T08:45:00.000Z');
});
