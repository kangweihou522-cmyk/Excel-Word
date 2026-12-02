const ExcelJS = require('exceljs');
const pptxgen = require('pptxgenjs');
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, ImageRun,
  WidthType, BorderStyle, AlignmentType, PageOrientation, HeadingLevel } = require('docx');
const { shown, formats } = require('./model.cjs');

const white = 'FFFFFF';
const dark = '192722';
const line = 'CDD9D2';

function ink(style) {
  return style.color.slice(1).toUpperCase();
}

function tint(hex) {
  return hex.match(/../g).map(pair => Math.round(parseInt(pair, 16) * 0.13 + 255 * 0.87)
    .toString(16).padStart(2, '0')).join('').toUpperCase();
}

function headerColors(style) {
  if (style.header === 'solid') return { fill: ink(style), text: white };
  if (style.header === 'light') return { fill: tint(ink(style)), text: ink(style) };
  return { fill: white, text: ink(style) };
}

function wordParagraph(text, style, options = {}) {
  const { bold = false, color = dark, size = style.size, ...paragraph } = options;
  const chunks = String(text).split(/\r\n|\r|\n/);
  return new Paragraph({
    alignment: AlignmentType[style.align.toUpperCase()],
    spacing: { after: 110, line: Math.round(style.spacing * 240) },
    children: chunks.map((part, index) => new TextRun({
      text: part, break: index ? 1 : undefined, bold, color, size: size * 2,
      font: { ascii: style.font, hAnsi: style.font, eastAsia: style.font, cs: style.font }
    })),
    ...paragraph
  });
}

function wordTable(block, style, width) {
  const normal = { style: BorderStyle.SINGLE, size: 4, color: line };
  const strong = { style: BorderStyle.SINGLE, size: 10, color: ink(style) };
  const absent = { style: BorderStyle.NIL };
  const three = style.header === 'three';
  const noHeaderLine = style.header === 'plain';
  const cellWidth = Math.floor(width / block.rows[0].length);
  const colors = headerColors(style);

  const rows = block.rows.map((row, index) => {
    const header = block.headers && index === 0;
    return new TableRow({
      tableHeader: header, cantSplit: true,
      children: row.map(value => new TableCell({
        width: { size: cellWidth, type: WidthType.DXA },
        shading: { fill: header ? colors.fill : white },
        borders: three ? { bottom: header && index < block.rows.length - 1 ? normal : undefined } : undefined,
        children: [wordParagraph(shown(value), style, {
          bold: header, color: header ? colors.text : dark, spacing: { after: 0, line: Math.round(style.spacing * 240) }
        })]
      }))
    });
  });

  return new Table({
    width: { type: WidthType.DXA, size: width },
    columnWidths: block.rows[0].map(() => cellWidth),
    margins: { top: 95, bottom: 95, left: 110, right: 110 },
    borders: three ? {
      top: strong, bottom: strong, left: absent, right: absent, insideHorizontal: absent, insideVertical: absent
    } : {
      top: normal, bottom: normal, left: normal, right: normal,
      insideVertical: noHeaderLine ? absent : normal, insideHorizontal: normal
    },
    rows
  });
}

async function toWord(doc, style) {
  const landscape = style.orientation === 'landscape';
  const width = landscape ? 14500 : 9550;
  const content = [];
  if (style.title && doc.title) {
    content.push(wordParagraph(doc.title, style, {
      alignment: AlignmentType.LEFT, heading: HeadingLevel.TITLE, color: ink(style), size: style.size + 9, bold: true
    }));
  }
  for (const section of doc.sections) {
    if (doc.sections.length > 1 && section.name) {
      content.push(wordParagraph(section.name, style, { heading: HeadingLevel.HEADING_1, bold: true, size: style.size + 3 }));
    }
    for (const block of section.blocks) {
      if (block.type === 'text') {
        for (const paragraph of block.text.split(/\r\n|\r|\n/)) content.push(wordParagraph(paragraph, style));
      }
      if (block.type === 'table') {
        content.push(wordTable(block, style, width), wordParagraph('', style, { spacing: { after: 30 } }));
      }
      if (block.type === 'image') {
        const ratio = Math.min(1, (landscape ? 900 : 620) / block.width, 620 / block.height);
        content.push(new Paragraph({ children: [new ImageRun({
          type: 'png', data: Buffer.from(block.data.split(',')[1], 'base64'),
          transformation: { width: Math.max(1, Math.round(block.width * ratio)), height: Math.max(1, Math.round(block.height * ratio)) }
        })] }));
      }
    }
  }
  const book = new Document({ title: doc.title, sections: [{
    properties: { page: {
      size: { width: 11906, height: 16838, orientation: landscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT },
      margin: { top: 1150, bottom: 1150, left: 1150, right: 1150 }
    } }, children: content.length ? content : [wordParagraph('', style)]
  }] });
  return Packer.toBuffer(book);
}

function sheetName(workbook, raw) {
  const base = raw.replace(/[\\/*?:\[\]]/g, ' ').replace(/^'+|'+$/g, '').trim() || '工作表';
  let name = base.slice(0, 31);
  for (let suffix = 2; workbook.getWorksheet(name) || name.toLowerCase() === 'history'; suffix++) {
    const ending = ' ' + suffix;
    name = base.slice(0, 31 - ending.length) + ending;
  }
  return name;
}

function excelValue(value) {
  if (typeof value !== 'object' || value == null) return value;
  if (value.formula) {
    let result = value.result;
    if (result !== undefined) {
      if (value.resultType === 'date') result = new Date(result);
      if (value.resultType === 'error') result = { error: result };
    }
    return { formula: value.formula, result };
  }
  if (value.date) return new Date(value.date);
  if (typeof value.number === 'number') return value.number;
  return shown(value);
}

async function toExcel(doc, style) {
  const workbook = new ExcelJS.Workbook();
  workbook.calcProperties.fullCalcOnLoad = true;
  const colors = headerColors(style);
  for (const section of doc.sections) {
    const sheet = workbook.addWorksheet(sheetName(workbook, section.name), {
      pageSetup: { orientation: style.orientation, paperSize: 9 }
    });
    const widths = [];
    let tables = 0;
    let freeze = false;
    for (const block of section.blocks) {
      if (block.type === 'table') {
        if (tables++) sheet.addRow(['']);
        if (block.headers && !sheet.rowCount) freeze = true;
        for (const [index, values] of block.rows.entries()) {
          const header = block.headers && index === 0;
          const row = sheet.addRow(values.map(excelValue));
          values.forEach((value, offset) => {
            const cell = row.getCell(offset + 1);
            cell.font = { name: style.font, size: style.size, bold: header, color: { argb: 'FF' + (header ? colors.text : dark) } };
            cell.alignment = { horizontal: style.align, vertical: 'middle', wrapText: true };
            if (value?.numFmt) cell.numFmt = value.numFmt;
            if (header && style.header !== 'three') cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + colors.fill } };
            if (style.header === 'three') {
              const rule = { style: 'thin', color: { argb: 'FF' + ink(style) } };
              cell.border = { top: index === 0 ? rule : undefined, bottom: header || index === block.rows.length - 1 ? rule : undefined };
            }
            widths[offset] = Math.max(widths[offset] || 14, Math.min(50, String(shown(value)).length * 1.5 + 3));
          });
        }
      }
      if (block.type === 'text') {
        for (const text of block.text.split(/\r\n|\r|\n/)) {
          const cell = sheet.addRow([text]).getCell(1);
          cell.font = { name: style.font, size: style.size };
          cell.alignment = { horizontal: style.align, wrapText: true };
          widths[0] = Math.max(widths[0] || 14, Math.min(70, text.length * 1.6 + 4));
        }
      }
      if (block.type === 'image') {
        const id = workbook.addImage({ base64: block.data, extension: 'png' });
        const ratio = Math.min(1, 560 / block.width, 450 / block.height);
        const start = sheet.rowCount;
        sheet.addImage(id, { tl: { col: 0, row: start }, ext: { width: block.width * ratio, height: block.height * ratio } });
        for (let i = 0; i < Math.ceil(block.height * ratio / 19); i++) sheet.addRow(['']);
      }
    }
    widths.forEach((width, i) => { sheet.getColumn(i + 1).width = width; });
    if (freeze) sheet.views = [{ state: 'frozen', ySplit: 1 }];
  }
  return Buffer.from(await workbook.xlsx.writeBuffer());
}

function chunksOf(text, width, count) {
  const lines = text.split(/\r\n|\r|\n/).flatMap(line => line.match(new RegExp('[\\s\\S]{1,' + width + '}', 'gu')) || ['']);
  const output = [];
  for (let i = 0; i < lines.length; i += count) output.push(lines.slice(i, i + count).join('\n'));
  return output;
}

async function toPowerPoint(doc, style) {
  const pptx = new pptxgen();
  pptx.layout = 'LAYOUT_WIDE';
  pptx.title = doc.title;
  const colors = headerColors(style);
  const fontSize = Math.max(12, Math.min(26, style.size + 4));
  function newSlide(heading) {
    const slide = pptx.addSlide();
    slide.background = { color: 'F8FAF8' };
    if (heading) slide.addText(heading, { x: 0.65, y: 0.4, w: 12, h: 0.52, fontFace: style.font, fontSize: 22, bold: true, color: ink(style), margin: 0, fit: 'shrink' });
    return slide;
  }
  for (const [index, section] of doc.sections.entries()) {
    const heading = doc.sections.length > 1 ? section.name : (style.title ? doc.title : '');
    let paragraphs = [];
    const flush = () => {
      for (const text of chunksOf(paragraphs.join('\n'), Math.floor(1250 / fontSize), Math.floor(200 / fontSize))) {
        if (text) newSlide(heading).addText(text, {
          x: 0.65, y: 1.18, w: 12, h: 5.9, fontFace: style.font, fontSize, align: style.align,
          valign: 'top', breakLine: false, color: dark, margin: 0, fit: 'shrink'
        });
      }
      paragraphs = [];
    };
    for (const block of section.blocks) {
      if (block.type === 'text') { paragraphs.push(block.text); continue; }
      flush();
      if (block.type === 'image') {
        const scale = Math.min(12 / block.width, 5.9 / block.height);
        const w = block.width * scale;
        const h = block.height * scale;
        newSlide(heading).addImage({ data: block.data, x: (13.33 - w) / 2, y: 1.13 + (5.9 - h) / 2, w, h });
      }
      if (block.type === 'table') {
        for (let start = 0; start < block.rows[0].length; start += 10) {
          const cols = Math.min(10, block.rows[0].length - start);
          const tableFont = Math.max(8, Math.min(fontSize, 19 - cols));
          const lineWidth = Math.max(8, Math.floor(770 / cols / tableFont));
          const header = block.headers ? block.rows[0].slice(start, start + cols) : null;
          const rows = block.rows.slice(header ? 1 : 0).map(row => row.slice(start, start + cols));
          const heightOf = row => Math.max(...row.map(value =>
            String(shown(value)).split(/\r\n|\r|\n/).reduce((sum, part) => sum + Math.max(1, Math.ceil(part.length / lineWidth)), 0)));
          const headerHeight = header ? heightOf(header) + 1 : 0;
          const lineBudget = Math.floor(290 / (tableFont + 2));
          let page = header ? [header] : [];
          let height = headerHeight;
          function publish() {
            const data = page.map((row, rowIndex) => {
              const isHeader = header && rowIndex === 0;
              return row.map(value => ({
                text: String(shown(value)),
                options: {
                  bold: Boolean(isHeader), color: isHeader ? colors.text : dark,
                  fill: { color: isHeader ? colors.fill : white }
                }
              }));
            });
            newSlide(heading).addTable(data, {
              x: 0.65, y: 1.15, w: 12, margin: 4, align: style.align, valign: 'mid',
              fontFace: style.font, fontSize: tableFont,
              border: { type: 'solid', color: line, pt: 0.5 }
            });
            page = header ? [header] : [];
            height = headerHeight;
          }
          for (const row of rows) {
            const cost = heightOf(row) + 1;
            if (height + cost > lineBudget && page.length > (header ? 1 : 0)) publish();
            page.push(row);
            height += cost;
          }
          if (page.length > (header ? 1 : 0) || !rows.length) publish();
        }
      }
    }
    flush();
    if (!index && !pptx.slides.length) newSlide(heading);
  }
  return Buffer.from(await pptx.write({ outputType: 'nodebuffer' }));
}

function csvValue(value) {
  const content = String(shown(value));
  const raw = (typeof value === 'number' || typeof value?.number === 'number' || typeof value?.result === 'number')
    ? content : content.replace(/^(?=[\s\uFEFF]*[=+\-@]|[\t\r\n])/, "'");
  return /[",\r\n]/.test(raw) ? '"' + raw.replace(/"/g, '""') + '"' : raw;
}

function toCSV(doc) {
  const tables = doc.sections.flatMap(section => section.blocks.filter(block => block.type === 'table'));
  if (tables.length !== 1) throw new Error('CSV 每个文件只支持一张表。请选择仅包含一张表的工作表，或改用 Excel。');
  return Buffer.from('\uFEFF' + tables[0].rows.map(row => row.map(csvValue).join(',')).join('\r\n') + '\r\n');
}

function toText(doc, style) {
  const lines = style.title && doc.title ? [doc.title, ''] : [];
  for (const section of doc.sections) {
    if (doc.sections.length > 1) lines.push(section.name);
    for (const block of section.blocks) {
      if (block.type === 'text') lines.push(block.text);
      if (block.type === 'table') lines.push(...block.rows.map(row => row.map(shown).join('\t')));
      if (block.type === 'image') lines.push('[图片：' + block.name + ']');
    }
  }
  return Buffer.from(lines.join('\n'));
}

const exporters = { docx: toWord, xlsx: toExcel, pptx: toPowerPoint, csv: toCSV, txt: toText };
async function exportDocument(doc, style, format) {
  if (!Object.hasOwn(formats, format) || !exporters[format]) throw new Error('无效的输出格式。');
  return exporters[format](doc, style);
}

module.exports = { exportDocument };
