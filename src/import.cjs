const path = require('node:path');
const JSZip = require('jszip');
const ExcelJS = require('exceljs');
const SSF = require('ssf');
const { parse } = require('csv-parse/sync');
const { DOMParser } = require('@xmldom/xmldom');
const { table, documentSize, maxCols, maxRows } = require('./model.cjs');

const maxFile = 25 * 1024 * 1024;
const imageTypes = { png: 'image/png', jpeg: 'image/jpeg', jpg: 'image/jpeg', webp: 'image/webp', gif: 'image/gif', bmp: 'image/bmp' };
const extensions = ['xlsx', 'docx', 'pptx', 'csv', 'tsv', 'txt', ...Object.keys(imageTypes)];
const namespaces = {
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  rel: 'http://schemas.openxmlformats.org/package/2006/relationships'
};
const elements = (element, ns, name) => Array.from(element?.getElementsByTagNameNS(namespaces[ns], name) || []);
const children = element => Array.from(element?.childNodes || []).filter(node => node.nodeType === 1);
const has = (node, ns, name) => node?.namespaceURI === namespaces[ns] && node.localName === name;

function xml(raw) {
  if (/<!DOCTYPE|<!ENTITY/i.test(raw)) throw new Error('文档包含不受支持的 XML 声明。');
  return new DOMParser({ onError: () => { throw new Error('文档 XML 无法读取。'); } }).parseFromString(raw, 'text/xml');
}

async function openZip(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  let size = 0;
  const files = Object.values(zip.files);
  for (const entry of files) size += entry._data?.uncompressedSize || 0;
  if (size > 100 * 1024 * 1024 || files.length > 5000) throw new Error('Office 文件解压后过大，请拆分后导入。');
  return zip;
}

async function readXml(zip, file, optional = false) {
  const entry = zip.file(file);
  if (!entry && optional) return null;
  if (!entry) throw new Error('Office 文件缺少必需的组件。');
  return xml(await entry.async('string'));
}

function decodeText(bytes) {
  if (bytes[0] === 255 && bytes[1] === 254) return new TextDecoder('utf-16le').decode(bytes);
  if (bytes[0] === 254 && bytes[1] === 255) return new TextDecoder('utf-16be').decode(bytes);
  try { return new TextDecoder('utf-8', { fatal: true }).decode(bytes); }
  catch { return new TextDecoder('gb18030', { fatal: true }).decode(bytes); }
}

function formatted(value, cell, date1904) {
  if (value instanceof Date) {
    const iso = value.toISOString();
    if (!cell.numFmt || cell.numFmt === 'General') return iso.replace('T00:00:00.000Z', '');
    const serial = 25569 + value.getTime() / 86400000 - (date1904 ? 1462 : 0);
    try { return SSF.format(cell.numFmt, serial, { date1904 }); }
    catch { return iso; }
  }
  if (typeof value !== 'number' || !cell.numFmt || cell.numFmt === 'General') return cell.text;
  try { return SSF.format(cell.numFmt, value, { date1904 }); }
  catch { return cell.text; }
}

function cellValue(cell, date1904) {
  const value = cell.value;
  if (value == null) return '';
  if (value instanceof Date) return { label: formatted(value, cell, date1904), date: value.toISOString(), numFmt: cell.numFmt };
  if (typeof value === 'object' && cell.formula) {
    const result = cell.result;
    return {
      formula: cell.formula, result: result instanceof Date ? result.toISOString() : result?.error ?? result,
      resultType: result instanceof Date ? 'date' : (result?.error ? 'error' : undefined),
      label: result === undefined ? '=' + cell.formula : formatted(result, cell, date1904), numFmt: cell.numFmt
    };
  }
  if (typeof value === 'number' && cell.numFmt && cell.numFmt !== 'General') {
    return { number: value, numFmt: cell.numFmt, label: formatted(value, cell, date1904) };
  }
  return typeof value === 'object' ? cell.text : value;
}

function columnName(index) {
  return index <= 26 ? String.fromCharCode(64 + index) : columnName(Math.floor((index - 1) / 26)) + columnName((index - 1) % 26 + 1);
}

async function readWorkbook(bytes) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(bytes);
  return workbook.worksheets.map(sheet => {
    if (sheet.rowCount > maxRows || sheet.columnCount > maxCols) throw new Error('工作表过大，请先拆分或清理空白行列。');
    const rows = [];
    for (let r = 1; r <= sheet.rowCount; r++) {
      rows.push(Array.from({ length: sheet.columnCount }, (_, i) => {
        const cell = sheet.getRow(r).getCell(columnName(i + 1));
        return cell.isMerged && cell.master !== cell ? '' : cellValue(cell, workbook.properties.date1904);
      }));
    }
    const blocks = rows.length ? [table(rows)] : [];
    for (const image of sheet.getImages()) {
      const file = workbook.getImage(image.imageId);
      if (!file?.buffer || !imageTypes[file.extension]) continue;
      blocks.push({
        type: 'image', name: '工作表图片.' + file.extension,
        data: 'data:' + imageTypes[file.extension] + ';base64,' + Buffer.from(file.buffer).toString('base64')
      });
    }
    return { name: sheet.name, blocks: blocks.length ? blocks : [table([['']])] };
  });
}

function wordText(element) {
  const pieces = [];
  function visit(node) {
    if (has(node, 'w', 't')) pieces.push(node.textContent);
    else if (has(node, 'w', 'tab')) pieces.push('\t');
    else if (has(node, 'w', 'br') || has(node, 'w', 'cr')) pieces.push('\n');
    else for (const child of children(node)) visit(child);
  }
  visit(element);
  return pieces.join('');
}

async function related(zip, source) {
  const dir = path.posix.dirname(source);
  const relationships = await readXml(zip, dir + '/_rels/' + path.posix.basename(source) + '.rels', true);
  return new Map(elements(relationships, 'rel', 'Relationship')
    .filter(node => node.getAttribute('TargetMode') !== 'External')
    .map(node => {
      const target = node.getAttribute('Target');
      return [node.getAttribute('Id'), target.startsWith('/') ? target.slice(1) : path.posix.normalize(path.posix.join(dir, target))];
    }));
}

async function imageBlock(zip, file) {
  const ext = path.extname(file || '').slice(1).toLowerCase();
  if (!imageTypes[ext] || !zip.file(file)) return null;
  const bytes = await zip.file(file).async('nodebuffer');
  return { type: 'image', data: 'data:' + imageTypes[ext] + ';base64,' + bytes.toString('base64'), name: path.basename(file) };
}

async function appendedImages(blocks, zip, element, refs) {
  for (const node of elements(element, 'a', 'blip')) {
    const image = await imageBlock(zip, refs.get(node.getAttributeNS(namespaces.r, 'embed')));
    if (image) blocks.push(image);
  }
}

async function readWord(zip) {
  const src = 'word/document.xml';
  const root = await readXml(zip, src);
  const refs = await related(zip, src);
  const body = elements(root, 'w', 'body')[0];
  const blocks = [];
  for (const element of children(body)) {
    if (has(element, 'w', 'p')) {
      const text = wordText(element);
      if (text || !elements(element, 'a', 'blip').length) blocks.push({ type: 'text', text });
      await appendedImages(blocks, zip, element, refs);
    }
    if (has(element, 'w', 'tbl')) {
      const rows = children(element).filter(row => has(row, 'w', 'tr'));
      const cells = rows.map(row => children(row).filter(cell => has(cell, 'w', 'tc'))
        .map(cell => children(cell).filter(p => has(p, 'w', 'p')).map(wordText).join('\n')));
      const header = elements(rows[0], 'w', 'tblHeader')[0];
      blocks.push(table(cells, Boolean(header) && !['0', 'false', 'off'].includes(header.getAttributeNS(namespaces.w, 'val'))));
    }
  }
  return [{ name: '正文', blocks }];
}

async function readSlides(zip) {
  const src = 'ppt/presentation.xml';
  const root = await readXml(zip, src);
  const refs = await related(zip, src);
  const sections = [];
  for (const item of elements(root, 'p', 'sldId')) {
    const file = refs.get(item.getAttributeNS(namespaces.r, 'id'));
    if (!file || !/^ppt\/slides\/[^/]+\.xml$/.test(file)) continue;
    const slide = await readXml(zip, file);
    const slideRefs = await related(zip, file);
    const blocks = [];
    const walk = async parent => {
      for (const shape of children(parent)) {
        if (has(shape, 'p', 'grpSp')) await walk(shape);
        if (has(shape, 'p', 'sp')) {
          const text = elements(shape, 'a', 'p').map(p => elements(p, 'a', 't').map(t => t.textContent).join('')).join('\n');
          if (text) blocks.push({ type: 'text', text });
        }
        if (has(shape, 'p', 'pic')) await appendedImages(blocks, zip, shape, slideRefs);
        if (has(shape, 'p', 'graphicFrame')) {
          for (const grid of elements(shape, 'a', 'tbl')) {
            const rows = elements(grid, 'a', 'tr').map(row => elements(row, 'a', 'tc')
              .map(cell => elements(cell, 'a', 'p').map(p => elements(p, 'a', 't').map(t => t.textContent).join('')).join('\n')));
            const firstRow = elements(grid, 'a', 'tblPr')[0]?.getAttribute('firstRow');
            blocks.push(table(rows, firstRow === '1' || firstRow === 'true'));
          }
        }
      }
    };
    await walk(elements(slide, 'p', 'spTree')[0]);
    sections.push({ name: '幻灯片 ' + (sections.length + 1), blocks });
  }
  return sections;
}

const notes = {
  xlsx: '已读取工作表与缓存数据。输出按当前样式重新生成，图表、合并单元格和宏等高级对象不参与转换。',
  docx: '已读取正文中的段落、表格和正文图片。输出会重新排版，页眉页脚、修订和嵌入对象不参与转换。',
  pptx: '已读取幻灯片中的文本、表格和图片。输出会重新排版，母版、图表和动画不参与转换。'
};

async function readDocument(name, bytes) {
  const source = path.extname(name).toLowerCase().slice(1);
  if (bytes.length > maxFile) throw new Error('请选择 25 MB 以内的文件。');
  if (!extensions.includes(source)) throw new Error('此格式暂不支持。旧版 Office 文件请先另存为 .docx、.xlsx 或 .pptx。');
  const title = path.basename(name, path.extname(name));
  let sections;
  if (['docx', 'xlsx', 'pptx'].includes(source)) {
    const zip = await openZip(bytes);
    if (source === 'docx') sections = await readWord(zip);
    if (source === 'pptx') sections = await readSlides(zip);
    if (source === 'xlsx') sections = await readWorkbook(bytes);
  } else {
    let block;
    if (imageTypes[source]) {
      block = { type: 'image', name, data: 'data:' + imageTypes[source] + ';base64,' + bytes.toString('base64') };
    } else {
      const text = decodeText(bytes);
      block = source === 'txt'
        ? { type: 'text', text }
        : table(parse(text, { delimiter: source === 'tsv' ? '\t' : ',', bom: true, relax_column_count: true, skip_empty_lines: true }));
    }
    sections = [{ name: title, blocks: [block] }];
  }
  if (!sections?.length) throw new Error('文件中没有可读取的内容。');
  for (const section of sections) {
    section.blocks = section.blocks.filter(block => block.type !== 'table' || block.rows.length);
    if (!section.blocks.length) section.blocks.push({ type: 'text', text: '' });
  }
  return documentSize({ name, title, source, sections, note: notes[source] || '' });
}

module.exports = { readDocument, maxFile, extensions, columnName };
