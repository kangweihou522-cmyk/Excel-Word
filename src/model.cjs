const formats = {
  docx: 'Word 文档', xlsx: 'Excel 工作簿', pptx: 'PowerPoint 演示文稿',
  csv: 'CSV 表格', txt: '纯文本', png: 'PNG 图片'
};

const fonts = ['微软雅黑', '宋体', '黑体', '仿宋', '楷体', '等线', 'Microsoft YaHei', 'Arial', 'Calibri', 'Times New Roman'];
const defaults = {
  font: '微软雅黑', size: 11, header: 'solid', color: '#214f42',
  align: 'left', spacing: 1.35, orientation: 'portrait', title: true
};

const maxRows = 5000;
const maxCols = 100;
const maxCells = 120000;

function styleOf(input = {}, base = defaults) {
  const style = { ...base };
  if (fonts.includes(input.font)) style.font = input.font;
  if (Number.isInteger(input.size) && input.size >= 8 && input.size <= 36) style.size = input.size;
  if (['solid', 'light', 'plain', 'three'].includes(input.header)) style.header = input.header;
  if (/^#[0-9a-f]{6}$/i.test(input.color)) style.color = input.color.toLowerCase();
  if (['left', 'center', 'right'].includes(input.align)) style.align = input.align;
  if (typeof input.spacing === 'number' && input.spacing >= 1 && input.spacing <= 2.5) style.spacing = input.spacing;
  if (['portrait', 'landscape'].includes(input.orientation)) style.orientation = input.orientation;
  if (typeof input.title === 'boolean') style.title = input.title;
  return style;
}

function table(rows, headers = true) {
  const cols = Math.max(1, ...rows.map(row => row.length));
  if (rows.length > maxRows || cols > maxCols || rows.length * cols > maxCells) {
    throw new Error('表格过大。请将每张表拆为最多 5,000 行、100 列和 120,000 个单元格。');
  }
  return { type: 'table', headers, rows: rows.map(row => Array.from({ length: cols }, (_, i) => row[i] ?? '')) };
}

function shown(cell) {
  if (cell && typeof cell === 'object') return cell.label ?? cell.result ?? '';
  return cell ?? '';
}

function plain(doc, limit = 24000) {
  let output = '';
  let truncated = false;
  function add(value) {
    if (output.length + value.length > limit) truncated = true;
    output += value.slice(0, Math.max(0, limit - output.length));
  }
  for (const section of doc.sections) {
    if (truncated) break;
    add(section.name + '\n');
    for (const block of section.blocks) {
      if (truncated) break;
      if (block.type === 'table') {
        for (const row of block.rows) {
          if (truncated) break;
          add(row.map(shown).join('\t') + '\n');
        }
      }
      if (block.type === 'text') add(block.text + '\n');
      if (block.type === 'image') add('[图片：' + (block.name || '图像') + ']\n');
    }
  }
  return truncated ? output + '\n[达到对话上下文长度上限，其余内容未附上]' : output;
}

function documentSize(doc) {
  let cells = 0;
  for (const section of doc.sections) {
    for (const block of section.blocks) {
      if (block.type === 'table') cells += block.rows.length * (block.rows[0]?.length || 0);
    }
  }
  if (cells > maxCells) throw new Error('文档中的表格合计超过 120,000 个单元格，请拆分后处理。');
  return doc;
}

module.exports = { formats, fonts, defaults, styleOf, table, shown, plain, documentSize, maxCells, maxRows, maxCols };
