'use strict';

const $ = id => document.getElementById(id);
const api = window.workbench;
const defaults = { font: '微软雅黑', size: 11, header: 'solid', color: '#214f42', align: 'left', spacing: 1.35, orientation: 'portrait', title: true };
const sources = {
  docx: ['W', 'word', 'Word'], xlsx: ['X', 'excel', 'Excel'], csv: ['C', 'excel', 'CSV'],
  tsv: ['T', 'excel', 'TSV'], txt: ['T', '', '文本'], png: ['▧', '', 'PNG'],
  pptx: ['P', 'ppt', 'PowerPoint'], demo: ['X', 'excel', '示例 Excel'], paste: ['▤', '', '粘贴内容']
};
const fontNames = ['微软雅黑', '宋体', '黑体', '仿宋', '楷体', '等线', 'Microsoft YaHei', 'Arial', 'Calibri', 'Times New Roman'];
const fontFallback = { 宋体: 'Noto Serif CJK SC', 仿宋: 'Noto Serif CJK SC', 楷体: 'Noto Serif CJK SC', 'Times New Roman': 'serif' };
const labels = { docx: 'Word', xlsx: 'Excel', pptx: 'PowerPoint', csv: 'CSV', txt: '文本', png: 'PNG' };
const demo = {
  name: '研究项目进度.xlsx', title: '研究项目进度', source: 'demo',
  sections: [
    { name: '项目进度', blocks: [{ type: 'table', headers: true, rows: [
      ['研究任务', '负责人', '计划日期', '当前进度'],
      ['样本收集与编号', '王悦', '2026-12-04', '已完成'],
      ['数据清洗与质控', '李文', '2026-12-08', '进行中'],
      ['初步统计分析', '张宁', '2026-12-12', '待开始'],
      ['图表整理与核对', '周扬', '2026-12-16', '待开始'],
      ['研究报告初稿', '陈晨', '2026-12-20', '待开始']
    ] }] },
    { name: '阶段备注', blocks: [
      { type: 'text', text: '样本已统一编号，并完成第一轮清点。\n\n统计分析开始前，请核对数据字典中各字段的定义。' }
    ] }
  ]
};

let doc = structuredClone(demo);
let style = { ...defaults };
let memory = { enabled: true, notes: '', profiles: {} };
let sectionIndex = 0;
let blockSelection;
const pages = new WeakMap();
let account = { connected: false, models: [] };
let messages = [];
let busy = false;
let fileBusy = false;
let exporting = false;
let logging = false;
let noticeTimer;
let settingVersion = 0;
const pageSize = 30;

function element(tag, text, className) {
  const node = document.createElement(tag);
  if (text !== undefined) node.textContent = text;
  if (className) node.className = className;
  return node;
}

function button(text, onClick, className = 'plain') {
  const node = element('button', text, className);
  node.type = 'button';
  node.addEventListener('click', onClick);
  return node;
}

function check(text, checked, change) {
  const label = element('label', undefined, 'check');
  const input = element('input');
  input.type = 'checkbox';
  input.checked = checked;
  input.addEventListener('change', () => change(input.checked));
  label.append(input, text);
  return label;
}

function announce(text, error = false, undo) {
  clearTimeout(noticeTimer);
  const notice = $('notice');
  notice.textContent = text;
  if (undo) notice.append(button('撤销', undo, 'undo'));
  notice.classList.toggle('error', error);
  notice.hidden = false;
  noticeTimer = setTimeout(() => {
    notice.hidden = true;
    notice.replaceChildren();
  }, undo ? 12000 : (error ? 9500 : 4200));
}

function report(error) { announce(error.message, true); }
function current() { return doc?.sections[sectionIndex]; }
function route() { return doc.source + ' → ' + $('output').value; }
function routeLabel(value) {
  const [from, to] = value.split(' → ');
  return (sources[from]?.[2] || from.toUpperCase()) + ' → ' + (labels[to] || to.toUpperCase());
}
function shown(cell) { return cell && typeof cell === 'object' ? cell.label ?? cell.result ?? '' : cell ?? ''; }
function font(stack = style.font) { return '"' + stack + '", "' + (fontFallback[stack] || 'Noto Sans CJK SC') + '", sans-serif'; }

function icon(id, format) {
  const [symbol, variant] = sources[format] || ['▧', ''];
  $(id).textContent = symbol;
  $(id).className = 'file-symbol ' + variant;
}

function useProfile(keepStyle = false) {
  const profile = memory.enabled && doc ? memory.profiles[route()] : null;
  if (profile || !keepStyle) style = { ...defaults, ...profile?.style };
  for (const section of doc?.sections ?? []) {
    for (const block of section.blocks) {
      if (block.type !== 'table') continue;
      block.sourceHeader ??= block.headers;
      block.headers = profile?.headers ?? block.sourceHeader;
    }
  }
  $('styleStatus').textContent = profile ? '已应用此转换场景的记忆' : '更改后可在上方预览';
  $('remember').checked = Boolean(doc && memory.enabled && doc.source !== 'demo');
  settingVersion++;
}

function setDocument(value) {
  doc = value;
  sectionIndex = 0;
  blockSelection = null;
  $('scope').value = 'all';
  $('include').checked = false;
  useProfile();
  render();
  $('preview').scrollTop = 0;
}

function removeInput() {
  const previous = { doc, sectionIndex, style, scope: $('scope').value, remember: $('remember').checked, status: $('styleStatus').textContent };
  setDocument(null);
  $('openFile').focus();
  announce('已移除当前输入。', false, () => {
    if (doc) return announce('已载入新内容。', true);
    ({ doc, sectionIndex, style } = previous);
    $('scope').value = previous.scope;
    $('remember').checked = previous.remember && memory.enabled;
    $('styleStatus').textContent = previous.status;
    settingVersion++;
    render();
    $('removeInput').focus();
    announce('已恢复输入。');
  });
}

async function importWith(task) {
  if (fileBusy) return;
  fileBusy = true;
  $('openFile').disabled = true;
  try {
    const value = await task();
    if (value) setDocument(value);
  }
  catch (error) { report(error); }
  finally { fileBusy = false; $('openFile').disabled = false; }
}

function tabName(i) {
  return i < 26 ? String.fromCharCode(65 + i) : tabName(Math.floor(i / 26) - 1) + tabName(i % 26);
}

function styleNode(node) {
  node.style.fontFamily = font();
  node.style.fontSize = style.size + 'pt';
  node.style.textAlign = style.align;
  node.style.lineHeight = String(style.spacing);
  node.style.setProperty('--accent', style.color);
}

function editCell(input, block, row, col) {
  const before = block.rows[row][col];
  const editable = before?.formula ? '=' + before.formula : String(shown(before));
  input.value = editable;
  input.addEventListener('blur', () => { input.value = String(shown(block.rows[row][col])); }, { once: true });
  input.onchange = () => {
    const text = input.value;
    if (text === editable) return;
    if (text.length > 32767) {
      input.value = editable;
      announce('Excel 单元格最多支持 32,767 字。', true);
      return;
    }
    if (text.startsWith('=') && text.length > 1) {
      // Formula input is explicit. Imported CSV strings stay text until edited.
      block.rows[row][col] = { formula: text.slice(1), label: text };
    } else if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(text) && text.replace(/[^0-9]/g, '').length <= 15) {
      block.rows[row][col] = text.includes('.') ? { number: Number(text), label: text, numFmt: '0.' + '0'.repeat(text.split('.')[1].length) } : Number(text);
    } else block.rows[row][col] = text;
    // Cached values belong to the original workbook. Excel recalculates on load.
    for (const section of doc.sections) {
      for (const item of section.blocks) {
        if (item.type !== 'table') continue;
        for (const cells of item.rows) for (const cell of cells) {
          if (!cell?.formula || cell.result === undefined) continue;
          delete cell.result;
          cell.label = '=' + cell.formula;
        }
      }
    }
    if (block.rows[row][col]?.formula) input.dataset.formula = '=' + block.rows[row][col].formula;
    else delete input.dataset.formula;
    for (const input of $('preview').querySelectorAll('.cell[data-formula]')) {
      if (input !== document.activeElement) input.value = input.dataset.formula;
    }
  };
}

function expandTable(block, axis, delta) {
  const rows = block.rows.length + (axis === 'row' ? delta : 0);
  const cols = block.rows[0].length + (axis === 'col' ? delta : 0);
  const total = doc.sections.flatMap(part => part.blocks).reduce((sum, item) => sum + (item.type === 'table' && item !== block ? item.rows.length * item.rows[0].length : 0), rows * cols);
  if (rows > 5000 || cols > 100 || total > 120000) return announce('已达到表格大小上限。', true);
  if (rows < 1 || cols < 1) return announce('至少需要保留一行一列。', true);
  if (delta < 0 && (axis === 'row' ? block.rows.at(-1).some(value => value !== '') : block.rows.some(row => row.at(-1) !== ''))) {
    return announce('请先清空末行或末列的内容。', true);
  }
  if (axis === 'row') {
    if (delta > 0) block.rows.push(Array(cols).fill(''));
    else block.rows.pop();
    pages.set(block, Math.floor((rows - 1) / pageSize));
  } else {
    for (const row of block.rows) {
      if (delta > 0) row.push('');
      else row.pop();
    }
  }
  renderPreview();
}

function removeBlockButton(label, block) {
  return button('删除' + label, () => {
    const section = current();
    const index = section.blocks.indexOf(block);
    const original = doc;
    section.blocks.splice(index, 1);
    if (blockSelection === block) blockSelection = null;
    renderPreview();
    $('addText').focus({ preventScroll: true });
    announce('已删除' + label + '。', false, () => {
      if (doc !== original) return announce('已载入新内容。', true);
      section.blocks.splice(index, 0, block);
      renderPreview();
      $('addText').focus({ preventScroll: true });
      announce('已恢复' + label + '。');
    });
  }, 'plain danger remove-block');
}

function drawTable(block) {
  const group = element('div');
  const tools = element('div', undefined, 'table-controls');
  tools.append(
    check('首行为表头', block.headers, value => {
      block.headers = value;
      block.sourceHeader = value;
      renderPreview();
    }),
    button('＋ 行', () => expandTable(block, 'row', 1)),
    button('＋ 列', () => expandTable(block, 'col', 1)),
    button('− 末行', () => expandTable(block, 'row', -1)),
    button('− 末列', () => expandTable(block, 'col', -1)),
    removeBlockButton('表格', block)
  );
  const wrap = element('div', undefined, 'table-wrap');
  const theme = style.header === 'plain' ? 'plain-head' : style.header;
  const grid = element('table', undefined, 'data-table ' + theme);
  grid.style.minWidth = block.rows[0].length * 103 + 38 + 'px';
  styleNode(grid);
  const head = element('thead');
  const header = element('tr', undefined, 'col-index');
  header.append(element('th', '', 'index'));
  block.rows[0].forEach((_, i) => header.append(element('th', tabName(i))));
  head.append(header);
  const body = element('tbody');
  const page = pages.get(block) || 0;
  const offset = page * pageSize;
  for (const [i, row] of block.rows.slice(offset, offset + pageSize).entries()) {
    const ri = i + offset;
    const tr = element('tr', undefined, block.headers && ri === 0 ? 'table-heading' : '');
    const rowLabel = element('th', ri + 1, 'index');
    rowLabel.scope = 'row';
    tr.append(rowLabel);
    for (const [ci, value] of row.entries()) {
      const td = element('td');
      const input = element('input', undefined, 'cell');
      input.type = 'text';
      input.value = String(shown(value));
      if (value?.formula) input.dataset.formula = '=' + value.formula;
      input.setAttribute('aria-label', tabName(ci) + (ri + 1));
      input.addEventListener('focus', () => {
        blockSelection = null;
        editCell(input, block, ri, ci);
      });
      td.append(input);
      tr.append(td);
    }
    body.append(tr);
  }
  grid.append(head, body);
  wrap.append(grid);
  group.append(tools, wrap);
  if (block.rows.length > pageSize) {
    const more = element('div', undefined, 'more');
    const prev = button('上一页', () => { pages.set(block, page - 1); renderPreview(); });
    const next = button('下一页', () => { pages.set(block, page + 1); renderPreview(); });
    prev.disabled = page === 0;
    next.disabled = offset + pageSize >= block.rows.length;
    more.append(prev, element('span', (offset + 1) + '–' + Math.min(offset + pageSize, block.rows.length) + ' / ' + block.rows.length + ' 行', 'muted'), next);
    group.append(more);
  }
  return group;
}

function drawText(block) {
  const wrapper = element('div');
  const tools = element('div', undefined, 'text-controls');
  tools.append(element('span', '段落', 'muted'));
  const input = element('textarea', undefined, 'preview-text');
  input.value = block.text;
  input.placeholder = '输入正文…';
  input.maxLength = 350000;
  input.setAttribute('aria-label', '编辑段落');
  styleNode(input);
  input.addEventListener('focus', () => { blockSelection = block; });
  input.addEventListener('input', () => { block.text = input.value; });
  tools.append(button('用 ChatGPT 润色', () => {
    blockSelection = block;
    $('include').checked = true;
    setChatVisible(true);
    $('prompt').value = '请润色所选段落，保留原意、数字和专有名词。';
    $('prompt').focus();
  }), removeBlockButton('段落', block));
  wrapper.append(tools, input);
  return wrapper;
}

function drawImage(block) {
  const wrapper = element('div');
  const tools = element('div', undefined, 'image-controls');
  const image = element('img', undefined, 'preview-image');
  image.src = block.data;
  image.alt = block.name || '已导入图片';
  const language = element('select');
  language.setAttribute('aria-label', '识别语言');
  for (const [code, title] of [['chi_sim+eng', '中英混合'], ['chi_sim', '简体中文'], ['eng', '英语']]) language.add(new Option(title, code));
  const ocr = button('识别图片文字', async () => {
    const section = current();
    const original = doc;
    ocr.disabled = true;
    ocr.textContent = '识别中…';
    try {
      const text = await api.ocr(await compatibleImage(block.data), language.value);
      const index = section.blocks.indexOf(block);
      if (doc !== original || index === -1) return;
      section.blocks.splice(index + 1, 0, { type: 'text', text });
      renderPreview();
      announce('识别结果已插入图片下方。');
    } catch (error) {
      if (doc === original && section.blocks.includes(block)) report(error);
    }
    finally { ocr.disabled = false; ocr.textContent = '识别图片文字'; }
  }, 'button compact');
  tools.append(language, ocr, element('span', '使用本机 Tesseract', 'muted'), removeBlockButton('图片', block));
  wrapper.append(tools, image);
  return wrapper;
}

function updateAvailability() {
  const hasContent = Boolean(doc?.sections.some(section => section.blocks.length));
  const currentOnly = $('output').value === 'png' || $('scope').value === 'current';
  const hasOutput = currentOnly ? Boolean(current()?.blocks.length) : hasContent;
  $('include').disabled = !hasContent;
  if (!hasContent) $('include').checked = false;
  $('remember').disabled = !hasContent || !memory.enabled;
  $('export').disabled = exporting || !hasOutput;
  $('scope').disabled = !hasContent || $('output').value === 'png';
}

function renderPreview() {
  const preview = $('preview');
  const scroll = preview.scrollTop;
  const blocks = current()?.blocks ?? [];
  const entries = blocks.map(block => {
    if (block.type === 'table') return drawTable(block);
    if (block.type === 'image') return drawImage(block);
    return drawText(block);
  });
  if (!entries.length) {
    entries.push(element('p', doc ? '此章节没有内容。可添加表格或段落。' : '导入文件、拖放文件或粘贴内容以开始。', 'empty-preview'));
  }
  preview.replaceChildren(...entries);
  preview.scrollTop = scroll;
  const rows = blocks.filter(block => block.type === 'table').reduce((sum, block) => sum + block.rows.length, 0);
  $('docInfo').textContent = doc ? doc.sections.length + ' 个章节' + (rows ? ' · 当前 ' + rows + ' 行' : '') + (doc.source === 'demo' ? ' · 示例数据' : '') : '';
  updateAvailability();
}

function render() {
  const output = $('output').value;
  $('docTitle').value = doc?.title ?? '';
  $('sourceName').textContent = doc?.name ?? '未导入文件';
  $('sourceName').title = doc?.name ?? '';
  $('removeInput').hidden = !doc;
  for (const id of ['addTable', 'addText', 'addSection', 'docTitle']) $(id).disabled = !doc;
  icon('inputIcon', doc?.source);
  icon('outputIcon', output);
  $('routeLabel').textContent = !doc ? '' : (output === 'png' ? 'PNG 导出当前章节' : routeLabel(route()));
  $('export').textContent = '↓ 导出 ' + labels[output];
  $('importDetails').hidden = !doc?.note;
  $('importNote').textContent = doc?.note || '';
  $('sections').replaceChildren(...(doc?.sections ?? []).map((section, index) => {
    const tab = button(section.name, () => {
      sectionIndex = index;
      blockSelection = null;
      render();
      $('preview').scrollTop = 0;
    }, 'section-tab' + (index === sectionIndex ? ' active' : ''));
    tab.setAttribute('aria-pressed', index === sectionIndex);
    return tab;
  }));
  for (const key of Object.keys(style)) {
    const input = $(key);
    if (key === 'title') input.checked = style.title;
    else {
      if (input.tagName === 'SELECT' && !Array.from(input.options).some(option => option.value === String(style[key]))) {
        input.add(new Option(style[key] + ' 倍', style[key]));
      }
      input.value = style[key];
    }
  }
  renderPreview();
}

function addParagraph(text = '') {
  blockSelection = { type: 'text', text };
  current().blocks.push(blockSelection);
  renderPreview();
  Array.from($('preview').querySelectorAll('textarea')).at(-1)?.focus();
}

function setView(view) {
  $('workspace').hidden = view !== 'workspace';
  $('memory').hidden = view !== 'memory';
  $('breadcrumb').textContent = '工作区 / ' + (view === 'workspace' ? '文档转换' : '排版记忆');
  document.querySelectorAll('.nav').forEach(node => node.classList.toggle('active', node.dataset.view === view));
  if (view === 'memory') renderMemory();
}

function renderMemory() {
  $('memoryNotes').value = memory.notes;
  $('memoryEnabled').checked = memory.enabled;
  const entries = Object.entries(memory.profiles).sort((a, b) => b[1].updated.localeCompare(a[1].updated));
  const rows = entries.map(([key, pref]) => {
    const row = element('div', undefined, 'profile');
    const body = element('div');
    const styleNames = { solid: '深色表头', light: '浅色表头', plain: '简洁表格', three: '三线表' };
    body.append(element('strong', routeLabel(key)), element('span',
      pref.style.font + ' · ' + pref.style.size + ' pt · ' + styleNames[pref.style.header] + ' · 保存 ' + pref.count + ' 次', 'muted'));
    row.append(body, button('删除', async () => {
      try {
        memory = await api.removeMemory(key);
        renderMemory();
        announce('已删除此转换场景。');
      } catch (error) { report(error); }
    }, 'plain danger'));
    return row;
  });
  $('profiles').replaceChildren(...(rows.length ? rows : [element('p', '导出时勾选「记住本次排版设置」，对应的转换场景会显示在这里。', 'muted')]));
  $('memoryClear').disabled = !rows.length && !memory.notes;
}

function setChatVisible(show) {
  $('assistant').hidden = !show;
  document.querySelector('.shell').classList.toggle('no-chat', !show);
  $('chatToggle').setAttribute('aria-expanded', show);
}

function updateAccount(next) {
  const previous = $('model').value;
  account = next;
  const connected = account.connected;
  $('accountState').textContent = connected ? (account.models.length ? account.accountLabel : '已授权 · 模型待连接') : '尚未连接';
  $('accountState').title = account.accountLabel || '';
  $('login').textContent = logging ? '取消登录' : '连接 ChatGPT';
  $('login').hidden = connected && !logging;
  $('models').hidden = !connected;
  $('logout').hidden = !connected;
  $('modelBar').hidden = !connected;
  $('model').replaceChildren(...account.models.map(model => new Option(model.name, model.id)));
  if (account.models.some(model => model.id === previous)) $('model').value = previous;
  $('send').title = account.models.length ? '' : '请先连接 ChatGPT 并读取模型';
}

async function accountAction(task, control) {
  control.disabled = true;
  try { updateAccount(await task()); }
  catch (error) {
    report(error);
    try { updateAccount(await api.status()); } catch { /* Keep the last known account state. */ }
  } finally { control.disabled = false; }
}

function chatLog() {
  const log = $('chatLog');
  if (!messages.length) {
    const welcome = element('div', undefined, 'chat-welcome');
    welcome.append(element('h2', '你想怎样处理这份文件？'), element('p', '连接账号后，可以分析表格、润色段落或建议排版。'));
    for (const text of ['把表格改为三线表', '总结这份表格的重点', '按科研报告的格式排版']) {
      welcome.append(button(text, () => {
        $('prompt').value = text;
        if (text.startsWith('总结') && !$('include').disabled) $('include').checked = true;
        $('prompt').focus();
      }, 'button compact suggestion'));
    }
    log.replaceChildren(welcome);
    return;
  }
  log.replaceChildren(...messages.map(message => {
    const row = element('div', undefined, 'message ' + message.role);
    row.append(element('div', message.content));
    if (message.result) {
      const actions = element('div', undefined, 'actions');
      const { result, target, reference, original, version } = message;
      if (result.style) actions.append(button('应用排版建议', () => {
        if (doc !== reference || settingVersion !== version) return announce('文档或样式已切换，请重新生成建议。', true);
        style = { ...style, ...result.style };
        $('styleStatus').textContent = '已应用 ChatGPT 建议';
        settingVersion++;
        render();
        announce('排版建议已应用，可检查预览后导出。');
      }, 'button compact'));
      if (result.rewrite && target) actions.append(button('替换选中段落', () => {
        if (doc !== reference || target.text !== original || !doc.sections.some(section => section.blocks.includes(target))) {
          return announce('原段落已改变或已删除，请重新生成建议。', true);
        }
        target.text = result.rewrite;
        renderPreview();
        announce('已替换选中段落。');
      }, 'button compact'));
      if (result.rewrite && !target) actions.append(button('插入为段落', () => {
        if (!doc || doc !== reference) return announce('请先载入文档，再生成建议。', true);
        addParagraph(result.rewrite);
      }, 'button compact'));
      if (result.preference) {
        actions.append(button('记住建议的偏好', async () => {
          const entries = memory.notes.split('\n').filter(Boolean);
          if (!entries.includes(result.preference)) entries.push(result.preference);
          if (entries.join('\n').length > 4000) return announce('长期偏好已达到 4,000 字，请先整理。', true);
          try {
            memory = await api.setMemory({ enabled: memory.enabled, notes: entries.join('\n') });
            if (!$('memory').hidden) renderMemory();
            announce('已保存偏好：' + result.preference);
          } catch (error) { report(error); }
        }, 'button compact'));
        actions.append(element('span', result.preference, 'muted'));
      }
      if (actions.childNodes.length) row.append(actions);
    }
    return row;
  }));
  log.scrollTop = log.scrollHeight;
}

async function handleChat(event) {
  event.preventDefault();
  if (busy) {
    try { await api.cancelChat(); } catch (error) { report(error); }
    return;
  }
  if (!$('model').value) return announce('请先连接 ChatGPT 并读取账户可用模型。', true);
  const prompt = $('prompt').value.trim();
  if (!prompt) return;
  const include = Boolean(doc && $('include').checked);
  const history = messages.filter(item => item.role === 'user' || item.role === 'assistant')
    .map(({ role, content }) => ({ role, content }));
  const reference = doc;
  const version = settingVersion;
  const target = include ? blockSelection : null;
  const original = target?.text;
  messages.push({ role: 'user', content: prompt });
  const waiting = { role: 'pending', content: '正在等待 ChatGPT 回复…' };
  messages.push(waiting);
  $('prompt').value = '';
  busy = true;
  $('send').textContent = '■';
  $('send').setAttribute('aria-label', '取消请求');
  chatLog();
  try {
    const result = await api.send({ model: $('model').value, prompt, history, include, doc: include ? doc : null, selection: original, style });
    messages.splice(messages.indexOf(waiting), 1, { role: 'assistant', content: result.text, result, target, reference, original, version });
  } catch (error) {
    messages.splice(messages.indexOf(waiting) - 1, 2);
    if (!$('prompt').value) $('prompt').value = prompt;
    report(error);
  } finally {
    busy = false;
    $('send').textContent = '↑';
    $('send').setAttribute('aria-label', '发送消息');
    chatLog();
  }
}

function linesFor(context, text, maxWidth) {
  const result = [];
  for (const paragraph of String(text).split(/\r\n|\r|\n/)) {
    let line = '';
    for (const char of paragraph) {
      if (line && context.measureText(line + char).width > maxWidth) {
        result.push(line);
        line = '';
      }
      line += char;
    }
    result.push(line);
  }
  return result;
}

async function renderPNG(section) {
  const canvas = document.createElement('canvas');
  const context = canvas.getContext('2d');
  const columns = Math.max(1, ...section.blocks.filter(block => block.type === 'table').map(block => block.rows[0].length));
  const width = Math.max(style.orientation === 'landscape' ? 1180 : 820, 92 + columns * 124);
  const margin = 40;
  const usable = width - 2 * margin;
  const size = Math.round(style.size * 4 / 3);
  const lineHeight = Math.ceil(size * style.spacing + 3);
  const effects = [];
  let y = margin;
  function ensure() {
    if (width > 5200 || y > 10000 || width * y > 22_000_000) throw new Error('当前章节太大，无法导出为单张 PNG。请拆分内容或导出为 Word。');
  }
  function drawTextLines(lines, x, top, w, bold, color, px = size, align = style.align, spacing = lineHeight) {
    context.font = (bold ? '700 ' : '400 ') + px + 'px ' + font();
    context.textBaseline = 'top';
    context.fillStyle = color;
    context.textAlign = align;
    const at = align === 'right' ? x + w : align === 'center' ? x + w / 2 : x;
    lines.forEach((line, index) => context.fillText(line, at, top + index * spacing));
  }
  if (style.title && doc.title) {
    const top = y;
    context.font = '700 27px ' + font();
    const titleLines = linesFor(context, doc.title, usable);
    effects.push(() => drawTextLines(titleLines, margin, top, usable, true, style.color, 27, 'left', 34));
    y += titleLines.length * 34 + 15;
  }
  for (const block of section.blocks) {
    ensure();
    if (block.type === 'text') {
      context.font = size + 'px ' + font();
      const lines = linesFor(context, block.text, usable);
      const top = y;
      effects.push(() => drawTextLines(lines, margin, top, usable, false, '#192722'));
      y += lines.length * lineHeight + 13;
    }
    if (block.type === 'image') {
      const img = new Image();
      img.src = block.data;
      await img.decode();
      const ratio = Math.min(1, usable / img.naturalWidth, 1100 / img.naturalHeight);
      const top = y;
      effects.push(() => context.drawImage(img, margin, top, img.naturalWidth * ratio, img.naturalHeight * ratio));
      y += img.naturalHeight * ratio + 14;
    }
    if (block.type === 'table') {
      const colWidth = usable / block.rows[0].length;
      for (const [ri, row] of block.rows.entries()) {
        const header = ri === 0 && block.headers;
        context.font = (header ? '700 ' : '400 ') + size + 'px ' + font();
        const lines = row.map(cell => linesFor(context, shown(cell), colWidth - 20));
        const height = Math.max(...lines.map(items => items.length)) * lineHeight + 15;
        const top = y;
        effects.push(() => {
          context.fillStyle = header && style.header === 'solid' ? style.color : '#fff';
          context.fillRect(margin, top, usable, height);
          if (header && style.header === 'light') {
            context.fillStyle = style.color + '22';
            context.fillRect(margin, top, usable, height);
          }
          const three = style.header === 'three';
          context.strokeStyle = three ? style.color : '#ced9d1';
          if (three && (ri === 0 || header || ri === block.rows.length - 1)) {
            context.beginPath();
            for (const edge of [ri === 0 ? top : null, header || ri === block.rows.length - 1 ? top + height : null]) {
              if (edge === null) continue;
              context.moveTo(margin, edge);
              context.lineTo(width - margin, edge);
            }
            context.stroke();
          }
          lines.forEach((items, j) => {
            const left = margin + j * colWidth;
            if (!three) context.strokeRect(left, top, colWidth, height);
            drawTextLines(items, left + 10, top + 8, colWidth - 20, header, header ? (style.header === 'solid' ? '#fff' : style.color) : '#192722');
          });
        });
        y += height;
        ensure();
      }
      y += 14;
    }
  }
  y += margin;
  ensure();
  canvas.width = width;
  canvas.height = Math.ceil(y);
  context.fillStyle = 'white';
  context.fillRect(0, 0, width, y);
  for (const paint of effects) paint();
  return canvas.toDataURL('image/png');
}

async function compatibleImage(data) {
  if (/^data:image\/(?:png|jpeg);/.test(data)) return data;
  const img = new Image();
  img.src = data;
  await img.decode();
  if (img.naturalWidth * img.naturalHeight > 24000000) throw new Error('图片像素超过 2,400 万，请缩小后重试。');
  const scale = Math.min(1, 2400 / Math.max(img.naturalWidth, img.naturalHeight));
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.round(img.naturalWidth * scale));
  canvas.height = Math.max(1, Math.round(img.naturalHeight * scale));
  canvas.getContext('2d').drawImage(img, 0, 0, canvas.width, canvas.height);
  return canvas.toDataURL('image/png');
}

async function save() {
  if ($('export').disabled) return;
  const reference = doc;
  const format = $('output').value;
  const remember = $('remember').checked;
  const chosen = format === 'png' || $('scope').value === 'current' ? [current()] : doc.sections;
  const data = { title: doc.title, source: doc.source, sections: chosen, defaultHeaders: chosen.flatMap(section => section.blocks).find(block => block.type === 'table')?.headers };
  exporting = true;
  updateAvailability();
  try {
    if (format !== 'png') {
      data.sections = await Promise.all(chosen.map(async section => ({
        ...section, blocks: await Promise.all(section.blocks.map(async block =>
          block.type === 'image' ? { ...block, data: await compatibleImage(block.data) } : block))
      })));
    }
    const png = format === 'png' ? await renderPNG(chosen[0]) : null;
    if (doc !== reference) return;
    const result = await api.save({ doc: data, style, format, remember, png });
    if (!result) return;
    if (result.memory) memory = result.memory;
    announce(result.memoryError || '已保存 ' + result.name + (remember && result.memory ? '，排版已记住。' : '。'), Boolean(result.memoryError));
  } catch (error) { report(error); }
  finally { exporting = false; updateAvailability(); }
}

for (const name of fontNames) $('font').add(new Option(name));
for (const key of Object.keys(defaults)) {
  $(key).addEventListener('change', event => {
    const input = event.target;
    if (!input.checkValidity()) {
      input.value = style[key];
      return announce('字号范围为 8–36。', true);
    }
    style[key] = key === 'title' ? input.checked : (key === 'size' || key === 'spacing' ? Number(input.value) : input.value);
    settingVersion++;
    $('styleStatus').textContent = '已更新当前排版';
    renderPreview();
  });
}
$('output').addEventListener('change', () => { useProfile(true); render(); });
$('scope').addEventListener('change', updateAvailability);
$('openFile').addEventListener('click', () => importWith(api.open));
$('removeInput').addEventListener('click', removeInput);
$('export').addEventListener('click', save);
$('pasteOpen').addEventListener('click', () => { $('pasteDialog').showModal(); $('pasteValue').focus(); });
$('pasteCancel').addEventListener('click', () => $('pasteDialog').close());
$('pasteForm').addEventListener('submit', async event => {
  event.preventDefault();
  try {
    const value = await api.paste({ type: $('pasteType').value, text: $('pasteValue').value });
    setDocument(value);
    $('pasteDialog').close();
    $('pasteValue').value = '';
  } catch (error) { report(error); }
});
$('addText').addEventListener('click', () => addParagraph());
$('addTable').addEventListener('click', () => {
  const section = current();
  const empty = section.blocks.length === 1 && section.blocks[0].type === 'text' && !section.blocks[0].text;
  if (empty) section.blocks.length = 0;
  section.blocks.push({ type: 'table', headers: true, rows: [['列名 1', '列名 2'], ['', '']] });
  blockSelection = null;
  renderPreview();
  Array.from($('preview').querySelectorAll('.table-wrap')).at(-1)?.querySelector('.cell')?.focus();
});
$('docTitle').addEventListener('input', event => { doc.title = event.target.value; });
$('addSection').addEventListener('click', () => {
  doc.sections.push({ name: '章节 ' + (doc.sections.length + 1), blocks: [{ type: 'text', text: '' }] });
  sectionIndex = doc.sections.length - 1;
  blockSelection = null;
  render();
});
$('resetStyle').addEventListener('click', () => {
  style = { ...defaults };
  settingVersion++;
  $('styleStatus').textContent = '已恢复默认排版';
  render();
});
document.querySelectorAll('.nav').forEach(node => node.addEventListener('click', () => setView(node.dataset.view)));
$('memorySave').addEventListener('click', async () => {
  try {
    memory = await api.setMemory({ enabled: $('memoryEnabled').checked, notes: $('memoryNotes').value });
    $('remember').checked = Boolean(doc && memory.enabled && doc.source !== 'demo');
    updateAvailability();
    renderMemory();
    announce('长期偏好已保存。');
  } catch (error) { report(error); }
});
$('memoryClear').addEventListener('click', () => { $('confirmDialog').returnValue = ''; $('confirmDialog').showModal(); });
$('confirmDialog').addEventListener('close', async () => {
  if ($('confirmDialog').returnValue !== 'clear') return;
  try { memory = await api.removeMemory(null); renderMemory(); announce('本机排版记忆已清空。'); }
  catch (error) { report(error); }
});
$('chatToggle').addEventListener('click', () => setChatVisible($('assistant').hidden));
$('closeChat').addEventListener('click', () => setChatVisible(false));
$('chatForm').addEventListener('submit', handleChat);
$('clearChat').addEventListener('click', () => {
  if (busy) return;
  messages = [];
  chatLog();
});
$('login').addEventListener('click', async () => {
  if (logging) {
    try { await api.cancelLogin(); } catch (error) { report(error); }
    return;
  }
  logging = true;
  updateAccount(account);
  try { updateAccount(await api.login()); }
  catch (error) {
    report(error);
    try { updateAccount(await api.status()); } catch { /* Keep last known status. */ }
  } finally {
    logging = false;
    updateAccount(account);
  }
});
$('models').addEventListener('click', () => accountAction(api.models, $('models')));
$('logout').addEventListener('click', () => accountAction(async () => {
  const next = await api.logout();
  messages = [];
  chatLog();
  if (next.message) announce(next.message);
  return next;
}, $('logout')));
$('usage').addEventListener('click', () => api.usage().catch(report));
api.onLoginStep(step => {
  if (!logging) return;
  $('accountState').textContent = { browser: '请在浏览器完成授权', exchange: '正在交换授权凭据', identity: '正在验证身份', models: '正在读取模型' }[step] || '正在完成授权';
});
const dropZone = $('dropZone');
document.addEventListener('dragover', event => event.preventDefault());
document.addEventListener('drop', event => event.preventDefault());
dropZone.addEventListener('dragover', event => {
  if (event.dataTransfer.types.includes('Files')) dropZone.classList.add('drag');
});
dropZone.addEventListener('dragleave', event => {
  if (!dropZone.contains(event.relatedTarget)) dropZone.classList.remove('drag');
});
dropZone.addEventListener('drop', event => {
  dropZone.classList.remove('drag');
  const file = event.dataTransfer.files[0];
  if (file) void importWith(() => api.drop(file));
});

useProfile();
render();
chatLog();
api.memory().then(state => {
  memory = state;
  if (settingVersion === 1) { useProfile(); render(); }
}).catch(report);
api.status().then(state => {
  updateAccount(state);
  if (state.connected && !state.models.length) void accountAction(api.models, $('models'));
}).catch(report);
