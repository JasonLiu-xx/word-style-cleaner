'use strict';
const $ = id => document.getElementById(id);
const types = {paragraph:'段落', character:'字符', table:'表格', numbering:'编号'};
const groups = {
  all: ['全部样式', '#8190ac'],
  used: ['实际使用', '#315def'],
  dependency: ['依赖保留', '#e8a033'],
  unused: ['可清理', '#17a486']
};
const versions = [];
const selected = new Set();
let group = 'unused';
let visible = [];
let timer;
const current = () => versions.at(-1);
const locked = () => !$('busy').hidden || !!document.querySelector('dialog[open]');

function notify(message) {
  clearTimeout(timer);
  $('toast').textContent = message;
  $('toast').hidden = false;
  timer = setTimeout(() => $('toast').hidden = true, 4100);
}

async function run(message, task) {
  if (locked()) return;
  $('busy').textContent = message;
  $('busy').hidden = false;
  $('toast').hidden = true;
  $('workspace').inert = $('landing').inert = true;
  try {
    await task();
  } catch (error) {
    notify(error.message);
  } finally {
    $('workspace').inert = $('landing').inert = false;
    $('busy').hidden = true;
  }
}

async function post(path, fields) {
  const body = new FormData();
  for (const [key,value] of Object.entries(fields)) body.append(key,value);
  const response = await fetch(path, {method:'POST',body});
  const data = await response.json().catch(() => null);
  if (!response.ok || !data) throw new Error(data?.error || '请求失败，请重试');
  return data;
}

async function openFile(file) {
  if (!file || locked()) return;
  if (!/\.docx$/i.test(file.name)) return notify('请选择 .docx 文档');
  if (versions.length > 1) {
    const dialog = $('confirm');
    dialog.returnValue = '';
    dialog.showModal();
    await new Promise(resolve => dialog.addEventListener('close', resolve, {once:true}));
    if (dialog.returnValue !== 'yes') return;
  }
  await run('正在分析样式…', async () => {
    const data = await post('/preview', {file,mode:'all'});
    versions.length = 0;
    versions.push({file,data,label:'原始文档'});
    showVersion(data.unused_count ? 'unused' : 'used');
  });
}

function showVersion(next) {
  const {file,data,label} = current();
  $('landing').hidden = true;
  $('workspace').hidden = false;
  $('filename').textContent = $('filename').title = file.name;
  $('info').textContent = (file.size < 1048576 ? (file.size/1024).toFixed(1)+' KB' :
    (file.size/1048576).toFixed(1)+' MB') + '  ·  ' + label;
  $('export').disabled = $('undoBtn').disabled = versions.length === 1;
  $('filters').replaceChildren();
  const amounts = {all:data.total,used:data.used_count,dependency:data.dependency_count,unused:data.unused_count};
  for (const [key,[title,color]] of Object.entries(groups)) {
    const button = document.createElement('button');
    button.style.setProperty('--dot',color);
    button.dataset.group = key;
    const count = document.createElement('b');
    count.textContent = amounts[key];
    button.append(title,count);
    button.onclick = () => switchGroup(key);
    $('filters').append(button);
  }
  switchGroup(next);
}

function switchGroup(next) {
  if (group !== next && selected.size) notify('已切换分类，原勾选已清空');
  group = next;
  selected.clear();
  $('query').value = $('kind').value = '';
  $('target').replaceChildren();
  for (const item of $('filters').children) {
    item.classList.toggle('active',item.dataset.group === group);
    item.setAttribute('aria-pressed',item.dataset.group === group);
  }
  renderRows();
}

function renderRows() {
  const query = $('query').value.trim().toLowerCase();
  visible = current().data.all_styles.filter(s =>
    (group === 'all' || s.status === group) &&
    (!$('kind').value || $('kind').value === s.type) &&
    (!query || (s.name+' '+s.id).toLowerCase().includes(query)));
  $('listTitle').textContent = groups[group][0] + ' · ' + visible.length;
  const fragment = document.createDocumentFragment();
  const actionable = group === 'unused' || group === 'used';
  $('all').style.visibility = actionable ? 'visible' : 'hidden';
  if (!visible.length) {
    const empty = document.createElement('p');
    empty.className = 'empty';
    empty.textContent = query || $('kind').value ? '没有匹配的样式' : '此分类暂无样式';
    fragment.append(empty);
  }
  for (const style of visible) {
    const row = document.createElement(actionable ? 'label' : 'div');
    row.className = 'row';
    const check = document.createElement('input');
    check.type = 'checkbox';
    check.checked = selected.has(style.id);
    check.onchange = () => {
      if (check.checked) selected.add(style.id);
      else selected.delete(style.id);
      updateSelection();
    };
    const name = document.createElement('span');
    name.className = 'name';
    name.textContent = style.name;
    name.title = style.name + ' · ID ' + style.id;
    const type = document.createElement('span');
    type.textContent = types[style.type] || style.type;
    const count = document.createElement('span');
    count.textContent = style.count.toLocaleString();
    const status = document.createElement('span');
    status.className = 'status';
    status.textContent = groups[style.status][0];
    status.style.setProperty('--dot',groups[style.status][1]);
    row.append(actionable ? check : document.createElement('span'),name,type,count,status);
    fragment.append(row);
  }
  $('rows').replaceChildren(fragment);
  $('rows').scrollTop = 0;
  updateSelection();
}

function updateSelection() {
  const styles = current().data.all_styles;
  const chosen = styles.filter(s => selected.has(s.id));
  const type = chosen[0]?.type;
  const replacing = group === 'used';
  const available = visible.filter(s => !replacing || !type || s.type === type);
  const marked = available.filter(s => selected.has(s.id)).length;
  $('all').indeterminate = marked > 0 && marked < available.length;
  $('all').checked = marked > 0 && marked === available.length;
  $('all').disabled = !available.length || (replacing && new Set(available.map(s=>s.type)).size > 1);
  $('all').title = replacing ? '先选择一种类型，再全选筛选结果' : '选择当前筛选结果';
  $('rows').querySelectorAll('input').forEach((box,i) => {
    box.disabled = replacing && !!type && visible[i].type !== type;
    box.checked = selected.has(visible[i].id);
  });
  const target = $('target');
  target.hidden = !replacing;
  $('apply').hidden = !replacing && group !== 'unused';
  $('clear').hidden = !chosen.length;
  if ($('apply').hidden) {
    $('summary').textContent = group === 'all' ? '选择「可清理」删除样式，或选择「实际使用」批量替换。' :
      '这些样式由默认规则、修订记录、编号或其他样式引用，清理时自动保留。';
    return;
  }
  let summary = '已选 ' + chosen.length + ' 项';
  if (replacing) {
    const last = target.value;
    target.replaceChildren(new Option(type ? '选择目标样式' : '先选择源样式',''));
    for (const s of styles) {
      if (s.type === type && !selected.has(s.id)) target.add(new Option(s.name,s.id));
    }
    target.value = last;
    if (!target.value) target.selectedIndex = 0;
    target.disabled = !type;
    if (type) summary += ' · 影响 ' + chosen.reduce((n,s)=>n+s.count,0) +
      ({paragraph:' 个段落',character:' 个文字片段',table:' 个表格'})[type];
  }
  $('summary').textContent = summary;
  $('apply').disabled = !chosen.length || (replacing && !target.value);
  $('apply').textContent = replacing ? '执行替换' : '清理所选';
}

$('all').onchange = () => {
  const type = current().data.all_styles.find(s => selected.has(s.id))?.type;
  for (const style of visible) {
    if (group === 'used' && type && type !== style.type) continue;
    if ($('all').checked) selected.add(style.id);
    else selected.delete(style.id);
  }
  updateSelection();
};
$('clear').onclick = () => { selected.clear(); updateSelection(); };
$('target').onchange = updateSelection;
$('kind').onchange = $('query').oninput = renderRows;

$('apply').onclick = () => run('正在生成副本…', async () => {
  const {file} = current();
  const ids = JSON.stringify([...selected]);
  const clean = group === 'unused';
  const result = clean ? await post('/process',{file,style_ids:ids}) :
    await post('/replace',{file,old_style_ids:ids,new_style_id:$('target').value});
  const response = await fetch('/download?file_id='+encodeURIComponent(result.file_id));
  if (!response.ok) throw new Error('读取结果失败，请重试');
  const blob = await response.blob();
  if (!blob.size) throw new Error('生成的副本为空');
  const data = await post('/preview-file',{file_id:result.file_id,mode:'all'});
  const label = clean ? '已清理 '+result.removed+' 个样式' : '已替换 '+result.total_replaced+' 处';
  const protectedCount = clean ? selected.size-result.removed : 0;
  versions.push({file:new File([blob],file.name,{type:blob.type}),data,label});
  selected.clear();
  showVersion(clean && data.unused_count ? 'unused' : 'used');
  notify(label + (protectedCount ? '，另有 '+protectedCount+' 项因依赖保留' : '，可导出副本'));
});

$('undoBtn').onclick = () => {
  if (versions.length < 2) return;
  versions.pop();
  selected.clear();
  showVersion(group);
  notify('已恢复上一步的文档');
};
$('export').onclick = () => {
  const link = document.createElement('a');
  link.href = URL.createObjectURL(current().file);
  link.download = current().file.name.replace(/\.docx$/i,'_样式已整理.docx');
  link.click();
  setTimeout(() => URL.revokeObjectURL(link.href),60000);
};
$('guide').onclick = () => $('help').showModal();
$('choose').onclick = $('change').onclick = () => $('file').click();
$('file').onchange = event => {
  openFile(event.target.files[0]);
  event.target.value = '';
};
window.ondragover = event => {
  event.preventDefault();
  if (!locked() && event.dataTransfer.types.includes('Files')) document.body.classList.add('drag');
};
window.ondragleave = event => {
  if (!event.relatedTarget) document.body.classList.remove('drag');
};
window.ondrop = event => {
  event.preventDefault();
  document.body.classList.remove('drag');
  openFile(event.dataTransfer.files[0]);
};
window.onkeydown = event => {
  if (locked() || !event.ctrlKey || event.target.matches('input,select')) return;
  const action = {o:'choose',s:'export',z:'undoBtn'}[event.key.toLowerCase()];
  if (action) {
    event.preventDefault();
    $(action).click();
  }
};
