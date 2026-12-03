import { createWorkspace, fieldValue, valueOf, normalizeValue, updateRecord, projectRecords, gridRows, leafGroups, groupFields, sortRules, makeView, saveField, deleteField, newTable, defaultsFor, TYPES, VIEW_TYPES, editable, dateKey, relativeDate, addDays, uid } from './model.js';
import { GC, connectWorkspace } from './collaboration.js';
import { SharedHistory, difference, applyChanges, structureGuardMessage } from './shared-model.js';
import { demoUsers, defaultDemoUser, findDemoUser, demoReadOnlyMessage, demoRoomNeedsEditorMessage } from './demo-users.js';

const runtimeConfig = await fetch('/runtime-config').then(response => {
  if (!response.ok) throw new Error('无法读取运行配置');
  return response.json();
});
if (runtimeConfig.licenseKey) GC.Spread.Sheets.LicenseKey = runtimeConfig.licenseKey;
const S = GC.Spread.Sheets;
const $ = id => document.getElementById(id);
const room = new URLSearchParams(location.search).get('room') || 'multi-view-datamanager-v1';
const personalKey = `multi-view-personal:${room}`;
const demoUserKey = `multi-view-user:${room}`;
let currentUser = defaultDemoUser;
try { currentUser = findDemoUser(sessionStorage.getItem(demoUserKey)) || defaultDemoUser; }
catch (error) { console.warn('无法读取当前用户', error); }
const mobileLayout = window.matchMedia('(max-width: 1000px)');
const FONT_STACK = 'Inter, "Microsoft YaHei", "微软雅黑", -apple-system, BlinkMacSystemFont, "Noto Sans", "Liberation Sans", "PingFang SC", "Hiragino Sans GB", "Noto Sans CJK SC", "Noto Sans SC", "WenQuanYi Micro Hei", system-ui, sans-serif';
const sansFont = (size, weight = '') => (weight ? weight + ' ' : '') + size + ' ' + FONT_STACK;
let workspace = createWorkspace();
workspace.currentUser = currentUser.name;
let state = workspace.tables.find(t => t.id === workspace.activeTableId);
let history = new SharedHistory(workspace);
let collaboration;
let switchingUser = false;
let published = structuredClone(workspace);
let editingId = null;
let editingTableId = null;
let editingFieldId = null;
let pendingBefore = null;
let editFrame = 0;
let drag = null;
let ghost = null;
let dropColumn = -1;
let dragFieldId = null;
let dragDropIndex = -1;
let rowDropIndex = -1;
let rowDropAfter = false;
let layoutPending = false;

const palette = {
  '待开始': ['#f2eef4', '#7a6b80'], '进行中': ['#f8ebf3', '#941966'], '已完成': ['#e6f5ec', '#319461'], '已暂停': ['#edf0f4', '#8b94a4'],
  '重要紧急': ['#ffeded', '#de5e67'], '紧急不重要': ['#fff0e2', '#ca8642'], '重要不紧急': ['#fff6cf', '#b28c1c'], '不紧急不重要': ['#e5f5ee', '#389b76'],
  '已延期': ['#ffeded', '#d65b65'], '正常': ['#eef7f1', '#419867'], '延期完成': ['#fff0e2', '#ca8642'],
  '初步沟通': ['#f2eef4', '#7a6b80'], '需求确认': ['#f8ebf3', '#941966'], '方案报价': ['#fff0e2', '#ca8642'], '合同签订': ['#e6f5ec', '#319461'],
  '待撰写': ['#f2eef4', '#7a6b80'], '待审核': ['#fff6cf', '#b28c1c'], '已发布': ['#e6f5ec', '#319461'],
  '公众号': ['#e6f5ec', '#319461'], '视频号': ['#ffeded', '#d65b65'], '小红书': ['#f8ebf3', '#941966'], '官网': ['#f2eef4', '#7a6b80']
};
const personColors = ['#c2688f', '#8f74c9', '#48a89b', '#d59a55'];
const fieldIcons = { text: 'A', number: '#', date: '▦', select: '◉', multiselect: '☷', person: '●', progress: '%', rating: '★', button: '↗', creator: '♙', computed: 'ƒ' };
const view = () => state.views.find(v => v.id === state.activeView) || state.views[0];
const findRecord = id => state.records.find(r => r.id === id);
const groupTitle = key => key || '未设置';
const colorFor = value => palette[value] || ['#f6eaf1', '#8a3c6b'];

// Workbook remains the rendering host in all five view types.
const spread = new S.Workbook($('ss'), {
  sheetCount: 1, tabStripVisible: false, newTabVisible: false,
  allowUserDragDrop: false, allowUserDragFill: false, allowUserResize: false,
  allowUndo: false, allowContextMenu: false, showHorizontalScrollbar: true, showVerticalScrollbar: true,
  scrollbarShowMax: false
});
let sheet = spread.getActiveSheet();
// 像素滚动：所有视图共用同一个 Workbook，每次滚动 10 像素。
spread.options.scrollByPixel = true;
spread.options.scrollPixel = 10;
function configureSheet() {
  sheet.name('任务');
  sheet.options.rowHeaderVisible = false;
  sheet.options.colHeaderVisible = false;
  sheet.options.gridline = { showVerticalGridline: false, showHorizontalGridline: false };
  sheet.options.isProtected = true;
  sheet.options.selectionBorderColor = '#941966';
  sheet.options.selectionBackColor = 'rgba(148, 25, 102, 0.06)';
  sheet.options.frozenlineColor = '#e4e9f1';
  sheet.defaults.rowHeight = 38;
  sheet.setDefaultStyle(Object.assign(new S.Style(), { font: sansFont('12px'), foreColor: '#414b60', backColor: '#ffffff', locked: true, vAlign: S.VerticalAlign.center }));
}
configureSheet();

function clippedText(ctx, text, x, y, maxWidth) {
  let result = String(text ?? '');
  if (ctx.measureText(result).width > maxWidth) {
    while (result.length && ctx.measureText(result + '…').width > maxWidth) result = result.slice(0, -1);
    result += '…';
  }
  ctx.fillText(result, x, y);
}

function rounded(ctx, x, y, width, height, radius, fill, stroke) {
  ctx.beginPath();
  ctx.roundRect(x, y, Math.max(0, width), Math.max(0, height), radius);
  if (fill) { ctx.fillStyle = fill; ctx.fill(); }
  if (stroke) { ctx.strokeStyle = stroke; ctx.lineWidth = 1; ctx.stroke(); }
}

function pill(ctx, text, x, y, maxWidth = 200) {
  const [background, foreground] = colorFor(text);
  ctx.font = sansFont('11px');
  ctx.textAlign = 'left';
  const width = Math.min(maxWidth, ctx.measureText(String(text)).width + 20);
  rounded(ctx, x, y, width, 21, 10, background);
  ctx.fillStyle = foreground;
  ctx.textBaseline = 'middle';
  clippedText(ctx, text, x + 10, y + 12, width - 17);
  return width;
}

function person(ctx, text, x, y) {
  const field = state.fields.find(f => f.id === 'owner');
  const i = Math.max(0, (field?.options||workspace.members).indexOf(text));
  ctx.fillStyle = personColors[i % personColors.length];
  ctx.beginPath(); ctx.arc(x + 10, y, 10, 0, 2 * Math.PI); ctx.fill();
  ctx.font = sansFont('9px'); ctx.textAlign = 'center'; ctx.textBaseline = 'middle'; ctx.fillStyle = 'white';
  ctx.fillText(String(text).slice(0, 1), x + 10, y);
  ctx.textAlign = 'left'; ctx.font = sansFont('12px'); ctx.fillStyle = '#59647a';
  ctx.fillText(text || '未分配', x + 29, y);
}

function pillSpan(text, value) {
  const [background, foreground] = colorFor(value || '');
  const el = document.createElement('span');
  el.className = 'ss-pill';
  el.style.background = background;
  el.style.color = foreground;
  el.textContent = text;
  return el;
}
function avatarSpan(name, field) {
  const list = field?.options || workspace.members || [];
  const i = Math.max(0, list.indexOf(name));
  const el = document.createElement('span');
  el.className = 'ss-avatar';
  el.style.background = personColors[i % personColors.length];
  el.textContent = String(name || '').slice(0, 1);
  return el;
}
function placeMenu(menu, anchor) {
  menu.style.minWidth = `${Math.min(Math.max(160, anchor.width), 280)}px`;
  menu.style.left = '0px';
  menu.style.top = '0px';
  const width = menu.offsetWidth, height = menu.offsetHeight;
  menu.style.left = `${Math.max(8, Math.min(anchor.left, innerWidth - width - 8))}px`;
  let top = anchor.bottom + 4;
  if (top + height > innerHeight - 8) top = Math.max(8, anchor.top - height - 4);
  menu.style.top = `${top}px`;
}
let cellPicker = null;
function closeCellPicker(save = false) {
  if (!cellPicker) return;
  const picker = cellPicker;
  cellPicker = null;
  picker.menu.remove();
  if (save && picker.field.type === 'multiselect') {
    const next = Array.isArray(picker.value) ? [...picker.value] : [];
    const record = findRecord(picker.recordId);
    const current = Array.isArray(record?.[picker.field.id]) ? record[picker.field.id] : [];
    if (JSON.stringify([...current].sort()) !== JSON.stringify([...next].sort())) {
      commit('编辑记录', () => updateRecord(state, picker.recordId, { [picker.field.id]: next }));
    }
  }
}
function renderCellPicker(picker) {
  const { field, menu, value } = picker;
  menu.replaceChildren();
  const options = field.type === 'multiselect'
    ? (field.options || []).map(item => ({ label: item, value: item }))
    : [{ label: '未设置', value: '' }, ...(field.options || []).map(item => ({ label: item, value: item }))];
  for (const option of options) {
    const button = document.createElement('button');
    button.type = 'button';
    button.className = 'ss-menu-option';
    button.dataset.value = option.value;
    button.setAttribute('role', 'option');
    button.setAttribute('aria-label', option.label);
    if (field.type === 'person' && option.value) {
      button.append(avatarSpan(option.value, field));
      const label = document.createElement('span');
      label.className = 'ss-person-name';
      label.textContent = option.label;
      button.append(label);
    } else button.append(pillSpan(option.label, option.value));
    const selected = field.type === 'multiselect' ? value.includes(option.value) : value === option.value;
    button.setAttribute('aria-selected', String(selected));
    if (selected) {
      button.classList.add('is-selected');
      const check = document.createElement('span');
      check.className = 'ss-check';
      check.textContent = '✓';
      button.append(check);
    }
    button.addEventListener('click', () => {
      if (field.type === 'multiselect') {
        const index = picker.value.indexOf(option.value);
        if (index >= 0) picker.value.splice(index, 1); else picker.value.push(option.value);
        renderCellPicker(picker);
      } else {
        commit('编辑记录', () => updateRecord(state, picker.recordId, { [field.id]: option.value }));
        closeCellPicker(false);
      }
    });
    menu.append(button);
  }
  if (field.type === 'multiselect') {
    const done = document.createElement('button');
    done.type = 'button';
    done.className = 'ss-menu-done';
    done.textContent = '完成';
    done.addEventListener('click', () => closeCellPicker(true));
    menu.append(done);
  }
  placeMenu(menu, picker.anchor);
}
function openCellPicker(recordId, field, row, col) {
  if (!currentUser.canEdit) return;
  closeCellPicker(false);
  const host = $('ss').getBoundingClientRect();
  const rect = sheet.getCellRect(row, col);
  const anchor = { left: host.left + rect.x, top: host.top + rect.y, bottom: host.top + rect.y + rect.height, width: rect.width };
  const record = findRecord(recordId);
  const raw = record?.[field.id];
  const menu = document.createElement('div');
  menu.className = 'ss-pill-menu';
  menu.setAttribute('role', 'listbox');
  if (field.type === 'multiselect') menu.setAttribute('aria-multiselectable', 'true');
  cellPicker = {
    recordId,
    field,
    value: field.type === 'multiselect' ? (Array.isArray(raw) ? [...raw] : []) : (raw ?? ''),
    menu,
    anchor
  };
  renderCellPicker(cellPicker);
  document.body.append(menu);
  placeMenu(menu, anchor);
}
document.addEventListener('mousedown', event => {
  if (!cellPicker) return;
  if (cellPicker.menu.contains(event.target)) return;
  closeCellPicker(true);
}, true);
document.addEventListener('keydown', event => {
  if (event.key === 'Escape' && cellPicker) closeCellPicker(false);
});
window.addEventListener('resize', () => closeCellPicker(false));
document.addEventListener('scroll', event => {
  if (cellPicker && !cellPicker.menu.contains(event.target)) closeCellPicker(false);
}, true);

class FieldCell extends S.CellTypes.Base {
  constructor(field) { super(); this.field = field; }
  paint(ctx, value, x, y, w, h, style, context) {
    if (!ctx) return;
    ctx.save(); ctx.beginPath(); ctx.rect(x, y, w, h); ctx.clip();
    const text = Array.isArray(value) ? value.join('、') : String(value ?? '');
    if (this.field.type === 'person' && text) person(ctx, text, x + 12, y + h / 2);
    else if (['select', 'computed', 'person', 'multiselect'].includes(this.field.type) && text) pill(ctx, text, x + 10, y + (h - 21) / 2, w - 18);
    else if (this.field.type === 'progress') {
      const progress = Math.max(0, Math.min(100, Number(value) || 0));
      rounded(ctx, x + 10, y + h / 2 - 4, w - 42, 8, 4, '#edf0f5');
      rounded(ctx, x + 10, y + h / 2 - 4, (w - 42) * progress / 100, 8, 4, '#941966');
      ctx.font = sansFont('10px'); ctx.fillStyle = '#68748b'; ctx.textAlign = 'right'; ctx.textBaseline = 'middle'; ctx.fillText(`${progress}%`, x + w - 10, y + h / 2);
    } else if (this.field.type === 'rating') {
      ctx.font = sansFont('14px'); ctx.fillStyle = '#dba943'; ctx.textAlign = 'left'; ctx.textBaseline = 'middle'; ctx.fillText('★'.repeat(Number(value) || 0) + '☆'.repeat(5 - (Number(value) || 0)), x + 10, y + h / 2);
    } else if (this.field.type === 'button') {
      const disabled = this.field.action === 'complete' && !currentUser.canEdit;
      rounded(ctx, x + 10, y + h / 2 - 11, Math.min(w - 20, 88), 22, 5, disabled ? '#f1f3f7' : '#f8ebf3', disabled ? '#e4e9f1' : '#e8d9e1');
      ctx.font = sansFont('11px'); ctx.fillStyle = disabled ? '#68748b' : '#7d2a5e'; ctx.textAlign = 'center'; ctx.textBaseline = 'middle'; ctx.fillText(String(value), x + 54, y + h / 2);
    }
    else {
      ctx.font = this.field.id === 'title' ? sansFont('12px') : sansFont('11px');
      ctx.fillStyle = this.field.id === 'note' ? '#8a93a4' : '#465168'; ctx.textAlign = 'left'; ctx.textBaseline = 'middle';
      let display=text;
      if(this.field.type==='number'&&value!==''&&value!=null){const options={integer:{maximumFractionDigits:0},decimal:{minimumFractionDigits:2,maximumFractionDigits:2},percent:{style:'percent',maximumFractionDigits:2},currency:{style:'currency',currency:'CNY'}};display=new Intl.NumberFormat('zh-CN',options[this.field.format]||{maximumFractionDigits:10}).format(Number(value));}
      const showView = this.field.id === 'title' && view().type === 'grid' && context?.sheet?.getActiveRowIndex() === context.row;
      clippedText(ctx, display, x + 12, y + h / 2, w - (showView ? 68 : 24));
      if (showView) {
        const bx = x + w - 50, by = y + h / 2 - 10;
        rounded(ctx, bx, by, 42, 20, 10, '#f8ebf3', '#e8d9e1');
        ctx.font = sansFont('10px'); ctx.fillStyle = '#941966'; ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
        ctx.fillText('查看', bx + 21, y + h / 2 + 1.5);
      }
    }
    ctx.restore();
  }
  // Native input/select editors keep keyboard and IME editing on the DataRange path.
  createEditorElement() {
    const root = document.createElement('div');
    root.setAttribute('gcUIElement', 'gcEditingInput');
    const input = document.createElement(['select','person','multiselect'].includes(this.field.type) ? 'select' : 'input');
    input.setAttribute('gcUIElement', 'gcEditingInput');
    input.setAttribute('aria-label', this.field.name);
    if (['select','person'].includes(this.field.type)) {
      input.add(new Option('未设置', ''));
      (this.field.options||[]).forEach(value => input.add(new Option(value, value)));
    } else if (this.field.type === 'multiselect') { input.multiple=true; (this.field.options||[]).forEach(value => input.add(new Option(value,value))); }
    else input.type = this.field.type === 'date' ? 'date' : ['number','progress','rating'].includes(this.field.type) ? 'number' : 'text';
    Object.assign(input.style, { width: '100%', height: '100%', minWidth: '0', border: '0', outline: 'none', padding: '0 9px', font: sansFont(mobileLayout.matches ? '16px' : '12px'), background: 'white', color: '#34415d', boxSizing: 'border-box' });
    if (input.type === 'number') { input.step = this.field.type === 'rating' ? '1' : 'any'; if(this.field.type==='progress'){input.min='0';input.max='100';} if(this.field.type==='rating'){input.min='0';input.max='5';} }
    root.append(input);
    return root;
  }
  setEditorValue(root, value) { const input=root.firstElementChild; if(input.multiple){const values=Array.isArray(value)?value:[];[...input.options].forEach(o=>o.selected=values.includes(o.value));}else input.value = value ?? ''; }
  getEditorValue(root) { const input=root.firstElementChild; return input.multiple?[...input.selectedOptions].map(o=>o.value):input.value; }
  updateEditor(root, style, rect) { Object.assign(root.style, { width: `${rect.width}px`, height: `${rect.height}px`, background: 'white' }); }
  focus(root) { root.firstElementChild.focus(); }
  isReservedKey(e) { return this.field.type === 'select' && [38, 40].includes(e.keyCode); }
  isImeAware() { return true; }
}

class LayoutCell extends S.CellTypes.Base {
  paint(ctx, value, x, y, w, h) {
    if (!ctx || !value) return;
    ctx.save(); ctx.beginPath(); ctx.rect(x, y, w, h); ctx.clip();
    ctx.textBaseline = 'middle'; ctx.textAlign = 'left';
    if (value.kind === 'group') {
      ctx.font = sansFont('12px'); ctx.fillStyle = '#8b95a5';
      ctx.fillText(view().collapsed.includes(value.key) ? '›' : '⌄', x + 15, y + h / 2 - 1);
      const width = pill(ctx, value.label||groupTitle(value.key), x + 36, y + (h - 21) / 2);
      ctx.font = sansFont('10px'); ctx.fillStyle = '#9ba4b4';
      ctx.fillText(`${value.count} 条记录`, x + 49 + width, y + h / 2);
    } else if (value.kind === 'header') {
      ctx.font = sansFont('11px'); ctx.fillStyle = '#939dae';
      ctx.fillText(value.icon || '', x + 12, y + h / 2);
      ctx.fillStyle = '#6e798e'; clippedText(ctx, value.text, x + 33, y + h / 2, w - 40);
    } else if (value.kind === 'add') {
      ctx.font = sansFont('17px'); ctx.fillStyle = '#aab5c7'; ctx.fillText('+', x + 15, y + h / 2);
      ctx.font = sansFont('11px'); ctx.fillStyle = '#a0aabd'; ctx.fillText('添加记录', x + 39, y + h / 2);
    } else if (value.kind === 'empty') {
      ctx.font = sansFont('12px'); ctx.fillStyle = '#98a2b4'; ctx.fillText('没有符合条件的任务', x + 20, y + h / 2);
    }
    ctx.restore();
  }
  format(value) { return value?.text || value?.key || ''; }
}

// Row-number cell: shows a grip handle when its row is the active one.
class IndexCell extends S.CellTypes.Base {
  paint(ctx, value, x, y, w, h, style, context) {
    if (!ctx) return;
    const active = context?.sheet ? context.sheet.getActiveRowIndex() === context.row : false;
    const canDrag = currentUser.canEdit && active && !sortRules(view()).length;
    ctx.save();
    ctx.beginPath(); ctx.rect(x, y, w, h); ctx.clip();
    ctx.textBaseline = 'middle';
    ctx.textAlign = 'center';
    ctx.font = sansFont('11px');
    ctx.fillStyle = '#a4adbd';
    ctx.fillText(String(value ?? ''), x + w / 2 + (canDrag ? 5 : 0), y + h / 2);
    if (canDrag) {
      ctx.fillStyle = '#b3a5ad';
      for (let row = 0; row < 3; row++) {
        for (let col = 0; col < 2; col++) {
          ctx.beginPath();
          ctx.arc(x + 8 + col * 4, y + h / 2 - 4 + row * 4, 1.8, 0, Math.PI * 2);
          ctx.fill();
        }
      }
    }
    ctx.restore();
  }
  format(value) { return String(value ?? ''); }
}

function paintSummary(ctx,record,x,y,w){
  const fields=view().columns.map(id=>state.fields.find(f=>f.id===id)).filter(f=>f&&f.id!=='title'&&f.type!=='button').slice(0,4);
  fields.forEach((field,index)=>{const cy=y+index*24;ctx.font=sansFont('10px');ctx.fillStyle='#949eaf';ctx.textAlign='left';ctx.textBaseline='middle';clippedText(ctx,field.name,x,cy+12,72);new FieldCell(field).paint(ctx,valueOf(record,field),x+72,cy,w-72,24,{});});
}

class CardCell extends S.CellTypes.Base {
  paint(ctx, value, x, y, w, h, style) {
    if (!ctx) return;
    ctx.save(); ctx.beginPath(); ctx.rect(x, y, w, h); ctx.clip();
    ctx.fillStyle = style.backColor || '#f5f7fb'; ctx.fillRect(x, y, w, h);
    ctx.textAlign = 'left';
    if (!value) { ctx.restore(); return; }
    if(value.kind==='header') {ctx.font=sansFont('10px');ctx.fillStyle='#69758b';ctx.textBaseline='middle';ctx.textAlign='left';clippedText(ctx,value.text,x+8,y+h/2,w-16);ctx.restore();return;}
    if (value.kind === 'boardHeader') {
      const [bg, fg] = colorFor(value.key);
      ctx.fillStyle = fg; ctx.beginPath(); ctx.arc(x + 22, y + h / 2, 4, 0, 2 * Math.PI); ctx.fill();
      ctx.font = sansFont('13px','600'); ctx.fillStyle = '#4d5a72'; ctx.textBaseline = 'middle';
      clippedText(ctx, groupTitle(value.key), x + 35, y + h / 2, w - 100);
      rounded(ctx, x + w - 75, y + 19, 23, 21, 5, '#e8edf4');
      ctx.font = sansFont('10px'); ctx.textAlign = 'center'; ctx.fillStyle = '#909bae'; ctx.fillText(value.count, x + w - 63.5, y + 29.5);
      if (currentUser.canEdit) {
        ctx.textAlign = 'left'; ctx.font = sansFont('20px'); ctx.fillStyle = '#9ca8bb'; ctx.fillText('+', x + w - 35, y + h / 2);
      }
    } else if (value.kind === 'card') {
      const record = value.record;
      rounded(ctx, x + 12, y + 3, w - 24, h - 12, 7, '#fff', '#e4e9f1');
      ctx.font = sansFont('12px','600'); ctx.fillStyle = '#37435c'; ctx.textBaseline = 'middle';
      clippedText(ctx, record.title, x + 27, y + 29, w - 57);
      paintSummary(ctx,record,x+27,y+47,w-54);
    } else if (value.kind === 'boardAdd') {
      ctx.font = sansFont('12px'); ctx.fillStyle = '#9aa6b9'; ctx.textBaseline = 'middle'; ctx.fillText('+  添加任务', x + 25, y + 27);
    } else if (value.kind === 'calendarDay') {
      ctx.fillStyle=value.outside?'#f7f8fb':'#fff';ctx.fillRect(x,y,w,h);ctx.fillStyle='#f8f9fc';ctx.fillRect(x,y,w,28);ctx.font=sansFont('11px');ctx.fillStyle=value.outside?'#b3bbc9':'#778197';ctx.textBaseline='middle';ctx.fillText(value.label,x+10,y+14);
      if (currentUser.canEdit) ctx.fillText('+',x+w-16,y+14);
      if(value.today){ctx.fillStyle='#941966';ctx.beginPath();ctx.arc(x+w-18,y+17,4,0,Math.PI*2);ctx.fill();}
      value.records.slice(0,2).forEach((record,i)=>{const cy=y+33+i*25;rounded(ctx,x+5,cy,w-10,21,4,colorFor(record.status)[0]);ctx.fillStyle=colorFor(record.status)[1];ctx.fillRect(x+5,cy,3,21);ctx.font=sansFont('10px');ctx.fillStyle='#465168';ctx.textAlign='left';clippedText(ctx,record.title,x+12,cy+11,w-22);});
      if(value.records.length>2){ctx.font=sansFont('10px');ctx.fillStyle='#8a5172';ctx.fillText(`查看全部 ${value.records.length} 项`,x+8,y+h-10);}
    } else if (value.kind === 'gantt') {
      const start=value.record[view().startField]||value.record[view().endField],end=value.record[view().endField]||start;
      ctx.fillStyle=value.weekend?'#f7f9fc':'#fff';ctx.fillRect(x,y,w,h);
      if(start&&end&&value.day>=start&&value.day<=end){ctx.fillStyle='#dfb2c9';ctx.fillRect(x,y+h/2-9,w,18);if(value.day===start||value.day===end){ctx.fillStyle='#8f2f65';ctx.fillRect(value.day===start?x+2:x+w-5,y+h/2-5,3,10);}}
      else {ctx.fillStyle=value.weekend?'#fafbfd':'#fff';ctx.fillRect(x,y,w,h);}
      if(value.today){ctx.fillStyle='#dc5965';ctx.fillRect(x,y,1,h);}
    } else if (value.kind === 'gallery') {
      rounded(ctx,x+8,y+6,w-16,h-12,7,'#fff','#e4e9f1');
      ctx.fillStyle=colorFor(value.record.status)[0];ctx.fillRect(x+9,y+7,w-18,Math.min(78,h*.34));
      ctx.font=sansFont('12px','600');ctx.fillStyle='#37435c';ctx.textBaseline='top';ctx.textAlign='left';clippedText(ctx,value.record.title,x+19,y+98,w-38);
      paintSummary(ctx,value.record,x+19,y+122,w-38);
    }
    ctx.restore();
  }
  format(value) { return value?.record?.title || value?.key || ''; }
}

// A single provider renders different projections of the same state.records.
class TaskDataProvider {
  constructor() {
    this.typeName = 'TaskDataProvider';
    this.layoutCell = new LayoutCell();
    this.cardCell = new CardCell();
    this.indexCell = new IndexCell();
  }
  rebuild() {
    const current = view();
    this.fields = current.columns.map(id => state.fields.find(f => f.id === id)).filter(Boolean);
    if (!this.fields.some(f => f.id === 'title')) this.fields.unshift(state.fields[0]);
    this.cells = new Map(this.fields.map(f => [f.id, new FieldCell(f)]));
    this.records = projectRecords(state,current);
    this.groups = current.type === 'board' ? leafGroups(state,current) : [];
    this.rows = current.type === 'grid' ? gridRows(state, current) : [];
    if (!currentUser.canEdit) this.rows = this.rows.filter(item => item.kind !== 'add');
    if(current.type==='calendar') {
      const [year,month]=current.month.split('-').map(Number),first=new Date(year,month-1,1),offset=(first.getDay()+6)%7;
      this.calendarStart=relativeDate(-offset,first);this.calendarDays=Array.from({length:42},(_,i)=>addDays(this.calendarStart,i));
      this.rowCount=7;this.colCount=7;
    } else if(current.type==='gantt') { this.rowCount=Math.max(1,this.records.length+1);this.colCount=44; }
    else if(current.type==='gallery') { this.galleryColumns=Math.max(1,Math.floor(($('ss').clientWidth||1000)/250));this.rowCount=Math.max(1,Math.ceil(this.records.length/this.galleryColumns));this.colCount=this.galleryColumns; }
    else {
      this.rowCount = current.type === 'grid' ? this.rows.length : Math.max(1, ...this.groups.map(g => g.records.length)) + 2;
      this.colCount = current.type === 'grid' ? this.fields.length + (currentUser.canEdit ? 2 : 1) : Math.max(1, this.groups.length);
    }
    this.styleCache = new Map();
  }
  recordAt(row, col) {
    if (view().type === 'grid') return this.rows[row]?.kind === 'record' ? findRecord(this.rows[row].id) : null;
    if(view().type==='calendar') return row>0?this.records.filter(r=>(r[view().dateField]||'')===this.calendarDays[(row-1)*7+col])[0]||null:null;
    if(view().type==='gantt') return this.records[row-1]||null;
    if(view().type==='gallery') return this.records[row*this.galleryColumns+col]||null;
    return this.groups[col]?.records[row - 1] || null;
  }
  getValue(row, col) {
    if(view().type==='calendar') {
      if(row>=7||col>=7)return null;
      if(row===0)return {kind:'header',text:['周一','周二','周三','周四','周五','周六','周日'][col]};
      const day=this.calendarDays[(row-1)*7+col],dateField=state.fields.find(f=>f.id===view().dateField);
      return {kind:'calendarDay',label:day.slice(-2),today:day===dateKey(),outside:day.slice(0,7)!==view().month,records:this.records.filter(r=>r[dateField?.id]===day)};
    }
    if(view().type==='gantt') {
      if(row>=this.rowCount||col>=this.colCount)return null;
      if(row===0)return {kind:'header',text:col<2?['任务','负责人'][col]:addDays(view().timelineStart,col-2).slice(-2)};
      const record=this.records[row-1];
      if(!record)return null;
      if(col===0)return {kind:'header',text:record.title||''};
      if(col===1)return {kind:'header',text:record.owner||''};
      return {kind:'gantt',record,day:addDays(view().timelineStart,col-2),today:addDays(view().timelineStart,col-2)===dateKey(),weekend:[0,6].includes(new Date(addDays(view().timelineStart,col-2)+'T00:00:00').getDay())};
    }
    if(view().type==='gallery') {if(col>=this.galleryColumns||row>=this.rowCount)return null;const record=this.records[row*this.galleryColumns+col];return record?{kind:'gallery',record}:null;}
    if (view().type === 'board') {
      const group = this.groups[col];
      if (!group) return null;
      if (row === 0) return { kind: 'boardHeader', key: group.labels.join(' / '), count: group.records.length };
      const record = group.records[row - 1];
      if (record) return { kind: 'card', record };
      return currentUser.canEdit && row === group.records.length + 1 ? { kind: 'boardAdd' } : null;
    }
    const item = this.rows[row];
    if (!item) return null;
    if (item.kind === 'header') {
      if (col === 0) return '#';
      if (currentUser.canEdit && col === this.colCount - 1) return '+';
      const field = this.fields[col - 1];
      if (!field) return null;
      return { kind: 'header', icon: fieldIcons[field.type], text: field.name };
    }
    if (item.kind === 'record') {
      if (col === 0) return item.index;
      const field = this.fields[col - 1];
      return field ? valueOf(findRecord(item.id), field) : null;
    }
    return col === 0 && ['group', 'add', 'empty'].includes(item.kind) ? item : null;
  }
  getStyle(row, col) {
    const board = view().type === 'board';
    const special=['calendar','gantt','gallery'].includes(view().type);
    if(special){const style=new S.Style();style.locked=true;style.backColor='#fff';style.borderBottom=new S.LineBorder('#e9edf3',S.LineStyle.thin);style.borderRight=new S.LineBorder('#e9edf3',S.LineStyle.thin);style.cellType=view().type==='calendar'||view().type==='gantt'?this.cardCell:this.cardCell;return style;}
    const item = this.rows[row];
    const field = this.fields[col - 1];
    const dropMark = row === rowDropIndex ? `:drop${rowDropAfter ? 'after' : 'before'}` : '';
    const key = board ? `board:${col}${dropMark}` : `${item?.kind}:${col}${dropMark}`;
    if (this.styleCache.has(key)) return this.styleCache.get(key);
    const style = new S.Style();
    style.locked = true; style.vAlign = S.VerticalAlign.center;
    style.backColor = '#fff'; style.foreColor = '#465168';
    style.font = sansFont('11px');
    if (board) {
      style.backColor = col === dropColumn ? '#f7e9f1' : '#f7f4f6';
      style.cellType = this.cardCell;
      style.borderRight = new S.LineBorder('#fff', S.LineStyle.medium);
    } else {
      style.borderBottom = new S.LineBorder('#edf0f5', S.LineStyle.thin);
      if (item?.kind === 'record') {
        if (field) {
          style.cellType = this.cells.get(field.id); style.locked = !currentUser.canEdit || !editable(field);
          // Business dates are ISO strings. Automatic date parsing would pass an
          // /OADate(...)/ marker to the provider instead of the editor's value.
          if (field.type === 'date') style.formatter = '@';
        }
        if (col === 0) { style.cellType = this.indexCell; style.hAlign = S.HorizontalAlign.center; style.foreColor = '#a4adbd'; }
        if (row === rowDropIndex) {
          if (rowDropAfter) style.borderBottom = new S.LineBorder('#941966', S.LineStyle.medium);
          else style.borderTop = new S.LineBorder('#941966', S.LineStyle.medium);
        }
        style.borderRight = new S.LineBorder('#edf0f5', S.LineStyle.thin);
      } else if (item?.kind === 'header') {
        style.backColor = '#f8f9fc';
        style.borderRight = new S.LineBorder('#e8ecf2', S.LineStyle.thin);
        if (field) style.cellType = this.layoutCell;
        else { style.hAlign = S.HorizontalAlign.center; style.foreColor = '#9ba7b8'; }
      } else if (item?.kind === 'spacer') { style.backColor = '#fafbfd'; }
      else style.cellType = this.layoutCell;
    }
    this.styleCache.set(key, style);
    return style;
  }
  getSpans(row, col, rowCount, colCount) {
    if (view().type !== 'grid') return [];
    return this.rows.flatMap((item, i) => ['group', 'add', 'empty'].includes(item.kind) && i >= row && i < row + rowCount ? [new S.Range(i, 0, 1, this.colCount)] : []);
  }
  setValue(row, col, value, changes) {
    if (switchingUser || !currentUser.canEdit || !collaboration?.ready) return true;
    const item = this.rows[row];
    const field = this.fields[col - 1];
    if (view().type !== 'grid' || item?.kind !== 'record' || !field || !editable(field)) return true;
    try {
      // Keep this projection stable until a paste/edit batch finishes.
      const normalized = normalizeValue(field, value);
      pendingBefore ||= history.snapshot();
      updateRecord(state, item.id, { [field.id]: normalized });
      if (!editFrame) editFrame = requestAnimationFrame(flushEdits);
    } catch (error) { console.warn(error.message); showToast(error.message, 'error'); }
    return true; // The provider owns the value; do not write a second copy to Worksheet.
  }
  onClear(row, col, rowCount, colCount) {
    if (!currentUser.canEdit) return true;
    for (let r = row; r < row + rowCount; r++) for (let c = col; c < col + colCount; c++) {
      const field = this.fields[c - 1];
      if (field && !field.required && editable(field)) this.setValue(r, c, field.type === 'multiselect' ? [] : '');
    }
    return true;
  }
  onMouseDown(row, col, event) {
    if (event.button !== 0) return false;
    if (view().type === 'board') {
      const group = this.groups[col];
      if (!group) return true;
      sheet.setActiveCell(row, col);
      if (row === 0) {
        const rect = sheet.getCellRect(0, col);
        const host = $('ss').getBoundingClientRect();
        if (currentUser.canEdit && event.clientX - host.left > rect.x + rect.width - 48) openRecord(null, group.values);
        return true;
      }
      const record = this.recordAt(row, col);
      if (record && currentUser.canEdit) drag = { kind: 'card', id: record.id, x: event.clientX, y: event.clientY, sourceColumn: col, moved: false };
      else if (!record && currentUser.canEdit && row === group.records.length + 1) openRecord(null, group.values);
      return true;
    }
    if(view().type==='calendar'){
      if(row<1)return true;
      const day=this.calendarDays[(row-1)*7+col],value=this.getValue(row,col),rect=sheet.getCellRect(row,col),host=$('ss').getBoundingClientRect(),dy=event.clientY-host.top-rect.y,dx=event.clientX-host.left-rect.x;
      if(!view().dateField){showToast('请先添加日期字段并在日历中选择','error');return true;}
      if(currentUser.canEdit&&dy<28&&dx>rect.width-28){openRecord(null,{[view().dateField]:day});return true;}
      const index=Math.floor((dy-33)/25),record=dy>=33&&index<2?value.records[index]:null;
      if(record&&currentUser.canEdit)drag={kind:'calendar',id:record.id,field:view().dateField,x:event.clientX,y:event.clientY,moved:false};
      else if(record)openRecord(record.id);
      else if(value.records.length)showRecordList(day,value.records,{[view().dateField]:day});
      else if(currentUser.canEdit)openRecord(null,{[view().dateField]:day});
      return true;
    }
    if(view().type==='gantt'){
      const record=this.recordAt(row,col);if(!record)return true;
      const start=record[view().startField],end=record[view().endField],day=addDays(view().timelineStart,col-2),rect=sheet.getCellRect(row,col),host=$('ss').getBoundingClientRect(),dx=event.clientX-host.left-rect.x;
      if(currentUser.canEdit&&col>=2&&start&&end&&start<=day&&day<=end&&view().startField!==view().endField)drag={kind:'gantt',mode:day===start&&dx<10?'start':day===end&&dx>rect.width-10?'end':'move',id:record.id,start,end,startField:view().startField,endField:view().endField,sourceColumn:col,x:event.clientX,y:event.clientY,moved:false};
      else openRecord(record.id);return true;
    }
    if(view().type==='gallery'){const record=this.recordAt(row,col);if(record)openRecord(record.id);return true;}
    const item = this.rows[row];
    if (item?.kind === 'group') {
      sheet.endEdit();
      if (pendingBefore) flushEdits();
      const collapsed = view().collapsed;
      view().collapsed = collapsed.includes(item.key) ? collapsed.filter(k => k !== item.key) : [...collapsed, item.key];
      render(); save(); return true;
    }
    if (item?.kind === 'add') { startInlineRecord(item.values || (groupFields(view())[0] ? { [groupFields(view())[0]]: item.key } : {})); return true; }
    if (currentUser.canEdit && row === 0 && col === this.colCount - 1) { openNewField(); return true; }
    if (item?.kind === 'record' && col === 0) {
      sheet.setActiveCell(row, 0);
      sheet.setSelection(row, 0, 1, this.colCount);
      if (currentUser.canEdit) drag = { kind: 'row', id: item.id, x: event.clientX, y: event.clientY, moved: false };
      else openRecord(item.id);
      return true;
    }
    const titleCol = this.fields.findIndex(field => field.id === 'title') + 1;
    if (item?.kind === 'record' && titleCol > 0 && col === titleCol && sheet.getActiveRowIndex() === row) {
      const rect = sheet.getCellRect(row, col), host = $('ss').getBoundingClientRect();
      if (event.clientX - host.left > rect.x + rect.width - 54) { openRecord(item.id); return true; }
    }
    const field = this.fields[col - 1];
    if (item?.kind === 'record' && field?.type === 'button') {
      if (field.action !== 'complete') openRecord(item.id);
      else if (currentUser.canEdit) {
        const status = state.fields.find(f => f.id === 'status');
        if (status?.options?.includes('已完成')) commit('快捷完成任务', () => updateRecord(state, item.id, { status: '已完成' }));
        else showToast('当前表需要包含“已完成”选项的状态字段', 'error');
      }
      return true;
    }
    return false;
  }
  onDoubleClick(row, col) {
    if (view().type === 'board') {
      const record = this.recordAt(row, col);
      if (record) openRecord(record.id);
      return true;
    }
    if (currentUser.canEdit && view().type === 'grid') {
      const item = this.rows[row];
      const field = this.fields[col - 1];
      if (item?.kind === 'record' && field && ['select','person','multiselect'].includes(field.type)) {
        openCellPicker(item.id, field, row, col);
        return true;
      }
    }
    return false;
  }
  onContextMenu() { return true; }
  toJSON() { return { typeName: this.typeName }; }
}

const provider = new TaskDataProvider();
provider.rebuild();
// DataRange renders a view projection of workspace, which collaboration materializes from DataManager rows.
let dataRange = { repaint() {}, range() {} };
let dataRangeReady = false;

function save() {
  if (!collaboration) return;
  if (currentUser.canEdit) {
    const changes = difference(published, workspace);
    if (changes.length) {
      if (!collaboration.ready) { showToast('连接尚未恢复，请稍后再编辑', 'error'); return; }
      published = structuredClone(workspace);
      collaboration.submit(changes);
    }
  }
  try {
    localStorage.setItem(personalKey, JSON.stringify({ activeTableId: workspace.activeTableId,
      tables: workspace.tables.map(table => ({ id: table.id, activeView: table.activeView,
        views: table.views.map(({ id, query, collapsed, timelineStart, month }) => ({ id, query, collapsed, timelineStart, month })) })) }));
  } catch (error) { console.warn('个人视图设置保存失败', error); }
}

function flushEdits() {
  cancelAnimationFrame(editFrame); editFrame = 0;
  if (pendingBefore) { history.record(pendingBefore); pendingBefore = null; }
  render(); save();
}

function commit(label, action) {
  if (switchingUser) return false;
  if (!currentUser.canEdit) { showToast(demoReadOnlyMessage, 'error'); return false; }
  if (!collaboration?.ready) { showToast('协同连接不可用，请等待恢复', 'error'); return false; }
  if (!sheet.endEdit()) return false;
  if (pendingBefore) flushEdits();
  const before = history.snapshot();
  action();
  history.record(before);
  render(); save();
  console.log(label, { records: state.records.length, activeView: state.activeView });
  return true;
}

function render() {
  if (!dataRangeReady) return;
  layoutPending = false;
  hideRowMenu();
  provider.rebuild();
  const current = view();
  spread.suspendPaint();
  try {
    sheet.setRowCount(Math.max(provider.rowCount,current.type==='grid'?40:1));
    sheet.setColumnCount(Math.max(provider.colCount, 1));
    const range = dataRange.range();
    if (range.rowCount !== provider.rowCount || range.colCount !== provider.colCount) {
      dataRange.range(new S.Range(0, 0, provider.rowCount, provider.colCount));
    }
    const frozenRows = current.type === 'gallery' ? 0 : 1;
    const frozenCols = current.type === 'grid' || current.type === 'gantt' ? (mobileLayout.matches ? 1 : 2) : 0;
    // Re-assigning the same frozen count makes SpreadJS scroll back to the top,
    // so only touch it when the target view needs a different value.
    if (sheet.frozenRowCount() !== frozenRows) sheet.frozenRowCount(frozenRows);
    if (sheet.frozenColumnCount() !== frozenCols) sheet.frozenColumnCount(frozenCols);
    if (current.type === 'grid') {
      sheet.setColumnWidth(0, mobileLayout.matches ? 36 : 44);
      provider.fields.forEach((field, i) => {
        // Keep saved field widths intact; only cap the mobile title projection.
        const width = mobileLayout.matches && field.id === 'title'
          ? Math.min(field.width, Math.max(140, Math.min(220, $('ss').clientWidth * .55)))
          : field.width;
        sheet.setColumnWidth(i + 1, width);
      });
      if (currentUser.canEdit) sheet.setColumnWidth(provider.colCount - 1, 45);
      for (let r = 0; r < sheet.getRowCount(); r++) sheet.setRowHeight(r, provider.rows[r]?.kind === 'spacer' ? 14 : provider.rows[r]?.kind === 'group' ? 46 : r === 0 ? 40 : mobileLayout.matches ? 44 : 38);
    } else if(current.type==='board') {
      // Fit whole lanes into the actual canvas viewport, excluding scrollbars.
      // Keep lanes readable, then share any spare pixels across each screenful.
      // Include frozen panes: immediately after switching from a grid, SpreadJS
      // can still report the previous split until the suspended paint resumes.
      const availableWidth = Math.max(1, Math.floor(
        [0, 1, 2].reduce((total, pane) => total + sheet.getViewportWidth(pane), 0)
      ));
      const visibleColumns = Math.max(1, Math.min(provider.colCount, Math.floor(availableWidth / 270)));
      const width = Math.floor(availableWidth / visibleColumns);
      const remainder = availableWidth % visibleColumns;
      for (let c = 0; c < provider.colCount; c++) {
        sheet.setColumnWidth(c, width + (c % visibleColumns < remainder ? 1 : 0));
      }
      for (let r = 0; r < sheet.getRowCount(); r++) sheet.setRowHeight(r, r === 0 ? 60 : 163);
    } else if(current.type==='calendar') {
      for(let c=0;c<7;c++)sheet.setColumnWidth(c,Math.max(100,Math.floor(($('ss').clientWidth-20)/7)));
      sheet.setRowHeight(0,30);for(let r=1;r<7;r++)sheet.setRowHeight(r,Math.max(105,Math.floor(($('ss').clientHeight-50)/6)));
    } else if(current.type==='gantt') {
      sheet.setColumnWidth(0,mobileLayout.matches?Math.min(160,$('ss').clientWidth*.42):220);sheet.setColumnWidth(1,120);
      for(let c=2;c<provider.colCount;c++)sheet.setColumnWidth(c,44);
      for(let r=0;r<sheet.getRowCount();r++)sheet.setRowHeight(r,r===0?38:48);
    } else {
      const width=Math.floor(($('ss').clientWidth-20)/provider.galleryColumns);
      for(let c=0;c<provider.colCount;c++)sheet.setColumnWidth(c,width);
      for(let r=0;r<sheet.getRowCount();r++)sheet.setRowHeight(r,245);
    }
    dataRange.repaint();
  } finally { spread.resumePaint(); }
  const viewButton=(v,role)=>{const button=document.createElement('button');button.dataset.view=v.id;button.className=role==='tab'?'view-tab':'side-view';button.setAttribute('role',role);button.setAttribute('aria-selected',String(v.id===state.activeView));button.classList.toggle('active',v.id===state.activeView);button.innerHTML=`<svg><use href="#i-${v.type==='board'?'board':v.type==='grid'?'table':v.type==='calendar'?'calendar':v.type==='gantt'?'gantt':'gallery'}"/></svg>`;button.append(document.createTextNode(v.name));button.onclick=()=>switchView(v.id);button.oncontextmenu=e=>{e.preventDefault();switchView(v.id);openManager('view');};return button;};
  const tabsScroll = $('view-tabs').scrollLeft;
  $('view-tabs').replaceChildren(...state.views.map(v=>viewButton(v,'tab')));
  $('view-tabs').scrollLeft = tabsScroll;
  $('table-list').replaceChildren(...workspace.tables.map(table => {
    const button = document.createElement('button');
    button.type = 'button';
    button.className = 'table-item' + (table.id === state.id ? ' active' : '');
    button.setAttribute('aria-current', String(table.id === state.id));
    button.innerHTML = '<svg><use href="#i-table"/></svg>';
    const name = document.createElement('span'); name.className = 'table-name'; name.textContent = table.name;
    const count = document.createElement('span'); count.className = 'table-count'; count.textContent = table.records.length;
    button.append(name, count);
    button.onclick = () => switchTable(table.id);
    button.oncontextmenu = event => { event.preventDefault(); if (table.id !== state.id) switchTable(table.id); openManager('table'); };
    return button;
  }));
  document.querySelector('h1').textContent=state.name;
  document.querySelectorAll('[data-view]').forEach(button => {
    const active = button.dataset.view === state.activeView;
    button.classList.toggle('active', active);
    if (button.getAttribute('role') === 'tab') button.setAttribute('aria-selected', String(active));
  });
  const filterCount = current.filters?.conditions?.length || 0;
  $('filter-count').hidden = !filterCount;
  $('filter-count').textContent = filterCount;
  $('filter-button').classList.toggle('active', !!filterCount);
  $('sort-button').classList.toggle('active', sortRules(current).length>0);
  $('group-button').classList.toggle('active', groupFields(current).length>0);
  $('mobile-more').querySelector('.mobile-filter-dot').hidden = !(filterCount || sortRules(current).length);
  $('group-label').textContent = groupFields(current).length ? `分组 · ${groupFields(current).map(id=>state.fields.find(f=>f.id===id)?.name).filter(Boolean).join(' / ')}` : '分组';
  $('search-input').value = current.query;
  const count = projectRecords(state, current).length;
  $('record-count').textContent = count === state.records.length ? `${count} 条记录` : `${count} / ${state.records.length} 条记录`;
  const groups = leafGroups(state,current);
  $('group-count').textContent = groupFields(current).length ? `${groups.length} 个分组` : '未分组';
  $('undo-button').disabled = !currentUser.canEdit || !history.past.length;
  $('redo-button').disabled = !currentUser.canEdit || !history.future.length;
  $('group-button').disabled = !currentUser.canEdit || !['grid','board'].includes(current.type);
  const groupName = groupFields(current).map(id=>state.fields.find(f=>f.id===id)?.name).filter(Boolean).join(' / ');
  const gridDescription = currentUser.canEdit ? '集中查看和编辑全部任务' : '集中查看全部任务';
  $('view-description').textContent = current.type === 'grid' ? (groupName ? `按${groupName}分组` : gridDescription) : `${VIEW_TYPES[current.type]}视图${groupName?` · ${groupName}`:''}`;
  $('view-hint').textContent = current.type === 'grid' ? '双击编辑 · 序号拖拽排序 · 右键删除' : current.type === 'board'?'单击选中 · 双击详情 · 拖动调整分组':current.type==='calendar'?'拖动改期 · 日期右上角＋新增':current.type==='gantt'?'拖动任务条改期 · 两端调整起止日期':'点击记录打开详情';
  if (!currentUser.canEdit) $('view-hint').textContent = current.type === 'board' ? '双击记录打开详情' : '点击记录打开详情';
  const period=$('period-control');period.replaceChildren();
  const calendarControl=$('calendar-date-control');
  if(current.type==='calendar'){
    const select=$('calendar-date-select');
    setOptions(select,state.fields.filter(f=>f.type==='date').map(f=>({id:f.id,name:f.name})));
    select.value=current.dateField;
    select.onchange=()=>{if(!currentUser.canEdit)return;current.dateField=select.value;render();save();};
    calendarControl.hidden=false;
  } else calendarControl.hidden=true;
  if(current.type==='gantt'){
    const prev=document.createElement('button');prev.textContent='‹';prev.title='向前一周';prev.onclick=()=>{current.timelineStart=addDays(current.timelineStart,-7);render();save();};
    const label=document.createElement('strong');label.textContent=`${current.timelineStart} 起`;
    const next=document.createElement('button');next.textContent='›';next.title='向后一周';next.onclick=()=>{current.timelineStart=addDays(current.timelineStart,7);render();save();};period.append(prev,label,next);
    const dateFields=state.fields.filter(f=>f.type==='date');
    for(const key of ['startField','endField']){const select=document.createElement('select');setOptions(select,dateFields.map(f=>({id:f.id,name:f.name})));select.value=current[key];select.disabled=!currentUser.canEdit;select.setAttribute('aria-label',key==='startField'?'甘特开始字段':'甘特结束字段');select.onchange=()=>{if(!currentUser.canEdit)return;current[key]=select.value;render();save();};period.append(select);}
  }
}

function switchView(id) {
  if (!sheet.endEdit()) return;
  if (pendingBefore) flushEdits();
  state.activeView = id;
  provider.rebuild();
  sheet.setActiveCell(0, 0);
  sheet.showCell(0, 0, S.VerticalPosition.top, S.HorizontalPosition.left);
  render(); save();
  $('view-tabs').querySelector('.active')?.scrollIntoView({block:'nearest',inline:'nearest'});
}

function switchTable(id) {
  if (!sheet.endEdit()) return;
  if (pendingBefore) flushEdits();
  workspace.activeTableId = id;
  state = workspace.tables.find(t => t.id === id);
  if (!state.views.some(v => v.id === state.activeView)) state.activeView = state.views[0].id;
  provider.rebuild();
  sheet.setActiveCell(0, 0);
  sheet.showCell(0, 0, S.VerticalPosition.top, S.HorizontalPosition.left);
  render(); save();
}

function openTool(id, anchor) {
  sheet.endEdit();
  const dialog = $(id);
  dialog.showModal();
  if (!mobileLayout.matches) {
    const rect = anchor.getBoundingClientRect();
    dialog.style.left = `${Math.max(12, Math.min(rect.left, innerWidth - dialog.offsetWidth - 12))}px`;
    dialog.style.top = `${Math.max(12, Math.min(rect.bottom + 8, innerHeight - dialog.offsetHeight - 12))}px`;
  }
}

function setOptions(select, choices, blankLabel) {
  select.replaceChildren();
  if (blankLabel !== undefined) select.add(new Option(blankLabel, ''));
  choices.forEach(choice => select.add(new Option(typeof choice === 'string' ? choice : choice.name, typeof choice === 'string' ? choice : choice.id)));
}

function showFields() {
  const container = $('field-list'); container.replaceChildren();
  const current = view();
  const order = current.fieldOrder || [];
  const fieldsById = new Map(state.fields.map(field => [field.id, field]));
  const ordered = [...order.map(id => fieldsById.get(id)).filter(Boolean), ...state.fields.filter(field => !order.includes(field.id))];
  const fullOrder = ordered.map(field => field.id);
  current.fieldOrder = fullOrder;
  const setOrder = ids => { current.fieldOrder = ids; current.columns = ids.filter(id => current.columns.includes(id)); };
  ordered.forEach(field => {
    const row = document.createElement('div');
    row.className = 'field-row' + (current.columns.includes(field.id) ? '' : ' is-hidden');
    const handle = document.createElement('span');
    handle.className = 'field-drag';
    handle.textContent = '⠿';
    handle.title = '拖动排序';
    handle.draggable = true;
    handle.setAttribute('aria-hidden', 'true');
    row.append(handle);
    const label = document.createElement('label');
    const check = document.createElement('input'); check.type = 'checkbox'; check.checked = current.columns.includes(field.id); check.disabled = field.id === 'title';
    check.onchange = () => {
      commit('调整字段显示', () => {
        const ids = fullOrder;
        if (check.checked) {
          if (!current.columns.includes(field.id)) {
            const at = ids.indexOf(field.id);
            const before = ids.slice(0, at < 0 ? ids.length : at).filter(id => current.columns.includes(id)).length;
            current.columns.splice(before, 0, field.id);
          }
        } else current.columns = current.columns.filter(id => id !== field.id);
      });
      showFields();
    };
    const type = document.createElement('span'); type.className = 'field-type-icon'; type.textContent = fieldIcons[field.type];
    label.append(check, type, document.createTextNode(field.name)); row.append(label);
    const edit=document.createElement('button');edit.textContent='✎';edit.title='编辑字段';edit.setAttribute('aria-label',`编辑字段${field.name}`);edit.onclick=()=>openNewField(field);row.append(edit);
    const remove=document.createElement('button');remove.textContent='×';remove.title='删除字段';remove.setAttribute('aria-label',`删除字段${field.name}`);remove.disabled=field.id==='title';remove.onclick=async()=>{const ok=await askConfirm({title:'删除字段',message:`删除字段“${field.name}”及其在整张表中的值？`,confirmText:'删除',danger:true});if(ok)commit('删除字段',()=>deleteField(state,field.id));showFields();};row.append(remove);
    for (const [direction, symbol] of [[-1, '↑'], [1, '↓']]) {
      const button = document.createElement('button'); button.textContent = symbol; button.title = direction === -1 ? '上移' : '下移'; button.setAttribute('aria-label', `${button.title}${field.name}`);
      const index = fullOrder.indexOf(field.id), target = index + direction;
      button.disabled = index < 0 || target < 0 || target >= fullOrder.length;
      button.onclick = () => { commit('调整字段顺序', () => { const ids = fullOrder.slice(); [ids[index], ids[target]] = [ids[target], ids[index]]; setOrder(ids); }); showFields(); };
      row.append(button);
    }
    handle.addEventListener('dragstart', event => {
      dragFieldId = field.id;
      dragDropIndex = -1;
      event.dataTransfer.effectAllowed = 'move';
      event.dataTransfer.setData('text/plain', field.id);
      row.classList.add('dragging');
    });
    handle.addEventListener('dragend', () => {
      dragFieldId = null;
      dragDropIndex = -1;
      row.classList.remove('dragging');
      hideFieldDropLine();
    });
    container.append(row);
  });
  const line = document.createElement('div');
  line.className = 'field-drop-line';
  line.hidden = true;
  container.append(line);
}

function hideFieldDropLine() {
  const line = $('field-list').querySelector('.field-drop-line');
  if (line) line.hidden = true;
}
function fieldDropIndex(event) {
  const rows = [...$('field-list').querySelectorAll('.field-row')];
  for (let i = 0; i < rows.length; i++) {
    const rect = rows[i].getBoundingClientRect();
    if (event.clientY < rect.top + rect.height / 2) return i;
  }
  return rows.length;
}
$('field-list').addEventListener('dragover', event => {
  if (!dragFieldId) return;
  event.preventDefault();
  event.dataTransfer.dropEffect = 'move';
  const container = event.currentTarget;
  const rows = [...container.querySelectorAll('.field-row')];
  const line = container.querySelector('.field-drop-line');
  if (!line || !rows.length) return;
  dragDropIndex = fieldDropIndex(event);
  const ref = dragDropIndex < rows.length ? rows[dragDropIndex] : rows[rows.length - 1];
  const top = dragDropIndex < rows.length ? ref.offsetTop : ref.offsetTop + ref.offsetHeight;
  line.style.top = `${top - 1}px`;
  line.hidden = false;
});
$('field-list').addEventListener('dragleave', event => {
  if (!event.currentTarget.contains(event.relatedTarget)) hideFieldDropLine();
});
$('field-list').addEventListener('drop', event => {
  if (!dragFieldId) return;
  event.preventDefault();
  const id = dragFieldId;
  const index = dragDropIndex >= 0 ? dragDropIndex : fieldDropIndex(event);
  dragFieldId = null;
  dragDropIndex = -1;
  hideFieldDropLine();
  if (index < 0) return;
  commit('调整字段顺序', () => {
    const ids = view().fieldOrder.slice();
    const from = ids.indexOf(id); if (from < 0) return;
    ids.splice(from, 1);
    let to = index;
    if (from < index) to -= 1;
    ids.splice(to, 0, id);
    view().fieldOrder = ids;
    view().columns = ids.filter(x => view().columns.includes(x));
  });
  showFields();
});

function openNewField(field=null) {
  if (!currentUser.canEdit) return;
  $('fields-dialog').close();
  const form=$('new-field-form');form.reset();$('new-options-label').hidden=true;$('new-field-error').textContent='';editingFieldId=field?.id||null;
  form.elements.name.value=field?.name||'';form.elements.type.value=field?.type||'text';form.elements.options.value=(field?.options||[]).join(',');form.elements.defaultValue.value=field?.defaultValue??'';form.elements.width.value=field?.width||150;
  form.querySelector('h2').textContent=field?'编辑字段':'添加字段';form.querySelector('[type=submit]').textContent=field?'保存字段':'创建字段';
  $('new-options-label').hidden=!['select','multiselect','person'].includes(form.elements.type.value);
  form.elements.format.value=field?.format||'plain';form.elements.buttonLabel.value=field?.buttonLabel||'查看详情';form.elements.action.value=field?.action||'detail';fieldTypeUI();
  $('new-field-dialog').showModal();
}

function startInlineRecord(values = {}) {
  if (!currentUser.canEdit) return;
  if (!sheet.endEdit()) return;
  if (pendingBefore) flushEdits();
  const id = crypto.randomUUID();
  const record = { ...defaultsFor(state, currentUser.name), ...values, id, title: '', __creator: currentUser.name };
  if (!commit('添加记录', () => { state.records.push(record); })) return;
  const row = provider.rows.findIndex(item => item.kind === 'record' && item.id === id);
  if (row < 0) { showToast('已添加记录，但当前筛选或搜索条件下不可见', 'error'); return; }
  const titleIndex = provider.fields.findIndex(field => field.id === 'title');
  const col = titleIndex >= 0 ? titleIndex + 1 : 1;
  sheet.setActiveCell(row, col);
  sheet.showCell(row, col, S.VerticalPosition.center, S.HorizontalPosition.left);
  sheet.startEdit(true);
}

function openRecord(id, defaults = {}) {
  if (!id && !currentUser.canEdit) return;
  sheet.endEdit();
  if (pendingBefore) flushEdits();
  const record = id ? findRecord(id) : { ...defaultsFor(state, currentUser.name), ...defaults, title: '', __creator: currentUser.name };
  if (!record) return;
  editingId = id;
  editingTableId = state.id;
  $('record-dialog-title').textContent = id ? '任务详情' : '添加任务';
  $('record-error').textContent = '';
  $('delete-record').hidden = !id || !currentUser.canEdit;
  $('save-record').hidden = !currentUser.canEdit;
  $('close-record').textContent = currentUser.canEdit ? '取消' : '关闭';
  const formFields = $('record-fields'); formFields.replaceChildren();
  for (const field of state.fields) {
    const label = document.createElement('label'); label.append(document.createTextNode(field.name));
    const input = document.createElement(['select','person'].includes(field.type) ? 'select' : field.type === 'multiselect' ? 'select' : field.id === 'note' ? 'textarea' : 'input');
    input.name = field.id; input.setAttribute('aria-label', field.name);
    if (['select','person'].includes(field.type)) setOptions(input, field.options||[], '未设置');
    else if(field.type==='multiselect'){input.multiple=true;setOptions(input,field.options||[]);}
    else if (field.id !== 'note') input.type = field.type === 'date' ? 'date' : ['number','progress','rating'].includes(field.type) ? 'number' : 'text';
    if (['number','progress','rating'].includes(field.type)) input.step = field.type==='rating'?'1':'any';
    const raw=valueOf(record,field); if(input.multiple)[...input.options].forEach(o=>o.selected=(raw||[]).includes(o.value));else input.value=raw;
    input.disabled = !currentUser.canEdit || !editable(field); input.required = field.id === 'title';
    label.append(input); formFields.append(label);
  }
  $('record-dialog').showModal();
}

function closeDialogsAfterSharedUpdate(next, changes) {
  const dialogs = [...document.querySelectorAll('dialog[open]')].filter(dialog => {
    if (dialog.id !== 'record-dialog' || next.activeTableId !== editingTableId) return true;
    return changes.some(({ key }) => {
      const [kind, tableId, itemId, property] = JSON.parse(key);
      return tableId === editingTableId && (kind === 'field' ||
        (kind === 'record' && itemId === editingId && property !== '_order'));
    });
  });
  for (const dialog of dialogs) dialog.close();
  if (dialogs.length) showToast('收到协同更新，请重新打开表单后编辑；未保存的表单内容未提交', 'error');
}

function showRecordList(title,records,defaults={}){
  $('records-list-title').textContent=title;$('records-list').replaceChildren(...records.map(record=>{const button=document.createElement('button');button.textContent=record.title;button.onclick=()=>{$('records-list-dialog').close();openRecord(record.id);};return button;}));
  $('list-add-record').onclick=()=>{$('records-list-dialog').close();openRecord(null,defaults);};$('records-list-dialog').showModal();
}

$('add-button').onclick = () => openRecord(null);
$('fields-button').onclick = () => { sheet.endEdit(); showFields(); $('fields-dialog').showModal(); };
$('new-field-button').onclick = () => openNewField();
$('search-input').oninput = event => { if (pendingBefore) flushEdits(); view().query = event.target.value; render(); save(); };
let filterDraft;
function filterEditor(node, container) {
  const group=document.createElement('section');group.className='filter-group';
  const head=document.createElement('div');head.className='filter-group-head';
  const logic=document.createElement('select');logic.setAttribute('aria-label','条件组关系');setOptions(logic,[{id:'and',name:'全部满足 AND'},{id:'or',name:'任一满足 OR'}]);logic.value=node.logic;logic.onchange=()=>node.logic=logic.value;
  const add=document.createElement('button');add.type='button';add.textContent='＋ 条件';add.onclick=()=>{node.conditions.push({field:state.fields[0].id,op:'eq',value:''});drawFilters();};
  const sub=document.createElement('button');sub.type='button';sub.textContent='＋ 条件组';sub.onclick=()=>{node.conditions.push({logic:'or',conditions:[]});drawFilters();};head.append(logic,add,sub);group.append(head);
  for(const condition of node.conditions){
    const wrapper=document.createElement('div');wrapper.className=condition.conditions?'filter-subgroup':'filter-condition';
    if(condition.conditions)filterEditor(condition,wrapper);
    else {
      const field=document.createElement('select');field.setAttribute('aria-label','筛选字段');setOptions(field,state.fields.filter(f=>f.type!=='button'));field.value=condition.field;
      const op=document.createElement('select');op.setAttribute('aria-label','筛选操作');setOptions(op,Object.entries({eq:'等于',ne:'不等于',contains:'包含',notContains:'不包含',gt:'大于 / 晚于',gte:'大于等于',lt:'小于 / 早于',lte:'小于等于',empty:'为空',notEmpty:'不为空'}).map(([id,name])=>({id,name})));op.value=condition.op;
      let value;
      const updateValue=()=>{
        const f=state.fields.find(f=>f.id===field.value),select=['select','person','multiselect'].includes(f?.type)&&['eq','ne'].includes(op.value);
        const input=document.createElement(select?'select':'input');input.setAttribute('aria-label','筛选值');
        if(select)setOptions(input,f.options||[],'未设置');else input.type=f?.type==='date'?'date':['number','progress','rating'].includes(f?.type)?'number':'text';
        input.value=condition.value??'';input.disabled=['empty','notEmpty'].includes(op.value);input.oninput=()=>condition.value=input.value;input.onchange=()=>condition.value=input.value;
        if(value)value.replaceWith(input);else wrapper.append(input);value=input;
      };
      field.onchange=()=>{condition.field=field.value;condition.value='';updateValue();};op.onchange=()=>{condition.op=op.value;updateValue();};wrapper.append(field,op);updateValue();
    }
    const remove=document.createElement('button');remove.type='button';remove.textContent='×';remove.setAttribute('aria-label','删除条件');remove.onclick=()=>{node.conditions.splice(node.conditions.indexOf(condition),1);drawFilters();};wrapper.append(remove);group.append(wrapper);
  }
  container.append(group);
}
function drawFilters(){const container=$('filter-conditions');container.replaceChildren();filterEditor(filterDraft,container);}
$('filter-button').onclick=()=>{filterDraft=structuredClone(view().filters);drawFilters();openTool('filter-dialog',$('filter-button'));};
$('add-condition').onclick=()=>{filterDraft.conditions.push({field:state.fields[0].id,op:'eq',value:''});drawFilters();};
$('filter-form').onsubmit=event=>{event.preventDefault();commit('配置筛选',()=>view().filters=structuredClone(filterDraft));$('filter-dialog').close();};
$('clear-filter').onclick=()=>{commit('清除筛选',()=>view().filters={logic:'and',conditions:[]});$('filter-dialog').close();};
$('group-button').onclick = () => {
  const choices=state.fields.filter(f=>['select','person','multiselect'].includes(f.type));
  setOptions($('group-field'),choices,'不分组');setOptions($('group-field-2'),choices,'无');
  $('group-field').value=groupFields(view())[0]||'';$('group-field-2').value=groupFields(view())[1]||'';
  openTool('group-dialog', $('group-button'));
};
$('group-form').onsubmit = event => { event.preventDefault();commit('配置分组',()=>{view().groupFields=[...new Set([$('group-field').value,$('group-field-2').value].filter(Boolean))];view().collapsed=[];});$('group-dialog').close(); };
$('sort-button').onclick = () => {
  setOptions($('sort-field'),state.fields,'默认顺序');setOptions($('sort-field-2'),state.fields,'无');const rules=sortRules(view());$('sort-field').value=rules[0]?.field||'';$('sort-field-2').value=rules[1]?.field||'';$('sort-form').elements.direction.value=rules[0]?.direction||'asc';$('sort-form').elements.direction2.value=rules[1]?.direction||'asc';
  openTool('sort-dialog', $('sort-button'));
};
$('sort-form').onsubmit = event => { event.preventDefault();const f=event.currentTarget.elements;commit('配置排序',()=>{view().sorts=[{field:f.field.value,direction:f.direction.value},{field:f.field2.value,direction:f.direction2.value}].filter((x,i,items)=>x.field&&items.findIndex(item=>item.field===x.field)===i);});$('sort-dialog').close(); };
function fieldTypeUI() {
  const form=$('new-field-form'),type=form.elements.type.value;
  $('new-options-label').hidden=!['select','multiselect','person'].includes(type);
  $('button-options').hidden=type!=='button';
  form.elements.format.disabled=type!=='number';
  form.elements.defaultValue.disabled=!editable({type});
  form.elements.defaultValue.type=type==='date'?'date':['number','progress','rating'].includes(type)?'number':'text';
  form.elements.defaultValue.step=type==='rating'?'1':'any';
  form.elements.defaultValue.required=false;
}
$('new-field-form').elements.type.onchange=()=>{const form=$('new-field-form');form.elements.defaultValue.value='';if(form.elements.type.value==='person'&&!form.elements.options.value)form.elements.options.value=workspace.members.join(',');fieldTypeUI();};
$('new-field-form').elements.type.replaceChildren(...Object.entries(TYPES).map(([value,label])=>new Option(label,value)),new Option('固定延期计算','computed'));
$('new-field-form').onsubmit=event=>{
  event.preventDefault();const form=event.currentTarget,previous=state.fields.find(f=>f.id===editingFieldId);
  const field={...previous,id:editingFieldId||uid('field'),name:form.elements.name.value.trim(),type:form.elements.type.value,width:Math.max(60,Math.min(600,Number(form.elements.width.value)||150)),format:form.elements.format.value,defaultValue:form.elements.defaultValue.value};
  if(['select','multiselect','person'].includes(field.type))field.options=[...new Set(form.elements.options.value.split(/[,，\n]/).map(s=>s.trim()).filter(Boolean))];
  if(field.type==='button'){field.buttonLabel=form.elements.buttonLabel.value.trim()||'查看详情';field.action=form.elements.action.value;}
  try{
    if(field.type==='computed'&&editingFieldId!=='overdue')throw new Error('固定延期计算仅用于内置延期字段');
    commit(editingFieldId?'编辑字段':'添加字段',()=>saveField(state,field,editingFieldId));
    editingFieldId=null;$('new-field-dialog').close();
  }catch(error){$('new-field-error').textContent=error.message;}
};
$('record-form').onsubmit = event => {
  event.preventDefault(); const form = event.currentTarget;
  if (!currentUser.canEdit) return;
  try {
    const current = editingId ? findRecord(editingId) : null;
    if (state.id !== editingTableId || (editingId && !current)) throw new Error('记录已变化，请重新打开表单');
    const patch = Object.fromEntries(state.fields.filter(editable).map(f => {const input=form.elements.namedItem(f.id);return[f.id,input.multiple?[...input.selectedOptions].map(o=>o.value):input.value];}));
    // Let changing status set/clear completion date unless the user supplied a new one.
    if (current && patch.completed === current.completed && patch.status !== current.status) delete patch.completed;
    if (!editingId && patch.status === '已完成' && !patch.completed && state.fields.some(f=>f.id==='completed'&&f.type==='date')) patch.completed = dateKey();
    const draft = { ...state, records: structuredClone(state.records) };
    const id = editingId || crypto.randomUUID();
    if (!editingId) draft.records.push({ id, __creator: currentUser.name });
    updateRecord(draft, id, patch);
    if (commit(editingId ? '编辑记录' : '添加记录', () => { state.records = draft.records; })) $('record-dialog').close();
  } catch (error) { $('record-error').textContent = error.message; }
};
$('delete-record').onclick = async () => {
  if (!currentUser.canEdit || !editingId) return;
  if (!await askConfirm({title:'删除记录',message:'删除这条任务？可以通过撤销恢复。',confirmText:'删除',danger:true})) return;
  commit('删除记录', () => { state.records = state.records.filter(r => r.id !== editingId); }); $('record-dialog').close();
};
function restoreChanges(changes) {
  if (!collaboration?.ready || !changes.length) return;
  workspace = applyChanges(workspace, changes); history.document = workspace;
  state = workspace.tables.find(t => t.id === workspace.activeTableId); render(); save();
}
function undo() { if (switchingUser || !currentUser.canEdit || !collaboration?.ready) return; sheet.endEdit(); if (pendingBefore) flushEdits(); restoreChanges(history.takeUndo()); }
function redo() { if (switchingUser || !currentUser.canEdit || !collaboration?.ready) return; sheet.endEdit(); if (pendingBefore) flushEdits(); restoreChanges(history.takeRedo()); }
$('undo-button').onclick = undo; $('redo-button').onclick = redo;
// Move the real controls between desktop slots and mobile dialogs. Event handlers,
// disabled states and the current filter/group labels stay on the same elements.
function syncResponsiveControls() {
  $('mobile-tables-dialog').close();
  $('mobile-tools-dialog').close();
  if (mobileLayout.matches) {
    $('mobile-sidebar-mount').append(document.querySelector('.sidebar'));
    $('mobile-tools-mount').append($('toolbar-tools'));
    $('mobile-history').append($('undo-button'), $('redo-button'));
  } else {
    $('sidebar-slot').after(document.querySelector('.sidebar'));
    $('toolbar-tools-slot').after($('toolbar-tools'));
    $('history-slot').after($('undo-button'), $('redo-button'));
  }
}
$('mobile-tables').onclick = () => $('mobile-tables-dialog').showModal();
$('mobile-more').onclick = () => { sheet.endEdit(); $('mobile-tools-dialog').showModal(); };
$('mobile-tools-mount').addEventListener('click', event => {
  if (event.target.closest('button')) $('mobile-tools-dialog').close();
}, true);
$('mobile-sidebar-mount').addEventListener('click', event => {
  if (event.target.closest('button')) $('mobile-tables-dialog').close();
}, true);
mobileLayout.addEventListener('change', syncResponsiveControls);
syncResponsiveControls();
const collapseButton = $('collapse-header');
const collapsibleBlocks = document.querySelectorAll('.site-header,.page-header,.view-caption');
collapseButton.onclick = () => {
  const collapsed = document.body.classList.toggle('header-collapsed');
  // Animating height keeps the blocks in the DOM; make them unreachable for
  // keyboard and screen readers while they are collapsed.
  collapsibleBlocks.forEach(block => { block.inert = collapsed; });
  syncWorkspaceAvailability();
  collapseButton.setAttribute('aria-expanded', String(!collapsed));
  collapseButton.setAttribute('aria-label', collapsed ? '展开顶部区域' : '收起顶部区域');
  collapseButton.title = collapsed ? '展开顶部区域' : '收起顶部区域';
};
const toast = $('toast');
let toastTimer = 0;
function showToast(message, tone = 'success') {
  $('toast-text').textContent = message;
  $('toast-icon').setAttribute('href', tone === 'error' ? '#i-alert' : '#i-check');
  toast.classList.toggle('is-error', tone === 'error');
  toast.classList.add('is-visible');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => toast.classList.remove('is-visible'), 2600);
}
function askConfirm({ title, message, confirmText = '确定', danger = false }) {
  const dialog = $('confirm-dialog');
  $('confirm-title').textContent = title;
  $('confirm-message').textContent = message;
  const ok = $('confirm-ok');
  ok.textContent = confirmText;
  ok.classList.toggle('danger-primary', danger);
  return new Promise(resolve => {
    let confirmed = false;
    ok.onclick = () => { confirmed = true; dialog.close(); };
    dialog.addEventListener('close', () => resolve(confirmed), { once: true });
    dialog.showModal();
  });
}
function askText({ title, label = '名称', value = '' }) {
  const dialog = $('prompt-dialog');
  $('prompt-title').textContent = title;
  $('prompt-label').textContent = label;
  const input = $('prompt-input');
  input.value = value;
  return new Promise(resolve => {
    let result = null;
    $('prompt-form').onsubmit = event => {
      event.preventDefault();
      const text = input.value.trim();
      if (!text) return;
      result = text;
      dialog.close();
    };
    dialog.addEventListener('close', () => resolve(result), { once: true });
    dialog.showModal();
    requestAnimationFrame(() => { input.focus(); input.select(); });
  });
}
let rowMenuRecordId = null;
function hideRowMenu() {
  const menu = $('row-menu');
  if (menu) menu.hidden = true;
  rowMenuRecordId = null;
}
function showRowMenu(id, x, y) {
  const menu = $('row-menu');
  rowMenuRecordId = id;
  menu.hidden = false;
  const rect = menu.getBoundingClientRect();
  menu.style.left = `${Math.min(x, innerWidth - rect.width - 8)}px`;
  menu.style.top = `${Math.min(y, innerHeight - rect.height - 8)}px`;
}
$('row-menu-delete').onclick = async () => {
  const id = rowMenuRecordId;
  hideRowMenu();
  const record = findRecord(id);
  if (!record) return;
  const ok = await askConfirm({ title: '删除记录', message: `删除“${record.title || '未命名记录'}”？可以通过撤销恢复。`, confirmText: '删除', danger: true });
  if (ok) commit('删除记录', () => { state.records = state.records.filter(r => r.id !== id); });
};
$('ss').addEventListener('contextmenu', event => {
  event.preventDefault();
  event.stopPropagation();
  if (!currentUser.canEdit || view().type !== 'grid') { hideRowMenu(); return; }
  const hit = hitCell(event);
  const item = hit ? provider.rows[hit.row] : null;
  if (!hit || item?.kind !== 'record') { hideRowMenu(); return; }
  sheet.endEdit();
  sheet.setActiveCell(hit.row, hit.col);
  sheet.setSelection(hit.row, 0, 1, provider.colCount);
  showRowMenu(item.id, event.clientX, event.clientY);
}, true);
document.addEventListener('mousedown', event => {
  const menu = $('row-menu');
  if (menu && !menu.contains(event.target)) hideRowMenu();
});
$('reset-button').onclick = () => $('reset-dialog').showModal();
$('confirm-reset').onclick = () => {
  $('reset-dialog').close();
  if (!commit('恢复示例', () => {
    const fresh = createWorkspace();
    fresh.currentUser = currentUser.name;
    Object.keys(workspace).forEach(key => delete workspace[key]);
    Object.assign(workspace, fresh);
    state = workspace.tables[0];
  })) return;
  history.clear(); render();
  showToast(`已恢复示例数据，共 ${state.records.length} 条任务`);
};
// 线上发布时把这里换成视频链接（CDN / 对象存储）；本地开发用项目根目录的 intro.mp4，
// 该文件只由开发服务器提供，不会打进 dist/。
const INTRO_VIDEO_URL = 'https://videos.grapecity.com.cn/SpreadJS/online/demos/multi-view-table/intro.mp4';
const introVideo = $('intro-video');
$('intro-button').onclick = () => {
  $('intro-fallback').hidden = true;
  if (!introVideo.getAttribute('src')) introVideo.src = INTRO_VIDEO_URL;
  $('intro-dialog').showModal();
};
$('intro-dialog').addEventListener('close', () => { introVideo.pause(); if (introVideo.readyState > 0) introVideo.currentTime = 0; });
introVideo.addEventListener('error', () => { $('intro-fallback').hidden = false; });
$('manage-table').onclick=()=>openManager('table');$('manage-view').onclick=()=>openManager('view');
let manageKind='view';
function openManager(kind){if(!currentUser.canEdit)return;manageKind=kind;$('manage-title').textContent=kind==='view'?`管理视图：${view().name}`:`管理数据表：${state.name}`;$('manage-dialog').showModal();}
$('rename-item').onclick=async()=>{const item=manageKind==='view'?view():state;$('manage-dialog').close();const name=await askText({title:manageKind==='view'?'重命名视图':'重命名数据表',value:item.name});if(name)commit('重命名',()=>item.name=name);};
$('duplicate-item').onclick=()=>{if(manageKind==='view')commit('复制视图',()=>{const copy=structuredClone(view());copy.id=uid('view');copy.name=`${view().name} 副本`;state.views.splice(state.views.indexOf(view())+1,0,copy);state.activeView=copy.id;});else commit('复制数据表',()=>{const copy=structuredClone(state);copy.id=uid('table');copy.name=state.name+' 副本';copy.records=copy.records.map(r=>({...r,id:uid('record')}));workspace.tables.push(copy);workspace.activeTableId=copy.id;state=copy;});$('manage-dialog').close();};
function getDeletableTable(tableId, viewId) {
  const table = workspace.tables.find(item => item.id === tableId);
  if (!table || (viewId && !table.views.some(item => item.id === viewId))) return null;
  const items = viewId ? table.views : workspace.tables;
  if (items.length > 1) return table;
  showToast(viewId ? '不能删除最后一个视图' : '不能删除最后一张数据表', 'error');
  return null;
}
$('delete-item').onclick = async () => {
  const tableId = state.id;
  const targetView = manageKind === 'view' ? view() : null;
  const viewId = targetView?.id;
  const name = targetView?.name ?? state.name;
  $('manage-dialog').close();
  if (!getDeletableTable(tableId, viewId)) return;

  const title = viewId ? '删除视图' : '删除数据表';
  const message = viewId ? `删除视图“${name}”？` : `删除数据表“${name}”？该表及其记录会被移除。`;
  if (!await askConfirm({ title, message, confirmText: '删除', danger: true })) return;

  commit(title, () => {
    const table = getDeletableTable(tableId, viewId);
    if (!table) return;
    if (viewId) {
      table.views = table.views.filter(item => item.id !== viewId);
      if (table.activeView === viewId) table.activeView = table.views[0].id;
    } else {
      workspace.tables = workspace.tables.filter(item => item.id !== tableId);
      state = workspace.tables[0];
      workspace.activeTableId = state.id;
    }
  });
};
$('add-table').onclick=async()=>{const name=await askText({title:'新建数据表',label:'数据表名称',value:'新数据表'});if(!name)return;commit('新建数据表',()=>{const table=newTable(name);workspace.tables.push(table);workspace.activeTableId=table.id;state=table;});};
$('add-view').onclick=()=>{$('view-form').reset();setOptions($('view-form').elements.type,Object.entries(VIEW_TYPES).map(([id,name])=>({id,name})));$('view-dialog').showModal();};
$('view-form').onsubmit=event=>{event.preventDefault();const form=event.currentTarget;const type=form.elements.type.value,name=form.elements.name.value.trim();if(!name)return;commit('新建视图',()=>{const item=makeView(state,type,name);state.views.push(item);state.activeView=item.id;});$('view-dialog').close();};
document.querySelectorAll('[data-close]').forEach(button => button.onclick = () => button.closest('dialog').close());
document.querySelectorAll('dialog').forEach(dialog => dialog.addEventListener('click', event => {
  const rect = dialog.getBoundingClientRect();
  if (event.clientX < rect.left || event.clientX > rect.right || event.clientY < rect.top || event.clientY > rect.bottom) dialog.close();
}));
document.addEventListener('keydown', event => {
  const inInput = event.target.closest('input,textarea,select,[contenteditable=true]');
  if ((event.ctrlKey || event.metaKey) && !inInput && !document.querySelector('dialog[open]')) {
    if (event.key.toLowerCase() === 'z' || event.key.toLowerCase() === 'y') {
      event.preventDefault(); event.stopPropagation();
      if (event.shiftKey || event.key.toLowerCase() === 'y') redo(); else undo();
    }
  }
}, true);

function hitColumn(event) {
  const rect = $('ss').getBoundingClientRect();
  if (event.clientX < rect.left || event.clientX > rect.right || event.clientY < rect.top || event.clientY > rect.bottom) return -1;
  const hit = sheet.hitTest(event.clientX - rect.left, event.clientY - rect.top);
  return hit && hit.col >= 0 && hit.col < provider.groups.length ? hit.col : -1;
}
function hitCell(event){const rect=$('ss').getBoundingClientRect();if(event.clientX<rect.left||event.clientX>rect.right||event.clientY<rect.top||event.clientY>rect.bottom)return null;const hit=sheet.hitTest(event.clientX-rect.left,event.clientY-rect.top);return hit&&hit.row>=0&&hit.row<provider.rowCount&&hit.col>=0&&hit.col<provider.colCount?hit:null;}
$('ss').addEventListener('mousemove', event => {
  if (drag && drag.kind === 'row' && drag.moved) {
    $('ss').classList.add('grabbing-cursor');
    $('ss').classList.remove('grab-cursor');
    return;
  }
  let grab = false;
  if (currentUser.canEdit && view().type === 'grid' && !sortRules(view()).length) {
    const hit = hitCell(event);
    if (hit && hit.col === 0 && provider.rows[hit.row]?.kind === 'record') grab = true;
  }
  $('ss').classList.toggle('grab-cursor', grab);
});
$('ss').addEventListener('mouseleave', () => {
  if (!drag || !drag.moved) $('ss').classList.remove('grab-cursor');
});
document.addEventListener('mousemove', event => {
  if (!drag) return;
  if (!drag.moved && Math.hypot(event.clientX - drag.x, event.clientY - drag.y) > 6) {
    drag.moved = true; ghost = document.createElement('div'); ghost.className = 'drag-ghost'; ghost.textContent = findRecord(drag.id)?.title; document.body.append(ghost);
    if (drag.kind === 'row') { $('ss').classList.remove('grab-cursor'); $('ss').classList.add('grabbing-cursor'); }
  }
  if (!drag.moved) return;
  ghost.style.left = `${event.clientX + 15}px`; ghost.style.top = `${event.clientY + 12}px`;
  if (drag.kind === 'row') {
    const hit = hitCell(event);
    const item = hit ? provider.rows[hit.row] : null;
    let target = item?.kind === 'record' && item.id !== drag.id ? hit.row : -1;
    let after = false;
    if (target >= 0) {
      const rect = sheet.getCellRect(target, 0), host = $('ss').getBoundingClientRect();
      after = event.clientY - host.top > rect.y + rect.height / 2;
    }
    if (target !== rowDropIndex || after !== rowDropAfter) {
      rowDropIndex = target; rowDropAfter = after; provider.styleCache.clear(); dataRange.repaint();
    }
    return;
  }
  if(drag.kind==='calendar'||drag.kind==='gantt')return;
  const col = hitColumn(event);
  if (col !== dropColumn) { dropColumn = col; provider.styleCache.clear(); dataRange.repaint(); }
});
document.addEventListener('mouseup', event => {
  if (!drag) return;
  const finished = drag; drag = null; ghost?.remove(); ghost = null; dropColumn = -1;
  rowDropIndex = -1; rowDropAfter = false; provider.styleCache.clear();
  $('ss').classList.remove('grab-cursor', 'grabbing-cursor');
  if (!finished.moved) {
    if (finished.kind === 'card' || finished.kind === 'row') return;
    openRecord(finished.id); return;
  }
  if (finished.kind === 'row') {
    const hit = hitCell(event);
    const targetItem = hit ? provider.rows[hit.row] : null;
    if (!hit || targetItem?.kind !== 'record' || targetItem.id === finished.id) { dataRange.repaint(); return; }
    if (sortRules(view()).length) { showToast('排序状态下不能调整行顺序，请先取消排序', 'error'); dataRange.repaint(); return; }
    const target = findRecord(targetItem.id);
    const rect = sheet.getCellRect(hit.row, 0);
    const host = $('ss').getBoundingClientRect();
    const after = event.clientY - host.top > rect.y + rect.height / 2;
    const groupValues = {};
    for (const fieldId of groupFields(view())) {
      const field = state.fields.find(f => f.id === fieldId);
      groupValues[fieldId] = structuredClone(target[fieldId] ?? (field?.type === 'multiselect' ? [] : ''));
    }
    const id = finished.id;
    commit('调整记录顺序', () => {
      const from = state.records.findIndex(r => r.id === id);
      if (from < 0) return;
      const [record] = state.records.splice(from, 1);
      Object.assign(record, groupValues);
      let to = state.records.findIndex(r => r.id === target.id);
      if (to < 0) { state.records.push(record); return; }
      if (after) to += 1;
      state.records.splice(to, 0, record);
    });
    const newRow = provider.rows.findIndex(item => item.kind === 'record' && item.id === id);
    if (newRow >= 0) sheet.setActiveCell(newRow, 0);
    dataRange.repaint();
    return;
  }
  if(finished.kind==='calendar'){
    const hit=hitCell(event);if(hit&&hit.row>0){const date=provider.calendarDays[(hit.row-1)*7+hit.col];try{commit('日历拖动改期',()=>updateRecord(state,finished.id,{[finished.field]:date}));}catch(error){showToast(error.message,'error');dataRange.repaint();}}else dataRange.repaint();return;
  }
  if(finished.kind==='gantt'){
    const hit=hitCell(event);if(!hit||hit.col<2){dataRange.repaint();return;}
    const delta=hit.col-finished.sourceColumn,start=finished.mode==='end'?finished.start:addDays(finished.start,delta),end=finished.mode==='start'?finished.end:addDays(finished.end,delta);
    if(end<start){showToast('结束日期不能早于开始日期','error');dataRange.repaint();return;}
    commit('甘特拖动改期',()=>updateRecord(state,finished.id,{[finished.startField]:start,[finished.endField]:end}));return;
  }
  const col = hitColumn(event);
  if (col >= 0 && col !== finished.sourceColumn) {
    const values=provider.groups[col].values;
    commit('看板拖动更新字段', () => updateRecord(state, finished.id, values));
  } else { provider.styleCache.clear(); dataRange.repaint(); }
});
window.addEventListener('blur', () => { drag = null; ghost?.remove(); ghost = null; dropColumn = -1; rowDropIndex = -1; rowDropAfter = false; hideRowMenu(); $('ss').classList.remove('grab-cursor', 'grabbing-cursor'); provider.styleCache.clear(); dataRange.repaint(); });
let resizeFrame=0,resizeTimer=0,lastSize='';
new ResizeObserver(entries=>{
 const rect=entries[0].contentRect,key=Math.round(rect.width)+'x'+Math.round(rect.height);if(key===lastSize)return;lastSize=key;
 // The header collapse transition resizes the shell every frame; keep the canvas
 // in sync immediately and defer the heavier layout rebuild until the size settles.
 cancelAnimationFrame(resizeFrame);resizeFrame=requestAnimationFrame(()=>spread.refresh());
 clearTimeout(resizeTimer);
 // A mobile keyboard also resizes the host. Do not commit/close the editor just
 // because it opened; defer the projection rebuild until editing finishes.
 layoutPending = true;
 resizeTimer=setTimeout(()=>{if(sheet.isEditing())return;if(pendingBefore)flushEdits();else render();},180);
}).observe($('spread-shell'));
let lastActiveRow = -1;
function syncActiveRow() {
  const row = sheet.getActiveRowIndex();
  if (row === lastActiveRow) return;
  const previous = lastActiveRow;
  lastActiveRow = row;
  if (view().type !== 'grid') return;
  // The grid freezes the index/title columns; dataRange.repaint() alone does not
  // refresh those frozen cells, so repaint the affected cells of both rows.
  const titleCol = provider.fields.findIndex(field => field.id === 'title') + 1;
  for (const target of [previous, row]) {
    if (target < 0) continue;
    for (const col of [0, titleCol]) {
      const rect = sheet.getCellRect(target, col);
      if (rect && rect.height > 0) sheet.repaint(new S.Rect(rect.x, rect.y, rect.width, rect.height));
    }
  }
}
let personal;
try { personal = JSON.parse(localStorage.getItem(personalKey)); } catch (error) { console.warn('无法读取个人视图设置', error); }
const userSelect = $('current-user');
const presenceList = $('online-users');
const workspaceAreas = document.querySelectorAll('.sidebar, .view-tabs-row, .toolbar, #spread-shell');
let collaborationState = 'connecting';
let onlineUserIds = [];

function syncWorkspaceAvailability() {
  const blocked = switchingUser || ['connecting', 'offline', 'error'].includes(collaborationState);
  workspaceAreas.forEach(area => { area.inert = blocked; });
  document.querySelector('.view-caption').inert = blocked || document.body.classList.contains('header-collapsed');
  userSelect.disabled = switchingUser || collaborationState === 'connecting';
}

function renderOnlineUsers() {
  const connected = ['ready', 'saving'].includes(collaborationState);
  const online = new Set(connected ? [currentUser.id, ...onlineUserIds] : []);
  const avatars = demoUsers.flatMap((user, index) => {
    if (!online.has(user.id)) return [];
    const avatar = document.createElement('b');
    avatar.dataset.userId = user.id;
    avatar.title = user.id === currentUser.id ? `${user.name}（你）` : user.name;
    avatar.setAttribute('role', 'img');
    avatar.setAttribute('aria-label', avatar.title);
    avatar.style.setProperty('--member-color', personColors[index]);
    avatar.textContent = user.name[0];
    return [avatar];
  });
  presenceList.replaceChildren(...avatars);
  presenceList.hidden = !avatars.length;
}

setOptions(userSelect, demoUsers.map(user => ({ id: user.id, name: `${user.name}（${user.canEdit ? '可编辑' : '只读'}）` })));
userSelect.value = currentUser.id;
userSelect.onchange = async () => {
  const nextUser = findDemoUser(userSelect.value);
  if (switchingUser || !nextUser || nextUser.id === currentUser.id) return;
  if (sheet.isEditing() && !sheet.endEdit()) {
    userSelect.value = currentUser.id;
    return;
  }
  switchingUser = true;
  syncWorkspaceAvailability();
  try {
    if (pendingBefore) flushEdits();
    if (collaboration) await collaboration.whenIdle();
    sessionStorage.setItem(demoUserKey, nextUser.id);
    collaboration?.destroy();
    location.reload();
  } catch (error) {
    switchingUser = false;
    userSelect.value = currentUser.id;
    syncWorkspaceAvailability();
    showToast(error.message || '切换用户失败，请稍后重试', 'error');
  }
};
syncWorkspaceAvailability();
for (const id of ['manage-table', 'add-table', 'reset-button', 'add-view', 'add-button',
  'fields-button', 'filter-button', 'sort-button', 'manage-view', 'calendar-date-select']) {
  $(id).disabled = !currentUser.canEdit;
}
$('list-add-record').hidden = !currentUser.canEdit;

function receiveShared({ own, rejected = false }) {
  if (!collaboration) return;
  if (pendingBefore) flushEdits();
  const next = collaboration.materialize(workspace);
  const changes = difference(workspace, next);
  // An acknowledgement can arrive while there are more edits in the queue.
  // Keep the current projection and undo stack if those edits are still visible.
  if (own && !rejected && !changes.length) return;
  if (!own || rejected) {
    history.clear();
    closeCellPicker(false);
    closeDialogsAfterSharedUpdate(next, changes);
  }
  workspace = next;
  history.document = workspace;
  published = structuredClone(workspace);
  state = workspace.tables.find(t => t.id === workspace.activeTableId);
  if (rejected) attachDisplaySheet();
  if (dataRangeReady) { render(); save(); }
  if (rejected) showToast(structureGuardMessage, 'error');
}
function collaborationStatus(status, error) {
  const labels = { connecting: '正在连接协同服务', saving: '正在同步', ready: '已连接协同服务', offline: '连接中断，正在重连', error: '协同异常，请刷新重试' };
  const wasConnected = ['ready', 'saving'].includes(collaborationState);
  collaborationState = status;
  $('storage-status').textContent = labels[status];
  $('storage-status').title = error?.message || `房间：${room}`;
  document.querySelector('.storage-dot').style.background = status === 'ready' ? '#46b481' : status === 'error' ? '#d76868' : '#d59a55';
  const warning = $('workspace-warning');
  const needsEditor = status === 'error' && error?.message?.includes(demoRoomNeedsEditorMessage);
  warning.hidden = !needsEditor;
  warning.textContent = needsEditor ? demoRoomNeedsEditorMessage : '';
  syncWorkspaceAvailability();
  if (wasConnected !== ['ready', 'saving'].includes(status)) renderOnlineUsers();
}
function attachDisplaySheet() {
  sheet = spread.getSheet(0);
  configureSheet();
  spread.setActiveSheet(sheet.name());
  lastActiveRow = -1;
  provider.rebuild();
  dataRange = sheet.dataRanges.add('task-view', provider, new S.Range(0, 0, provider.rowCount, provider.colCount));
  dataRangeReady = true;
  sheet.bind(S.Events.EditEnded, () => {
    if (pendingBefore && !editFrame) editFrame = requestAnimationFrame(flushEdits);
    else if (layoutPending) requestAnimationFrame(() => { if (layoutPending && !sheet.isEditing()) render(); });
  });
  sheet.bind(S.Events.SelectionChanged, syncActiveRow);
  sheet.bind(S.Events.EnterCell, syncActiveRow);
}
try {
  collaboration = await connectWorkspace({ workbook: spread, room, seed: workspace, userId: currentUser.id,
    beforeRemote() { if (dataRangeReady) { sheet.endEdit(); if (pendingBefore) flushEdits(); } }, onRemote: receiveShared, onStatus: collaborationStatus,
    onPresence(userIds) { onlineUserIds = userIds; renderOnlineUsers(); } });
  workspace = collaboration.materialize({ ...(personal || workspace), currentUser: currentUser.name });
  history.document = workspace; published = structuredClone(workspace);
  state = workspace.tables.find(t => t.id === workspace.activeTableId);
  attachDisplaySheet();
  render(); save();
  if (collaboration.recoveryMessage) showToast(collaboration.recoveryMessage, 'error');
} catch (error) {
  collaborationStatus('error', error);
  console.error('协同初始化失败', error);
  if (!dataRangeReady) {
    attachDisplaySheet();
    render();
  }
}
// Canvas text is painted with whatever font is ready at that moment; repaint once
// Inter finishes loading so the first paint does not stay on the fallback font.
if (document.fonts?.ready) document.fonts.ready.then(() => { provider.styleCache.clear(); dataRange.repaint(); });
// Console inspection entry: no extra diagnostic panels in the business UI.
window.demo = { spread, get sheet() { return sheet; }, get dataRange() { return dataRange; }, provider, get state() { return state; }, get workspace(){return workspace;}, get collaboration(){return collaboration;}, switchView, switchTable, openRecord, commit, undo, redo };
console.log('DataRange 多维表格已就绪', { version: S.productVersion, views: state.views.map(v => v.name), records: state.records.length });
