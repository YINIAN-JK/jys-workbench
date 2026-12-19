'use strict';

/* ============================================================
   匠艺诗 · 圆弧/异形板接单工作台 —— 前端逻辑
   ============================================================ */

const svg = (p, s = 18) => `<svg viewBox="0 0 24 24" width="${s}" height="${s}" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">${p}</svg>`;
const I = {
  entry: svg('<path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4z"/>'),
  orders: svg('<path d="M8 6h13M8 12h13M8 18h13M3 6h.01M3 12h.01M3 18h.01"/>'),
  quote: svg('<rect x="5" y="3" width="14" height="18" rx="2"/><path d="M8 7h8M8 11h.01M12 11h.01M16 11h.01M8 15h.01M12 15h.01M16 15h.01M8 19h4"/>'),
  customers: svg('<path d="M17 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9.5" cy="7" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/>'),
  settings: svg('<path d="M4 21v-7M4 10V3M12 21v-9M12 8V3M20 21v-5M20 12V3M1 14h6M9 8h6M17 16h6"/>'),
  docs: svg('<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6M8 13h8M8 17h5"/>'),
  logs: svg('<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>'),
  plus: svg('<path d="M12 5v14M5 12h14"/>', 16),
  trash: svg('<path d="M3 6h18M8 6V4h8v2M19 6l-1 14H6L5 6M10 11v6M14 11v6"/>', 15),
  alert: svg('<path d="M12 3l9 16H3z"/><path d="M12 9v5M12 17h.01"/>', 14),
  check: svg('<path d="M4 12l5 5L20 6"/>', 15),
  download: svg('<path d="M12 3v12M7 10l5 5 5-5M4 21h16"/>', 15),
  edit: svg('<path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4z"/>', 15),
  search: svg('<circle cx="11" cy="11" r="7"/><path d="M21 21l-4.3-4.3"/>', 15),
  refresh: svg('<path d="M21 12a9 9 0 1 1-2.6-6.4M21 3v6h-6"/>', 15),
  folder: svg('<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/>', 15),
  doc: svg('<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6M8 13h8M8 17h8"/>', 38),
  save: svg('<path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><path d="M17 21v-8H7v8M7 3v5h8"/>', 15),
  xlsx: svg('<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6M9 13l6 5M15 13l-6 5"/>', 15),
  copy: svg('<rect x="9" y="9" width="11" height="11" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/>', 15),
  arrow: svg('<path d="M5 12h14M13 6l6 6-6 6"/>', 15),
};

const NAV = [
  { id: 'entry', label: '接单台', icon: I.entry },
  { id: 'orders', label: '订单管理', icon: I.orders },
  { id: 'quote', label: '核价器', icon: I.quote },
  { id: 'customers', label: '客户定价', icon: I.customers },
  { id: 'settings', label: '规则配置', icon: I.settings },
  { id: 'docs', label: '单据设置', icon: I.docs },
  { id: 'logs', label: '操作日志', icon: I.logs },
];

const state = {
  settings: {},
  customers: [],
  profiles: [],
  stats: {},
  orders: [],
  logs: [],
  view: 'entry',
  draft: null,
  editingId: null,
  quote: null,
  quoteSeq: 0,
  quoteTimer: null,
  qv: null,
  qvResult: null,
  qvSeq: 0,
  qvTimer: null,
  ordersFilter: { q: '', status: '', arrived: '', month: '' },
  orderMonths: [],
  logsFilter: '全部',
  custProfileId: 0,
  custSearch: '',
};

/* ---------------- 工具 ---------------- */
const $ = (s, root = document) => root.querySelector(s);
const $$ = (s, root = document) => Array.from(root.querySelectorAll(s));
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const fm = (n) => (Number(n) || 0).toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 3 });
const fnum = (n) => { const v = Number(n); return Number.isFinite(v) ? String(Math.round(v * 1000) / 1000) : ''; };
const todayStr = () => { const d = new Date(); const p = (x) => String(x).padStart(2, '0'); return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`; };
const r2 = (n) => Math.round((Number(n) + 1e-9) * 100) / 100;

async function api(method, url, body) {
  const opt = { method, headers: {} };
  if (body !== undefined) { opt.headers['Content-Type'] = 'application/json'; opt.body = JSON.stringify(body); }
  let res;
  try { res = await fetch(url, opt); } catch (e) { throw new Error('无法连接本地服务，请确认工作台程序仍在运行'); }
  let data = null;
  try { data = await res.json(); } catch (e) { /* ignore */ }
  if (!res.ok) {
    const err = new Error((data && data.error) || `请求失败（${res.status}）`);
    err.data = data;
    throw err;
  }
  return data;
}

function toast(msg, type = 'ok') {
  const root = $('#toast-root');
  const el = document.createElement('div');
  el.className = `toast ${type}`;
  el.innerHTML = `${type === 'err' ? I.alert : I.check}<span>${esc(msg)}</span>`;
  root.appendChild(el);
  setTimeout(() => { el.style.opacity = '0'; el.style.transition = 'opacity .25s'; setTimeout(() => el.remove(), 260); }, 3600);
}

function openModal({ title, body, foot = '', wide = false }) {
  $('#modal-title').textContent = title;
  $('#modal-body').innerHTML = body;
  $('#modal-foot').innerHTML = foot;
  $('.modal').classList.toggle('wide', !!wide);
  $('#modal-root').classList.remove('hidden');
}
function closeModal() { $('#modal-root').classList.add('hidden'); }

function confirmDialog(title, message, onOk, okLabel = '确认删除') {
  openModal({
    title,
    body: `<div style="font-size:13.5px;line-height:1.8;color:#33445a">${message}</div>`,
    foot: `<button class="btn" data-close="1">取消</button><button class="btn btn-danger" id="confirm-ok">${esc(okLabel)}</button>`,
  });
  $('#confirm-ok').onclick = async () => { closeModal(); await onOk(); };
}

/* ---------------- 数据加载 ---------------- */
async function loadBootstrap() {
  const d = await api('GET', '/api/bootstrap');
  state.settings = d.settings;
  state.customers = d.customers;
  state.profiles = d.profiles || [];
  state.stats = d.stats;
  state.recent = d.recent_orders;
}

function findCustomer(name) {
  const n = (name || '').trim();
  if (!n) return null;
  return state.customers.find((c) => c.name === n) || null;
}
function profileById(pid) {
  return (state.profiles || []).find((p) => Number(p.id) === Number(pid)) || null;
}
function profileName(pid) {
  if (!Number(pid)) return '默认价';
  const p = profileById(pid);
  return p ? p.name : '默认价';
}
function profileNameOf(c) {
  return c ? profileName(c.profile_id) : '默认价';
}
function customerPriceLabel(c) {
  if (!c) return '';
  const pid = Number(c.profile_id) || 0;
  if (pid) {
    const p = profileById(pid);
    const n = p ? Object.keys(p.overrides || {}).length : 0;
    return `<b>${esc(p ? p.name : '专属方案')}</b>（${n ? n + ' 档不同价，其余同默认' : '价格同默认'}）`;
  }
  const n = Object.keys(parseOverrides(c)).length;
  return n ? `<b>专属阶梯价</b>（${n} 档客户价）` : '<b>默认价</b>';
}

/* 客户输入自动识别（输入即筛选，点击或回车选中） */
function setupCustomerAC(input, panel) {
  if (!input || !panel) return;
  let items = [];
  let active = -1;

  const close = () => { panel.classList.add('hidden'); active = -1; };
  const pick = (c) => {
    if (!c) return;
    input.value = c.name;
    input.dispatchEvent(new Event('input', { bubbles: true }));
    input.dispatchEvent(new Event('change', { bubbles: true }));
    close();
  };
  const highlight = (name, q) => {
    if (!q) return esc(name);
    const i = name.toLowerCase().indexOf(q.toLowerCase());
    if (i < 0) return esc(name);
    return esc(name.slice(0, i)) + '<mark>' + esc(name.slice(i, i + q.length)) + '</mark>' + esc(name.slice(i + q.length));
  };
  const render = () => {
    const q = input.value.trim();
    const all = state.customers || [];
    let matched;
    if (!q) matched = all.slice(0, 10);
    else {
      matched = all.filter((c) => c.name.toLowerCase().includes(q.toLowerCase()));
      if (!matched.length) {
        matched = all.filter((c) => [c.channel, profileNameOf(c), c.name].join(' ').toLowerCase().includes(q.toLowerCase())).slice(0, 10);
      }
      // 前缀匹配优先，再按名称长度
      matched.sort((a, b) => {
        const pa = a.name.toLowerCase().startsWith(q.toLowerCase()) ? 0 : 1;
        const pb = b.name.toLowerCase().startsWith(q.toLowerCase()) ? 0 : 1;
        return pa - pb || a.name.length - b.name.length;
      });
    }
    items = matched;
    active = -1;
    if (!items.length) {
      panel.innerHTML = `<div class="ac-empty">${q ? `未找到「${esc(q)}」<span>按默认价计算 · 可到「客户定价」里新增</span>` : '暂无客户档案'}</div>`;
    } else {
      panel.innerHTML = items.map((c, i) => {
        const pid = Number(c.profile_id) || 0;
        const p = pid ? profileById(pid) : null;
        const chip = pid ? `<span class="ac-chip amber">${esc(p ? p.name : '方案')}</span>` : '<span class="ac-chip">默认价</span>';
        return `<div class="ac-item" data-i="${i}">
          <span class="ac-name">${highlight(c.name, q)}</span>
          <span class="ac-right">${chip}<span class="ac-ch">${esc(c.channel || '国内')}</span></span>
        </div>`;
      }).join('');
      if (q) {
        const exact = all.some((c) => c.name === q);
        panel.insertAdjacentHTML('beforeend', `<div class="ac-foot">${exact ? `共 ${items.length} 个匹配` : `未建档客户「${esc(q)}」将按默认价计算 · 共 ${items.length} 个匹配`}</div>`);
      }
    }
    panel.classList.remove('hidden');
    applyActive();
  };
  const applyActive = () => {
    panel.querySelectorAll('.ac-item').forEach((el) => el.classList.toggle('active', Number(el.dataset.i) === active));
  };

  input.setAttribute('autocomplete', 'off');
  input.addEventListener('focus', render);
  input.addEventListener('input', render);
  input.addEventListener('keydown', (e) => {
    if (panel.classList.contains('hidden')) return;
    if (e.key === 'ArrowDown') { e.preventDefault(); if (items.length) { active = (active + 1) % items.length; applyActive(); } }
    else if (e.key === 'ArrowUp') { e.preventDefault(); if (items.length) { active = (active - 1 + items.length) % items.length; applyActive(); } }
    else if (e.key === 'Enter') {
      if (active >= 0 && items[active]) { e.preventDefault(); pick(items[active]); }
      else if (input.value.trim()) { close(); }
    } else if (e.key === 'Escape') { close(); }
  });
  panel.addEventListener('mousedown', (e) => {
    const it = e.target.closest('.ac-item');
    if (!it) return;
    e.preventDefault();
    pick(items[Number(it.dataset.i)]);
  });
  input.addEventListener('blur', () => { setTimeout(close, 140); });
}
function resolveCustomer() {
  const d = state.draft;
  const c = findCustomer(d.customer);
  d.customer_id = c ? c.id : null;
  if (c) { d.channel = c.channel || d.channel; }
  const chSel = $('#f-channel');
  if (chSel && c) chSel.value = d.channel;
  const tip = $('#cust-tip');
  if (tip) {
    tip.innerHTML = c
      ? `已匹配档案：${customerPriceLabel(c)} · ${esc(c.channel)}`
      : (d.customer.trim() ? '未建档客户，按全局默认阶梯表计算' : '未选客户，按全局默认阶梯表自动核算');
  }
}

/* ---------------- 导航 ---------------- */
function renderNav() {
  const nav = $('#nav');
  nav.innerHTML = NAV.map((n) => {
    let badge = '';
    if (n.id === 'orders' && state.stats.all_count) badge = `<span class="nav-badge">${state.stats.all_count}</span>`;
    if (n.id === 'entry' && state.stats.pending) badge = `<span class="nav-badge">${state.stats.pending}待下</span>`;
    return `<button class="nav-item ${state.view === n.id ? 'active' : ''}" data-view="${n.id}">${n.icon}<span class="nav-label">${n.label}</span>${badge}</button>`;
  }).join('');
  $$('#nav .nav-item').forEach((b) => { b.onclick = () => go(b.dataset.view); });
}

function go(view) {
  state.view = view;
  if (location.hash !== '#' + view) location.hash = view;
  renderNav();
  closeModal();
  window.scrollTo({ top: 0 });
  if (view === 'entry') renderEntry();
  else if (view === 'orders') renderOrders();
  else if (view === 'quote') renderQuoteView();
  else if (view === 'customers') renderCustomersView();
  else if (view === 'settings') renderSettingsView();
  else if (view === 'docs') renderDocsView();
  else if (view === 'logs') renderLogsView();
}

function tierSummaryHTML(s) {
  const tiers = s.quote_tiers || [];
  if (!tiers.length) return '未配置阶梯报价表';
  const map = new Map();
  tiers.forEach((t) => {
    const key = Number(t.r_min) === Number(t.r_max) ? `R${t.r_min}` : `R${t.r_min}-${t.r_max}`;
    if (!map.has(key)) map.set(key, []);
    map.get(key).push(t);
  });
  return Array.from(map.entries()).map(([k, rows]) => `${k} ` + rows.map((t) => `${t.h_max == null ? '超1m' : '≤' + t.h_max} ¥${t.price}/${t.mode === 'meter' ? '米' : '个'}`).join('、')).join('；');
}

/* ============================================================
   1. 接单台
   ============================================================ */
function newItem() {
  return {
    name: '圆弧板', type: '圆弧板', color: '0', h: '', face_w: '', depth: '', r: '', qty: 1,
    unit_price: '', edge_price: '', double_r: false, flush: false, edge_band: false, reinforce: false,
  };
}
function freshDraft() {
  return {
    order_date: todayStr(), customer: '', customer_id: null, terminal: '', channel: '国内', remark: '',
    items: [newItem()], extras: { crate: 0, cutting: 0 },
  };
}

function entryItemHTML(it, i) {
  const s = state.settings;
  const types = ['圆弧板', '异形板', '直板', '其他'];
  return `<div class="item-card" data-idx="${i}">
    <div class="item-head">
      <div class="item-no"><span class="idx">${i + 1}</span> 明细行</div>
      <div class="item-warn" style="display:none;padding:0"></div>
    </div>
    <div class="item-grid">
      <div class="f"><label>类型</label><select class="select" data-f="type">${types.map((t) => `<option ${it.type === t ? 'selected' : ''}>${t}</option>`).join('')}</select></div>
      <div class="f"><label title="颜色选填，留空默认为 0">颜色</label><input class="input" data-f="color" value="${esc(it.color ?? '0')}" placeholder="0"></div>
      <div class="f"><label>高度(mm)</label><input class="input" data-f="h" type="number" step="any" value="${esc(it.h)}" placeholder="2000"></div>
      <div class="f"><label>正面宽(mm)</label><input class="input" data-f="face_w" type="number" step="any" value="${esc(it.face_w)}" placeholder="800"></div>
      <div class="f"><label>深度(mm)</label><input class="input" data-f="depth" type="number" step="any" value="${esc(it.depth)}" placeholder="600"></div>
      <div class="f"><label title="R ≥ ${s.max_r} 停产不接单">R 值</label><input class="input" data-f="r" type="number" step="any" value="${esc(it.r)}" placeholder="30"></div>
      <div class="f"><label>数量</label><input class="input" data-f="qty" type="number" min="1" step="1" value="${esc(it.qty)}"></div>
      <div class="f"><label title="留空按阶梯表自动算；填写则覆盖该行档位单价（按米档=元/米，按个档=元/个）">单价(选填)</label><input class="input" data-f="unit_price" type="number" step="any" value="${esc(it.unit_price)}" placeholder="自动"></div>
      <button class="item-del" data-act="del-item" title="删除此行">${I.trash}</button>
    </div>
    <div class="item-foot">
      <div class="toggle-row">
        <label class="tog ${it.double_r ? 'on' : ''}"><input type="checkbox" data-f="double_r" ${it.double_r ? 'checked' : ''}><span class="tick"></span>双R<small>×${s.double_r_multiplier}</small></label>
        <label class="tog ${it.flush ? 'on' : ''}" title="勾选齐边：该行单价 ×${s.flush_multiplier}"><input type="checkbox" data-f="flush" ${it.flush ? 'checked' : ''}><span class="tick"></span>齐边<small>×${s.flush_multiplier}</small></label>
        <span class="tog tog-edge ${it.edge_band ? 'on' : ''}" title="勾选封边按件计费；价格可直接改，留空默认 ¥${s.edge_band_fee}/个">
          <label class="tog-hit"><input type="checkbox" data-f="edge_band" ${it.edge_band ? 'checked' : ''}><span class="tick"></span>封边</label>
          <input class="edge-inline-input" data-f="edge_price" type="number" step="any" value="${esc(it.edge_price ?? '')}" placeholder="${s.edge_band_fee}" aria-label="封边单价">
          <span class="edge-unit">元/个</span>
        </span>
        <label class="tog ${it.reinforce ? 'on' : ''}"><input type="checkbox" data-f="reinforce" ${it.reinforce ? 'checked' : ''}><span class="tick"></span>加固<small>≤1m ¥${s.reinforce_short_fee} / &gt;1m ¥${s.reinforce_long_fee}</small></label>
      </div>
      <div class="item-sub">小计 <b data-sub>—</b></div>
    </div>
  </div>`;
}

function renderEntry() {
  if (!state.draft) state.draft = freshDraft();
  const d = state.draft;
  const s = state.settings;
  const st = state.stats;
  const editing = state.editingId ? state.orders.find((o) => o.id === state.editingId) : null;
  const editingNo = state.editingOrderNo || (editing ? editing.order_no : '');

  $('#view').innerHTML = `
    <div class="view-head">
      <div>
        <h1>接单台</h1>
        <p>录入客户需求 → 实时核价 → 保存并生成生产下单表（${esc(s.company)}）</p>
      </div>
      <div class="head-actions">
        ${state.editingId ? `<span class="chip chip-amber">正在编辑 ${esc(editingNo || ('订单 #' + state.editingId))}</span><button class="btn btn-sm" id="btn-cancel-edit">退出编辑</button>` : ''}
        <button class="btn" id="btn-open-dir2">${I.folder} 输出文件夹设置</button>
      </div>
    </div>

    <div class="stat-row">
      <div class="stat-card"><div class="stat-ico">${I.orders}</div><div class="stat-meta"><div class="k">今日订单</div><div class="v">${st.today_count || 0}<small>单</small></div></div></div>
      <div class="stat-card"><div class="stat-ico warm">${I.quote}</div><div class="stat-meta"><div class="k">今日金额</div><div class="v">¥${fm(st.today_amount)}</div></div></div>
      <div class="stat-card"><div class="stat-ico green">${I.xlsx}</div><div class="stat-meta"><div class="k">本月金额</div><div class="v">¥${fm(st.month_amount)}</div></div></div>
      <div class="stat-card"><div class="stat-ico amber">${I.logs}</div><div class="stat-meta"><div class="k">待下单（未出Excel）</div><div class="v">${st.pending || 0}<small>单</small></div></div></div>
    </div>

    <div class="entry-grid">
      <div class="entry-main">
        <section class="card">
          <div class="card-title"><h2>订单信息</h2><span class="sub">订单编号按「0+月日-当日序号」自动生成（如 01218-1）</span></div>
          <div class="card-pad">
            <div class="order-info-grid">
              <div class="field ac-field">
                <label>客户 <span class="req">*</span></label>
                <div class="ac-box">
                  <input class="input" id="f-customer" value="${esc(d.customer)}" placeholder="输入客户名自动识别，如 金比居" autocomplete="off">
                  <div class="ac-panel hidden" id="f-customer-ac"></div>
                </div>
                <div class="cust-tip" id="cust-tip"></div>
              </div>
              <div class="field">
                <label>终端（终端客户 / 工地）</label>
                <input class="input" id="f-terminal" value="${esc(d.terminal)}" placeholder="如：碧桂园张姐 / 未填终端" autocomplete="off">
              </div>
              <div class="field">
                <label>渠道</label>
                <select class="select" id="f-channel">
                  ${['国内', '青白江', '新加坡', '美国', '新西兰', '其他'].map((c) => `<option ${d.channel === c ? 'selected' : ''}>${c}</option>`).join('')}
                </select>
              </div>
              <div class="field">
                <label>下单日期</label>
                <input class="input" id="f-date" type="date" value="${esc(d.order_date)}">
              </div>
            </div>
          </div>
        </section>

        <section class="card">
          <div class="card-title items-card-title">
            <h2>圆弧 / 异形明细</h2>
            <span class="sub">加固、封边单独成行计价，不并入圆弧单价</span>
            <button class="btn btn-sm smart-top-btn" id="smart-upload-top">✦ 上传图纸 / 表格识别</button>
          </div>
          <div class="smart-box">
            <div class="smart-head"><span class="smart-badge">AI 自动分析</span><span class="smart-title">直接打字或粘贴规格，自动拆成明细行</span></div>
            <div class="smart-input-row">
              <textarea id="smart-text" class="input smart-textarea" rows="2" placeholder="输入或粘贴，例如：2000*80*600*R50=2（每行一条，=2 表示数量 2 件）
也可粘贴表格文本 / 从 Excel 复制多列；或写：终端：1217-3阳光华府2-705"></textarea>
              <div class="smart-actions">
                <button class="btn btn-primary" id="smart-parse">${I.arrow} AI 识别并添加</button>
                <button class="btn" id="smart-upload">${I.folder} 上传图纸 / 表格</button>
                <input type="file" id="smart-file" accept="image/*,.xlsx,.xlsm,.csv,.txt" hidden>
              </div>
            </div>
            <div class="smart-preview" id="smart-preview"></div>
            <div class="smart-hint">边打字边自动分析：支持 <code>2000*80*600*R50</code>、<code>双R50</code>、数量写 <code>=2</code> / <code>x2</code> / <code>2件</code>、每行多条；上传或粘贴图纸截图后<strong>不会自动识别</strong>，确认后点「开始识别图片」手动识别（<strong>大模型按任意表头智能分析</strong>，失败自动切本地规则）；也支持 .xlsx / .csv / .txt；含「终端：xxx」自动填入终端框；按 Enter 快速识别（Shift+Enter 换行）</div>
          </div>
          <div id="items"></div>
          <div class="items-add-row">
            <button class="btn btn-primary" id="btn-add-item">${I.plus} 添加一行明细</button>
            <span class="extra-note">规格按 高度*正面宽*深*R 录入；按 R 档与高度自动套阶梯价，单价留空则自动算</span>
          </div>
          <div class="card-title" style="border-top:1px solid var(--line-soft);border-bottom:0"><h2>整单费用</h2><span class="sub">按整单收取，单独成行</span></div>
          <div class="extra-box">
            <label class="tog ${d.extras.crate > 0 ? 'on' : ''}" id="ex-crate-lbl"><input type="checkbox" id="ex-crate-chk" ${d.extras.crate > 0 ? 'checked' : ''}><span class="tick"></span>木架 <small>¥${s.crate_fee}/个</small></label>
            <span class="extra-item">数量 <input class="input sm num" id="ex-crate-qty" type="number" min="1" step="1" value="${d.extras.crate > 0 ? d.extras.crate : 1}" ${d.extras.crate > 0 ? '' : 'disabled'}></span>
            <span style="width:1px;height:20px;background:var(--line)"></span>
            <label class="tog ${d.extras.cutting > 0 ? 'on' : ''}" id="ex-cut-lbl"><input type="checkbox" id="ex-cut-chk" ${d.extras.cutting > 0 ? 'checked' : ''}><span class="tick"></span>开料 <small>¥${s.cutting_fee}/次</small></label>
            <span class="extra-item">次数 <input class="input sm num" id="ex-cut-qty" type="number" min="1" step="1" value="${d.extras.cutting > 0 ? d.extras.cutting : 1}" ${d.extras.cutting > 0 ? '' : 'disabled'}></span>
          </div>
          <div style="padding:0 20px 18px">
            <div class="field">
              <label>订单备注（选填，会写入生产单）</label>
              <input class="input" id="f-remark" value="${esc(d.remark)}" placeholder="如：颜色/板材、交期、包装要求、加急等">
            </div>
          </div>
        </section>
      </div>

      <aside class="entry-side">
        <div class="card summary">
          <div class="summary-head"><h3>核价汇总</h3><span class="live"><i></i>实时</span></div>
          <div id="sum-body">
            <div class="summary-body"><div class="sum-empty">正在核价…</div></div>
          </div>
          <div class="sum-actions">
            <button class="btn btn-primary btn-lg btn-block" id="btn-save">${I.save} ${state.editingId ? '保存修改' : '保存订单'}</button>
            <button class="btn btn-dark btn-lg btn-block" id="btn-save-excel">${I.xlsx} ${state.editingId ? '保存并更新生产单' : '保存并生成 Excel 生产单'}</button>
            <div class="row">
              <button class="btn btn-ghost" id="btn-reset" style="flex:1">重置表单</button>
            </div>
          </div>
          <div class="rule-tip"></div>
        </div>
      </aside>
    </div>`;

  // 规则提示
  $('.rule-tip').innerHTML = `<b>阶梯报价</b>　${tierSummaryHTML(s)}<br><b>其他规则</b>　双R ×${s.double_r_multiplier}；齐边单价 ×${s.flush_multiplier}；封边默认 ¥${s.edge_band_fee}/个（每行可改，留空即默认）；加固 ≤1m ¥${s.reinforce_short_fee} / &gt;1m ¥${s.reinforce_long_fee}；木架 ¥${s.crate_fee}/个；开料 ¥${s.cutting_fee}/次；R ≥ ${s.max_r} 停产不接单。`;

  renderEntryItems();
  resolveCustomer();

  // 客户 / 订单字段
  const cInput = $('#f-customer');
  cInput.addEventListener('input', () => { state.draft.customer = cInput.value; resolveCustomer(); scheduleQuote(); });
  cInput.addEventListener('change', () => { state.draft.customer = cInput.value; resolveCustomer(); scheduleQuote(); });
  setupCustomerAC(cInput, $('#f-customer-ac'));
  $('#f-terminal').addEventListener('input', (e) => { state.draft.terminal = e.target.value; });
  $('#f-channel').addEventListener('change', (e) => { state.draft.channel = e.target.value; });
  $('#f-date').addEventListener('change', (e) => { state.draft.order_date = e.target.value || todayStr(); });
  $('#f-remark').addEventListener('input', (e) => { state.draft.remark = e.target.value; });

  // 整单费用
  const bindExtra = (key, chkId, qtyId, lblId) => {
    const chk = $(chkId), qty = $(qtyId), lbl = $(lblId);
    const sync = () => {
      const on = chk.checked;
      lbl.classList.toggle('on', on);
      qty.disabled = !on;
      if (on) {
        const q = Math.max(1, parseInt(qty.value, 10) || 1);
        qty.value = q;
        state.draft.extras[key] = q;
      } else {
        state.draft.extras[key] = 0;
      }
      scheduleQuote();
    };
    chk.addEventListener('change', sync);
    qty.addEventListener('input', () => { if (chk.checked) { state.draft.extras[key] = Math.max(1, parseInt(qty.value, 10) || 1); scheduleQuote(); } });
  };
  bindExtra('crate', '#ex-crate-chk', '#ex-crate-qty', '#ex-crate-lbl');
  bindExtra('cutting', '#ex-cut-chk', '#ex-cut-qty', '#ex-cut-lbl');

  $('#btn-add-item').onclick = () => {
    state.draft.items.push(newItem());
    renderEntryItems();
    scheduleQuote();
  };
  $('#btn-save').onclick = () => saveOrder(false);
  $('#btn-save-excel').onclick = () => saveOrder(true);
  $('#btn-reset').onclick = () => {
    state.draft = freshDraft();
    state.editingId = null;
    state.editingOrderNo = '';
    renderEntry();
    toast('已重置表单');
  };
  const cancelEdit = $('#btn-cancel-edit');
  if (cancelEdit) cancelEdit.onclick = () => { state.editingId = null; state.editingOrderNo = ''; state.draft = freshDraft(); renderEntry(); };
  $('#btn-open-dir2').onclick = openOutputDir;

  // 智能识别：文字 / 画图表格（边打字边预览，Enter / 按钮填入）
  setupSmartBox({
    text: '#smart-text', parse: '#smart-parse', upload: '#smart-upload',
    top: '#smart-upload-top', file: '#smart-file', preview: '#smart-preview',
  }, mergeParsedItems);

  refreshQuoteNow();
}

function mapParsedItems(res) {
  return (res.items || []).map((p) => ({
    ...newItem(),
    name: p.name || '圆弧板',
    type: p.type || '圆弧板',
    color: p.color ?? '0',
    h: p.h ?? '', face_w: p.face_w ?? '', depth: p.depth ?? '', r: p.r ?? '',
    qty: p.qty ?? 1,
    double_r: !!p.double_r, flush: !!p.flush, edge_band: !!p.edge_band, reinforce: !!p.reinforce,
  }));
}

function smartPreviewHTML(res) {
  const items = res.items || [];
  if (!items.length) return `<span class="sp-none">未识别到规格：请按 高*宽*深*R 输入，例如 2000*80*600*R50=2</span>`;
  const txt = items.slice(0, 5).map((p, i) => `${i + 1}. ${esc(p.h)}×${esc(p.face_w)}×${esc(p.depth)}×${p.double_r ? '双' : ''}R${esc(p.r)} <b>×${esc(p.qty ?? 1)}件</b>`).join('；');
  const more = items.length > 5 ? ` …共 ${items.length} 行` : '';
  return `<span class="sp-ok">✓ AI 已识别 ${items.length} 行</span>：${txt}${more}${res.terminal ? ` · 终端「${esc(res.terminal)}」` : ''}<span class="sp-tip">按 Enter 或点「AI 识别并添加」填入</span>`;
}

function mergeParsedItems(res) {
  const d = state.draft;
  if (!d) return;
  if (res.terminal) {
    d.terminal = res.terminal;
    const ti = $('#f-terminal');
    if (ti) ti.value = res.terminal;
  }
  const base = res.items || [];
  if (!base.length) { toast('没有识别到有效规格', 'err'); return; }
  const cur = d.items || [];
  const isEmptyOnly = cur.length === 1 && ['h', 'face_w', 'depth', 'r'].every((k) => String(cur[0][k] ?? '').trim() === '')
    && !cur[0].double_r && !cur[0].flush && !cur[0].edge_band && !cur[0].reinforce;
  const mapped = mapParsedItems(res);
  d.items = isEmptyOnly ? mapped : cur.concat(mapped);
  renderEntryItems();
  scheduleQuote();
  const tstr = res.terminal ? `，终端已填入「${res.terminal}」` : '';
  toast(`已识别并添加 ${mapped.length} 行明细${tstr}`);
}

function mergeParsedToQv(res) {
  if (!state.qv) return;
  const base = res.items || [];
  if (!base.length) { toast('没有识别到有效规格', 'err'); return; }
  const cur = state.qv.items || [];
  const isEmptyOnly = cur.length === 1 && ['h', 'face_w', 'depth', 'r'].every((k) => String(cur[0][k] ?? '').trim() === '')
    && !cur[0].double_r && !cur[0].flush && !cur[0].edge_band && !cur[0].reinforce;
  const mapped = mapParsedItems(res);
  state.qv.items = isEmptyOnly ? mapped : cur.concat(mapped);
  renderQvItems();
  scheduleQv();
  toast(`已识别并添加 ${mapped.length} 行明细`);
}

/* ---------------- 大模型表格解析（WorkBuddy 云服务 LLM） ---------------- */
let _jysCloudPromise = null;
let _jysLlmModel = null;
const JYS_LLM_SYSTEM = '你是定制家具圆弧板下单表格解析助手。用户会给出OCR或表格得到的原始文字，列顺序和表头可能各不相同。请只输出一个JSON对象，不要Markdown、不要解释。';

function hasCloudLLM() {
  const cfg = window.JYS_CLOUD_CONFIG;
  return !!(cfg && cfg.endpoint && cfg.publishableKey && window.WorkBuddyCloud && typeof window.WorkBuddyCloud.createWorkBuddyCloud === 'function');
}
function getJysCloud() {
  if (!hasCloudLLM()) return Promise.reject(new Error('大模型组件未加载'));
  if (!_jysCloudPromise) {
    try {
      const cfg = window.JYS_CLOUD_CONFIG;
      _jysCloudPromise = Promise.resolve(window.WorkBuddyCloud.createWorkBuddyCloud({
        endpoint: cfg.endpoint,
        oauthRelayBaseUrl: cfg.oauthRelayBaseUrl || undefined,
        publishableKey: cfg.publishableKey,
      }));
    } catch (e) {
      _jysCloudPromise = Promise.reject(e);
    }
  }
  return _jysCloudPromise;
}
async function pickJysModel(cloud) {
  if (_jysLlmModel) return _jysLlmModel;
  const res = await cloud.llm.models.list();
  const arr = Array.isArray(res) ? res : (res && (res.models || res.data)) || [];
  const usable = arr.filter((m) => m && m.disabled !== true && m.onlyReasoning !== true && m.id);
  const prefer = ['deepseek-v4-flash', 'auto', 'hy4flash-free', 'glm-5.3-flash'];
  let pick = null;
  for (const id of prefer) { pick = usable.find((m) => m.id === id); if (pick) break; }
  if (!pick) pick = usable.find((m) => !/image|vision|embed/i.test(String(m.id) + ' ' + String(m.name || ''))) || usable[0];
  if (!pick) throw new Error('没有可用的大模型');
  _jysLlmModel = pick.id;
  return _jysLlmModel;
}
function extractJsonObject(txt) {
  let s = String(txt || '').replace(/```json/gi, '').replace(/```/g, '').trim();
  const a = s.indexOf('{'), b = s.lastIndexOf('}');
  if (a >= 0 && b > a) s = s.slice(a, b + 1);
  return JSON.parse(s);
}
function llmParsePrompt(rawText) {
  return `下面是图纸/表格识别出的原始文字（每行一条，单元格用 Tab 分隔）：\n${rawText}\n\n任务：识别其中的圆弧板明细行，并按 JSON 输出，格式：{"items":[{"color":"颜色或0","h":高度mm,"face_w":正面宽mm,"depth":深度mm,"r":半径数字,"qty":数量,"double_r":false}]}\n规则：\n1. 高/宽/深/R 可能在不同列，按表头含义判断；R 可能写在“面积”“规格”或任意列（如 r30、R50、双R50）。\n2. 高度是竖向高度（通常几百到几千），宽/深通常较小；如果颜色文字被 OCR 拆成两行要拼接（如“杰家-SPD-”下一行“517”=“杰家-SPD-517”）。\n3. 数量缺省为 1；颜色缺省为 "0"（字符串）；双R 时 double_r 为 true。\n4. 只输出能构成有效明细的行（h、face_w、depth、r 均大于 0），忽略表头、合计、备注行。\n5. 不要编造数据，只输出 JSON。`;
}
async function llmParseTable(rawText) {
  const text = (rawText || '').trim();
  if (!text) throw new Error('没有识别到表格文字');
  const cloud = await getJysCloud();
  const model = await pickJysModel(cloud);
  let out = '';
  for await (const chunk of cloud.llm.chat.completions.create({
    model,
    messages: [
      { role: 'system', content: JYS_LLM_SYSTEM },
      { role: 'user', content: llmParsePrompt(text.slice(0, 12000)) },
    ],
    stream: true,
    temperature: 0,
  })) {
    const ch = chunk && chunk.choices && chunk.choices[0];
    const piece = ch && ch.delta && ch.delta.content;
    if (piece) out += piece;
  }
  let data;
  try { data = extractJsonObject(out); } catch (e) { throw new Error('大模型返回格式无法解析'); }
  const rawItems = Array.isArray(data.items) ? data.items : [];
  const num = (v) => {
    if (v === null || v === undefined || v === '') return null;
    const n = Number(String(v).replace(/[^\d.\-]/g, ''));
    return Number.isFinite(n) ? n : null;
  };
  const items = [];
  rawItems.forEach((p) => {
    const h = num(p.h ?? p.height);
    const w = num(p.face_w ?? p.w ?? p.width);
    const d = num(p.depth ?? p.d ?? p.deep);
    const r = num(p.r);
    const qty = Math.max(1, parseInt(p.qty ?? 1, 10) || 1);
    if (!(h > 0 && w > 0 && d > 0 && r > 0)) return;
    const color = String(p.color ?? '').trim() || '0';
    const dbl = !!p.double_r || /双/.test(color);
    items.push({
      name: '圆弧板', type: '圆弧板', color, h, face_w: w, depth: d, r, qty,
      double_r: dbl, flush: false, edge_band: false, reinforce: false,
    });
  });
  if (!items.length) throw new Error('大模型未识别到有效明细');
  return items;
}

function setupSmartBox(opt, onParsed) {
  const text = $(opt.text);
  if (!text) return;
  const previewEl = $(opt.preview);
  const parseBtn = $(opt.parse);
  const upBtn = $(opt.upload);
  const topBtn = opt.top ? $(opt.top) : null;
  const fileInput = $(opt.file);
  let timer = null;
  let seq = 0;
  let pendingFile = null;
  const parseLabel = parseBtn ? parseBtn.innerHTML : 'AI 识别并添加';

  const clearPreview = () => {
    if (!previewEl) return;
    previewEl.innerHTML = '';
    previewEl.classList.remove('show');
  };
  const showPreview = (html) => {
    if (!previewEl) return;
    previewEl.innerHTML = html;
    previewEl.classList.add('show');
  };
  const clearPendingFile = () => {
    pendingFile = null;
    if (parseBtn) parseBtn.innerHTML = parseLabel;
  };
  const queueFile = (f) => {
    if (!f) return;
    pendingFile = f;
    seq++;
    clearTimeout(timer);
    if (parseBtn) parseBtn.innerHTML = '✦ 开始识别图片';
    const isImg = f.type && f.type.indexOf('image/') === 0;
    showPreview(`<span class="sp-file">已收到${isImg ? '图片' : '文件'}「${esc(f.name || '剪贴板图片')}」</span><span class="sp-tip">不会自动识别；确认后点「开始识别图片」</span>`);
  };
  const livePreview = async () => {
    const t = text.value.trim();
    if (!t) { clearPreview(); return; }
    const my = ++seq;
    try {
      const res = await api('POST', '/api/parse-order-text', { text: t });
      if (my !== seq) return;
      showPreview(smartPreviewHTML(res));
    } catch (e) {
      if (my === seq) showPreview(`<span class="sp-none">${esc(e.message || '识别失败')}</span>`);
    }
  };
  text.addEventListener('input', () => {
    if (pendingFile && text.value.trim()) clearPendingFile();
    clearTimeout(timer);
    timer = setTimeout(livePreview, 350);
  });

  const runText = async () => {
    const raw = text.value.trim();
    if (!raw && pendingFile) { runFile(pendingFile); return; }
    if (!raw) { toast('请先输入规格，或粘贴/上传图纸后点「开始识别图片」', 'err'); text.focus(); return; }
    if (parseBtn) parseBtn.disabled = true;
    try {
      const res = await api('POST', '/api/parse-order-text', { text: raw });
      if (!(res.items && res.items.length)) {
        showPreview(smartPreviewHTML(res));
        toast('没有识别到有效规格，请检查格式', 'err');
        return;
      }
      onParsed(res);
      seq++;
      text.value = '';
      clearPreview();
    } catch (e) {
      toast(e.message || '识别失败', 'err');
    } finally {
      if (parseBtn) parseBtn.disabled = false;
    }
  };
  if (parseBtn) parseBtn.onclick = runText;
  text.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && !e.shiftKey && !e.isComposing) { e.preventDefault(); runText(); }
  });

  const runFile = async (file) => {
    if (!file) return;
    const prevUp = upBtn ? upBtn.innerHTML : '';
    const prevTop = topBtn ? topBtn.innerHTML : '';
    [parseBtn, upBtn, topBtn].forEach((b) => { if (b) b.disabled = true; });
    if (parseBtn) parseBtn.innerHTML = '正在识别…';
    if (upBtn) upBtn.innerHTML = '正在识别…';
    if (topBtn) topBtn.textContent = '正在识别…';
    try {
      const dataUrl = await new Promise((resolve, reject) => {
        const fr = new FileReader();
        fr.onload = () => resolve(fr.result);
        fr.onerror = () => reject(new Error('读取文件失败'));
        fr.readAsDataURL(file);
      });
      let usedLlm = false;
      if (hasCloudLLM()) {
        try {
          // 大模型路径：先 OCR/读取原始表格文字，再让大模型按任意表头理解
          if (parseBtn) parseBtn.innerHTML = '大模型识别中…';
          const rawRes = await api('POST', '/api/ocr-table', { filename: file.name, data: dataUrl });
          if (rawRes && rawRes.text && rawRes.text.trim()) {
            const llmItems = await llmParseTable(rawRes.text);
            if (llmItems.length) {
              clearPendingFile();
              onParsed({ items: llmItems, terminal: '', source: 'llm' });
              clearPreview();
              usedLlm = true;
            }
          }
        } catch (err) {
          console.warn('大模型识别失败，改用本地规则识别：', err);
          if (parseBtn) parseBtn.innerHTML = '本地识别中…';
        }
      }
      if (!usedLlm) {
        const res = await api('POST', '/api/parse-order-file', { filename: file.name, data: dataUrl });
        if (!(res.items && res.items.length)) {
          showPreview(`<span class="sp-none">没有从文件中识别到规格，请换一张清晰截图或直接输入规格</span>`);
          toast('没有识别到有效规格', 'err');
          return;
        }
        clearPendingFile();
        onParsed(res);
        clearPreview();
      }
    } catch (e) {
      toast(e.message || '识别失败', 'err');
    } finally {
      [parseBtn, upBtn, topBtn].forEach((b) => { if (b) b.disabled = false; });
      if (parseBtn) parseBtn.innerHTML = pendingFile ? '✦ 开始识别图片' : parseLabel;
      if (upBtn) upBtn.innerHTML = prevUp;
      if (topBtn && prevTop) topBtn.innerHTML = prevTop;
      if (fileInput) fileInput.value = '';
    }
  };
  if (upBtn && fileInput) upBtn.onclick = () => fileInput.click();
  if (topBtn && fileInput) topBtn.onclick = () => fileInput.click();
  if (fileInput) fileInput.addEventListener('change', () => {
    const f = fileInput.files && fileInput.files[0];
    if (f) queueFile(f);
    fileInput.value = '';
  });
  text.addEventListener('paste', (e) => {
    const items = e.clipboardData && e.clipboardData.items;
    if (!items) return;
    for (const it of items) {
      if (it.type && it.type.indexOf('image/') === 0) {
        const f = it.getAsFile();
        if (f) { e.preventDefault(); queueFile(f); return; }
      }
    }
  });
}

function renderEntryItems() {
  const wrap = $('#items');
  if (!wrap) return;
  const d = state.draft;
  wrap.innerHTML = d.items.map((it, i) => entryItemHTML(it, i)).join('');
  if (state.quote) applyQuoteToItems();
}

function onItemsInput(e) {
  const card = e.target.closest('.item-card');
  if (!card) return;
  const f = e.target.dataset.f;
  if (!f) return;
  const idx = Number(card.dataset.idx);
  const it = state.draft.items[idx];
  if (!it) return;

  if (e.target.type === 'checkbox') {
    it[f] = e.target.checked;
    e.target.closest('.tog')?.classList.toggle('on', e.target.checked);
    scheduleQuote();
    return;
  }
  it[f] = e.target.value;
  scheduleQuote();
}

function onItemsClick(e) {
  const btn = e.target.closest('[data-act]');
  if (!btn) return;
  const card = btn.closest('.item-card');
  if (!card) return;
  const idx = Number(card.dataset.idx);
  const it = state.draft.items[idx];
  if (!it) return;
  if (btn.dataset.act === 'del-item') {
    if (state.draft.items.length <= 1) {
      state.draft.items[0] = newItem();
      renderEntryItems();
    } else {
      state.draft.items.splice(idx, 1);
      renderEntryItems();
    }
    scheduleQuote();
  }
}

/* ------------- 报价（接单台） ------------- */
function buildPayload() {
  const d = state.draft;
  const c = findCustomer(d.customer);
  return {
    order_date: d.order_date,
    customer: (d.customer || '').trim(),
    customer_id: d.customer_id || (c ? c.id : null),
    terminal: (d.terminal || '').trim(),
    channel: d.channel || '国内',
    remark: (d.remark || '').trim(),
    items: d.items.map((it) => ({
      name: it.name, type: it.type, color: it.color, h: it.h, face_w: it.face_w, depth: it.depth,
      r: it.r, qty: it.qty,
      unit_price: it.unit_price, edge_price: it.edge_price, double_r: !!it.double_r, flush: !!it.flush,
      edge_band: !!it.edge_band, reinforce: !!it.reinforce,
    })),
    extras: { crate: d.extras.crate || 0, cutting: d.extras.cutting || 0 },
  };
}

function scheduleQuote() {
  clearTimeout(state.quoteTimer);
  state.quoteTimer = setTimeout(refreshQuoteNow, 200);
}

async function refreshQuoteNow() {
  if (!state.draft || state.view !== 'entry') return;
  const seq = ++state.quoteSeq;
  try {
    const res = await api('POST', '/api/quote', buildPayload());
    if (seq !== state.quoteSeq) return;
    state.quote = res.compute;
    applyQuote();
  } catch (e) {
    if (seq !== state.quoteSeq) return;
    const body = $('#sum-body');
    if (body) body.innerHTML = `<div class="summary-body"><div class="sum-empty">${esc(e.message)}</div></div>`;
  }
}

function applyQuote() {
  const q = state.quote;
  const body = $('#sum-body');
  if (!q || !body) return;

  if (!q.items.length) {
    body.innerHTML = `<div class="summary-body"><div class="sum-empty">请添加明细行</div></div>`;
    return;
  }

  const itemLines = q.items.map((it) => {
    const specBits = [];
    if (it.h != null) specBits.push('高' + it.h);
    if (it.face_w != null) specBits.push('正面宽' + it.face_w);
    if (it.depth != null) specBits.push('深' + it.depth);
    if (it.r != null) specBits.push('R' + it.r);
    const specTxt = specBits.length ? ' · ' + specBits.join('*') : '';
    const sub = [it.tier_mode === 'meter'
      ? `高${it.h}mm × ${it.qty}件 = ${it.bill_qty}米 × ¥${fm(it.effective_rate)}/米`
      : `${it.qty}件 × ¥${fm(it.effective_rate)}/个`];
    if (it.geom && it.geom.blank) sub.push(`下料 ${it.geom.blank}`);
    const extra = [];
    if (it.reinforce_amount) extra.push(`加固 +¥${fm(it.reinforce_amount)}`);
    if (it.edge_amount) extra.push(`封边 +¥${fm(it.edge_amount)}`);
    return `<div class="sum-line"><div class="n"><b>${it.index}.</b>${esc(it.name)} <span style="color:var(--muted)">${esc(it.type)}${esc(specTxt)}</span><small>${esc(sub.join(' · '))}${extra.length ? '<br>' + esc(extra.join('　')) : ''}</small></div><div class="a">¥${fm(it.subtotal)}</div></div>`;
  }).join('');

  const extraLines = q.extras.map((ex) => `<div class="sum-line"><div class="n"><b>·</b>${esc(ex.label)} <small>${ex.qty} ${ex.unit} × ¥${fm(ex.unit_price)}</small></div><div class="a">¥${fm(ex.amount)}</div></div>`).join('');

  const flags = [
    ...q.errors.map((t) => `<div class="flag amber">${I.alert}<span>${esc(t)}</span></div>`),
    ...q.warnings.map((t) => `<div class="flag red">${I.alert}<span>${esc(t)}</span></div>`),
  ].join('');

  body.innerHTML = `
    <div class="summary-body">
      <div class="sum-lines">${itemLines}${extraLines}</div>
      <div class="sum-break">
        <div><span>圆弧 / 异形板基础（阶梯价）</span><span>¥${fm(q.totals.base)}</span></div>
        <div><span>工艺加价（加固 / 封边）</span><span>¥${fm(q.totals.surcharge)}</span></div>
        <div><span>整单费用（木架 / 开料）</span><span>¥${fm(q.totals.extras)}</span></div>
        <div><span>合计件数</span><span>${q.totals.pieces} 件 / ${q.totals.count} 行</span></div>
      </div>
    </div>
    <div class="sum-total"><span class="k">合计金额</span><span class="v"><small>¥</small>${fm(q.totals.total)}</span></div>
    ${flags ? `<div class="sum-flags">${flags}</div>` : ''}
    <div style="height:8px"></div>`;

  applyQuoteToItems();
}

function applyQuoteCards(selector, srcItems, q) {
  if (!q) return;
  $$(selector + ' .item-card').forEach((card) => {
    const idx = Number(card.dataset.idx);
    const cit = q.items[idx];
    const subEl = card.querySelector('[data-sub]');
    const warnEl = card.querySelector('.item-warn');
    card.classList.remove('err', 'warn');
    if (!cit) {
      if (subEl) subEl.textContent = '—';
      if (warnEl) warnEl.style.display = 'none';
      return;
    }
    if (subEl) subEl.textContent = `¥${fm(cit.subtotal)}`;
    const src = srcItems && srcItems[idx];
    const filled = src && ['h', 'face_w', 'depth', 'r'].some((k) => String(src[k] ?? '') !== '');
    if (filled && q.errors.some((e) => e.includes(`第 ${idx + 1} 行`))) card.classList.add('err');
    if (cit.warnings && cit.warnings.length) {
      card.classList.add('warn');
      if (warnEl) { warnEl.style.display = 'flex'; warnEl.innerHTML = `${I.alert}<span>${esc(cit.warnings.join('；'))}</span>`; }
    } else {
      if (warnEl) warnEl.style.display = 'none';
    }
  });
  $$(selector + ' .item-card').forEach((card) => {
    const idx = Number(card.dataset.idx);
    const cit = q.items[idx];
    if (!cit && q.errors.some((e) => e.includes(`第 ${idx + 1} 行`))) card.classList.add('err');
  });
}

function applyQuoteToItems() {
  applyQuoteCards('#items', state.draft && state.draft.items, state.quote);
}

async function saveOrder(withExcel) {
  if (!state.draft) return;
  const payload = buildPayload();
  if (!payload.customer) { toast('请填写客户名称', 'err'); $('#f-customer')?.focus(); return; }
  if (state.quote && state.quote.blocked) { toast(state.quote.warnings[0] || 'R 超限，停产不接单', 'err'); return; }
  if (state.quote && state.quote.errors.length) { toast(state.quote.errors[0], 'err'); return; }

  const btns = [$('#btn-save'), $('#btn-save-excel')].filter(Boolean);
  btns.forEach((b) => { b.disabled = true; });
  try {
    const res = state.editingId
      ? await api('PUT', `/api/orders/${state.editingId}`, payload)
      : await api('POST', '/api/orders', payload);
    const order = res.order;
    if (withExcel) {
      const ex = await api('POST', `/api/orders/${order.id}/excel`);
      toast(`订单 ${order.order_no} 已保存，生产单已生成：${ex.filename}`, 'ok');
    } else {
      toast(`订单 ${order.order_no} 已保存（${order.customer}，合计 ¥${fm(order.total)}）`, 'ok');
    }
    state.editingId = null;
    state.editingOrderNo = '';
    state.draft = freshDraft();
    state.quote = null;
    await loadBootstrap();
    renderNav();
    renderEntry();
  } catch (e) {
    toast(e.message || '保存失败', 'err');
  } finally {
    btns.forEach((b) => { b.disabled = false; });
  }
}

/* ============================================================
   2. 订单管理
   ============================================================ */
function renderOrders() {
  const f = state.ordersFilter;
  $('#view').innerHTML = `
    <div class="view-head">
      <div><h1>订单管理</h1><p>查看已接订单、生成或重新下载生产下单表</p></div>
      <div class="head-actions">
        <button class="btn" id="btn-new-order">${I.plus} 新建接单</button>
        <button class="btn" id="btn-open-dir">${I.folder} 输出文件夹设置</button>
      </div>
    </div>
    <div class="card">
      <div class="toolbar orders-toolbar">
        <input class="input" id="ord-q" placeholder="搜索编号 / 客户 / 终端 / 渠道" value="${esc(f.q)}">
        <select class="select" id="ord-status" style="width:112px">
          <option value="">全部状态</option>
          <option value="待下单" ${f.status === '待下单' ? 'selected' : ''}>待下单</option>
          <option value="已下单" ${f.status === '已下单' ? 'selected' : ''}>已下单</option>
        </select>
        <select class="select" id="ord-arrived" style="width:118px">
          <option value="">到厂：全部</option>
          <option value="1" ${f.arrived === '1' ? 'selected' : ''}>已到厂</option>
          <option value="0" ${f.arrived === '0' ? 'selected' : ''}>未到厂</option>
        </select>
        <select class="select" id="ord-month" style="width:126px">
          <option value="">全部月份</option>
          ${(state.orderMonths || []).map((m) => `<option value="${esc(m)}" ${f.month === m ? 'selected' : ''}>${esc(m)}</option>`).join('')}
        </select>
        <button class="btn" id="ord-refresh">${I.refresh} 刷新</button>
        <span class="spacer"></span>
        <span class="extra-note" id="ord-count"></span>
      </div>
      <div id="orders-body" class="tbl-wrap"><div class="empty-state">加载中…</div></div>
    </div>`;

  $('#btn-new-order').onclick = () => { state.editingId = null; state.draft = freshDraft(); go('entry'); };
  $('#btn-open-dir').onclick = openOutputDir;
  let t = null;
  $('#ord-q').addEventListener('input', (e) => { clearTimeout(t); t = setTimeout(() => { state.ordersFilter.q = e.target.value.trim(); loadOrders().then(renderOrdersTable); }, 220); });
  $('#ord-status').addEventListener('change', (e) => { state.ordersFilter.status = e.target.value; loadOrders().then(renderOrdersTable); });
  $('#ord-arrived').addEventListener('change', (e) => { state.ordersFilter.arrived = e.target.value; loadOrders().then(renderOrdersTable); });
  $('#ord-month').addEventListener('change', (e) => { state.ordersFilter.month = e.target.value; loadOrders().then(renderOrdersTable); });
  $('#ord-refresh').onclick = () => loadOrders().then(renderOrdersTable);

  const body = $('#orders-body');
  body.addEventListener('click', onOrdersClick);
  loadOrders().then(renderOrdersTable);
}

function syncOrderMonthOptions() {
  const sel = $('#ord-month');
  if (!sel) return;
  const cur = state.ordersFilter.month || '';
  sel.innerHTML = `<option value="">全部月份</option>` + (state.orderMonths || []).map((m) => `<option value="${esc(m)}">${esc(m)}</option>`).join('');
  sel.value = cur;
}

async function loadOrders() {
  const p = new URLSearchParams();
  if (state.ordersFilter.q) p.set('q', state.ordersFilter.q);
  if (state.ordersFilter.status) p.set('status', state.ordersFilter.status);
  if (state.ordersFilter.arrived) p.set('arrived', state.ordersFilter.arrived);
  if (state.ordersFilter.month) p.set('month', state.ordersFilter.month);
  const d = await api('GET', '/api/orders?' + p.toString());
  state.orders = d.orders || [];
  state.orderMonths = d.months || [];
  syncOrderMonthOptions();
}

function statusChip(status) {
  return status === '已下单' ? '<span class="chip chip-green">已下单</span>' : '<span class="chip chip-amber">待下单</span>';
}

function renderOrdersTable() {
  const body = $('#orders-body');
  if (!body) return;
  const rows = state.orders;
  const cnt = $('#ord-count');
  if (cnt) {
    const sumTotal = rows.reduce((s, o) => s + (Number(o.total) || 0), 0);
    const sumPaid = rows.reduce((s, o) => s + (Number(o.paid) || 0), 0);
    const sumUnpaid = rows.reduce((s, o) => s + (Number(o.unpaid) || 0), 0);
    cnt.innerHTML = `共 ${rows.length} 单 · 合计 ¥${fm(sumTotal)} · <b style="color:#148a66">已收 ¥${fm(sumPaid)}</b> · <b style="color:#c0392b">未收 ¥${fm(sumUnpaid)}</b>`;
  }
  if (!rows.length) {
    body.innerHTML = `<div class="empty-state">${I.doc}<div>暂无符合条件的订单</div></div>`;
    return;
  }
  body.innerHTML = `<table class="tbl orders-table">
    <thead><tr>
      <th>订单编号</th><th>下单日期</th><th>客户</th><th>终端</th><th>渠道</th>
      <th class="num">件数</th><th class="num">金额(元)</th><th class="num">收款(元)</th><th>到厂日期</th><th>状态</th><th style="text-align:right">操作</th>
    </tr></thead>
    <tbody>${rows.map((o) => {
      const paid = Number(o.paid) || 0;
      const unpaid = Number(o.unpaid) || 0;
      const payCls = paid <= 0 ? 'none' : (unpaid > 0.009 ? 'part' : 'done');
      const payTxt = paid <= 0 ? `未收 ¥${fm(o.total)}` : (unpaid > 0.009 ? `未收 ¥${fm(unpaid)}` : '已结清');
      return `
      <tr>
        <td class="mono strong">${esc(o.order_no)}</td>
        <td>${esc(o.order_date)}</td>
        <td class="strong">${esc(o.customer)}</td>
        <td>${esc(o.terminal || '—')}</td>
        <td>${esc(o.channel)}</td>
        <td class="num">${o.pricing.totals.pieces}</td>
        <td class="num money">${fm(o.total)}</td>
        <td class="num pay-cell">
          <input class="input sm track-paid" type="number" min="0" step="any" value="${paid > 0 ? esc(paid) : ''}" placeholder="0" data-id="${o.id}" aria-label="收款金额">
          <div class="pay-sub ${payCls}">${payTxt}</div>
        </td>
        <td class="arrive-cell">
          <input class="input sm track-arrival" type="date" value="${esc(o.arrival_date || '')}" data-id="${o.id}" aria-label="到厂日期">
          <div class="arrive-sub ${o.arrived ? 'yes' : ''}">${o.arrived ? '已到厂' : '未到厂'}</div>
        </td>
        <td>${statusChip(o.status)}</td>
        <td class="actions">
          <button class="link-btn" data-act="view" data-id="${o.id}">查看</button>
          <button class="link-btn" data-act="edit" data-id="${o.id}">编辑</button>
          ${o.has_file
            ? `<a class="link-btn" href="/api/orders/${o.id}/download" style="text-decoration:none">下载Excel</a>`
            : `<button class="link-btn" data-act="excel" data-id="${o.id}">生成Excel</button>`}
          <button class="link-btn danger" data-act="del" data-id="${o.id}">删除</button>
        </td>
      </tr>`;
    }).join('')}
    </tbody></table>`;

  const patchOrder = (order) => {
    const i = state.orders.findIndex((x) => x.id === order.id);
    if (i >= 0) state.orders[i] = order;
  };
  body.querySelectorAll('.track-paid').forEach((inp) => {
    let last = inp.value;
    inp.addEventListener('change', async () => {
      if (inp.value === last) return;
      const raw = inp.value.trim();
      const val = raw === '' ? 0 : Number(raw);
      if (!Number.isFinite(val) || val < 0) { toast('收款金额需为不小于 0 的数字', 'err'); inp.value = last; return; }
      try {
        const res = await api('PUT', `/api/orders/${inp.dataset.id}/track`, { paid: val });
        patchOrder(res.order);
        toast(`${res.order.order_no} 收款已登记：¥${fm(res.order.paid)}${res.order.unpaid > 0.009 ? `（未收 ¥${fm(res.order.unpaid)}）` : '（已结清）'}`);
        renderOrdersTable();
      } catch (e) { toast(e.message || '保存失败', 'err'); inp.value = last; }
    });
    inp.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); inp.blur(); } });
  });
  body.querySelectorAll('.track-arrival').forEach((inp) => {
    let last = inp.value;
    inp.addEventListener('change', async () => {
      if (inp.value === last) return;
      try {
        const res = await api('PUT', `/api/orders/${inp.dataset.id}/track`, { arrival_date: inp.value });
        patchOrder(res.order);
        toast(res.order.arrived ? `${res.order.order_no} 到厂日期：${res.order.arrival_date}` : `${res.order.order_no} 已改为未到厂`);
        renderOrdersTable();
      } catch (e) { toast(e.message || '保存失败', 'err'); inp.value = last; }
    });
  });
}

async function onOrdersClick(e) {
  const btn = e.target.closest('[data-act]');
  if (!btn) { return; }
  const id = Number(btn.dataset.id);
  const act = btn.dataset.act;
  const order = state.orders.find((o) => o.id === id);
  if (!order) return;

  if (act === 'view') { openOrderDetail(id); }
  else if (act === 'edit') { startEditOrder(order); }
  else if (act === 'excel') {
    btn.disabled = true;
    try {
      const res = await api('POST', `/api/orders/${id}/excel`);
      toast(`生产单已生成：${res.filename}`, 'ok');
      await loadOrders(); renderOrdersTable();
      await loadBootstrap(); state.orders = state.orders; renderNav();
    } catch (err) { toast(err.message || '生成失败', 'err'); btn.disabled = false; }
  } else if (act === 'del') {
    confirmDialog('删除订单', `确定删除订单 <b>${esc(order.order_no)}</b>（${esc(order.customer)} / ${esc(order.terminal || '未填终端')}，合计 ¥${fm(order.total)}）吗？<br><span style="color:var(--muted);font-size:12.5px">已生成的 Excel 文件也会一并删除，此操作不可恢复。</span>`, async () => {
      try {
        await api('DELETE', `/api/orders/${id}`);
        toast(`订单 ${order.order_no} 已删除`);
        await loadOrders(); renderOrdersTable();
        await loadBootstrap(); renderNav();
      } catch (err) { toast(err.message || '删除失败', 'err'); }
    });
  }
}

function startEditOrder(order) {
  const p = order.items || {};
  const items = (p.items || []).map((it) => ({
    name: it.name || '圆弧板', type: it.type || '圆弧板', color: it.color ?? '0',
    h: it.h ?? '', face_w: it.face_w ?? '', depth: it.depth ?? '', r: it.r ?? '',
    qty: it.qty ?? 1, unit_price: it.unit_price ?? '', edge_price: it.edge_price ?? '',
    double_r: !!it.double_r, flush: !!it.flush, edge_band: !!it.edge_band, reinforce: !!it.reinforce,
  }));
  if (!items.length) items.push(newItem());
  state.draft = {
    order_date: order.order_date, customer: order.customer || '', customer_id: order.customer_id || null,
    terminal: order.terminal || '', channel: order.channel || '国内', remark: p.remark || '',
    items,
    extras: { crate: (p.extras && p.extras.crate) || 0, cutting: (p.extras && p.extras.cutting) || 0 },
  };
  state.editingId = order.id;
  state.editingOrderNo = order.order_no;
  state.quote = null;
  closeModal();
  go('entry');
}

function breakdownTableHTML(pricing) {
  const rows = [];
  pricing.items.forEach((it) => {
    it.lines.forEach((line, li) => {
      rows.push(`<tr>
        <td>${li === 0 ? `<b>${esc(it.grade_name || line.label)}</b> <span class="tag">${esc(it.type)}</span>${it.geom && it.geom.blank ? `<span class="tag tag-arc">下料 ${esc(it.geom.blank)}</span>` : ''}` : esc(line.label)}${line.note ? `<span class="tag">${esc(line.note)}</span>` : ''}<br><span style="color:var(--muted);font-size:11.5px">${esc(line.spec || '')}</span></td>
        <td class="r">${line.qty} ${esc(line.unit)}</td>
        <td class="r">${fm(line.unit_price)}</td>
        <td class="r">${fm(line.amount)}</td>
      </tr>`);
    });
  });
  pricing.extras.forEach((ex) => {
    rows.push(`<tr><td>${esc(ex.label)} <span class="tag">整单</span></td><td class="r">${ex.qty} ${esc(ex.unit)}</td><td class="r">${fm(ex.unit_price)}</td><td class="r">${fm(ex.amount)}</td></tr>`);
  });
  return `<table class="break-table">
    <thead><tr><th>项目 / 规格</th><th class="r">计价数量</th><th class="r">单价(元)</th><th class="r">金额(元)</th></tr></thead>
    <tbody>${rows.join('')}
      <tr class="total"><td>合计（按原表口径四舍五入取整）<span style="display:block;font-weight:400;color:var(--muted);font-size:11px;margin-top:2px">阶梯基础 ¥${fm(pricing.totals.base)} · 工艺加价 ¥${fm(pricing.totals.surcharge)} · 整单 ¥${fm(pricing.totals.extras)}${pricing.totals.raw_total != null ? ` · 未取整 ¥${fm(pricing.totals.raw_total)}` : ''}</span></td><td class="r"></td><td class="r"></td><td class="r">¥${fm(pricing.totals.total)}</td></tr>
    </tbody></table>`;
}

async function openOrderDetail(id) {
  let order;
  try { order = (await api('GET', `/api/orders/${id}`)).order; }
  catch (e) { toast(e.message, 'err'); return; }
  const p = order.pricing;
  const body = `
    <div class="detail-grid">
      <div class="di"><div class="k">订单编号</div><div class="v">${esc(order.order_no)}</div></div>
      <div class="di"><div class="k">下单日期</div><div class="v">${esc(order.order_date)}</div></div>
      <div class="di"><div class="k">状态</div><div class="v">${statusChip(order.status)}</div></div>
      <div class="di"><div class="k">客户</div><div class="v">${esc(order.customer)}</div></div>
      <div class="di"><div class="k">终端</div><div class="v">${esc(order.terminal || '未填')}</div></div>
      <div class="di"><div class="k">渠道</div><div class="v">${esc(order.channel)}</div></div>
      <div class="di"><div class="k">收款金额</div><div class="v" style="color:${order.paid > 0 ? '#148a66' : '#7c8ea2'}">¥${fm(order.paid)} <span style="font-weight:400;font-size:11.5px;color:var(--muted)">${order.unpaid > 0.009 ? `未收 ¥${fm(order.unpaid)}` : '已结清'}</span></div></div>
      <div class="di"><div class="k">到厂日期</div><div class="v">${order.arrival_date ? esc(order.arrival_date) : '未到厂'}</div></div>
    </div>
    ${order.remark ? `<div class="file-bar none" style="margin:0 0 12px">客户备注：${esc(order.remark)}</div>` : ''}
    ${breakdownTableHTML(p)}
    ${order.has_file
      ? `<div class="file-bar">${I.xlsx}<span>生产单已生成：${esc(order.file_path)}</span></div>`
      : `<div class="file-bar none">${I.doc}<span>尚未生成 Excel 生产单</span></div>`}
  `;
  const foot = `
    <button class="btn btn-danger" id="md-del">${I.trash} 删除</button>
    <span style="flex:1"></span>
    <button class="btn" id="md-edit">${I.edit} 编辑</button>
    ${order.has_file ? `<a class="btn" href="/api/orders/${order.id}/download">${I.download} 下载 Excel</a>` : ''}
    <button class="btn btn-dark" id="md-excel">${I.xlsx} ${order.has_file ? '重新生成 Excel' : '生成 Excel 生产单'}</button>`;
  openModal({ title: `订单详情 · ${order.order_no}`, body, foot, wide: true });

  $('#md-edit').onclick = () => startEditOrder(order);
  $('#md-del').onclick = () => {
    closeModal();
    confirmDialog('删除订单', `确定删除订单 <b>${esc(order.order_no)}</b>（${esc(order.customer)} / ${esc(order.terminal || '未填终端')}，合计 ¥${fm(order.total)}）吗？<br><span style="color:var(--muted);font-size:12.5px">已生成的 Excel 文件也会一并删除，此操作不可恢复。</span>`, async () => {
      try {
        await api('DELETE', `/api/orders/${order.id}`);
        toast(`订单 ${order.order_no} 已删除`);
        await loadBootstrap(); renderNav();
        if (state.view === 'orders') { await loadOrders(); renderOrdersTable(); }
      } catch (err) { toast(err.message || '删除失败', 'err'); }
    });
  };
  $('#md-excel').onclick = async () => {
    const b = $('#md-excel'); b.disabled = true;
    try {
      const res = await api('POST', `/api/orders/${order.id}/excel`);
      toast(`生产单已生成：${res.filename}`, 'ok');
      await loadBootstrap(); renderNav();
      openOrderDetail(order.id);
      if (state.view === 'orders') { await loadOrders(); renderOrdersTable(); }
    } catch (err) { toast(err.message || '生成失败', 'err'); b.disabled = false; }
  };
}

/* ============================================================
   3. 核价器
   ============================================================ */
function freshQv() {
  return {
    customer: '', customer_id: null,
    items: [newItem()],
    extras: { crate: 0, cutting: 0 },
  };
}

function renderQuoteView() {
  if (!state.qv || !Array.isArray(state.qv.items)) state.qv = freshQv();
  const qv = state.qv;
  const s = state.settings;
  $('#view').innerHTML = `
    <div class="view-head">
      <div><h1>核价器</h1><p>多件批量快速核价（与接单台同一套算法），自动算下料并生成微信报价话术（不保存订单）</p></div>
      <div class="head-actions">
        <button class="btn" id="qv-reset">${I.refresh} 重置</button>
        <button class="btn btn-primary" id="qv-to-entry">${I.arrow} 全部带入接单台</button>
      </div>
    </div>
    <div class="quote-grid">
      <section class="card">
        <div class="card-title"><h2>核价参数</h2><span class="sub">按 R 档 + 高度档自动套阶梯价 · 支持多行多件</span></div>
        <div class="card-pad" style="padding-bottom:6px">
          <div class="field ac-field">
            <label>客户</label>
            <div class="ac-box">
              <input class="input" id="qv-customer" value="${esc(qv.customer)}" placeholder="输入客户名自动识别，如 金比居" autocomplete="off">
              <div class="ac-panel hidden" id="qv-customer-ac"></div>
            </div>
            <div class="cust-tip" id="qv-cust-tip"></div>
          </div>
        </div>
        <div class="card-title" style="border-top:1px solid var(--line-soft)"><h2>圆弧 / 异形明细</h2><span class="sub">每行一条规格，可添加多行一起核价</span></div>
        <div class="smart-box qv-smart-box">
          <div class="smart-head"><span class="smart-badge">AI 自动分析</span><span class="smart-title">直接打字或粘贴规格，自动拆成明细行</span></div>
          <div class="smart-input-row">
            <textarea id="qv-smart-text" class="input smart-textarea" rows="2" placeholder="输入或粘贴，例如：2000*80*600*R50=2（每行一条，=2 表示数量 2 件）"></textarea>
            <div class="smart-actions">
              <button class="btn btn-primary" id="qv-smart-parse">${I.arrow} AI 识别并添加</button>
              <button class="btn" id="qv-smart-upload">${I.folder} 上传图纸 / 表格</button>
              <input type="file" id="qv-smart-file" accept="image/*,.xlsx,.xlsm,.csv,.txt" hidden>
            </div>
          </div>
          <div class="smart-preview" id="qv-smart-preview"></div>
          <div class="smart-hint">边打字边自动分析：支持 <code>2000*80*600*R50</code>、<code>双R50</code>、数量写 <code>=2</code> / <code>x2</code> / <code>2件</code>、每行多条；上传或粘贴图纸截图后<strong>不会自动识别</strong>，确认后点「开始识别图片」手动识别（<strong>大模型按任意表头智能分析</strong>，失败自动切本地规则）；也支持 .xlsx / .csv / .txt；按 Enter 快速识别（Shift+Enter 换行）</div>
        </div>
        <div id="qv-items"></div>
        <div class="items-add-row">
          <button class="btn btn-primary" id="qv-add-item">${I.plus} 添加一行明细</button>
          <span class="extra-note">规格按 高度*正面宽*深*R 录入；加固、封边单独成行计价</span>
        </div>
        <div class="card-title" style="border-top:1px solid var(--line-soft);border-bottom:0"><h2>整单费用（可选）</h2><span class="sub">按整单收取，单独成行</span></div>
        <div class="extra-box">
          <label class="tog ${qv.extras.crate > 0 ? 'on' : ''}" id="qv-crate-lbl"><input type="checkbox" id="qv-crate" ${qv.extras.crate > 0 ? 'checked' : ''}><span class="tick"></span>木架 <small>¥${s.crate_fee}/个</small></label>
          <span class="extra-item">数量 <input class="input sm num" id="qv-crate-qty" type="number" min="1" step="1" value="${qv.extras.crate > 0 ? qv.extras.crate : 1}" ${qv.extras.crate > 0 ? '' : 'disabled'}></span>
          <span style="width:1px;height:20px;background:var(--line)"></span>
          <label class="tog ${qv.extras.cutting > 0 ? 'on' : ''}" id="qv-cutting-lbl"><input type="checkbox" id="qv-cutting" ${qv.extras.cutting > 0 ? 'checked' : ''}><span class="tick"></span>开料 <small>¥${s.cutting_fee}/次</small></label>
          <span class="extra-item">次数 <input class="input sm num" id="qv-cutting-qty" type="number" min="1" step="1" value="${qv.extras.cutting > 0 ? qv.extras.cutting : 1}" ${qv.extras.cutting > 0 ? '' : 'disabled'}></span>
        </div>
      </section>

      <section class="card">
        <div class="card-title"><h2>核价结果</h2><span class="sub">与生产单同口径 · 多件合并明细</span></div>
        <div id="qv-result"><div class="card-pad"><div class="sum-empty">正在核价…</div></div></div>
        <div class="quote-actions">
          <button class="btn btn-primary" id="qv-copy">${I.copy} 复制微信报价话术</button>
          <button class="btn" id="qv-reset2">重置</button>
        </div>
      </section>
    </div>`;

  const updQvCust = () => {
    const c = findCustomer(state.qv.customer);
    state.qv.customer_id = c ? c.id : null;
    const tip = $('#qv-cust-tip');
    if (tip) tip.innerHTML = c
      ? `已匹配档案：${customerPriceLabel(c)} · ${esc(c.channel)}`
      : (state.qv.customer.trim() ? '未建档客户，按全局默认阶梯表计算' : '未选客户，按全局默认阶梯表核算');
  };
  const custInput = $('#qv-customer');
  custInput.addEventListener('input', () => { state.qv.customer = custInput.value; updQvCust(); scheduleQv(); });
  custInput.addEventListener('change', () => { state.qv.customer = custInput.value; updQvCust(); scheduleQv(); });
  setupCustomerAC(custInput, $('#qv-customer-ac'));

  const bindExtraQv = (key, chkId, qtyId, lblId) => {
    const chk = $(chkId), qty = $(qtyId), lbl = $(lblId);
    const sync = () => {
      const on = chk.checked;
      lbl.classList.toggle('on', on);
      qty.disabled = !on;
      if (on) {
        const q = Math.max(1, parseInt(qty.value, 10) || 1);
        qty.value = q;
        state.qv.extras[key] = q;
      } else {
        state.qv.extras[key] = 0;
      }
      scheduleQv();
    };
    chk.addEventListener('change', sync);
    qty.addEventListener('input', () => { if (chk.checked) { state.qv.extras[key] = Math.max(1, parseInt(qty.value, 10) || 1); scheduleQv(); } });
  };
  bindExtraQv('crate', '#qv-crate', '#qv-crate-qty', '#qv-crate-lbl');
  bindExtraQv('cutting', '#qv-cutting', '#qv-cutting-qty', '#qv-cutting-lbl');

  const resetQv = () => { state.qv = freshQv(); state.qvResult = null; renderQuoteView(); };
  $('#qv-reset').onclick = resetQv;
  $('#qv-reset2').onclick = resetQv;
  $('#qv-add-item').onclick = () => {
    state.qv.items.push(newItem());
    renderQvItems();
    scheduleQv();
  };
  $('#qv-to-entry').onclick = () => {
    const qv = state.qv;
    const c = findCustomer(qv.customer);
    state.draft = {
      order_date: todayStr(), customer: qv.customer, customer_id: qv.customer_id, terminal: '',
      channel: (c || {}).channel || '国内', remark: '',
      items: (qv.items || []).map((it) => ({
        name: it.name, type: it.type, color: it.color ?? '0', h: it.h, face_w: it.face_w, depth: it.depth,
        r: it.r, qty: it.qty, unit_price: it.unit_price, edge_price: it.edge_price,
        double_r: !!it.double_r, flush: !!it.flush, edge_band: !!it.edge_band, reinforce: !!it.reinforce,
      })),
      extras: { crate: qv.extras.crate || 0, cutting: qv.extras.cutting || 0 },
    };
    if (!state.draft.items.length) state.draft.items.push(newItem());
    state.editingId = null;
    state.editingOrderNo = '';
    state.quote = null;
    go('entry');
  };
  $('#qv-copy').onclick = copyQuoteText;

  setupSmartBox({
    text: '#qv-smart-text', parse: '#qv-smart-parse', upload: '#qv-smart-upload',
    file: '#qv-smart-file', preview: '#qv-smart-preview',
  }, mergeParsedToQv);

  updQvCust();
  renderQvItems();
  refreshQvNow();
}

function renderQvItems() {
  const wrap = $('#qv-items');
  if (!wrap || !state.qv) return;
  wrap.innerHTML = state.qv.items.map((it, i) => entryItemHTML(it, i)).join('');
  if (state.qvResult) applyQvToItems();
}

function applyQvToItems() {
  applyQuoteCards('#qv-items', state.qv && state.qv.items, state.qvResult);
}

function onQvItemsInput(e) {
  const card = e.target.closest('.item-card');
  if (!card || !state.qv) return;
  const f = e.target.dataset.f;
  if (!f) return;
  const idx = Number(card.dataset.idx);
  const it = state.qv.items[idx];
  if (!it) return;
  if (e.target.type === 'checkbox') {
    it[f] = e.target.checked;
    e.target.closest('.tog')?.classList.toggle('on', e.target.checked);
    scheduleQv();
    return;
  }
  it[f] = e.target.value;
  scheduleQv();
}

function onQvItemsClick(e) {
  const btn = e.target.closest('[data-act]');
  if (!btn || !state.qv) return;
  const card = btn.closest('.item-card');
  if (!card) return;
  const idx = Number(card.dataset.idx);
  if (btn.dataset.act === 'del-item') {
    if (state.qv.items.length <= 1) {
      state.qv.items[0] = newItem();
      renderQvItems();
    } else {
      state.qv.items.splice(idx, 1);
      renderQvItems();
    }
    scheduleQv();
  }
}

function scheduleQv() {
  clearTimeout(state.qvTimer);
  state.qvTimer = setTimeout(refreshQvNow, 180);
}

function qvPayload() {
  const q = state.qv;
  return {
    customer: (q.customer || '').trim(), customer_id: q.customer_id,
    items: (q.items || []).map((it) => ({
      name: it.name, type: it.type, color: it.color ?? '0', h: it.h, face_w: it.face_w, depth: it.depth, r: it.r,
      qty: it.qty,
      unit_price: it.unit_price, edge_price: it.edge_price, double_r: !!it.double_r, flush: !!it.flush, edge_band: !!it.edge_band, reinforce: !!it.reinforce,
    })),
    extras: { crate: (q.extras && q.extras.crate) || 0, cutting: (q.extras && q.extras.cutting) || 0 },
  };
}

async function refreshQvNow() {
  if (state.view !== 'quote' || !state.qv) return;
  const seq = ++state.qvSeq;
  try {
    const res = await api('POST', '/api/quote', qvPayload());
    if (seq !== state.qvSeq) return;
    state.qvResult = res.compute;
    renderQvResult();
    applyQvToItems();
  } catch (e) {
    const el = $('#qv-result');
    if (el) el.innerHTML = `<div class="card-pad"><div class="sum-empty">${esc(e.message)}</div></div>`;
  }
}

function renderQvResult() {
  const el = $('#qv-result');
  const q = state.qvResult;
  if (!el || !q) return;
  const flags = [
    ...q.errors.map((t) => `<div class="flag amber">${I.alert}<span>${esc(t)}</span></div>`),
    ...q.warnings.map((t) => `<div class="flag red">${I.alert}<span>${esc(t)}</span></div>`),
  ].join('');
  el.innerHTML = `<div style="padding:6px 18px 18px">
    ${breakdownTableHTML(q)}
    ${flags ? `<div style="margin-top:12px;display:flex;flex-direction:column;gap:6px">${flags}</div>` : ''}
    ${q.blocked ? `<div class="flag red" style="margin-top:10px">${I.alert}<span>该规格 R ≥ ${state.settings.max_r}，按规则停产不接单，无法带入保存</span></div>` : ''}
  </div>`;
}

function quoteText() {
  const qv = state.qv, q = state.qvResult;
  if (!qv || !q) return '';
  const lines = [];
  lines.push('【匠艺诗 · 圆弧/异形板报价】');
  if ((qv.customer || '').trim()) lines.push(`客户：${qv.customer.trim()}`);
  q.items.forEach((it) => {
    const flags = [];
    if (it.double_r) flags.push('双R');
    if (it.flush) flags.push('齐边');
    const dims = [it.h, it.face_w, it.depth].filter((x) => x != null).join('*');
    const specTxt = it.spec_sheet || [dims, it.r != null ? 'R' + it.r : ''].filter(Boolean).join('*');
    lines.push(`${it.index}. ${it.grade_name || it.name}（${specTxt}）×${it.qty}件${flags.length ? ' · ' + flags.join('/') : ''}`);
    if (it.geom && it.geom.blank) lines.push(`   下料尺寸：${it.geom.blank} mm（展开长 ${it.geom.dev_mm}mm）`);
    it.lines.forEach((ln) => {
      lines.push(`   ${ln.label}：${ln.qty}${ln.unit} × ¥${fm(ln.unit_price)} = ¥${fm(ln.amount)}`);
    });
  });
  q.extras.forEach((ex) => lines.push(`${ex.label}：${ex.qty}${ex.unit} × ¥${fm(ex.unit_price)} = ¥${fm(ex.amount)}`));
  lines.push(`合计：¥${fm(q.totals.total)}`);
  lines.push('备注：' + (state.settings.sheet_remark || ''));
  return lines.join('\n');
}

async function copyQuoteText() {
  const text = quoteText();
  if (!text) { toast('暂无报价结果', 'err'); return; }
  try {
    await navigator.clipboard.writeText(text);
    toast('报价话术已复制，可直接粘贴到微信');
  } catch (e) {
    const ta = document.createElement('textarea');
    ta.value = text; ta.style.position = 'fixed'; ta.style.opacity = '0';
    document.body.appendChild(ta); ta.select();
    try { document.execCommand('copy'); toast('报价话术已复制'); } catch (e2) { toast('复制失败，请手动选择复制', 'err'); }
    ta.remove();
  }
}

/* ============================================================
   4. 客户定价（按客户覆盖阶梯单价）
   ============================================================ */
function parseOverrides(c) {
  if (!c) return {};
  let o = c.tiers_overrides;
  const pid = Number(c.profile_id) || 0;
  if (pid) {
    const p = profileById(pid);
    o = p ? p.overrides : {};
  }
  if (!o) return {};
  if (typeof o === 'string') { try { o = JSON.parse(o); } catch (e) { return {}; } }
  if (!o || typeof o !== 'object' || Array.isArray(o)) return {};
  const out = {};
  Object.keys(o).forEach((k) => { const v = Number(o[k]); if (v > 0) out[k] = v; });
  return out;
}
function tierKeyJS(t) {
  const h = (t.h_max === null || t.h_max === undefined || t.h_max === '') ? 'meter' : String(Number(t.h_max));
  return `${Number(t.r_min)}-${Number(t.r_max)}|${h}`;
}
function heightColLabel(hmax) {
  if (hmax == null) return '>1m';
  if (Number(hmax) === 1000) return '≤1m';
  return '≤' + Number(hmax) + 'mm';
}

function renderCustomersView() {
  const list = state.customers || [];
  const profiles = state.profiles || [];
  if (!list.length) {
    $('#view').innerHTML = `
      <div class="view-head">
        <div><h1>客户与价格方案</h1><p>只需维护几套价格方案：同价客户归到同一方案，改一次全部同步</p></div>
        <div class="head-actions"><button class="btn btn-primary" id="cust-add">${I.plus} 新增客户</button></div>
      </div>
      <div class="card"><div class="empty-state">${I.customers}<div>暂无客户档案，点击右上角「新增客户」</div></div></div>`;
    $('#cust-add').onclick = () => openCustomerModal(null);
    return;
  }
  if (typeof state.custProfileId !== 'number') state.custProfileId = 0;
  if (state.custProfileId && !profiles.some((p) => p.id === state.custProfileId)) state.custProfileId = 0;
  const sel = state.custProfileId;
  const selProfile = profiles.find((p) => p.id === sel) || null;
  const countOf = (pid) => list.filter((c) => (Number(c.profile_id) || 0) === pid).length;

  const tabs = [`<button class="scheme-tab ${sel === 0 ? 'active' : ''}" data-pid="0">
      <span class="scheme-name">默认价</span><span class="scheme-meta">${countOf(0)} 家 · 标准阶梯价</span>
    </button>`]
    .concat(profiles.map((p) => {
      const n = Object.keys(p.overrides || {}).length;
      return `<button class="scheme-tab ${sel === p.id ? 'active' : ''}" data-pid="${p.id}">
        <span class="scheme-name">${esc(p.name)}</span><span class="scheme-meta">${countOf(p.id)} 家${n ? ' · ' + n + ' 档不同价' : ' · 同默认价'}</span>
      </button>`;
    })).join('');

  $('#view').innerHTML = `
    <div class="view-head">
      <div><h1>客户与价格方案</h1><p>同价客户归入同一「价格方案」（如 金比居、美饰家 → 青白江价），编辑一次同方案客户全部生效；其他客户用「默认价」。接单台、核价器输入客户名会自动识别并套用对应方案</p></div>
      <div class="head-actions">
        <button class="btn" id="cust-add">${I.plus} 新增客户</button>
        <button class="btn btn-primary" id="scheme-add">${I.plus} 新建价格方案</button>
      </div>
    </div>

    <section class="card scheme-card">
      <div class="scheme-bar">
        <div class="scheme-tabs" id="scheme-tabs">${tabs}</div>
        <div class="scheme-tools">
          ${sel ? `<span class="chip chip-amber">正在编辑方案「${esc(selProfile.name)}」</span>
            <button class="btn btn-sm" id="scheme-rename">${I.edit} 重命名</button>
            <button class="btn btn-sm btn-danger" id="scheme-del">${I.trash} 删除方案</button>`
            : `<span class="chip chip-blue">正在编辑全局默认阶梯价</span>`}
        </div>
      </div>
      <div id="scheme-editor"></div>
    </section>

    <section class="card cust-table-card">
      <div class="card-title">
        <div><h2>客户列表</h2><span class="sub">共 ${list.length} 位 · 可直接在表格里切换每位客户所属的价格方案</span></div>
        <div class="cust-search-wrap"><span>${I.search}</span><input class="input" id="cust-search" placeholder="搜索客户 / 渠道 / 方案" value="${esc(state.custSearch || '')}" autocomplete="off"></div>
      </div>
      <div id="cust-table-wrap"></div>
    </section>`;

  // 方案切换 / 新建
  $('#scheme-tabs').addEventListener('click', (e) => {
    const b = e.target.closest('.scheme-tab');
    if (!b) return;
    state.custProfileId = Number(b.dataset.pid);
    renderCustomersView();
  });
  $('#scheme-add').onclick = () => openSchemeModal(null);
  if (selProfile) {
    $('#scheme-rename').onclick = () => openSchemeModal(selProfile);
    $('#scheme-del').onclick = () => deleteSchemeFlow(selProfile);
  }
  $('#cust-add').onclick = () => openCustomerModal(null);
  const search = $('#cust-search');
  search.addEventListener('input', () => { state.custSearch = search.value; renderCustomerTable(); });
  renderSchemeEditor();
  renderCustomerTable();
}

function openSchemeModal(p) {
  const isEdit = !!p;
  const profiles = state.profiles || [];
  const opts = [`<option value="0">默认价（当前全局阶梯表）</option>`]
    .concat(profiles.map((x) => `<option value="${x.id}">${esc(x.name)}（复制它的价格）</option>`)).join('');
  openModal({
    title: isEdit ? `重命名 / 备注 · ${p.name}` : '新建价格方案',
    body: `
      <div class="form-grid g2">
        <div class="field"><label>方案名称 <span class="req">*</span></label><input class="input" id="sm-name" value="${esc(isEdit ? p.name : '')}" placeholder="如：青白江价 / 派莱格价"></div>
        ${isEdit ? '' : `<div class="field"><label>复制价格来自</label><select class="select" id="sm-copy">${opts}</select></div>`}
        <div class="field" style="grid-column:1/-1"><label>备注</label><input class="input" id="sm-note" value="${esc(isEdit ? (p.note || '') : '')}" placeholder="适用哪些客户、结算方式等"></div>
      </div>
      <div class="hint" style="margin-top:10px;color:var(--muted);font-size:12px">新建后请把同价客户分配到该方案；未单独修改的档位会自动跟随全局默认阶梯价。</div>`,
    foot: `<button class="btn" data-close="1">取消</button><button class="btn btn-primary" id="sm-save">${isEdit ? '保存' : '创建方案'}</button>`,
  });
  $('#sm-save').onclick = async () => {
    const body = { name: $('#sm-name').value.trim(), note: $('#sm-note').value.trim() };
    if (!body.name) { toast('请填写方案名称', 'err'); return; }
    $('#sm-save').disabled = true;
    try {
      if (isEdit) {
        await api('PUT', `/api/profiles/${p.id}`, body);
        toast(`方案「${body.name}」已更新`);
      } else {
        const copy = Number($('#sm-copy').value) || 0;
        body.copy_from = copy;
        const res = await api('POST', '/api/profiles', body);
        state.custProfileId = res.profile.id;
        toast(`已创建方案「${body.name}」，接着把同价客户分配进来`);
      }
      closeModal();
      await loadBootstrap(); renderCustomersView();
    } catch (e) { toast(e.message || '保存失败', 'err'); const b = $('#sm-save'); if (b) b.disabled = false; }
  };
}

function deleteSchemeFlow(p) {
  const cnt = (state.customers || []).filter((c) => Number(c.profile_id) === p.id).length;
  confirmDialog('删除价格方案', `确定删除方案 <b>${esc(p.name)}</b> 吗？<br><span style="color:var(--muted);font-size:12.5px">${cnt ? `方案内 <b>${cnt} 位客户</b>将改为按「默认价」计算；` : ''}此操作不可恢复。</span>`, async () => {
    try {
      await api('DELETE', `/api/profiles/${p.id}`);
      toast(`方案「${p.name}」已删除`);
      state.custProfileId = 0;
      await loadBootstrap(); renderCustomersView();
    } catch (err) { toast(err.message || '删除失败', 'err'); }
  });
}

function renderSchemeEditor() {
  const wrap = $('#scheme-editor');
  if (!wrap) return;
  const globalTiers = state.settings.quote_tiers || [];
  const sel = state.custProfileId || 0;
  const p = sel ? (state.profiles || []).find((x) => x.id === sel) : null;
  const overrides = p ? (p.overrides || {}) : {};

  const rowMap = new Map();
  const cols = [];
  globalTiers.forEach((t) => {
    const rk = `${Number(t.r_min)}-${Number(t.r_max)}`;
    if (!rowMap.has(rk)) rowMap.set(rk, { rk, r_min: Number(t.r_min), r_max: Number(t.r_max), cells: {} });
    rowMap.get(rk).cells[tierKeyJS(t)] = t;
    const hk = (t.h_max == null) ? 'meter' : String(Number(t.h_max));
    if (!cols.some((x) => x.key === hk)) cols.push({ key: hk, h_max: t.h_max });
  });
  const rows = Array.from(rowMap.values()).sort((a, b) => a.r_min - b.r_min);
  cols.sort((a, b) => (a.h_max == null ? 1e12 : Number(a.h_max)) - (b.h_max == null ? 1e12 : Number(b.h_max)));
  const nOv = Object.keys(overrides).length;
  const countUse = sel ? (state.customers || []).filter((c) => Number(c.profile_id) === sel).length : (state.customers || []).filter((c) => !Number(c.profile_id)).length;

  wrap.innerHTML = `
    <div class="scheme-editor-head">
      <div>
        <h3>${sel ? esc(p.name) : '默认价（全局默认阶梯表）'}</h3>
        <div class="scheme-sub">${sel
          ? `适用于 ${countUse} 位客户 · ${p.note ? esc(p.note) + ' · ' : ''}改过的格子标黄，只保存与全局默认不同的档位`
          : `适用于 ${countUse} 位客户 · 这里是所有方案的基础价，修改后未覆盖的档位会跟随变化`}</div>
      </div>
      <div class="scheme-stats" id="scheme-ovr-count">${sel ? (nOv ? `已改 ${nOv} 档` : '当前与默认价一致') : '全局默认阶梯价'}</div>
    </div>
    <div class="tbl-wrap">
      <table class="price-matrix">
        <thead><tr>
          <th class="pm-th-r">R 档</th>
          ${cols.map((col) => `<th>${heightColLabel(col.h_max)}<small>${col.h_max == null ? '按高度米数 · 元/米' : '元/个'}</small></th>`).join('')}
        </tr></thead>
        <tbody>
          ${rows.map((row) => `<tr>
            <td class="pm-row-label">${row.r_min === row.r_max ? 'R' + row.r_min : 'R' + row.r_min + '–R' + row.r_max}</td>
            ${cols.map((col) => {
              const t = row.cells[`${row.rk}|${col.key}`];
              if (!t) return `<td class="pm-none">—</td>`;
              const k = tierKeyJS(t);
              const ov = overrides[k];
              const val = ov != null ? ov : t.price;
              return `<td>
                <div class="pm-cell ${ov != null ? 'ovr' : ''}">
                  <input class="price-input" type="number" step="any" min="0" value="${esc(val)}" data-key="${esc(k)}" data-default="${esc(t.price)}" aria-label="${esc(k)}">
                  <span class="pm-unit">${col.h_max == null ? '/米' : '/个'}</span>
                </div>
              </td>`;
            }).join('')}
          </tr>`).join('')}
        </tbody>
      </table>
    </div>
    <div class="pm-tip">${sel
      ? '未改的格子跟随「默认价」。修改保存后，属于该方案的所有客户（如金比居、美饰家）在接单台/核价器立即按新价格计算。'
      : '正在编辑全局默认价：会同时影响所有使用「默认价」的客户，以及各方案里未单独改过的档位。'}</div>
    <div class="pm-actions">
      <button class="btn btn-primary btn-lg" id="scheme-save">${I.save} ${sel ? '保存方案价格' : '保存默认阶梯价'}</button>
      ${sel ? `<button class="btn" id="scheme-reset" ${nOv ? '' : 'disabled'}>恢复与默认价一致</button>` : ''}
      <span class="pm-count" id="scheme-save-count">${sel ? (nOv ? `已改 ${nOv} 档` : '当前与默认一致') : '修改后记得保存'}</span>
    </div>`;

  const refreshCount = () => {
    const cnt = $$('#scheme-editor .pm-cell.ovr').length;
    const el = $('#scheme-save-count');
    if (el) el.textContent = cnt ? `已改 ${cnt} 档（未保存）` : (sel ? '当前与默认一致' : '与当前默认一致');
    const rb = $('#scheme-reset');
    if (rb) rb.disabled = cnt === 0;
  };
  const markCell = (inp) => {
    const cell = inp.closest('.pm-cell');
    const dv = Number(inp.dataset.default);
    const v = inp.value.trim() === '' ? dv : Number(inp.value);
    cell.classList.toggle('ovr', Number.isFinite(v) && Math.abs(v - dv) > 1e-9);
    refreshCount();
  };
  $$('#scheme-editor .price-input').forEach((inp) => inp.addEventListener('input', () => markCell(inp)));

  if (sel) {
    $('#scheme-reset').onclick = () => {
      confirmDialog('恢复默认价', `将清空方案「${esc(p.name)}」的全部专属单价，方案内客户改回按全局默认阶梯价计算。`, async () => {
        try {
          await api('PUT', `/api/profiles/${p.id}`, { prices: {} });
          toast(`方案「${p.name}」已恢复与默认价一致`);
          await loadBootstrap(); renderCustomersView();
        } catch (err) { toast(err.message || '操作失败', 'err'); }
      }, '确认恢复');
    };
  }
  $('#scheme-save').onclick = async () => {
    const prices = {};
    let bad = false;
    $$('#scheme-editor .price-input').forEach((inp) => {
      const raw = inp.value.trim();
      if (raw === '') { prices[inp.dataset.key] = Number(inp.dataset.default); return; }
      const v = Number(raw);
      if (!Number.isFinite(v) || v <= 0) bad = true;
      prices[inp.dataset.key] = v;
    });
    if (bad) { toast('单价需为大于 0 的数字', 'err'); return; }
    const btn = $('#scheme-save');
    btn.disabled = true;
    try {
      if (sel) {
        const res = await api('PUT', `/api/profiles/${p.id}`, { prices });
        const n = Object.keys(res.profile.overrides || {}).length;
        toast(n ? `方案「${p.name}」已保存：${n} 档与默认不同，同方案客户已同步` : `方案「${p.name}」已与默认价一致`);
      } else {
        const newTiers = (state.settings.quote_tiers || []).map((t) => {
          const k = tierKeyJS(t);
          return prices[k] != null ? { ...t, price: prices[k] } : t;
        });
        await api('PUT', '/api/settings', { quote_tiers: newTiers });
        toast('默认阶梯价已保存并立即生效');
      }
      await loadBootstrap(); renderCustomersView();
    } catch (e) { toast(e.message || '保存失败', 'err'); const b = $('#scheme-save'); if (b) b.disabled = false; }
  };
}

function renderCustomerTable() {
  const wrap = $('#cust-table-wrap');
  if (!wrap) return;
  const list = state.customers || [];
  const profiles = state.profiles || [];
  const q = (state.custSearch || '').trim().toLowerCase();
  const rows = list.filter((c) => {
    if (!q) return true;
    const hay = [c.name, c.channel, c.note, profileNameOf(c)].join(' ').toLowerCase();
    return hay.includes(q);
  });
  if (!rows.length) {
    wrap.innerHTML = `<div class="empty-state" style="padding:36px 16px">没有匹配「${esc(q)}」的客户</div>`;
    return;
  }
  wrap.innerHTML = `<table class="tbl cust-table">
    <thead><tr><th>客户名称</th><th>渠道 / 区域</th><th>价格方案</th><th class="num">方案内档位</th><th>备注</th><th style="text-align:right">操作</th></tr></thead>
    <tbody>
      ${rows.map((c) => {
        const pid = Number(c.profile_id) || 0;
        const p = profiles.find((x) => x.id === pid);
        const n = p ? Object.keys(p.overrides || {}).length : 0;
        const unit = n ? `<span class="chip chip-amber">${n} 档专属</span>` : `<span class="chip chip-gray">标准价</span>`;
        return `<tr data-cid="${c.id}">
          <td class="strong"><span class="cust-name-cell">${esc(c.name)}</span></td>
          <td><span class="chip chip-gray">${esc(c.channel || '国内')}</span></td>
          <td>
            <select class="select sm profile-select" data-cid="${c.id}" aria-label="${esc(c.name)} 的价格方案">
              <option value="0" ${pid === 0 ? 'selected' : ''}>默认价</option>
              ${profiles.map((x) => `<option value="${x.id}" ${x.id === pid ? 'selected' : ''}>${esc(x.name)}</option>`).join('')}
            </select>
          </td>
          <td class="num">${pid ? unit : '<span class="muted">—</span>'}</td>
          <td class="muted">${esc(c.note || '—')}</td>
          <td style="text-align:right;white-space:nowrap">
            <button class="link-btn" data-act="edit-cust" data-cid="${c.id}">编辑</button>
            <button class="link-btn danger" data-act="del-cust" data-cid="${c.id}">删除</button>
          </td>
        </tr>`;
      }).join('')}
    </tbody>
  </table>`;

  wrap.querySelectorAll('.profile-select').forEach((sel) => {
    sel.addEventListener('change', async () => {
      const cid = Number(sel.dataset.cid);
      const pid = Number(sel.value) || 0;
      const c = list.find((x) => x.id === cid);
      sel.disabled = true;
      try {
        await api('PUT', `/api/customers/${cid}/profile`, { profile_id: pid });
        toast(`「${c ? c.name : ''}」已改用「${pid ? profileName(pid) : '默认价'}」`);
        await loadBootstrap(); renderCustomersView();
      } catch (err) { toast(err.message || '设置失败', 'err'); sel.disabled = false; }
    });
  });
  wrap.querySelectorAll('[data-act]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const c = list.find((x) => x.id === Number(btn.dataset.cid));
      if (!c) return;
      if (btn.dataset.act === 'edit-cust') openCustomerModal(c);
      else deleteCustomerFlow(c);
    });
  });
}

async function deleteCustomerFlow(c) {
  confirmDialog('删除客户', `确定删除客户 <b>${esc(c.name)}</b> 吗？<br><span style="color:var(--muted);font-size:12.5px">已保存订单不受影响；后续接单该名称将按默认价计算。</span>`, async () => {
    try {
      await api('DELETE', `/api/customers/${c.id}`);
      toast('客户已删除');
      await loadBootstrap(); renderNav(); renderCustomersView();
    } catch (err) { toast(err.message || '删除失败', 'err'); }
  });
}

function openCustomerModal(c) {
  const isEdit = !!c;
  const v = c || { name: '', channel: '国内', note: '', profile_id: 0 };
  const profiles = state.profiles || [];
  const curPid = Number(v.profile_id) || 0;
  const chList = ['国内', '青白江', '新加坡', '美国', '新西兰', '其他'];
  if (v.channel && !chList.includes(v.channel)) chList.unshift(v.channel);
  openModal({
    title: isEdit ? `编辑客户资料 · ${c.name}` : '新增客户',
    body: `
      <div class="form-grid g2">
        <div class="field"><label>客户名称 <span class="req">*</span></label><input class="input" id="cm-name" value="${esc(v.name)}" placeholder="如：金比居"></div>
        <div class="field"><label>渠道 / 区域</label>
          <select class="select" id="cm-channel">${chList.map((x) => `<option ${x === v.channel ? 'selected' : ''}>${x}</option>`).join('')}</select>
        </div>
        <div class="field"><label>价格方案</label>
          <select class="select" id="cm-profile">
            <option value="0" ${curPid === 0 ? 'selected' : ''}>默认价</option>
            ${profiles.map((x) => `<option value="${x.id}" ${x.id === curPid ? 'selected' : ''}>${esc(x.name)}</option>`).join('')}
          </select>
          <div class="hint">同价客户选同一个方案，改一次全部同步</div>
        </div>
        <div class="field"><label>备注</label><input class="input" id="cm-note" value="${esc(v.note)}" placeholder="区域、结算方式、特殊约定等"></div>
      </div>`,
    foot: `<button class="btn" data-close="1">取消</button><button class="btn btn-primary" id="cm-save">${isEdit ? '保存修改' : '新增客户'}</button>`,
  });
  $('#cm-save').onclick = async () => {
    const body = {
      name: $('#cm-name').value.trim(), channel: $('#cm-channel').value,
      profile_id: Number($('#cm-profile').value) || 0, note: $('#cm-note').value.trim(),
    };
    if (!body.name) { toast('请填写客户名称', 'err'); return; }
    $('#cm-save').disabled = true;
    try {
      await (isEdit ? api('PUT', `/api/customers/${c.id}`, body) : api('POST', '/api/customers', body));
      toast(isEdit ? '客户资料已更新' : '客户已新增，会自动出现在接单台输入提示里');
      closeModal();
      await loadBootstrap(); renderNav();
      if (state.view === 'customers') renderCustomersView();
    } catch (e) { toast(e.message || '保存失败', 'err'); const b = $('#cm-save'); if (b) b.disabled = false; }
  };
}

/* ============================================================
   5. 规则配置
   ============================================================ */
function tierRowHTML(t) {
  return `<tr class="tier-row">
    <td><input class="input sm tier-input" data-tf="r_min" type="number" step="any" value="${esc(t.r_min)}" placeholder="18"></td>
    <td><input class="input sm tier-input" data-tf="r_max" type="number" step="any" value="${esc(t.r_max)}" placeholder="50"></td>
    <td><input class="input sm tier-input" data-tf="h_max" type="number" step="any" value="${t.h_max == null || t.h_max === '' ? '' : esc(t.h_max)}" placeholder="留空=超1m按米"></td>
    <td><select class="select sm tier-input" data-tf="mode">
      <option value="piece" ${t.mode === 'meter' ? '' : 'selected'}>按个（件）</option>
      <option value="meter" ${t.mode === 'meter' ? 'selected' : ''}>按米（高）</option>
    </select></td>
    <td><input class="input sm tier-input" data-tf="price" type="number" step="any" value="${esc(t.price)}" placeholder="38"></td>
    <td style="text-align:right"><button class="link-btn danger tier-del" title="删除该档">删除</button></td>
  </tr>`;
}

function renderSettingsView() {
  const s = state.settings;
  const tiers = s.quote_tiers || [];
  const numRow = (key, label, hint, unit = '') => `
    <div class="set-row">
      <div class="lbl">${label}<small>${hint}</small></div>
      <div class="ctl"><input class="input" type="number" step="any" id="s-${key}" value="${esc(s[key])}"><span class="unit">${unit}</span></div>
    </div>`;
  $('#view').innerHTML = `
    <div class="view-head">
      <div><h1>规则配置</h1><p>阶梯报价表与各项加价规则均可在此调整，保存后立即生效</p></div>
      <div class="head-actions"><button class="btn btn-primary" id="set-save-top">${I.save} 保存配置</button></div>
    </div>
    <div class="settings-grid">
      <section class="card set-card set-full">
        <div class="card-title"><h2>阶梯报价表（按 R 档 × 高度档自动出价）</h2><span class="sub">高度上限(mm) 留空 = 该档以上按米计价；同一 R 档可多行</span></div>
        <div class="card-pad">
          <div class="tbl-wrap">
            <table class="tier-table">
              <thead><tr><th>R 下限</th><th>R 上限</th><th>高度上限(mm)</th><th>计价方式</th><th>单价(元)</th><th></th></tr></thead>
              <tbody id="tier-body">${tiers.map(tierRowHTML).join('')}</tbody>
            </table>
          </div>
          <div style="margin-top:10px;display:flex;align-items:center;gap:10px;flex-wrap:wrap">
            <button class="btn btn-sm" id="tier-add">${I.plus} 添加档位</button>
            <span class="extra-note">当前：${esc(tierSummaryHTML(s))}</span>
          </div>
        </div>
      </section>

      <section class="card set-card">
        <div class="card-title"><h2>基础与输出</h2></div>
        <div class="card-pad">
          <div class="set-row"><div class="lbl">公司抬头<small>写入 Excel 标题与界面展示</small></div><div class="ctl"><input class="input" id="s-company" value="${esc(s.company)}"></div></div>
          <div class="set-row wide"><div class="lbl">订单输出目录<small>生成的 Excel 保存在此目录，可填绝对路径（如 D:\\订单）或本工作台内的相对路径</small></div><div class="ctl"><input class="input" id="s-output_dir" value="${esc(s.output_dir)}"></div></div>
          ${numRow('max_r', '停产阈值 R', 'R 达到或超过该值时禁止接单（≥ 该值停产不接单）', '')}
        </div>
      </section>

      <section class="card set-card">
        <div class="card-title"><h2>工艺加价规则</h2><span class="sub">加固、封边单独成行</span></div>
        <div class="card-pad">
          ${numRow('double_r_multiplier', '双R 倍数', '勾选双R时，该行阶梯价 × 该倍数（原规则：×2）', '倍')}
          ${numRow('flush_multiplier', '齐边倍数', '勾选齐边时，该行单价 × 该倍数（原规则：×1.5）；可与双R叠加', '倍')}
          ${numRow('edge_band_fee', '封边默认单价', '按件计、单独成行；每行可另填封边单价覆盖（留空用此默认，原规则：50）', '元/个')}
          ${numRow('reinforce_short_fee', '加固（≤1m）', '高度 ≤ 1000mm 时按件计，单独成行', '元/个')}
          ${numRow('reinforce_long_fee', '加固（>1m）', '高度 > 1000mm 时按件计，单独成行', '元/个')}
          ${numRow('crate_fee', '木架', '整单费用，按个计', '元/个')}
          ${numRow('cutting_fee', '开料', '整单费用，按次计', '元/次')}
        </div>
      </section>

      <section class="card set-card" style="grid-column:1/-1">
        <div class="card-title"><h2>其他说明</h2><span class="sub">报价单 / 生产单的标题与底部条款已移到「单据设置」</span></div>
        <div class="card-pad"><div class="rules-note">接单台只保留计价规则；报价单抬头、6 条条款、下料尺寸说明在左侧「<b>单据设置</b>」里统一维护。</div></div>
      </section>
    </div>
    <div class="save-bar">
      <button class="btn btn-primary btn-lg" id="set-save">${I.save} 保存配置</button>
      <span class="tip">保存后接单台、核价器与后续生成的 Excel 立即按新规则计算</span>
    </div>`;

  $('#tier-add').onclick = () => {
    $('#tier-body').insertAdjacentHTML('beforeend', tierRowHTML({ r_min: '', r_max: '', h_max: null, mode: 'piece', price: '' }));
  };
  $('#tier-body').addEventListener('click', (e) => {
    const b = e.target.closest('.tier-del');
    if (!b) return;
    if ($$('#tier-body .tier-row').length <= 1) { toast('至少保留一档', 'err'); return; }
    b.closest('tr').remove();
  });

  const doSave = async () => {
    const body = {};
    $$('#view [id^="s-"]').forEach((el) => { body[el.id.slice(2)] = el.value; });
    const tierRows = [];
    let bad = false;
    $$('#tier-body .tier-row').forEach((tr) => {
      const g = (f) => (tr.querySelector(`[data-tf="${f}"]`)?.value ?? '').trim();
      const row = { r_min: g('r_min'), r_max: g('r_max'), h_max: g('h_max'), mode: g('mode'), price: g('price') };
      if (row.r_min === '' || row.r_max === '' || row.price === '') bad = true;
      if (Number(row.r_min) > Number(row.r_max)) bad = true;
      tierRows.push(row);
    });
    if (bad || !tierRows.length) { toast('阶梯表每行需填写 R 下限、R 上限、单价，且下限不能大于上限', 'err'); return; }
    body.quote_tiers = tierRows;
    try {
      const res = await api('PUT', '/api/settings', body);
      state.settings = res.settings;
      toast('配置已保存并生效');
      await loadBootstrap(); renderNav(); renderSettingsView();
    } catch (e) { toast(e.message || '保存失败', 'err'); }
  };
  $('#set-save').onclick = doSave;
  $('#set-save-top').onclick = doSave;
}

/* ============================================================
   5.5 单据设置（报价单 / 生产单）
   ============================================================ */
function renderDocsView() {
  const s = state.settings;
  $('#view').innerHTML = `
    <div class="view-head">
      <div><h1>单据设置</h1><p>报价单与生产单的标题、底部条款；下料尺寸按公式自动写入两张单据</p></div>
      <div class="head-actions"><button class="btn btn-primary" id="doc-save-top">${I.save} 保存设置</button></div>
    </div>
    <div class="settings-grid">
      <section class="card set-card">
        <div class="card-title"><h2>单据标题</h2><span class="sub">同时作为工作表名与表头大标题</span></div>
        <div class="card-pad">
          <div class="field" style="margin-bottom:14px"><label>报价单标题</label><input class="input" id="d-quote_title" value="${esc(s.doc_quote_title || '定制圆弧报价单')}" placeholder="定制圆弧报价单"></div>
          <div class="field"><label>生产单标题</label><input class="input" id="d-prod_title" value="${esc(s.doc_prod_title || '匠艺诗圆弧生产单')}" placeholder="匠艺诗圆弧生产单"></div>
        </div>
      </section>
      <section class="card set-card">
        <div class="card-title"><h2>圆弧板下料尺寸</h2><span class="sub">公式来自「圆弧尺寸公式.xlsx」，自动写入备注列</span></div>
        <div class="card-pad">
          <div class="formula-box">
            <div><b>单R</b>　展开长 = 宽度 + 深度 + R×3.14÷2 − R×2</div>
            <div><b>双R</b>　展开长 = 宽度 + 宽度2 + 深度 +（R×3.14÷2 − R×2）+（R2×3.14÷2 − R2×2）<small>当前取 宽度2 = 宽度、R2 = R</small></div>
            <div><b>下料尺寸</b>　展开长向下取整(mm)，备注写「高度×展开长」，如 2340×478</div>
          </div>
        </div>
      </section>
      <section class="card set-card set-full">
        <div class="card-title"><h2>报价单底部条款</h2><span class="sub">打印在报价单最下方；生产单不带条款</span></div>
        <div class="card-pad">
          <div class="field">
            <textarea class="textarea" id="d-terms" rows="8">${esc(s.doc_terms || '')}</textarea>
            <div class="hint">每行一条；第 3 条圆弧封边按默认 ¥${s.edge_band_fee}/个 填写，改「规则配置」封边默认价后可同步修改本条款。</div>
          </div>
        </div>
      </section>
    </div>
    <div class="save-bar">
      <button class="btn btn-primary btn-lg" id="doc-save">${I.save} 保存设置</button>
      <span class="tip">保存后新生成的报价单 / 生产单立即生效；已生成的 Excel 可在订单管理里重新生成</span>
    </div>`;

  const doSave = async () => {
    const body = {
      doc_quote_title: $('#d-quote_title').value.trim() || '定制圆弧报价单',
      doc_prod_title: $('#d-prod_title').value.trim() || '匠艺诗圆弧生产单',
      doc_terms: $('#d-terms').value.replace(/\r\n/g, '\n'),
    };
    try {
      const res = await api('PUT', '/api/settings', body);
      state.settings = res.settings;
      toast('单据设置已保存');
      await loadBootstrap(); renderDocsView();
    } catch (e) { toast(e.message || '保存失败', 'err'); }
  };
  $('#doc-save').onclick = doSave;
  $('#doc-save-top').onclick = doSave;
}

/* ============================================================
   6. 操作日志
   ============================================================ */
function renderLogsView() {
  const kinds = ['全部', '接单', '下单', '配置', '客户', '删除', '系统'];
  $('#view').innerHTML = `
    <div class="view-head">
      <div><h1>操作日志</h1><p>记录接单、生成生产单、配置及客户定价的全部变更</p></div>
      <div class="head-actions"><button class="btn" id="log-refresh">${I.refresh} 刷新</button></div>
    </div>
    <div class="card">
      <div class="toolbar">
        ${kinds.map((k) => `<button class="btn btn-sm ${state.logsFilter === k ? 'btn-primary' : ''}" data-kind="${k}">${k}</button>`).join('')}
        <span class="spacer"></span><span class="extra-note" id="log-count"></span>
      </div>
      <div id="logs-body" class="tbl-wrap"><div class="empty-state">加载中…</div></div>
    </div>`;
  $$('#view [data-kind]').forEach((b) => {
    b.onclick = () => { state.logsFilter = b.dataset.kind; renderLogsView(); };
  });
  $('#log-refresh').onclick = () => loadLogs().then(renderLogsTable);
  loadLogs().then(renderLogsTable);
}

async function loadLogs() {
  const d = await api('GET', '/api/logs?limit=300');
  state.logs = d.logs;
}

function renderLogsTable() {
  const body = $('#logs-body');
  if (!body) return;
  const rows = state.logs.filter((l) => state.logsFilter === '全部' || l.kind === state.logsFilter);
  const cnt = $('#log-count');
  if (cnt) cnt.textContent = `共 ${rows.length} 条记录`;
  if (!rows.length) {
    body.innerHTML = `<div class="empty-state">${I.logs}<div>暂无日志记录</div></div>`;
    return;
  }
  body.innerHTML = `<table class="tbl">
    <thead><tr><th style="width:170px">时间</th><th style="width:90px">类型</th><th>内容</th></tr></thead>
    <tbody>${rows.map((l) => `<tr><td class="mono muted">${esc(l.ts)}</td><td><span class="log-kind k-${esc(l.kind)}">${esc(l.kind)}</span></td><td>${esc(l.detail)}</td></tr>`).join('')}</tbody>
  </table>`;
}

/* ---------------- 全局 ---------------- */
function openOutputDir() {
  const s = state.settings || {};
  const month = todayStr().slice(0, 7);
  const initial = s.output_dir || '';
  openModal({
    title: '订单输出文件夹设置',
    body: `
      <div class="dir-modal">
        <div class="field">
          <label>输出根目录（可自己设定，也可点「浏览选择」）</label>
          <div class="dir-pick-row">
            <input class="input" id="od-path" value="${esc(initial)}" placeholder="如 D:\\匠艺诗订单" autocomplete="off">
            <button class="btn" id="od-browse" type="button">${I.folder} 浏览选择…</button>
          </div>
          <div class="hint">生成的 Excel 会保存在此目录；换电脑或团队接单时，各自设置自己的文件夹即可</div>
        </div>
        <div class="field">
          <label>按月份自动分文件夹（每月单独一个）</label>
          <div class="dir-tree" id="od-tree"></div>
          <div class="hint">订单生成的 Excel、重新生成的 Excel 都会放到下单日期所属月份的文件夹里，例如 <code>${esc(month)}</code> 月</div>
        </div>
      </div>`,
    foot: `
      <button class="btn" id="od-open-root" type="button">${I.folder} 打开根目录</button>
      <button class="btn" id="od-open-month" type="button">${I.folder} 打开本月文件夹</button>
      <span style="flex:1"></span>
      <button class="btn" data-close="1">关闭</button>
      <button class="btn btn-primary" id="od-save">${I.save} 保存设置</button>`,
  });
  const inp = $('#od-path');
  const renderTree = () => {
    const base = (inp.value.trim() || initial || '（未设置输出目录）').replace(/[\\/]+$/, '');
    $('#od-tree').innerHTML = `<span class="dt-root">${esc(base)}</span><span class="dt-sep">\\</span><span class="dt-month">${esc(month)}</span><span class="dt-sep">\\</span><span class="dt-file">01218-1-客户-终端.xlsx</span><div class="dt-other">其他月份 → <b>2026-11</b> \\ 01217-16-客户-终端.xlsx、<b>2026-10</b> \\ …</div>`;
  };
  renderTree();
  inp.addEventListener('input', renderTree);

  $('#od-browse').onclick = async () => {
    const b = $('#od-browse');
    const old = b.innerHTML;
    b.disabled = true; b.innerHTML = '请在弹出的窗口中选择…';
    try {
      const res = await api('POST', '/api/output-dir/pick', {});
      if (res && res.ok && res.path) {
        inp.value = res.path;
        state.settings.output_dir = res.path;
        if (res.settings) state.settings = res.settings;
        renderTree();
        toast(`输出文件夹已设置：${res.path}`);
      }
    } catch (e) { toast(e.message || '选择文件夹失败', 'err'); }
    finally { b.disabled = false; b.innerHTML = old; }
  };

  $('#od-save').onclick = async () => {
    const val = inp.value.trim();
    if (!val) { toast('请填写输出文件夹路径', 'err'); inp.focus(); return; }
    const b = $('#od-save'); b.disabled = true;
    try {
      const res = await api('PUT', '/api/settings', { output_dir: val });
      state.settings = res.settings || state.settings;
      inp.value = state.settings.output_dir || val;
      renderTree();
      toast(`输出文件夹已保存：${state.settings.output_dir}`);
    } catch (e) { toast(e.message || '保存失败', 'err'); }
    finally { b.disabled = false; }
  };

  const openDir = async (m) => {
    try {
      const res = await api('POST', '/api/open-output-dir', m ? { month: m } : {});
      toast(`已打开：${res.path}`);
    } catch (e) { toast(e.message || '无法打开文件夹，请检查路径是否存在', 'err'); }
  };
  $('#od-open-root').onclick = () => openDir('');
  $('#od-open-month').onclick = () => openDir(todayStr().slice(0, 7));
}

function updateClock() {
  const el = $('#side-time');
  if (!el) return;
  const d = new Date();
  const p = (x) => String(x).padStart(2, '0');
  el.textContent = `${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`;
}

function bindGlobal() {
  // 侧边栏按钮
  $('#btn-open-dir').onclick = openOutputDir;
  const quitBtn = $('#btn-quit-app');
  if (quitBtn) quitBtn.onclick = () => {
    confirmDialog('退出工作台', '退出后后台服务会关闭，浏览器页面将不能再操作（未保存的订单请先保存）。<br><span style="color:var(--muted);font-size:12.5px">下次双击程序图标即可重新启动，无需手动开任何窗口。</span>', async () => {
      try { await api('POST', '/api/shutdown'); } catch (e) { /* 服务已退出时忽略 */ }
      toast('工作台已退出，可关闭本页面');
      setTimeout(() => {
        document.body.innerHTML = `<div class="app-quit-screen">
          <h2>匠艺诗圆弧系统已退出</h2>
          <p>后台服务已关闭，可以直接关闭此页面。<br>下次双击桌面上的「匠艺诗圆弧系统」图标即可重新启动。</p>
        </div>`;
      }, 700);
    }, '确认退出');
  };

  // 弹窗关闭
  $('#modal-root').addEventListener('click', (e) => {
    if (e.target.closest('[data-close]')) closeModal();
  });
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape') closeModal(); });

  // 事件委托：明细行（接单台 #items / 核价器 #qv-items 共用同一套行控件）
  document.addEventListener('input', (e) => {
    if (state.view === 'entry' && e.target.closest('#items .item-card')) onItemsInput(e);
    else if (state.view === 'quote' && e.target.closest('#qv-items .item-card')) onQvItemsInput(e);
  });
  document.addEventListener('change', (e) => {
    const okType = e.target.type === 'checkbox' || e.target.tagName === 'SELECT';
    if (state.view === 'entry' && e.target.closest('#items .item-card') && okType) onItemsInput(e);
    else if (state.view === 'quote' && e.target.closest('#qv-items .item-card') && okType) onQvItemsInput(e);
  });
  document.addEventListener('click', (e) => {
    if (state.view === 'entry' && e.target.closest('#items [data-act]')) onItemsClick(e);
    else if (state.view === 'quote' && e.target.closest('#qv-items [data-act]')) onQvItemsClick(e);
  });

  window.addEventListener('hashchange', () => {
    const v = location.hash.replace('#', '');
    if (NAV.some((n) => n.id === v) && v !== state.view) go(v);
  });
}

async function init() {
  bindGlobal();
  updateClock();
  setInterval(updateClock, 30000);
  try {
    await loadBootstrap();
  } catch (e) {
    $('#view').innerHTML = `<div class="card card-pad"><div class="empty-state">${I.alert}<div>${esc(e.message)}</div></div></div>`;
    return;
  }
  const hash = location.hash.replace('#', '');
  go(NAV.some((n) => n.id === hash) ? hash : 'entry');
}

window.addEventListener('DOMContentLoaded', init);
