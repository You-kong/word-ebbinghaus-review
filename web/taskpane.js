/* 遗忘曲线复习 —— 侧边栏逻辑
 *
 * 文档结构：单独一行的日期（如 2026/6/5）开启一个条目，直到下一个日期行为止。
 * 复习规则：条目在记录后的第 1/2/4/7/15/30/60/120 天各复习一次（可在设置里改）。
 *   - 某个复习点到了还没打勾 → 出现在“今天”；过了没打勾 → 留在“逾期”。
 *   - 打勾时，今天及之前所有未完成的复习点一起算完成，下一次按原曲线的下一个点。
 *   - 全部复习点完成 → 已掌握，不再出现。
 */
'use strict';

const DEFAULT_SETTINGS = { intervals: [1, 2, 4, 7, 15, 30, 60, 120], dayStartHour: 4 };
const WD = ['日', '一', '二', '三', '四', '五', '六'];
const DATE_RE = /^\s*(\d{4})\s*[\/.\-年]\s*(\d{1,2})\s*[\/.\-月]\s*(\d{1,2})\s*日?\s*(?:[（(]?\s*(?:周|星期|礼拜)[一二三四五六日天]\s*[)）]?)?\s*$/;

const app = {
  mode: 'word',          // 'word' | 'demo'
  docKey: '',
  entries: [],           // 从文档扫描出的条目
  data: null,            // { settings, entries: { key: { stage, hist: [[day, from, to]] } } }
  selDay: null,          // 当前选中的日（天数编号）
  scanning: false,
  lastScan: 0,
  online: null,         // 本地服务是否可用
  sig: '',
};

/* ---------- 日期工具 ---------- */
const dayNum = (y, m, d) => Math.floor(Date.UTC(y, m - 1, d) / 864e5);
function dayParts(n) {
  const dt = new Date(n * 864e5);
  return { y: dt.getUTCFullYear(), m: dt.getUTCMonth() + 1, d: dt.getUTCDate(), wd: dt.getUTCDay() };
}
function today() {
  const shifted = new Date(Date.now() - settings().dayStartHour * 3600e3);
  return dayNum(shifted.getFullYear(), shifted.getMonth() + 1, shifted.getDate());
}
const fmtFull = (n) => { const p = dayParts(n); return `${p.y}/${p.m}/${p.d}`; };
const fmtMD = (n) => { const p = dayParts(n); return `${p.m}月${p.d}日`; };
const fmtWD = (n) => '周' + WD[dayParts(n).wd];

function parseDateLine(text) {
  const m = DATE_RE.exec(text);
  if (!m) return null;
  const y = +m[1], mo = +m[2], d = +m[3];
  if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
  const n = dayNum(y, mo, d);
  if (dayParts(n).d !== d) return null; // 2 月 30 日之类
  return n;
}

const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const $ = (id) => document.getElementById(id);

/* ---------- 文档扫描 ---------- */
function buildEntries(texts) {
  const out = [];
  const seen = {};
  let cur = null;
  texts.forEach((raw, i) => {
    const text = (raw || '').replace(/[\u0007\u000b\r]/g, ' ');
    const day = parseDateLine(text);
    if (day !== null) {
      const iso = isoOf(day);
      seen[iso] = (seen[iso] || 0) + 1;
      cur = { key: seen[iso] > 1 ? `${iso}#${seen[iso]}` : iso, day, occ: seen[iso], paraIdx: i, lines: [], paras: 0 };
      out.push(cur);
    } else if (cur) {
      cur.paras++;
      const t = text.trim();
      if (t && cur.lines.length < 4) cur.lines.push(t);
    }
  });
  return out;
}
function isoOf(n) {
  const p = dayParts(n);
  return `${p.y}-${String(p.m).padStart(2, '0')}-${String(p.d).padStart(2, '0')}`;
}

async function readParagraphTexts() {
  if (app.mode === 'demo') return demoParagraphs();
  return Word.run(async (ctx) => {
    const ps = ctx.document.body.paragraphs;
    ps.load('items/text');
    await ctx.sync();
    return ps.items.map((p) => p.text);
  });
}

async function scan(force) {
  if (app.scanning || !app.data) return;
  if (!force && Date.now() - app.lastScan < 1500) return;
  app.scanning = true;
  try {
    const entries = buildEntries(await readParagraphTexts());
    const sig = JSON.stringify(entries);
    app.lastScan = Date.now();
    // 文档没变就不重绘，避免点进侧边栏时列表刷新吞掉这次点击
    if (sig === app.sig && !force) return;
    app.sig = sig;
    app.entries = entries;
    render();
  } catch (e) {
    console.error(e);
    toast('读取文档失败：' + (e.message || e));
  } finally {
    app.scanning = false;
  }
}

/* ---------- 复习计划 ---------- */
function settings() {
  return Object.assign({}, DEFAULT_SETTINGS, (app.data && app.data.settings) || {});
}
const blankRec = () => ({ stage: 0, due: null, hist: [] });
function rec(key) {
  return (app.data.entries[key] = app.data.entries[key] || blankRec());
}
function peekRec(key) {
  return app.data.entries[key] || blankRec();
}

// 条目在第 T 天的状态。
// 当天记下的内容当晚先复习一遍（hist 里记作阶段 NEW），之后按曲线走。
// 按时复习：完全按固定曲线（记录后第 iv[k] 天）。
// 迟了：补完这一轮后，后面的间隔从补的那天起算（不会因为拖延而直接跳过几轮）。
const NEW = -1;
function statusOf(e, T) {
  const iv = settings().intervals;
  const n = iv.length;
  const r = peekRec(e.key);
  const stage = Math.min(r.stage || 0, n);
  const mastered = stage >= n;
  const due = mastered ? null : (r.due != null ? r.due : e.day + iv[stage]);
  const isNew = !mastered && stage === 0 && r.due == null && e.day === T &&
    !r.hist.some((h) => h[1] === NEW);
  const pending = isNew || (!mastered && due <= T);
  const last = r.hist[r.hist.length - 1];
  // 往后一个月内的复习日（假设之后都按时；待复习的当作今天完成）
  const upcoming = [];
  if (!mastered) {
    const fromToday = pending && !isNew;
    let d = fromToday ? T : due;
    let s = stage;
    if (!fromToday) upcoming.push([d, s]);
    while (s + 1 < n) {
      d += iv[s + 1] - iv[s];
      s++;
      if (d > T + 31) break;
      upcoming.push([d, s]);
    }
  }
  return {
    stage, mastered, due, pending, upcoming, isNew,
    isToday: pending && (isNew || due === T),
    lateDays: pending && !isNew ? T - due : 0,
    doneToday: !!last && last[0] === T,
  };
}

function check(e) {
  const T = today();
  const s = statusOf(e, T);
  if (!s.pending) return;
  const iv = settings().intervals;
  const r = rec(e.key);
  if (s.isNew) { r.hist.push([T, NEW, null]); return; } // 当晚这一遍不改变曲线
  r.hist.push([T, s.stage, r.due != null ? r.due : null]);
  if (r.hist.length > 40) r.hist.splice(0, r.hist.length - 40);
  r.stage = s.stage + 1;
  // 按时复习时 T + 间隔 正好等于原曲线上的下一个点
  r.due = r.stage < iv.length ? T + iv[r.stage] - iv[s.stage] : null;
}
function uncheck(e) {
  const T = today();
  const r = rec(e.key);
  const last = r.hist[r.hist.length - 1];
  if (!last || last[0] !== T) return;
  if (last[1] === NEW) { r.hist.pop(); return; }
  r.stage = last[1];
  r.due = last[2];
  r.hist.pop();
}

// 第一次使用：文档里已有的旧记录怎么算
function oldBacklog(T) {
  return app.entries.filter((e) => !app.data.entries[e.key] && statusOf(e, T).lateDays > 0);
}
function initAssumeOnTime() {
  const T = today();
  const iv = settings().intervals;
  for (const e of app.entries) {
    if (app.data.entries[e.key]) continue;
    const stage = iv.filter((x) => e.day + x < T).length;
    if (stage > 0) app.data.entries[e.key] = { stage, due: null, hist: [] };
  }
  app.data.initialized = true;
}

/* ---------- 渲染 ---------- */
function render() {
  const T = today();
  if (app.selDay === null || app.selDay < T) app.selDay = T;
  const S = app.selDay;
  const iv = settings().intervals;

  if (!app.data.initialized && app.entries.length && !oldBacklog(T).length) {
    app.data.initialized = true;
    save();
  }

  const st = new Map(app.entries.map((e) => [e.key, statusOf(e, T)]));
  const overdue = [], dueToday = [], doneToday = [];
  for (const e of app.entries) {
    const s = st.get(e.key);
    if (s.pending) (s.isToday ? dueToday : overdue).push(e);
    else if (s.doneToday) doneToday.push(e);
  }
  overdue.sort((a, b) => st.get(b.key).lateDays - st.get(a.key).lateDays || a.day - b.day);
  const dueOn = (D) => app.entries.filter((e) => st.get(e.key).upcoming.some(([d]) => d === D));

  // 顶部标题
  $('viewTitle').textContent = S === T ? '今日复习' : (S === T + 1 ? '明天' : fmtMD(S));
  $('viewSub').textContent = S === T ? `${fmtMD(T)} ${fmtWD(T)}` : `${fmtWD(S)} · 预览`;

  // 一周条
  let wk = '';
  for (let i = 0; i < 7; i++) {
    const D = T + i;
    let cnt, cls = '';
    if (i === 0) {
      const n = overdue.length + dueToday.length;
      if (n) { cnt = n; cls = overdue.length ? 'late' : 'has'; }
      else if (doneToday.length) { cnt = '✓'; cls = 'clear'; }
      else cnt = '·';
    } else {
      const n = dueOn(D).length;
      cnt = n || '·';
      if (n) cls = 'has';
    }
    wk += `<button class="day${D === S ? ' sel' : ''}" data-day="${D}" title="${fmtMD(D)} ${fmtWD(D)}">
      <span class="wd">${i === 0 ? '今' : WD[dayParts(D).wd]}</span>
      <span class="dn">${dayParts(D).d}</span>
      <span class="cnt ${cls}">${cnt}</span></button>`;
  }
  $('week').innerHTML = wk;

  // 进度条（仅今天）
  const total = overdue.length + dueToday.length + doneToday.length;
  const showProg = S === T && total > 0;
  $('progress').hidden = !showProg;
  if (showProg) {
    $('progressFill').style.width = `${(doneToday.length / total) * 100}%`;
    $('progressText').textContent = `${doneToday.length} / ${total}`;
  }

  // 列表
  let html = '';
  if (!app.data.initialized && S === T) {
    const n = oldBacklog(T).length;
    html += `<div class="init">
      <div class="init-t">文档里有 ${n} 条以前的记录还没有复习进度</div>
      <div class="init-d">如果之前一直在复习，就按时间算作已复习过，今天起按曲线继续；否则全部列入逾期，从头补。</div>
      <div class="init-a"><button class="primary-btn" data-act="initOnTime">算作已复习过</button><button class="text-btn" data-act="initFresh">从头开始补</button></div>
    </div>`;
  }
  if (!app.entries.length) {
    html = `<div class="empty warn"><div class="big">?</div>没有找到日期行<div class="next">在每天的知识前单独写一行日期，如 2026/12/7</div></div>`;
  } else if (S === T) {
    if (overdue.length) {
      html += `<div class="group-h late"><span>逾期 ${overdue.length}</span>${overdue.length > 1 ? '<button class="text-btn" data-act="allLate">全部完成</button>' : ''}</div>`;
      html += overdue.map((e) => itemHTML(e, st.get(e.key), 'late')).join('');
    }
    if (dueToday.length) {
      html += overdue.length ? `<div class="group-h"><span>今天 ${dueToday.length}</span></div>` : '';
      html += dueToday.map((e) => itemHTML(e, st.get(e.key), 'today')).join('');
    }
    if (!overdue.length && !dueToday.length) {
      const nextDay = nextDueDay(st, T);
      html += `<div class="empty"><div class="big">✓</div>${doneToday.length ? '今天的复习都完成了' : '今天没有要复习的内容'}${nextDay ? `<div class="next">下次：${nextDay[0] === T + 1 ? '明天' : fmtMD(nextDay[0])}，${nextDay[1]} 条</div>` : ''}</div>`;
    }
    if (doneToday.length) {
      html += `<div class="group-h"><span>已完成 ${doneToday.length}</span></div>`;
      html += doneToday.map((e) => itemHTML(e, st.get(e.key), 'done')).join('');
    }
  } else {
    const list = dueOn(S);
    if (list.length) html += list.map((e) => itemHTML(e, st.get(e.key), 'future', S)).join('');
    else html = `<div class="empty"><div class="big" style="color:var(--faint)">·</div>${fmtMD(S)} 没有安排复习</div>`;
  }
  $('list').innerHTML = html;

  // 页脚
  const mastered = app.entries.filter((e) => st.get(e.key).mastered).length;
  $('foot').textContent = `共 ${app.entries.length} 条记录 · 已掌握 ${mastered} · 曲线 ${iv.join('·')} 天`;
}

function nextDueDay(st, T) {
  const counts = {};
  let best = null;
  for (const e of app.entries) {
    const u = st.get(e.key).upcoming.find(([d]) => d > T);
    if (!u) continue;
    counts[u[0]] = (counts[u[0]] || 0) + 1;
    if (best === null || u[0] < best) best = u[0];
  }
  return best === null ? null : [best, counts[best]];
}

function itemHTML(e, s, kind, D) {
  const iv = settings().intervals;
  let k;
  if (kind === 'future') k = (s.upcoming.find(([d]) => d === D) || [0, 0])[1];
  else if (kind === 'done') {
    const r = peekRec(e.key);
    k = r.hist[r.hist.length - 1][1];
  } else k = s.isNew ? NEW : s.stage;
  let tag = '今天新记';
  if (k !== NEW) {
    k = Math.max(0, Math.min(k, iv.length - 1));
    tag = `第${iv[k]}天 · ${k + 1}/${iv.length}`;
  }
  const late = kind === 'late' ? `<span class="late-tag">逾期${s.lateDays}天</span>` : '';
  const snip = e.lines.length
    ? `<div class="snip">${esc(e.lines[0])}</div>`
    : `<div class="snip pic">${e.paras ? '图片 / 无文字内容' : '（空）'}</div>`;
  const checkBtn = kind === 'future'
    ? `<span class="check ro" title="到那天再打勾"></span>`
    : `<button class="check" data-act="${kind === 'done' ? 'uncheck' : 'check'}" title="${kind === 'done' ? '撤销' : '标记已复习'}">
         <svg viewBox="0 0 12 12" width="11" height="11"><path d="M2.5 6.2 5 8.5l4.5-5" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg></button>`;
  return `<div class="item${kind === 'done' ? ' done' : ''}" data-key="${esc(e.key)}">
    ${checkBtn}
    <div class="body" data-act="jump" title="${esc(e.lines.slice(0, 3).join('\n') || '点击跳转')}">
      <div class="row1"><span class="d">${fmtFull(e.day)}</span><span class="tag">${tag}</span>${late}</div>
      ${snip}
    </div></div>`;
}

/* ---------- 跳转 ---------- */
async function jumpTo(e) {
  if (app.mode === 'demo') { toast(`（演示）跳转到 ${fmtFull(e.day)}`); return; }
  try {
    await Word.run(async (ctx) => {
      const ps = ctx.document.body.paragraphs;
      ps.load('items/text');
      await ctx.sync();
      // 重新定位（文档可能已改动）：找第 occ 个同日期的日期行
      let idx = -1, n = 0;
      for (let i = 0; i < ps.items.length; i++) {
        if (parseDateLine(ps.items[i].text) === e.day && ++n === e.occ) { idx = i; break; }
      }
      if (idx < 0) throw new Error('找不到这个日期行，文档可能改过了');
      // 先跳到文末再跳回来，让目标日期尽量出现在窗口上方
      ctx.document.body.getRange('End').select();
      await ctx.sync();
      ps.items[idx].select('Select');
      await ctx.sync();
    });
  } catch (err) {
    toast('跳转失败：' + (err.message || err));
    scan(true);
  }
}

/* ---------- 存储 ----------
 * 本地优先：每次改动先写进侧边栏自己的 localStorage（不依赖服务），
 * 再同步到本地服务的 data/state.json（持久保存 + 每日备份）。
 * 服务没运行时进度不会丢，顶部会一直提示；服务恢复后自动同步。
 */
const localKey = () => `review-state:${app.docKey}`;

function readLocal() {
  try { return JSON.parse(localStorage.getItem(app.mode === 'demo' ? 'review-demo' : localKey()) || 'null'); } catch { return null; }
}
function writeLocal() {
  try {
    localStorage.setItem(app.mode === 'demo' ? 'review-demo' : localKey(), JSON.stringify(app.data));
    return true;
  } catch { return false; }
}

async function fetchServer() {
  const r = await fetch(`/api/state?doc=${encodeURIComponent(app.docKey)}`, { headers: { 'X-Review-Addin': '1' }, cache: 'no-store' });
  if (!r.ok) throw new Error('HTTP ' + r.status);
  return r.json();
}
async function pushServer() {
  const r = await fetch(`/api/state?doc=${encodeURIComponent(app.docKey)}`, {
    method: 'PUT',
    headers: { 'X-Review-Addin': '1', 'Content-Type': 'application/json' },
    body: JSON.stringify(app.data),
  });
  if (!r.ok) throw new Error('HTTP ' + r.status);
}

function setOnline(on) {
  if (app.online === on) return;
  app.online = on;
  renderOffline();
  if (!on) startRetry();
}

async function loadData() {
  const local = readLocal();
  let server = null;
  if (app.mode === 'demo') {
    app.online = true;
  } else {
    try { server = await fetchServer(); app.online = true; } catch { app.online = false; }
  }
  // 取较新的一份（updatedAt 越大越新；旧数据没有 updatedAt 视为 0）
  const ts = (d) => (d && d.updatedAt) || 0;
  let d = server;
  if (local && (!server || ts(local) > ts(server))) d = local;
  app.data = d && typeof d === 'object' ? d : {};
  app.data.entries = app.data.entries || {};
  app.data.settings = app.data.settings || {};
  writeLocal();
  // 本地比服务器新（上次服务没运行时改过）→ 补同步
  if (app.mode === 'word' && app.online && d === local && ts(local) > ts(server)) {
    try { await pushServer(); } catch { app.online = false; }
  }
  renderOffline();
  if (!app.online) startRetry();
}

let saveTimer = null;
function save() {
  app.data.updatedAt = Date.now();
  const okLocal = writeLocal();
  if (app.mode === 'demo') return;
  clearTimeout(saveTimer);
  saveTimer = setTimeout(async () => {
    try {
      await pushServer();
      setOnline(true);
    } catch {
      setOnline(false);
      if (!okLocal) toast('进度保存失败：复习服务没有运行，本地缓存也写不进去');
    }
  }, 250);
}

// 服务离线时每 20 秒探测一次，恢复后把本地进度同步回去
let retryTimer = null;
function startRetry() {
  if (retryTimer || app.mode === 'demo') return;
  retryTimer = setInterval(async () => {
    try {
      const r = await fetch('/api/ping', { cache: 'no-store' });
      if (!r.ok) throw new Error();
      await pushServer();
      clearInterval(retryTimer);
      retryTimer = null;
      setOnline(true);
      toast('复习服务已恢复，进度已同步');
    } catch { /* 继续等 */ }
  }, 20e3);
}

function renderOffline() {
  const el = $('offline');
  if (el) el.hidden = app.mode === 'demo' || app.online !== false;
}

function docKeyFromUrl(url) {
  if (!url) return '未保存的文档';
  const name = decodeURIComponent(url).split(/[\\/]/).pop();
  return name || url;
}

/* ---------- 交互 ---------- */
function bind() {
  $('week').addEventListener('click', (ev) => {
    const b = ev.target.closest('.day');
    if (!b) return;
    app.selDay = +b.dataset.day;
    render();
  });

  $('list').addEventListener('click', (ev) => {
    const actEl = ev.target.closest('[data-act]');
    if (!actEl) return;
    const act = actEl.dataset.act;
    if (act === 'initOnTime' || act === 'initFresh') {
      if (act === 'initOnTime') initAssumeOnTime(); else app.data.initialized = true;
      save(); render();
      return;
    }
    if (act === 'allLate') {
      const T = today();
      app.entries.forEach((e) => { const s = statusOf(e, T); if (s.pending && !s.isToday) check(e); });
      app.data.initialized = true;
      save(); render();
      return;
    }
    const itemEl = actEl.closest('.item');
    const e = itemEl && app.entries.find((x) => x.key === itemEl.dataset.key);
    if (!e) return;
    if (act === 'jump') jumpTo(e);
    else if (act === 'check') { check(e); save(); render(); }
    else if (act === 'uncheck') { uncheck(e); save(); render(); }
  });

  $('btnRefresh').addEventListener('click', () => {
    const b = $('btnRefresh');
    b.classList.remove('spin'); void b.offsetWidth; b.classList.add('spin');
    scan(true);
  });

  $('btnSettings').addEventListener('click', () => {
    const panel = $('settings');
    if (!panel.hidden) { panel.hidden = true; return; }
    const s = settings();
    $('setIntervals').value = s.intervals.join(', ');
    $('setDayStart').value = String(s.dayStartHour);
    $('autoShowRow').hidden = app.mode !== 'word';
    if (app.mode === 'word') $('setAutoShow').checked = !!Office.context.document.settings.get(AUTO_SHOW);
    panel.hidden = false;
    $('setIntervals').focus();
  });
  $('btnSettingsCancel').addEventListener('click', () => { $('settings').hidden = true; });
  $('btnSettingsSave').addEventListener('click', saveSettings);

  // 回到侧边栏时自动重新读取文档（新加的条目会出现）
  window.addEventListener('focus', () => scan(false));
  document.addEventListener('visibilitychange', () => { if (!document.hidden) scan(false); });
  // 过了零点（或设定的起始时刻）自动换天
  let lastT = today();
  setInterval(() => { const t = today(); if (t !== lastT) { lastT = t; app.selDay = t; render(); } }, 60e3);
}

function saveSettings() {
  const nums = $('setIntervals').value.split(/[,，\s、]+/).map(Number).filter((n) => Number.isInteger(n) && n > 0);
  const intervals = [...new Set(nums)].sort((a, b) => a - b);
  if (!intervals.length) { toast('请填写正整数天数，用逗号隔开'); return; }
  app.data.settings.intervals = intervals;
  app.data.settings.dayStartHour = +$('setDayStart').value;
  save();

  if (app.mode === 'word') {
    const want = $('setAutoShow').checked;
    const ds = Office.context.document.settings;
    if (!!ds.get(AUTO_SHOW) !== want) {
      if (want) { ds.set(AUTO_SHOW, true); ds.remove(AUTO_SHOW_OFF); }
      else { ds.remove(AUTO_SHOW); ds.set(AUTO_SHOW_OFF, true); }
      ds.saveAsync(() => toast(want ? '已开启，保存一次文档后生效' : '已关闭，保存一次文档后生效'));
    }
  }
  $('settings').hidden = true;
  render();
}

// 在一个记了日期的文档里打开过插件，以后打开它就自动显示侧边栏。
// 用户在设置里关掉过的（AUTO_SHOW_OFF）不再自动打开。
const AUTO_SHOW = 'Office.AutoShowTaskpaneWithDocument';
const AUTO_SHOW_OFF = 'reviewAddin.autoShowOff';
function ensureAutoShow() {
  if (app.mode !== 'word' || !app.entries.length) return;
  try {
    const ds = Office.context.document.settings;
    if (ds.get(AUTO_SHOW) || ds.get(AUTO_SHOW_OFF)) return;
    ds.set(AUTO_SHOW, true);
    ds.saveAsync(() => toast('以后打开这个文档会自动显示侧边栏（保存一次文档后生效），不需要时关掉侧边栏即可'));
  } catch { /* 文档只读等情况 */ }
}
// 用户点 ✕ 关掉侧边栏 = 这个文档以后不再自动弹出；再点「今日复习」打开就重新开启。
async function dropAutoShow() {
  const ds = Office.context.document.settings;
  if (!ds.get(AUTO_SHOW)) return;
  await Word.run(async (ctx) => {
    const doc = ctx.document;
    doc.load('saved');
    await ctx.sync();
    const clean = doc.saved;
    ds.remove(AUTO_SHOW);
    await new Promise((done) => ds.saveAsync(done));
    // 文档没有别的改动时顺手存盘，免得关闭时又问要不要保存
    if (clean) { doc.save(); await ctx.sync(); }
  });
}
// 需要共享运行时（manifest 里的 Runtimes）；不支持的旧版 Word 只能在设置里取消勾选
async function watchPaneClosed() {
  try {
    await Office.addin.onVisibilityModeChanged((m) => {
      if (m.visibilityMode === Office.VisibilityMode.hidden) dropAutoShow().catch(() => {});
      else ensureAutoShow();
    });
  } catch { /* 不支持 */ }
}

let toastTimer = null;
function toast(msg) {
  const t = $('toast');
  t.textContent = msg;
  t.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { t.hidden = true; }, 3200);
}

function applyTheme() {
  try {
    const th = Office.context.officeTheme;
    if (!th || !th.bodyBackgroundColor) return;
    const hex = th.bodyBackgroundColor.replace('#', '');
    const v = parseInt(hex.length === 3 ? hex.replace(/./g, '$&$&') : hex, 16);
    const lum = 0.299 * ((v >> 16) & 255) + 0.587 * ((v >> 8) & 255) + 0.114 * (v & 255);
    document.body.classList.toggle('dark', lum < 110);
  } catch { /* 旧版本没有主题信息 */ }
}

/* ---------- 演示数据（浏览器里直接打开时使用） ---------- */
function demoParagraphs() {
  const T = today();
  const lines = [];
  const add = (ago, ...content) => { lines.push(fmtFull(T - ago)); lines.push(...content); };
  add(186, '番茄钟：25 分钟专注 + 5 分钟休息', '');
  add(120, '');
  add(60, '光合作用的暗反应发生在叶绿体基质中');
  add(30, '复利公式 A = P(1 + r/n)^(nt)', '72 法则：翻倍年数 ≈ 72 / 年化收益率');
  add(15, '大三和弦：根音 + 大三度 + 小三度');
  add(9, '');
  add(7, '二分查找的循环不变式：答案始终在 [lo, hi] 之内');
  add(4, '咖啡因半衰期约 5 小时');
  add(2, '水的比热容 4.2 kJ/(kg·℃)', '所以沿海地区昼夜温差小');
  add(1, '“温故而知新”出自《论语·为政》');
  add(0, '今天新记的内容，今晚先复习一遍');
  return lines;
}

/* ---------- 启动 ---------- */
async function start(mode) {
  app.mode = mode;
  if (mode === 'word') {
    app.docKey = docKeyFromUrl(Office.context.document.url);
    applyTheme();
  } else {
    app.docKey = 'demo';
  }
  bind();
  try {
    await loadData();
  } catch (e) {
    app.data = { entries: {}, settings: {} };
    toast('读取复习进度失败：' + e.message);
  }
  await scan(true);
  if (mode === 'demo') demoPreset();
  else { ensureAutoShow(); watchPaneClosed(); }
}

// 演示用：?demo=ready 跳过首次提示并勾掉两条，?theme=dark 深色（仅浏览器预览）
function demoPreset() {
  const q = new URLSearchParams(location.search);
  if (q.get('theme') === 'dark') document.body.classList.add('dark');
  if (q.get('w')) { document.body.style.width = `${+q.get('w')}px`; document.body.style.minHeight = '0'; }
  if (q.get('demo') !== 'ready') return;
  app.data = { entries: {}, settings: {} };
  initAssumeOnTime();
  const T = today();
  app.entries.filter((e) => statusOf(e, T).pending).slice(0, 2).forEach(check);
  render();
}

if ('serviceWorker' in navigator && location.protocol === 'https:') {
  navigator.serviceWorker.register('sw.js').catch(() => {});
}

if (typeof Office !== 'undefined' && Office.onReady) {
  Office.onReady((info) => start(info.host === Office.HostType.Word ? 'word' : 'demo'));
} else {
  start('demo');
}
