/* 表格小助理 · 核心
 * 状态、主题、导入、表头识别、撤销、弹窗、导出基础
 */
(function () {
  'use strict';

  const App = window.App = window.App || {};

  /* ---------------- 工具函数 ---------------- */
  const $ = (sel, root) => (root || document).querySelector(sel);
  const $$ = (sel, root) => Array.from((root || document).querySelectorAll(sel));

  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function isDate(v) { return Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v); }

  function pad2(n) { return String(n).padStart(2, '0'); }
  function fmtDate(d, withTime) {
    if (!isDate(d)) return '';
    const s = `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
    if (withTime && (d.getHours() || d.getMinutes())) return `${s} ${pad2(d.getHours())}:${pad2(d.getMinutes())}`;
    return s;
  }

  function toNumber(v) {
    if (v == null || v === '') return NaN;
    if (typeof v === 'number') return isFinite(v) ? v : NaN;
    if (isDate(v)) return NaN;
    let s = String(v).trim();
    if (!s) return NaN;
    let neg = false;
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    s = s.replace(/[¥￥$,，\s]/g, '').replace(/[％%]/g, '');
    if (!/^[+-]?(\d+(\.\d*)?|\.\d+)(e[+-]?\d+)?$/i.test(s)) return NaN;
    let n = parseFloat(s);
    if (/%|％/.test(String(v))) n = n / 100;
    if (neg) n = -Math.abs(n);
    return isFinite(n) ? n : NaN;
  }

  const DATE_RE = [
    /^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})[日]?$/,
    /^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})[日]?\s+(\d{1,2}):(\d{2})(?::(\d{2}))?$/,
    /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/
  ];
  function toDate(v) {
    if (isDate(v)) return v;
    if (typeof v === 'number' && v > 20000 && v < 80000 && window.XLSX && XLSX.SSF) {
      try {
        const p = XLSX.SSF.parse_date_code(v);
        if (p) return new Date(p.y, p.m - 1, p.d, p.H || 0, p.M || 0, Math.round(p.S || 0));
      } catch (e) { /* ignore */ }
    }
    if (typeof v !== 'string') return null;
    const s = v.trim();
    if (!s || s.length > 30) return null;
    let m = s.match(DATE_RE[0]);
    if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
    m = s.match(DATE_RE[1]);
    if (m) return new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +(m[6] || 0));
    m = s.match(DATE_RE[2]);
    if (m) return new Date(+m[3], +m[1] - 1, +m[2]);
    return null;
  }
  function looksLikeDate(v) { return !!toDate(v); }

  function fmtNum(n, maxDigits) {
    if (!isFinite(n)) return '';
    const d = maxDigits == null ? 2 : maxDigits;
    return n.toLocaleString('zh-CN', { maximumFractionDigits: d, minimumFractionDigits: 0 });
  }
  function fmtCell(v, type, withTime) {
    if (v == null || v === '') return '';
    if (isDate(v)) return fmtDate(v, withTime);
    if (typeof v === 'number') {
      if (type === 'date') {
        const d = toDate(v);
        if (d) return fmtDate(d, withTime);
      }
      return fmtNum(v, 2);
    }
    return String(v);
  }
  function cellText(v) { return isDate(v) ? fmtDate(v, true) : (v == null ? '' : String(v)); }

  const TOTAL_RE = /^(合计|小计|总计|汇总|共计|累计|总和|总合计|求和|平均|平均值|均值|最大|最大値|最小|最小值|中位数|计数|总数)([\s:：·—\-（(].*)?$/;
  function isTotalText(v) {
    if (v == null) return false;
    if (typeof v !== 'string') return false;
    const s = v.trim().replace(/\s+/g, '');
    return TOTAL_RE.test(s);
  }
  function isSummaryRow(sheet, r) {
    if (sheet.summaryRows && sheet.summaryRows.has(r)) return true;
    const row = sheet.aoa[r] || [];
    for (let c = 0; c < Math.min(row.length, 8); c++) {
      if (isTotalText(row[c])) return true;
    }
    return false;
  }

  function cloneVal(v) { return isDate(v) ? new Date(v.getTime()) : v; }
  function cloneAoa(aoa) { return aoa.map(row => (row || []).map(cloneVal)); }
  function cloneSheet(si) {
    const s = App.state.wb.sheets[si];
    return {
      si,
      aoa: cloneAoa(s.aoa),
      headerRow: s.headerRow,
      dataStart: s.dataStart,
      viewRows: (s.viewRows || []).slice(),
      filtered: !!s.filtered,
      style: s.style ? JSON.parse(JSON.stringify(s.style)) : null,
      summaryRows: Array.from(s.summaryRows || [])
    };
  }

  function deepEqual(a, b) {
    if (a === b) return true;
    if (isDate(a) && isDate(b)) return a.getTime() === b.getTime();
    if (Array.isArray(a) && Array.isArray(b)) {
      if (a.length !== b.length) return false;
      for (let i = 0; i < a.length; i++) if (!deepEqual(a[i], b[i])) return false;
      return true;
    }
    return false;
  }

  function colName(i) {
    let n = i + 1, s = '';
    while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }

  function sanitizeName(name) {
    return String(name || '').replace(/[\\/:*?"<>|]/g, '_').replace(/\s+/g, ' ').trim().slice(0, 120);
  }
  function downloadBlob(blob, name) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = name; a.style.display = 'none';
    document.body.appendChild(a); a.click();
    setTimeout(() => { URL.revokeObjectURL(url); a.remove(); }, 1500);
  }
  function downloadArrayBuffer(buf, name) {
    downloadBlob(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), name);
  }

  /* ---------------- 状态 ---------------- */
  const state = App.state = {
    wb: null,
    page: 'home',
    theme: 'rose',
    bg: { file: 'bg09_lake.jpg', intensity: 'soft' },
    settings: { name: '任俊荣' },
    undo: [],
    redo: [],
    selection: null,
    search: { q: '', matches: [], index: -1 },
    modal: null,
    pendingSnapshot: null,
    loading: false
  };

  App.util = { $, $$, esc, isDate, fmtDate, fmtNum, fmtCell, cellText, toNumber, toDate, looksLikeDate, isTotalText, isSummaryRow, cloneAoa, cloneSheet, deepEqual, colName, sanitizeName, downloadBlob, downloadArrayBuffer, pad2 };
  App.const = { TOTAL_RE };

  function activeSheet() {
    if (!state.wb) return null;
    return state.wb.sheets[state.wb.active] || null;
  }
  App.activeSheet = activeSheet;

  function activeIndex() { return state.wb ? state.wb.active : -1; }

  /* ---------------- 本地设置 ---------------- */
  const LS = {
    theme: 'manyi.tables.theme',
    bg: 'manyi.tables.bg',
    name: 'manyi.tables.name',
    recent: 'manyi.tables.recent'
  };
  function loadSettings() {
    try {
      const t = localStorage.getItem(LS.theme);
      if (t && THEMES[t]) state.theme = t;
      const bg = JSON.parse(localStorage.getItem(LS.bg) || 'null');
      if (bg && bg.file) state.bg = bg;
      const name = localStorage.getItem(LS.name);
      if (name) state.settings.name = name;
    } catch (e) { /* ignore */ }
  }
  function saveSettings() {
    try {
      localStorage.setItem(LS.theme, state.theme);
      localStorage.setItem(LS.bg, JSON.stringify(state.bg));
      localStorage.setItem(LS.name, state.settings.name);
    } catch (e) { /* ignore */ }
  }
  function saveRecent(meta) {
    try { localStorage.setItem(LS.recent, JSON.stringify(meta)); } catch (e) { /* ignore */ }
  }
  function readRecent() {
    try { return JSON.parse(localStorage.getItem(LS.recent) || 'null'); } catch (e) { return null; }
  }

  /* ---------------- 主题 ---------------- */
  function applyTheme(key) {
    const th = THEMES[key] || THEMES.rose;
    state.theme = th.key;
    const root = document.documentElement.style;
    const map = {
      bg: th.bg, bg2: th.bg2, surface: th.surface, surface2: th.surface2, surface3: th.surface3,
      ink: th.ink, ink2: th.ink2, muted: th.muted, accent: th.accent, accent2: th.accent2,
      accentInk: th.accentInk, line: th.line, line2: th.line2, grid: th.grid, input: th.input,
      shadow: th.shadow, title: th.title, zebra: th.zebra
    };
    Object.keys(map).forEach(k => root.setProperty('--' + k, map[k]));
    document.body.dataset.theme = th.key;
    document.body.dataset.dark = th.dark ? '1' : '0';
    document.documentElement.style.colorScheme = th.dark ? 'dark' : 'light';
    saveSettings();
    const meta = $('meta[name="theme-color"]');
    if (meta) meta.setAttribute('content', th.bg);
  }
  App.applyTheme = applyTheme;

  /* ---------------- 工作表模型 ---------------- */
  function detectHeader(aoa) {
    const height = aoa.length;
    const width = Math.min(120, aoa.reduce((m, r) => Math.max(m, (r || []).length), 0));
    if (!height) return { headerRow: 0, names: ['列1'] };

    const rowStats = (r) => {
      const row = aoa[r] || [];
      let nonEmpty = 0, text = 0, numeric = 0, date = 0, longText = 0, blanks = 0, dup = false;
      const seen = new Set();
      for (let c = 0; c < width; c++) {
        const v = row[c];
        if (v == null || v === '') { blanks++; continue; }
        nonEmpty++;
        const s = String(v).trim();
        if (isDate(v) || looksLikeDate(v)) date++;
        else if (typeof v === 'number' || (!isNaN(toNumber(v)) && s.length < 16)) numeric++;
        else {
          text++;
          if (s.length > 24) longText++;
        }
        if (seen.has(s)) dup = true;
        seen.add(s);
      }
      return { nonEmpty, text, numeric, date, longText, blanks, dup };
    };

    const maxScan = Math.min(12, height - 1);
    let best = { row: 0, score: -1 };
    for (let r = 0; r <= maxScan; r++) {
      const st = rowStats(r);
      if (st.nonEmpty < 2) continue;
      let score = st.text * 2.2 + st.date * 0 + st.numeric * 0.25 - st.longText * 3 - st.blanks * 0.3;
      if (st.nonEmpty >= Math.min(3, width)) score += 2;
      if (st.dup) score += 0.6;
      if (st.text === 0 && st.numeric === 0) score -= 4;
      // 下方至少要有两行像数据
      const below1 = rowStats(r + 1).nonEmpty, below2 = rowStats(r + 2).nonEmpty;
      if (below1 >= 2) score += 1.2;
      if (below2 >= 2) score += 0.8;
      if (score > best.score) best = { row: r, score, st };
    }
    if (best.score < 0) best = { row: 0, score: 0, st: rowStats(0) };

    let headerRow = best.row;
    let dataStart = headerRow + 1;
    const st = rowStats(headerRow);
    const next = rowStats(headerRow + 1);

    // 两行表头：第一行有空白/重复，第二行也以短文本为主并补齐空白
    if (next.nonEmpty >= 2 && next.text >= Math.max(2, Math.floor(next.nonEmpty * 0.6)) &&
        (st.blanks > 0 || st.dup) && headerRow + 2 < height) {
      const r1 = aoa[headerRow] || [], r2 = aoa[headerRow + 1] || [];
      let useful = 0;
      for (let c = 0; c < width; c++) {
        if ((r1[c] == null || r1[c] === '') && r2[c] != null && r2[c] !== '') useful++;
      }
      if (useful >= 1 || st.dup) {
        const names = [];
        for (let c = 0; c < width; c++) {
          const a = r1[c] == null ? '' : String(r1[c]).trim();
          const b = r2[c] == null ? '' : String(r2[c]).trim();
          if (a && b && a !== b) names[c] = a + ' ' + b;
          else names[c] = a || b;
        }
        aoa[headerRow] = names;
        aoa.splice(headerRow + 1, 1);
        dataStart = headerRow + 1;
        return { headerRow, names };
      }
    }

    // 普通表头
    const row = aoa[headerRow] || [];
    const names = [];
    for (let c = 0; c < width; c++) names[c] = row[c] == null ? '' : String(row[c]).trim();
    return { headerRow, names };
  }

  function normalizeHeaderNames(names) {
    const used = {};
    const out = [];
    for (let c = 0; c < names.length; c++) {
      let n = String(names[c] == null ? '' : names[c]).replace(/\s+/g, ' ').trim();
      if (!n) n = '列' + (c + 1);
      let base = n, k = 2;
      while (used[n]) { n = `${base}（${k}）`; k++; }
      used[n] = true;
      out.push(n);
    }
    return out;
  }

  function createSheet(name, aoa, forcedHeader) {
    const cleanRows = (aoa || []).map(row => {
      if (!Array.isArray(row)) return [];
      return row.map(v => {
        if (v == null) return '';
        if (isDate(v)) return v;
        if (typeof v === 'string') {
          const s = v.replace(/\u0000/g, '').replace(/\r\n/g, '\n');
          return s;
        }
        return v;
      });
    }).filter((row, i, arr) => {
      // 尾部整行全空去掉；中间空行保留
      if (i < arr.length - 1) return true;
      return row.some(v => v !== '' && v != null);
    });

    const width = Math.min(200, Math.max(1, cleanRows.reduce((m, r) => Math.max(m, r.length), 0)));
    cleanRows.forEach(r => { while (r.length < width) r.push(''); });

    let headerRow = forcedHeader, dataStart;
    if (typeof forcedHeader === 'number' && cleanRows[forcedHeader]) {
      dataStart = forcedHeader + 1;
    } else {
      const d = detectHeader(cleanRows);
      headerRow = d.headerRow; dataStart = d.headerRow + 1;
      if (d.names) cleanRows[headerRow] = d.names;
    }
    const names = normalizeHeaderNames((cleanRows[headerRow] || []).slice(0, width));
    cleanRows[headerRow] = names.concat(new Array(Math.max(0, width - names.length)).fill(''));

    const sheet = {
      name: name || '工作表',
      aoa: cleanRows,
      headerRow,
      dataStart,
      cols: [],
      viewRows: [],
      filtered: false,
      style: null,
      summaryRows: new Set(),
      widths: [],
      _types: null
    };
    refreshCols(sheet);
    resetView(sheet);
    refreshCols(sheet);
    return sheet;
  }

  function resetView(sheet) {
    const rows = [];
    for (let r = sheet.dataStart; r < sheet.aoa.length; r++) {
      const row = sheet.aoa[r] || [];
      if (row.some(v => v !== '' && v != null)) rows.push(r);
    }
    sheet.viewRows = rows;
    sheet.filtered = false;
  }

  function rowIsEmpty(sheet, r) {
    return !(sheet.aoa[r] || []).some(v => v !== '' && v != null);
  }

  function computeColType(sheet, c) {
    let n = 0, d = 0, t = 0, total = 0;
    const rows = sheet.viewRows && sheet.viewRows.length ? sheet.viewRows : [];
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      if (isSummaryRow(sheet, r)) continue;
      const v = (sheet.aoa[r] || [])[c];
      if (v == null || v === '') continue;
      total++;
      if (isDate(v)) { d++; continue; }
      if (typeof v === 'number') { n++; continue; }
      const s = String(v).trim();
      if (!isNaN(toNumber(s)) && /^[¥￥$+-]?[0-9][0-9,，.]*(%|％)?$/.test(s)) n++;
      else if (looksLikeDate(s)) d++;
      else t++;
    }
    if (!total) return 'text';
    if (n / total >= 0.65 && n >= d) return 'number';
    if (d / total >= 0.65) return 'date';
    return 'text';
  }

  function refreshCols(sheet) {
    const headers = sheet.aoa[sheet.headerRow] || [];
    const width = Math.max(1, headers.length);
    const old = sheet.cols || [];
    sheet.cols = [];
    for (let c = 0; c < width; c++) {
      const type = computeColType(sheet, c);
      sheet.cols.push({ index: c, name: headers[c] || ('列' + (c + 1)), type, width: 0 });
    }
    if (!sheet.widths || sheet.widths.length !== width) {
      sheet.widths = [];
      for (let c = 0; c < width; c++) {
        let w = 118;
        const name = String(sheet.cols[c].name || '');
        w = Math.max(w, Math.min(260, 34 + name.length * (name.match(/[\u4e00-\u9fa5]/) ? 14 : 8)));
        // 采样 8 行估宽
        const rows = (sheet.viewRows || []).slice(0, 8);
        for (const r of rows) {
          const v = fmtCell((sheet.aoa[r] || [])[c], sheet.cols[c].type);
          const len = String(v).length;
          w = Math.max(w, Math.min(300, 30 + len * (String(v).match(/[\u4e00-\u9fa5]/) ? 13 : 7.5)));
        }
        sheet.widths.push(Math.round(w));
      }
    }
    sheet._types = null;
    return sheet.cols;
  }

  function invalidateSheet(sheet) {
    sheet._types = null;
    refreshCols(sheet);
  }

  function dataRowCount(sheet) {
    let n = 0;
    for (let r = sheet.dataStart; r < sheet.aoa.length; r++) if (!rowIsEmpty(sheet, r)) n++;
    return n;
  }

  function totalColCount(sheet) { return (sheet.aoa[sheet.headerRow] || []).length; }

  App.sheetApi = {
    createSheet, refreshCols, resetView, invalidateSheet, dataRowCount, totalColCount,
    rowIsEmpty, isSummaryRow, detectHeader, normalizeHeaderNames, computeColType
  };

  /* ---------------- 撤销 ---------------- */
  function pushUndo(label, before) {
    if (!before) return;
    state.undo.push({ label, before, after: cloneSheet(before.si) });
    if (state.undo.length > 20) state.undo.shift();
    state.redo = [];
    updateUndoButtons();
  }
  function beginEdit(label) {
    if (!state.wb) return null;
    state.pendingSnapshot = { label: label || '编辑', snap: cloneSheet(activeIndex()) };
    return state.pendingSnapshot;
  }
  function commitEdit() {
    const p = state.pendingSnapshot;
    state.pendingSnapshot = null;
    if (!p) return;
    const after = cloneSheet(p.snap.si);
    const same = deepEqual(p.snap.aoa, after.aoa) && p.snap.headerRow === after.headerRow &&
      deepEqual(p.snap.viewRows, after.viewRows);
    if (same) return;
    state.undo.push({ label: p.label, before: p.snap, after });
    if (state.undo.length > 20) state.undo.shift();
    state.redo = [];
    updateUndoButtons();
  }
  function cancelEdit() { state.pendingSnapshot = null; }

  function applySnapshot(s) {
    if (!state.wb || !state.wb.sheets[s.si]) return;
    const sh = state.wb.sheets[s.si];
    sh.aoa = cloneAoa(s.aoa);
    sh.headerRow = s.headerRow;
    sh.dataStart = s.dataStart;
    sh.viewRows = s.viewRows.slice();
    sh.filtered = !!s.filtered;
    sh.style = s.style ? JSON.parse(JSON.stringify(s.style)) : null;
    sh.summaryRows = new Set(s.summaryRows || []);
    sh.widths = [];
    refreshCols(sh);
    state.wb.active = s.si;
    if (App.populateSheets) App.populateSheets();
    App.grid && App.grid.renderAll();
  }
  function undo() {
    if (!state.undo.length) { App.toast && App.toast('没有可以撤销的操作了', 'warn'); return; }
    const entry = state.undo.pop();
    const current = cloneSheet(entry.before.si);
    applySnapshot(entry.before);
    state.redo.push({ label: entry.label, before: entry.before, after: current });
    updateUndoButtons();
    App.toast && App.toast('已撤销：' + entry.label);
  }
  function redo() {
    if (!state.redo.length) { App.toast && App.toast('没有可以还原的操作了', 'warn'); return; }
    const entry = state.redo.pop();
    const current = cloneSheet(entry.after.si);
    applySnapshot(entry.after);
    state.undo.push({ label: entry.label, before: current, after: entry.after });
    updateUndoButtons();
    App.toast && App.toast('已还原：' + entry.label);
  }
  function updateUndoButtons() {
    const u = $('#btnUndo'), r = $('#btnRedo');
    if (u) u.disabled = !state.undo.length;
    if (r) r.disabled = !state.redo.length;
  }
  App.undo = undo; App.redo = redo; App.beginEdit = beginEdit; App.commitEdit = commitEdit; App.cancelEdit = cancelEdit; App.pushUndo = pushUndo;

  /* ---------------- 导入 ---------------- */
  function readAsArrayBuffer(file) {
    return new Promise((res, rej) => {
      const fr = new FileReader();
      fr.onload = () => res(fr.result); fr.onerror = rej; fr.readAsArrayBuffer(file);
    });
  }
  function readAsText(file, encoding) {
    return new Promise((res, rej) => {
      const fr = new FileReader();
      fr.onload = () => res(fr.result); fr.onerror = rej;
      fr.readAsText(file, encoding || 'utf-8');
    });
  }

  async function parseFile(file) {
    const ext = (file.name.split('.').pop() || '').toLowerCase();
    let wb;
    if (ext === 'csv' || ext === 'txt') {
      let text = await readAsText(file, 'utf-8');
      if (text.includes('\uFFFD')) {
        try {
          const buf = await readAsArrayBuffer(file);
          text = new TextDecoder('gbk').decode(new Uint8Array(buf));
        } catch (e) { /* ignore */ }
      }
      wb = XLSX.read(text, { type: 'string', cellDates: true, raw: true, codepage: 936 });
    } else {
      const buf = await readAsArrayBuffer(file);
      wb = XLSX.read(buf, { type: 'array', cellDates: true, cellNF: false, cellText: false });
    }
    const sheets = [];
    const names = wb.SheetNames || [];
    names.forEach((nm, idx) => {
      const ws = wb.Sheets[nm];
      if (!ws) return;
      let aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', blankrows: true });
      if (!aoa.length) aoa = [['列1']];
      sheets.push(createSheet(names.length > 1 ? nm : (ext === 'csv' ? file.name.replace(/\.[^.]+$/, '') : nm), aoa));
    });
    if (!sheets.length) throw new Error('这个文件里没有可读的工作表');
    return { sheets, fileName: file.name, ext };
  }

  async function openFile(file) {
    if (!file) return;
    if (!window.XLSX) { App.toast && App.toast('表格引擎还没加载好，请刷新页面再试', 'err'); return; }
    setLoading(true, '正在读表…', file.name);
    try {
      const { sheets, fileName, ext } = await parseFile(file);
      state.wb = {
        fileName,
        base: fileName.replace(/\.[^.]+$/, ''),
        ext,
        sheets,
        active: 0,
        sourceSize: file.size
      };
      state.undo = []; state.redo = [];
      state.selection = null;
      state.search = { q: '', matches: [], index: -1 };
      const sh = sheets[0];
      // 默认落在第一个有数据的表
      const firstData = sheets.findIndex(s => dataRowCount(s) > 0);
      state.wb.active = firstData >= 0 ? firstData : 0;
      saveRecent({ name: fileName, time: Date.now(), rows: dataRowCount(sheets[state.wb.active]), cols: totalColCount(sheets[state.wb.active]) });
      setLoading(false);
      App.showTable && App.showTable();
      App.toast && App.toast(`已载入：${sheets.length} 个工作表 · ${dataRowCount(sh)} 行 × ${totalColCount(sh)} 列`, 'ok');
    } catch (err) {
      setLoading(false);
      console.error(err);
      App.toast && App.toast('读取失败：' + (err.message || err), 'err');
      App.dialog && App.dialog.alert('打不开这个文件', '请确认它是正常的 .xlsx / .xls / .csv 文件，并且没有加密。如果文件很大，先等一会儿再试。');
    }
  }
  App.openFile = openFile;

  function setLoading(on, title, sub) {
    state.loading = on;
    const old = $('#loadingMask');
    if (!on) { if (old) old.remove(); return; }
    if (old) return;
    const mask = document.createElement('div');
    mask.id = 'loadingMask'; mask.className = 'loading-mask';
    mask.innerHTML = `<div class="loading-box"><div class="spinner"></div><b>${esc(title || '正在处理…')}</b><p>${esc(sub || '')}</p></div>`;
    document.body.appendChild(mask);
  }
  App.setLoading = setLoading;

  /* ---------------- 导出 ---------------- */
  function themeExportPalette() {
    const th = THEMES[state.theme] || THEMES.rose;
    const header = th.accent2 || th.accent;
    return {
      header: header.replace('#', ''),
      headerInk: 'FFFFFF',
      zebra: 'F8F3F5',
      border: 'DDD3D7',
      title: (th.title || th.accent2).replace('#', ''),
      muted: '8A7B81'
    };
  }

  function ensureCell(ws, r, c) {
    const addr = XLSX.utils.encode_cell({ r, c });
    if (!ws[addr]) ws[addr] = { t: 's', v: '' };
    return ws[addr];
  }
  function styleCell(cell, s) {
    if (!cell) return;
    cell.s = s;
  }
  function applySheetStyle(ws, aoa, headerRow, palette, opts) {
    opts = opts || {};
    const range = XLSX.utils.decode_range(ws['!ref'] || 'A1:A1');
    const border = { top: { style: 'thin', color: { rgb: palette.border } }, bottom: { style: 'thin', color: { rgb: palette.border } }, left: { style: 'thin', color: { rgb: palette.border } }, right: { style: 'thin', color: { rgb: palette.border } } };
    for (let r = range.s.r; r <= range.e.r; r++) {
      for (let c = range.s.c; c <= range.e.c; c++) {
        const cell = ensureCell(ws, r, c);
        const isHeader = r === headerRow;
        const isTitle = r < headerRow;
        const isSummary = isTotalText((aoa[r] || [])[c]);
        const base = { font: { name: 'Microsoft YaHei', sz: 10.5, color: { rgb: isTitle ? palette.title : '463C40' } }, alignment: { vertical: 'center', wrapText: false }, border };
        if (isHeader) {
          base.font = { name: 'Microsoft YaHei', sz: 10.5, bold: true, color: { rgb: palette.headerInk } };
          base.fill = { fgColor: { rgb: palette.header } };
          base.alignment = { vertical: 'center', horizontal: 'center', wrapText: false };
        } else if (isSummary) {
          base.font = { name: 'Microsoft YaHei', sz: 10.5, bold: true, color: { rgb: palette.title } };
          base.fill = { fgColor: { rgb: 'F7EEF1' } };
        } else if (opts.zebra && r > headerRow && (r - headerRow) % 2 === 0) {
          base.fill = { fgColor: { rgb: palette.zebra } };
        }
        if (typeof cell.v === 'number') base.alignment = { vertical: 'center', horizontal: 'right' };
        if (isDate(cell.v)) { base.alignment = { vertical: 'center', horizontal: 'center' }; base.numFmt = 'yyyy-mm-dd'; }
        cell.s = base;
      }
    }
    if (opts.colWidths) ws['!cols'] = opts.colWidths.map(w => ({ wch: Math.max(8, Math.round(w / 7)) }));
  }

  function buildWorkbook(opts) {
    opts = opts || {};
    const src = state.wb;
    const out = XLSX.utils.book_new();
    const palette = themeExportPalette();
    src.sheets.forEach((sh, si) => {
      let aoa;
      if (opts.viewOnly && si === src.active) {
        aoa = [sh.aoa[sh.headerRow] || []].concat((sh.viewRows || []).map(r => sh.aoa[r] || []));
      } else {
        aoa = cloneAoa(sh.aoa);
      }
      const ws = XLSX.utils.aoa_to_sheet(aoa);
      applySheetStyle(ws, aoa, opts.viewOnly && si === src.active ? 0 : sh.headerRow, palette, { zebra: opts.zebra !== false, colWidths: sh.widths });
      const range = XLSX.utils.decode_range(ws['!ref'] || 'A1:A1');
      ws['!autofilter'] = { ref: XLSX.utils.encode_range({ s: { r: opts.viewOnly && si === src.active ? 0 : sh.headerRow, c: 0 }, e: { r: range.e.r, c: range.e.c } }) };
      XLSX.utils.book_append_sheet(out, ws, sanitizeName(sh.name).slice(0, 31) || ('Sheet' + (si + 1)));
    });
    return out;
  }
  App.buildWorkbook = buildWorkbook;

  function saveWorkbook(mode) {
    if (!state.wb) return;
    let base = state.wb.base || '表格小助理';
    let name;
    if (mode === 'copy') {
      App.dialog.prompt('另存为', '给新文件起个名字', base + '-改').then(v => {
        if (v == null || !v.trim()) return;
        bashSave(v.trim(), false);
      });
      return;
    }
    bashSave(base + '-改', false);
  }
  function bashSave(name, viewOnly) {
    try {
      const wb = buildWorkbook({ viewOnly: !!viewOnly });
      const buf = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
      downloadArrayBuffer(buf, sanitizeName(name || '表格小助理') + '.xlsx');
      App.toast && App.toast('已导出 Excel：' + sanitizeName(name) + '.xlsx', 'ok');
    } catch (e) {
      console.error(e);
      App.toast && App.toast('导出失败：' + e.message, 'err');
    }
  }
  function exportCsv() {
    if (!state.wb) return;
    const sh = activeSheet();
    const aoa = [sh.aoa[sh.headerRow] || []].concat((sh.viewRows || []).map(r => sh.aoa[r] || []));
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const csv = XLSX.utils.sheet_to_csv(ws, { FS: ',', RS: '\n' });
    downloadBlob(new Blob(['\ufeff' + csv], { type: 'text/csv;charset=utf-8' }), sanitizeName(state.wb.base + '-当前视图') + '.csv');
    App.toast && App.toast('已导出 CSV（当前视图）', 'ok');
  }
  App.saveWorkbook = saveWorkbook;
  App.bashSave = bashSave;
  App.exportCsv = exportCsv;

  /* ---------------- 弹窗 / 提示 ---------------- */
  function toast(msg, kind, ms) {
    $$('.toast').forEach(t => t.remove());
    const el = document.createElement('div');
    el.className = 'toast ' + (kind || '');
    el.textContent = msg;
    document.body.appendChild(el);
    setTimeout(() => { el.style.opacity = '0'; el.style.transition = 'opacity .2s'; setTimeout(() => el.remove(), 250); }, ms || (kind === 'err' ? 4200 : 2600));
  }
  App.toast = toast;

  function closeModal() {
    if (!state.modal) return;
    const ov = state.modal;
    ov.classList.add('closing');
    setTimeout(() => ov.remove(), 150);
    state.modal = null;
    document.removeEventListener('keydown', escModalKey);
  }
  function escModalKey(e) {
    if (e.key === 'Escape' && state.modal) {
      if (document.activeElement && /INPUT|SELECT|TEXTAREA/.test(document.activeElement.tagName)) {
        if (document.activeElement.dataset && document.activeElement.dataset.noEsc === '1') return;
      }
      closeModal();
    }
  }

  /**
   * openModal({title, sub, body, size, footer:[{text,kind,id,onClick,left}], onMount})
   * body 可为 HTML 字符串或 DOM 节点
   */
  function openModal(cfg) {
    closeModal();
    const ov = document.createElement('div');
    ov.className = 'overlay';
    const sizeCls = cfg.size === 'lg' ? ' lg' : cfg.size === 'xl' ? ' xl' : cfg.size === 'sm' ? ' sm' : '';
    const foot = (cfg.footer || []).map(f => {
      if (f.left) return `<div class="left">${f.left}</div>`;
      return `<button class="btn ${f.kind || ''}" data-foot="${esc(f.id || '')}" ${f.disabled ? 'disabled' : ''}>${esc(f.text)}</button>`;
    }).join('');
    ov.innerHTML = `
      <div class="modal${sizeCls}" role="dialog" aria-modal="true">
        <div class="modal-head">
          <div class="tt"><h2>${cfg.title || ''}</h2>${cfg.sub ? `<p>${cfg.sub}</p>` : ''}</div>
          <button class="modal-close" data-close="1" aria-label="关闭">✕</button>
        </div>
        <div class="modal-body">${typeof cfg.body === 'string' ? cfg.body : ''}</div>
        ${foot ? `<div class="modal-foot">${foot}</div>` : ''}
      </div>`;
    document.body.appendChild(ov);
    state.modal = ov;
    if (typeof cfg.body !== 'string' && cfg.body instanceof Node) {
      $('.modal-body', ov).innerHTML = '';
      $('.modal-body', ov).appendChild(cfg.body);
    }
    ov.addEventListener('mousedown', e => { if (e.target === ov) closeModal(); });
    const closeBtn = $('[data-close]', ov);
    if (closeBtn) closeBtn.addEventListener('click', closeModal);
    (cfg.footer || []).forEach(f => {
      if (f.left || !f.id) return;
      const b = $('[data-foot="' + f.id + '"]', ov);
      if (b) b.addEventListener('click', () => f.onClick && f.onClick(closeModal, ov));
    });
    document.addEventListener('keydown', escModalKey);
    if (cfg.onMount) setTimeout(() => cfg.onMount(ov, closeModal), 0);
    return { el: ov, close: closeModal };
  }
  App.openModal = openModal;
  App.closeModal = closeModal;

  function dialogConfirm(title, message, opts) {
    opts = opts || {};
    return new Promise(resolve => {
      openModal({
        title, size: 'sm', body: `<p style="margin:2px 0 8px;font-size:13px;line-height:1.75;color:var(--ink2)">${message}</p>`,
        footer: [
          { text: opts.cancelText || '取消', id: 'c', onClick: close => { close(); resolve(false); } },
          { text: opts.okText || '确定', kind: 'primary', id: 'ok', onClick: close => { close(); resolve(true); } }
        ]
      });
    });
  }
  function dialogAlert(title, message) {
    openModal({
      title, size: 'sm', body: `<p style="margin:2px 0 8px;font-size:13px;line-height:1.8;color:var(--ink2)">${message}</p>`,
      footer: [{ text: '知道了', kind: 'primary', id: 'ok', onClick: close => close() }]
    });
  }
  function dialogPrompt(title, label, value, opts) {
    opts = opts || {};
    return new Promise(resolve => {
      openModal({
        title, size: 'sm',
        body: `<div class="field"><label>${esc(label)}</label><input class="input" id="dlgPrompt" value="${esc(value || '')}" autocomplete="off"></div>`,
        footer: [
          { text: '取消', id: 'c', onClick: close => { close(); resolve(null); } },
          { text: opts.okText || '确定', kind: 'primary', id: 'ok', onClick: close => { const v = $('#dlgPrompt', state.modal).value; close(); resolve(v); } }
        ],
        onMount: (ov) => {
          const inp = $('#dlgPrompt', ov);
          inp.focus(); inp.select();
          inp.addEventListener('keydown', e => {
            if (e.key === 'Enter') { const v = inp.value; closeModal(); resolve(v); }
          });
        }
      });
    });
  }
  App.dialog = { confirm: dialogConfirm, alert: dialogAlert, prompt: dialogPrompt };
  App.guard = (fn) => function () { if (!App.state.wb) { toast('先打开一张表格吧', 'warn'); return; } return fn.apply(this, arguments); };

  /* ---------------- 通用小控件 ---------------- */
  function bindTabs(root, onChange) {
    const tabs = $$('.tab', root), panels = $$('.tab-panel', root);
    tabs.forEach((t, i) => t.addEventListener('click', () => {
      tabs.forEach(x => x.classList.remove('active')); panels.forEach(x => x.classList.remove('active'));
      t.classList.add('active'); if (panels[i]) panels[i].classList.add('active');
      if (onChange) onChange(i);
    }));
  }
  function optionList(cols, sel, opts) {
    opts = opts || {};
    let html = opts.all ? `<option value="__all">${opts.allLabel || '全部列'}</option>` : '';
    (cols || []).forEach(c => {
      html += `<option value="${c.index}" ${String(sel) === String(c.index) ? 'selected' : ''}>${esc(c.name)}</option>`;
    });
    return html;
  }
  function checkboxList(cols, sel, name) {
    return (cols || []).map(c => `<label class="check"><input type="checkbox" name="${name}" value="${c.index}" ${sel && sel.includes(c.index) ? 'checked' : ''}><span>${esc(c.name)}</span></label>`).join('');
  }
  App.ui = { bindTabs, optionList, checkboxList, closeModal };
  App.themes = THEMES;

  loadSettings();
  applyTheme(state.theme);
  window.addEventListener('DOMContentLoaded', () => {
    applyTheme(state.theme);
    updateUndoButtons();
  });
})();
