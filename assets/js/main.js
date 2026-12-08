/* 表格小助理 · 入口
 * 首页、顶栏、侧栏、文件导入、快捷键、页面切换
 */
(function () {
  'use strict';
  const App = window.App;
  const U = App.util;
  const $ = U.$;
  const $$ = U.$$;
  const esc = U.esc;

  const state = App.state;
  let tipIndex = -1;

  function sheet() { return App.activeSheet(); }
  function hasWb() { return !!state.wb; }
  function needWb(fn) {
    return function () {
      if (!state.wb) { App.toast('先打开一张表格吧', 'warn'); return; }
      return fn.apply(this, arguments);
    };
  }

  /* ---------------- 页面切换 ---------------- */
  function showTable() {
    state.page = 'table';
    const home = $('#homePage'), table = $('#tablePage');
    if (home) home.style.display = 'none';
    if (table) table.style.display = '';
    populateSheets();
    updateChrome();
    if (sheet()) App.grid.renderAll();
    const body = $('#gridBody'); if (body) body.scrollTop = 0;
  }
  App.showTable = showTable;

  function showHome() {
    state.page = 'home';
    const home = $('#homePage'), table = $('#tablePage');
    if (home) home.style.display = '';
    if (table) table.style.display = 'none';
    renderHome();
    updateChrome();
  }
  App.showHome = showHome;

  function updateChrome() {
    const wb = state.wb;
    const fileEl = $('#topFile');
    if (fileEl) fileEl.textContent = wb ? (wb.fileName + ' · ' + (sheet() ? sheet().name : '') + (state.dirty ? ' · 已修改' : '')) : '还没有打开文件';
    document.title = wb ? (wb.base + ' · 表格小助理') : '表格小助理 · Excel Studio';
    const btnOpen = $('#btnOpen'); if (btnOpen) btnOpen.disabled = false;
    const sel = $('#sheetSelect');
    if (sel) sel.disabled = !wb;
    ['#btnSave', '#btnSaveAs', '#btnExport', '#btnReport'].forEach(id => {
      const b = $(id); if (b) b.disabled = !wb;
    });
  }
  App.updateChrome = updateChrome;
  App.markDirty = function () { state.dirty = true; updateChrome(); };

  // 统一在提交后标记“已修改”，并把文件名同步到顶部
  const rawCommit = App.commitEdit;
  App.commitEdit = function () {
    rawCommit();
    if (state.wb) { state.dirty = true; updateChrome(); }
  };

  /* ---------------- 首页 ---------------- */
  function renderHome() {
    const name = state.settings.name || '任俊荣';
    const now = new Date();
    const hour = now.getHours();
    const greet = hour < 6 ? '凌晨好' : hour < 11 ? '早上好' : hour < 14 ? '中午好' : hour < 18 ? '下午好' : '晚上好';
    const g = $('#homeGreeting');
    if (g) g.innerHTML = `${greet}，<em>${esc(name)}</em>`;
    const d = $('#homeDate'), w = $('#homeWeek');
    if (d) d.textContent = `${now.getMonth() + 1} 月 ${now.getDate()} 日`;
    if (w) w.textContent = '星期' + '日一二三四五六'[now.getDay()];
    const sub = $('#homeSub');
    if (sub) sub.textContent = state.page === 'home' && state.wb ? `「${state.wb.fileName}」还开着，随时可以回去继续。` : '今天想把哪张表收拾干净？打开一个 Excel，剩下的交给小助理。';
    const bg = $('#homeBg');
    if (bg) {
      const b = BACKGROUNDS.find(x => x.file === state.bg.file) || BACKGROUNDS[0];
      bg.style.backgroundImage = `url("assets/img/backgrounds/${b.file}")`;
      bg.style.opacity = state.bg.intensity === 'deep' ? '1' : state.bg.intensity === 'normal' ? '.82' : '.62';
    }
    const tip = $('#homeTip');
    if (tip) {
      const day = Math.floor((Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()) / 86400000));
      if (tipIndex < 0) tipIndex = day % TIPS.length;
      tip.textContent = TIPS[tipIndex];
    }
    const recent = $('#recentLine');
    if (recent) {
      try {
        const r = JSON.parse(localStorage.getItem('manyi.tables.recent') || 'null');
        if (r && r.name) {
          recent.innerHTML = `<span>上次打开：<b style="color:var(--ink2)">${esc(r.name)}</b> · ${r.rows || 0} 行 × ${r.cols || 0} 列</span><button id="recentOpen">再打开一个</button>`;
          const b = $('#recentOpen', recent); if (b) b.addEventListener('click', openPicker);
        } else {
          recent.innerHTML = '<span>第一次用？建议先点「模板库」拿一张现成的表试试。</span>';
        }
      } catch (e) { /* ignore */ }
    }
    const nameBtn = $('#btnSetName');
    if (nameBtn) nameBtn.textContent = '称呼：' + name;
  }
  App.renderHome = renderHome;

  /* ---------------- 文件 ---------------- */
  function openPicker() { const inp = $('#fileInput'); if (inp) { inp.value = ''; inp.click(); } }
  function openFirst(files) {
    if (!files || !files.length) return;
    App.openFile(files[0]);
  }

  function bindDrop(el) {
    if (!el) return;
    ['dragenter', 'dragover'].forEach(ev => el.addEventListener(ev, e => {
      e.preventDefault(); e.stopPropagation(); el.classList.add('over');
    }));
    ['dragleave', 'dragend'].forEach(ev => el.addEventListener(ev, e => {
      e.preventDefault(); e.stopPropagation(); el.classList.remove('over');
    }));
    el.addEventListener('drop', e => {
      e.preventDefault(); e.stopPropagation(); el.classList.remove('over');
      const files = e.dataTransfer && e.dataTransfer.files;
      if (files && files.length) openFirst(files);
    });
  }

  /* ---------------- 侧栏 / 顶栏动作 ---------------- */
  function quickDedupe() {
    if (!state.wb) return;
    App.beginEdit('删除重复行');
    const s = sheet();
    const seen = new Set(), drop = [];
    for (const r of s.viewRows) {
      if (App.sheetApi.isSummaryRow(s, r)) continue;
      const row = s.aoa[r] || [];
      const key = row.map(v => U.cellText(v).trim()).join('\u0001');
      if (!key.replace(/\u0001/g, '')) continue;
      if (seen.has(key)) drop.push(r); else seen.add(key);
    }
    if (!drop.length) { App.cancelEdit(); App.toast('没有发现完全重复的行', 'warn'); return; }
    drop.sort((a, b) => b - a).forEach(r => s.aoa.splice(r, 1));
    App.sheetApi.refreshCols(s); App.sheetApi.resetView(s);
    App.commitEdit(); App.grid.renderAll();
    App.toast(`删除了 ${drop.length} 行重复数据`, 'ok');
  }

  function quickDeleteEmpty() {
    if (!state.wb) return;
    App.beginEdit('删除整行全空');
    const s = sheet();
    let removed = 0;
    for (let r = s.aoa.length - 1; r >= s.dataStart; r--) {
      const row = s.aoa[r] || [];
      if (!row.some(v => v !== '' && v != null)) { s.aoa.splice(r, 1); removed++; }
    }
    if (!removed) { App.cancelEdit(); App.toast('没有整行全空的数据', 'warn'); return; }
    App.sheetApi.refreshCols(s); App.sheetApi.resetView(s);
    App.commitEdit(); App.grid.renderAll();
    App.toast(`删除了 ${removed} 行全空数据`, 'ok');
  }

  function reheader() {
    if (!state.wb) return;
    App.beginEdit('重新识别表头');
    const s = sheet();
    const copy = U.cloneAoa(s.aoa);
    const d = App.sheetApi.detectHeader(copy);
    s.aoa = copy;
    s.headerRow = d.headerRow;
    s.dataStart = d.headerRow + 1;
    App.sheetApi.refreshCols(s); App.sheetApi.resetView(s);
    App.commitEdit(); App.grid.renderAll();
    App.toast(`表头重新识别在第 ${d.headerRow + 1} 行`, 'ok');
  }

  const ACTIONS = {
    filterSort: needWb(() => App.tools.filterSort()),
    cleaning: needWb(() => App.tools.cleaning()),
    stats: needWb(() => App.tools.stats()),
    summary: needWb(() => App.tools.bottomSummary()),
    beautify: needWb(() => App.tools.beautify()),
    dedupe: needWb(quickDedupe),
    deleteEmpty: needWb(quickDeleteEmpty),
    reheader: needWb(reheader),
    findReplace: needWb(() => App.tools.findReplace()),
    pivot: needWb(() => App.tools.pivot()),
    condStat: needWb(() => App.tools.condStat()),
    calcColumn: needWb(() => App.tools.calcColumn()),
    rowMath: needWb(() => App.tools.rowMath()),
    columnStats: needWb(() => App.tools.columnStats(selCol())),
    typeConvert: needWb(() => App.tools.typeConvert(selCol())),
    batchEdit: needWb(() => App.tools.batchEdit()),
    moreMenu: needWb(() => App.tools.moreMenu()),
    templates: () => App.tools.templates(),
    guide: () => App.tools.guide(),
    backgrounds: () => App.tools.backgrounds(),
    appearance: () => App.tools.appearance()
  };
  function selCol() { return state.selection ? state.selection.c1 : 0; }

  function bindActions(root) {
    $$('[data-act]', root || document).forEach(b => {
      b.addEventListener('click', e => {
        e.preventDefault();
        const fn = ACTIONS[b.dataset.act];
        if (fn) fn();
      });
    });
  }

  function populateSheets() {
    const sel = $('#sheetSelect');
    if (!sel) return;
    if (!state.wb) { sel.innerHTML = ''; sel.disabled = true; return; }
    sel.disabled = false;
    sel.innerHTML = state.wb.sheets.map((s, i) => `<option value="${i}" ${i === state.wb.active ? 'selected' : ''}>${esc(s.name)}</option>`).join('');
    sel.value = String(state.wb.active);
  }
  App.populateSheets = populateSheets;

  /* ---------------- 初始化 ---------------- */
  document.addEventListener('DOMContentLoaded', () => {
    renderHome();
    bindActions(document);
    bindDrop($('#dropZone'));
    const home = $('#homePage'), table = $('#tablePage');
    if (home) bindDrop(home);
    if (table) bindDrop(table);

    const openBtn = $('#btnOpen'); if (openBtn) openBtn.addEventListener('click', openPicker);
    const openHome = $('#btnOpenHome'); if (openHome) openHome.addEventListener('click', openPicker);
    const fileInput = $('#fileInput');
    if (fileInput) fileInput.addEventListener('change', e => openFirst(e.target.files));

    const btnHome = $('#btnHome'); if (btnHome) btnHome.addEventListener('click', showHome);
    const undo = $('#btnUndo'); if (undo) undo.addEventListener('click', () => App.undo());
    const redo = $('#btnRedo'); if (redo) redo.addEventListener('click', () => App.redo());

    const save = $('#btnSave'); if (save) save.addEventListener('click', () => {
      if (!state.wb) return;
      App.bashSave(state.wb.base + '-改', false);
    });
    const saveAs = $('#btnSaveAs'); if (saveAs) saveAs.addEventListener('click', () => {
      if (!state.wb) return;
      App.saveWorkbook('copy');
    });
    const exp = $('#btnExport'); if (exp) exp.addEventListener('click', () => App.exportCsv());
    const rep = $('#btnReport'); if (rep) rep.addEventListener('click', needWb(() => App.tools.report()));
    const theme = $('#btnTheme'); if (theme) theme.addEventListener('click', () => App.tools.appearance());

    const sheetSel = $('#sheetSelect');
    if (sheetSel) sheetSel.addEventListener('change', () => App.grid.switchSheet(+sheetSel.value));

    const tbDedupe = $('#tbDedupe'); if (tbDedupe) tbDedupe.addEventListener('click', needWb(quickDedupe));
    const tbEmpty = $('#tbEmpty'); if (tbEmpty) tbEmpty.addEventListener('click', needWb(quickDeleteEmpty));
    const tbSummary = $('#tbSummary'); if (tbSummary) tbSummary.addEventListener('click', needWb(() => App.tools.bottomSummary()));
    const tbHeader = $('#tbHeader'); if (tbHeader) tbHeader.addEventListener('click', needWb(reheader));
    const tbBeautify = $('#tbBeautify'); if (tbBeautify) tbBeautify.addEventListener('click', needWb(() => App.tools.beautify()));

    const nameBtn = $('#btnSetName');
    if (nameBtn) nameBtn.addEventListener('click', () => {
      App.dialog.prompt('怎么称呼你？', '首页问候会用这个名字', state.settings.name || '任俊荣').then(v => {
        if (v == null || !v.trim()) return;
        state.settings.name = v.trim().slice(0, 12);
        try { localStorage.setItem('manyi.tables.name', state.settings.name); } catch (e) { }
        renderHome();
        App.toast('称呼已更新', 'ok');
      });
    });

    // 背景保存（工具弹窗会调用）
    App.saveBg = () => {
      try { localStorage.setItem('manyi.tables.bg', JSON.stringify(state.bg)); } catch (e) { }
      if (state.page === 'home') renderHome();
    };

    // 快捷键
    document.addEventListener('keydown', e => {
      const mod = e.ctrlKey || e.metaKey;
      if (!mod) return;
      const k = e.key.toLowerCase();
      if (k === 's') {
        e.preventDefault();
        if (state.wb) App.bashSave(state.wb.base + '-改', false);
        else App.toast('先打开一张表格', 'warn');
      } else if (k === 'o') {
        e.preventDefault(); openPicker();
      } else if (k === 'f') {
        e.preventDefault();
        if (state.page === 'table') { const inp = $('#searchInput'); if (inp) { inp.focus(); inp.select(); } }
      } else if (k === 'z' && !e.shiftKey) {
        e.preventDefault(); App.undo();
      } else if ((k === 'z' && e.shiftKey) || k === 'y') {
        e.preventDefault(); App.redo();
      }
    });

    // 初始化页面状态
    if (state.wb) showTable(); else showHome();
    updateChrome();
  });

  // 给 grid 的行列菜单和主页面共用
  App.actions = App.actions || {};
  App.actions.dedupe = quickDedupe;
  App.actions.deleteEmpty = quickDeleteEmpty;
  App.actions.reheader = reheader;
})();
