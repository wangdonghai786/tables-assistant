/* 表格小助理 · 表格视图
 * 虚拟滚动、选区、单元格编辑、搜索、右键菜单、行列操作
 */
(function () {
  'use strict';
  const App = window.App;
  const $ = App.util.$;
  const $$ = App.util.$$;
  const esc = App.util.esc;
  const fmtCell = App.util.fmtCell;
  const cloneAoa = App.util.cloneAoa;

  const ROW_H = () => (window.innerWidth <= 900 ? 32 : 34);
  const GUTTER = () => (window.innerWidth <= 900 ? 44 : 58);

  const grid = App.grid = {};
  let menuCtx = null;

  function sheet() { return App.activeSheet(); }
  function sel() { return App.state.selection; }

  function normSel() {
    const s = sel(); if (!s) return null;
    return { r1: Math.min(s.r1, s.r2), r2: Math.max(s.r1, s.r2), c1: Math.min(s.c1, s.c2), c2: Math.max(s.c1, s.c2) };
  }
  function colLeft(c) {
    let x = 0;
    const sh = sheet();
    for (let i = 0; i < c; i++) x += (sh.widths[i] || 120);
    return x;
  }
  function totalWidth() {
    const sh = sheet();
    return (sh.widths || []).reduce((a, b) => a + b, 0);
  }

  /* ---------------- 页面渲染 ---------------- */
  function renderAll() {
    const sh = sheet();
    if (!sh) return;
    renderSheetTabs();
    renderHead();
    renderBody();
    renderStatus();
    renderViewBanner();
    syncHeadScroll();
    updateSearchCount();
    const wrap = $('#gridEmpty');
    if (wrap) wrap.style.display = ((sh.viewRows || []).length ? 'none' : 'grid');
  }
  grid.renderAll = renderAll;

  function renderSheetTabs() {
    const box = $('#sheetTabs'); if (!box) return;
    const wb = App.state.wb;
    box.innerHTML = wb.sheets.map((s, i) =>
      `<button class="sheet-tab ${i === wb.active ? 'active' : ''}" data-sheet="${i}" title="${esc(s.name)}">${esc(s.name)}</button>`
    ).join('') + `<button class="sheet-tab add" data-addsheet="1" title="新建工作表">＋</button>`;
    $$('[data-sheet]', box).forEach(b => b.addEventListener('click', () => switchSheet(+b.dataset.sheet)));
    const add = $('[data-addsheet]', box);
    if (add) add.addEventListener('click', addSheet);
  }

  function switchSheet(i) {
    if (!App.state.wb || i === App.state.wb.active) return;
    App.state.wb.active = i;
    App.state.selection = null;
    App.state.search = { q: '', matches: [], index: -1 };
    const inp = $('#searchInput'); if (inp) inp.value = '';
    const selBox = $('#sheetSelect'); if (selBox) selBox.value = String(i);
    renderAll();
    if (App.populateSheets) App.populateSheets();
    App.grid.scrollTop(0);
    App.toast && App.toast('已切换到：' + App.state.wb.sheets[i].name);
  }
  grid.switchSheet = switchSheet;

  function addSheet() {
    App.dialog.prompt('新建工作表', '工作表名称', '新工作表').then(name => {
      if (name == null || !name.trim()) return;
      const sh = App.sheetApi.createSheet(name.trim(), [['列1', '列2', '列3', '列4', '列5', '列6'], ['', '', '', '', '', '']]);
      App.state.wb.sheets.push(sh);
      switchSheet(App.state.wb.sheets.length - 1);
      App.toast('已新建工作表：' + name.trim(), 'ok');
    });
  }
  grid.addSheet = addSheet;

  function renderHead() {
    const sh = sheet();
    const box = $('#headCells'); if (!box) return;
    let html = '';
    sh.cols.forEach(c => {
      const selected = sel() && normSel().c1 <= c.index && c.index <= normSel().c2;
      const typeLabel = c.type === 'number' ? '数字' : c.type === 'date' ? '日期' : '文本';
      html += `<div class="col-head ${selected ? 'sel' : ''}" data-col="${c.index}" style="width:${sh.widths[c.index]}px" title="${esc(c.name)} · ${typeLabel}">
        <span style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${esc(c.name)}</span>
        <span class="type">${typeLabel}</span>
        <span class="resize" data-resize="${c.index}"></span>
      </div>`;
    });
    if (!sh.cols.length) html = `<div class="col-head" style="width:160px">列1</div>`;
    box.innerHTML = html;
    $$('.col-head', box).forEach(el => {
      el.addEventListener('click', e => {
        if (e.target.dataset.resize) return;
        const c = +el.dataset.col;
        const vr = sel() ? sel().r1 : 0;
        setSelection(vr, c);
        App.state.selection = { r1: 0, c1: c, r2: Math.max(0, (sh.viewRows || []).length - 1), c2: c };
        renderBody(); renderHead();
      });
      el.addEventListener('contextmenu', e => {
        e.preventDefault();
        const c = +el.dataset.col;
        openColumnMenu(e.clientX, e.clientY, c);
      });
    });
    $$('[data-resize]', box).forEach(h => {
      h.addEventListener('mousedown', startResize);
      h.addEventListener('click', e => e.stopPropagation());
    });
  }

  function startResize(e) {
    e.preventDefault(); e.stopPropagation();
    const c = +e.currentTarget.dataset.resize;
    const sh = sheet();
    const startX = e.clientX, startW = sh.widths[c];
    document.body.style.cursor = 'col-resize';
    const move = ev => {
      sh.widths[c] = Math.max(64, Math.min(520, startW + ev.clientX - startX));
      const head = $('[data-col="' + c + '"]'); if (head) head.style.width = sh.widths[c] + 'px';
      renderBody();
    };
    const up = () => {
      document.body.style.cursor = '';
      document.removeEventListener('mousemove', move); document.removeEventListener('mouseup', up);
      renderHead(); renderBody();
    };
    document.addEventListener('mousemove', move); document.addEventListener('mouseup', up);
  }

  function renderBody() {
    const sh = sheet();
    const body = $('#gridBody'), canvas = $('#gridCanvas'), rowsBox = $('#gridRows');
    if (!body || !canvas || !rowsBox) return;
    const rows = sh.viewRows || [];
    const rh = ROW_H();
    canvas.style.height = Math.max(rows.length * rh, body.clientHeight) + 'px';
    canvas.style.width = (GUTTER() + totalWidth()) + 'px';
    const scrollTop = body.scrollTop;
    const start = Math.max(0, Math.floor(scrollTop / rh) - 6);
    const end = Math.min(rows.length, Math.ceil((scrollTop + body.clientHeight) / rh) + 6);
    const n = normSel();
    const hitSet = new Set((App.state.search.matches || []).map(m => m.r + ',' + m.c));
    let html = '';
    for (let vr = start; vr < end; vr++) {
      const ar = rows[vr];
      const row = sh.aoa[ar] || [];
      const isSum = App.sheetApi.isSummaryRow(sh, ar);
      const rowSel = n && n.r1 <= vr && vr <= n.r2;
      html += `<div class="g-row" data-row="${vr}" style="top:${vr * rh}px;height:${rh}px">`;
      html += `<div class="row-gutter ${rowSel && n.c1 === 0 && n.c2 === sh.cols.length - 1 ? 'sel' : ''}" data-gutter="${vr}" title="第 ${ar + 1} 行">${ar + 1}</div>`;
      for (let c = 0; c < sh.cols.length; c++) {
        const col = sh.cols[c];
        const v = row[c];
        const txt = fmtCell(v, col.type);
        const classes = ['g-cell'];
        if (col.type === 'number') classes.push('num');
        if (col.type === 'date') classes.push('date');
        if (isSum) classes.push('summary');
        if (n && n.r1 <= vr && vr <= n.r2 && n.c1 <= c && c <= n.c2) classes.push('sel');
        if (n && n.r1 === vr && n.r2 === vr && n.c1 === c && n.c2 === c) classes.push('active');
        if (hitSet.has(vr + ',' + c)) classes.push('hit');
        if (sh._dupFlags && sh._dupFlags.has(ar + ',' + c)) classes.push('dup');
        html += `<div class="${classes.join(' ')}" data-cell="${vr},${c}" style="width:${sh.widths[c]}px" title="${esc(txt)}">${esc(txt)}</div>`;
      }
      html += '</div>';
    }
    rowsBox.innerHTML = html;
    bindBodyEvents(rowsBox);
  }
  grid.renderBody = renderBody;

  function bindBodyEvents(box) {
    $$('.g-cell', box).forEach(el => {
      el.addEventListener('mousedown', e => {
        if (e.button !== 0) return;
        const [vr, c] = el.dataset.cell.split(',').map(Number);
        if (e.shiftKey && sel()) {
          App.state.selection.r2 = vr; App.state.selection.c2 = c;
          renderBody(); renderHead();
        } else {
          const cur = sel();
          // 已经选中这一格时不要再重绘，否则元素被替换，双击事件会丢失，导致无法进入编辑
          if (!(cur && cur.r1 === vr && cur.r2 === vr && cur.c1 === c && cur.c2 === c)) setSelection(vr, c);
        }
        startDrag(e, vr, c);
      });
      el.addEventListener('dblclick', () => {
        const [vr, c] = el.dataset.cell.split(',').map(Number);
        editCell(vr, c);
      });
      el.addEventListener('contextmenu', e => {
        e.preventDefault();
        const [vr, c] = el.dataset.cell.split(',').map(Number);
        if (!sel() || !pointInSel(vr, c)) setSelection(vr, c);
        openCellMenu(e.clientX, e.clientY, vr, c);
      });
    });
    $$('.row-gutter', box).forEach(el => {
      el.addEventListener('click', e => {
        const vr = +el.dataset.gutter;
        App.state.selection = { r1: vr, c1: 0, r2: vr, c2: sheet().cols.length - 1 };
        renderBody(); renderHead();
      });
      el.addEventListener('contextmenu', e => {
        e.preventDefault();
        const vr = +el.dataset.gutter;
        if (!sel() || !(normSel().r1 <= vr && vr <= normSel().r2)) {
          App.state.selection = { r1: vr, c1: 0, r2: vr, c2: sheet().cols.length - 1 };
          renderBody();
        }
        openRowMenu(e.clientX, e.clientY, vr);
      });
    });
  }

  function startDrag(e, vr, c) {
    if (e.button !== 0) return;
    const move = ev => {
      const el = document.elementFromPoint(ev.clientX, ev.clientY);
      const cell = el && el.closest ? el.closest('.g-cell') : null;
      if (!cell) return;
      const [r, cc] = cell.dataset.cell.split(',').map(Number);
      if (App.state.selection.r2 === r && App.state.selection.c2 === cc) return;
      App.state.selection.r2 = r; App.state.selection.c2 = cc;
      renderBody(); renderHead();
    };
    const up = () => { document.removeEventListener('mousemove', move); document.removeEventListener('mouseup', up); };
    document.addEventListener('mousemove', move); document.addEventListener('mouseup', up);
  }

  function pointInSel(vr, c) {
    const n = normSel(); if (!n) return false;
    return n.r1 <= vr && vr <= n.r2 && n.c1 <= c && c <= n.c2;
  }

  function setSelection(vr, c) {
    App.state.selection = { r1: vr, c1: c, r2: vr, c2: c };
    renderBody(); renderHead();
  }
  grid.setSelection = setSelection;

  function renderViewBanner() {
    const sh = sheet();
    const banner = $('#viewBanner'); if (!banner) return;
    if (!sh.filtered) { banner.classList.remove('show'); return; }
    banner.classList.add('show');
    banner.innerHTML = `<span>当前视图已调整：筛掉或排过序</span><span class="chip accent">显示 ${(sh.viewRows || []).length} 行</span><button class="btn small" id="clearViewBtn">恢复整表</button>`;
    const b = $('#clearViewBtn', banner);
    if (b) b.addEventListener('click', () => {
      App.beginEdit('恢复整表视图');
      App.sheetApi.resetView(sh);
      App.commitEdit();
      renderAll();
      App.toast('已恢复整表视图');
    });
  }
  grid.renderViewBanner = renderViewBanner;

  function renderStatus() {
    const sh = sheet(), wb = App.state.wb;
    if (!sh || !wb) return;
    const rows = (sh.viewRows || []).length;
    const cols = sh.cols.length;
    const size = estimateSize(sh);
    const headerInfo = `表头识别在第 ${sh.headerRow + 1} 行`;
    let html = `<span>已载入：[${esc(sh.name)}] · ${headerInfo}</span>`;
    if (sh.filtered) html += `<span class="warn">视图 ${rows} 行（原表 ${App.sheetApi.dataRowCount(sh)} 行）</span>`;
    html += `<div class="right"><span>${esc(wb.fileName)} / ${esc(sh.name)}</span><span>${rows} 行 × ${cols} 列</span><span>内存约 ${size}</span></div>`;
    const bar = $('#statusBar');
    if (bar) bar.innerHTML = html;
  }
  function estimateSize(sh) {
    let chars = 0, cells = 0;
    for (let r = sh.headerRow; r < Math.min(sh.aoa.length, sh.headerRow + 2000); r++) {
      for (const v of sh.aoa[r] || []) { cells++; chars += App.util.cellText(v).length; }
    }
    const bytes = chars * 2 + cells * 8;
    return bytes > 1024 * 1024 ? (bytes / 1024 / 1024).toFixed(1) + ' MB' : (bytes / 1024).toFixed(1) + ' KB';
  }

  function syncHeadScroll() {
    const body = $('#gridBody'), cells = $('#headCells');
    if (body && cells) cells.style.transform = `translateX(${-body.scrollLeft}px)`;
  }
  function scrollTop(v) {
    const body = $('#gridBody'); if (body) { body.scrollTop = v; renderBody(); syncHeadScroll(); }
  }
  grid.scrollTop = scrollTop;

  function scrollToCell(vr, c) {
    const body = $('#gridBody'); const sh = sheet(); if (!body || !sh) return;
    const rh = ROW_H();
    const top = vr * rh;
    if (top < body.scrollTop + rh * 2) body.scrollTop = Math.max(0, top - rh * 3);
    else if (top > body.scrollTop + body.clientHeight - rh * 3) body.scrollTop = top - body.clientHeight + rh * 4;
    const left = colLeft(c);
    if (left < body.scrollLeft + 100) body.scrollLeft = Math.max(0, left - 80);
    else if (left + (sh.widths[c] || 120) > body.scrollLeft + body.clientWidth - 80) body.scrollLeft = left - body.clientWidth + (sh.widths[c] || 120) + 80;
    renderBody(); syncHeadScroll();
  }
  grid.scrollToCell = scrollToCell;

  /* ---------------- 编辑 ---------------- */
  function editCell(vr, c) {
    const sh = sheet(); const ar = sh.viewRows[vr]; if (ar == null) return;
    const cell = $('.g-cell[data-cell="' + vr + ',' + c + '"]');
    if (!cell) return;
    const old = sh.aoa[ar][c];
    const oldText = App.util.cellText(old);
    App.beginEdit('修改单元格');
    const body = $('#gridBody');
    const inp = document.createElement('input');
    inp.className = 'cell-input';
    inp.value = oldText;
    inp.style.width = (sh.widths[c] - 1) + 'px';
    inp.style.height = ROW_H() + 'px';
    inp.style.top = (vr * ROW_H()) + 'px';
    inp.style.left = (colLeft(c) + GUTTER()) + 'px';
    body.appendChild(inp);
    inp.focus(); inp.select();
    let done = false;
    const finish = (commit, move) => {
      if (done) return; done = true;
      if (commit) {
        let v = inp.value;
        if (v !== oldText) {
          if (sh.cols[c].type === 'number') {
            const n = App.util.toNumber(v);
            v = isNaN(n) ? v : n;
          } else if (sh.cols[c].type === 'date') {
            const d = App.util.toDate(v);
            v = d || v;
          }
          sh.aoa[ar][c] = v;
          sh._types = null;
          App.sheetApi.refreshCols(sh);
          App.commitEdit();
          App.state.search.matches = App.state.search.q ? findMatches(App.state.search.q) : [];
          App.markDirty && App.markDirty();
        } else {
          App.cancelEdit();
        }
      } else {
        App.cancelEdit();
      }
      inp.remove();
      renderAll();
      if (move) {
        const n = normSel();
        let nr = vr, nc = c;
        if (move === 'right') nc++;
        else if (move === 'left') nc--;
        else if (move === 'down') nr++;
        else if (move === 'up') nr--;
        if (nr >= 0 && nr < sh.viewRows.length && nc >= 0 && nc < sh.cols.length) {
          setSelection(nr, nc); scrollToCell(nr, nc);
        }
      }
    };
    inp.addEventListener('keydown', e => {
      if (e.key === 'Enter') { e.preventDefault(); finish(true, 'down'); }
      else if (e.key === 'Tab') { e.preventDefault(); finish(true, e.shiftKey ? 'left' : 'right'); }
      else if (e.key === 'Escape') { e.preventDefault(); finish(false); }
    });
    inp.addEventListener('blur', () => { setTimeout(() => { if (!done) finish(true); }, 80); });
  }
  grid.editCell = editCell;

  function clearSelection() {
    const sh = sheet(), n = normSel(); if (!sh || !n) return;
    App.beginEdit('清除选中内容');
    let changed = false;
    for (let vr = n.r1; vr <= n.r2; vr++) {
      const ar = sh.viewRows[vr]; if (ar == null) continue;
      for (let c = n.c1; c <= n.c2; c++) {
        if (sh.aoa[ar][c] !== '') { sh.aoa[ar][c] = ''; changed = true; }
      }
    }
    if (!changed) { App.cancelEdit(); return; }
    App.sheetApi.refreshCols(sh);
    App.commitEdit();
    renderAll(); App.markDirty && App.markDirty();
  }
  grid.clearSelection = clearSelection;

  /* ---------------- 搜索 ---------------- */
  function findMatches(q) {
    const sh = sheet(); if (!sh || !q) return [];
    const needle = q.toLowerCase();
    const out = [];
    const rows = sh.viewRows || [];
    for (let vr = 0; vr < rows.length; vr++) {
      const row = sh.aoa[rows[vr]] || [];
      for (let c = 0; c < sh.cols.length; c++) {
        const txt = App.util.cellText(row[c]).toLowerCase();
        if (txt.includes(needle)) out.push({ r: vr, c });
        if (out.length > 3000) return out;
      }
    }
    return out;
  }
  function doSearch(q) {
    App.state.search.q = q;
    App.state.search.matches = findMatches(q);
    App.state.search.index = -1;
    updateSearchCount();
    renderBody();
    if (q && App.state.search.matches.length) nextMatch();
    else if (q) App.toast('没找到「' + q + '」', 'warn');
  }
  function nextMatch() {
    const m = App.state.search.matches; if (!m.length) return;
    App.state.search.index = (App.state.search.index + 1) % m.length;
    const hit = m[App.state.search.index];
    setSelection(hit.r, hit.c);
    scrollToCell(hit.r, hit.c);
    updateSearchCount();
  }
  function updateSearchCount() {
    const el = $('#searchCount'); if (!el) return;
    const q = App.state.search.q, m = App.state.search.matches || [];
    el.textContent = q ? (m.length ? `${App.state.search.index + 1 || 1}/${m.length}` : '无结果') : '';
    el.style.color = q && !m.length ? '#e89a9a' : '';
  }
  grid.doSearch = doSearch;
  grid.nextMatch = nextMatch;

  /* ---------------- 剪贴板 ---------------- */
  async function copySelection() {
    const sh = sheet(), n = normSel(); if (!sh || !n) return;
    const lines = [];
    for (let vr = n.r1; vr <= n.r2; vr++) {
      const row = sh.aoa[sh.viewRows[vr]] || [];
      const cells = [];
      for (let c = n.c1; c <= n.c2; c++) cells.push(App.util.cellText(row[c]));
      lines.push(cells.join('\t'));
    }
    const text = lines.join('\n');
    try { await navigator.clipboard.writeText(text); }
    catch (e) {
      const ta = document.createElement('textarea'); ta.value = text; document.body.appendChild(ta); ta.select();
      try { document.execCommand('copy'); } catch (_) { }
      ta.remove();
    }
    App.toast(`已复制 ${n.r2 - n.r1 + 1} 行 × ${n.c2 - n.c1 + 1} 列`, 'ok');
  }
  async function pasteClipboard() {
    let text = '';
    try { text = await navigator.clipboard.readText(); }
    catch (e) { App.toast('浏览器没有给剪贴板权限，直接按 Ctrl+V 即可', 'warn'); return; }
    pasteText(text);
  }
  function pasteText(text) {
    const sh = sheet(), n = normSel(); if (!sh || !n || !text) return;
    const lines = text.replace(/\r/g, '').split('\n');
    if (lines.length && lines[lines.length - 1] === '') lines.pop();
    App.beginEdit('粘贴内容');
    let clipped = false;
    for (let i = 0; i < lines.length; i++) {
      const vr = n.r1 + i;
      if (vr >= sh.viewRows.length) { clipped = true; break; }
      const ar = sh.viewRows[vr];
      const cells = lines[i].split('\t');
      for (let j = 0; j < cells.length; j++) {
        const c = n.c1 + j;
        if (c >= sh.cols.length) { clipped = true; continue; }
        let v = cells[j];
        if (sh.cols[c].type === 'number') { const num = App.util.toNumber(v); if (!isNaN(num)) v = num; }
        else if (sh.cols[c].type === 'date') { const d = App.util.toDate(v); if (d) v = d; }
        sh.aoa[ar][c] = v;
      }
    }
    App.sheetApi.refreshCols(sh);
    App.commitEdit();
    renderAll(); App.markDirty && App.markDirty();
    App.toast(clipped ? '已粘贴，超出表格范围的部分被忽略' : '已粘贴', clipped ? 'warn' : 'ok');
  }
  grid.copySelection = copySelection;
  grid.pasteClipboard = pasteClipboard;

  /* ---------------- 行操作 ---------------- */
  function selectedRows() {
    const n = normSel(); if (!n) return null;
    return { from: n.r1, to: n.r2 };
  }
  function insertRow(atVr) {
    const sh = sheet();
    App.beginEdit('插入空白行');
    const ar = atVr == null ? (sh.viewRows[0] || sh.dataStart) : (sh.viewRows[atVr] || sh.aoa.length);
    const blank = new Array(sh.cols.length).fill('');
    sh.aoa.splice(ar, 0, blank);
    if (sh.filtered) {
      sh.viewRows.splice(atVr == null ? 0 : atVr, 0, ar);
      for (let i = 0; i < sh.viewRows.length; i++) if (sh.viewRows[i] >= ar && sh.viewRows[i] !== ar) sh.viewRows[i]++;
      rebaseSummary(ar, 1);
    } else {
      App.sheetApi.resetView(sh);
    }
    App.sheetApi.refreshCols(sh);
    App.commitEdit();
    const vr = atVr == null ? 0 : atVr;
    setSelection(vr, 0);
    scrollToCell(vr, 0);
    renderAll(); App.markDirty && App.markDirty();
    App.toast('已插入 1 行');
  }
  function duplicateRows() {
    const sh = sheet(), s = selectedRows(); if (!s) return;
    const rows = [];
    for (let vr = s.from; vr <= s.to; vr++) rows.push(cloneAoa([sh.aoa[sh.viewRows[vr]] || []])[0]);
    App.beginEdit('复制选中行');
    const insertAt = sh.viewRows[s.to] + 1;
    for (let i = 0; i < rows.length; i++) {
      while (rows[i].length < sh.cols.length) rows[i].push('');
      sh.aoa.splice(insertAt + i, 0, rows[i]);
    }
    if (sh.filtered) {
      for (let i = 0; i < sh.viewRows.length; i++) if (sh.viewRows[i] >= insertAt) sh.viewRows[i] += rows.length;
      sh.viewRows.splice(s.to + 1, 0, ...rows.map((_, i) => insertAt + i));
      rebaseSummary(insertAt, rows.length);
    } else {
      App.sheetApi.resetView(sh);
    }
    App.sheetApi.refreshCols(sh);
    App.commitEdit();
    App.state.selection = { r1: s.to + 1, c1: 0, r2: s.to + rows.length, c2: sh.cols.length - 1 };
    renderAll(); App.markDirty && App.markDirty();
    App.toast(`已复制 ${rows.length} 行`);
  }
  function deleteRows() {
    const sh = sheet(), s = selectedRows(); if (!s) return;
    const count = s.to - s.from + 1;
    if (!count) return;
    App.dialog.confirm('删除选中行', `确定删除这 ${count} 行吗？删除后可以用 Ctrl+Z 撤销。`, { okText: '删除', danger: true }).then(ok => {
      if (!ok) return;
      App.beginEdit('删除选中行');
      const ars = [];
      for (let vr = s.from; vr <= s.to; vr++) ars.push(sh.viewRows[vr]);
      const sorted = ars.slice().sort((a, b) => b - a);
      sorted.forEach(ar => sh.aoa.splice(ar, 1));
      if (sh.filtered) {
        sh.viewRows.splice(s.from, count);
        for (let i = 0; i < sh.viewRows.length; i++) {
          let dec = 0;
          sorted.forEach(ar => { if (sh.viewRows[i] > ar) dec++; });
          sh.viewRows[i] -= dec;
        }
      } else {
        App.sheetApi.resetView(sh);
      }
      App.sheetApi.refreshCols(sh);
      App.commitEdit();
      App.state.selection = { r1: Math.min(s.from, Math.max(0, sh.viewRows.length - 1)), c1: 0, r2: Math.min(s.from, Math.max(0, sh.viewRows.length - 1)), c2: sh.cols.length - 1 };
      renderAll(); App.markDirty && App.markDirty();
      App.toast(`已删除 ${count} 行`);
    });
  }
  function rebaseSummary(from, delta) {
    const sh = sheet();
    const arr = Array.from(sh.summaryRows || []);
    sh.summaryRows = new Set(arr.map(r => r >= from ? r + delta : r));
  }

  /* ---------------- 列操作 ---------------- */
  function insertColumn(at, before) {
    const sh = sheet();
    App.beginEdit('插入新列');
    const pos = before ? at : at + 1;
    sh.aoa.forEach((row, ri) => { while (row.length < sh.cols.length) row.push(''); row.splice(pos, 0, ri === sh.headerRow ? '新列' : ''); });
    sh.widths.splice(pos, 0, 120);
    sh.cols = []; App.sheetApi.refreshCols(sh);
    App.commitEdit();
    App.state.selection = { r1: 0, c1: pos, r2: Math.max(0, sh.viewRows.length - 1), c2: pos };
    renderAll(); App.markDirty && App.markDirty();
    App.toast('已插入新列');
  }
  function duplicateColumn(c) {
    const sh = sheet();
    App.beginEdit('复制一列');
    const header = (sh.aoa[sh.headerRow] || [])[c] || ('列' + (c + 1));
    sh.aoa.forEach((row, ri) => {
      while (row.length < sh.cols.length) row.push('');
      row.splice(c + 1, 0, ri === sh.headerRow ? header + ' 副本' : (row[c] == null ? '' : row[c]));
    });
    sh.widths.splice(c + 1, 0, sh.widths[c] || 120);
    App.sheetApi.refreshCols(sh);
    App.commitEdit();
    App.state.selection = { r1: 0, c1: c + 1, r2: Math.max(0, sh.viewRows.length - 1), c2: c + 1 };
    renderAll(); App.markDirty && App.markDirty();
    App.toast('已复制一列');
  }
  function deleteColumns() {
    const sh = sheet(), n = normSel(); if (!n) return;
    const count = n.c2 - n.c1 + 1;
    if (count >= sh.cols.length) { App.toast('不能删完所有列', 'warn'); return; }
    App.dialog.confirm('删除选中列', `确定删除这 ${count} 列吗？列里的数据会一起删掉。`, { okText: '删除', danger: true }).then(ok => {
      if (!ok) return;
      App.beginEdit('删除选中列');
      sh.aoa.forEach(row => row.splice(n.c1, count));
      sh.widths.splice(n.c1, count);
      App.sheetApi.refreshCols(sh);
      App.commitEdit();
      App.state.selection = { r1: 0, c1: Math.min(n.c1, sh.cols.length - 1), r2: 0, c2: Math.min(n.c1, sh.cols.length - 1) };
      renderAll(); App.markDirty && App.markDirty();
      App.toast(`已删除 ${count} 列`);
    });
  }
  function renameColumn(c) {
    const sh = sheet();
    const old = sh.cols[c].name;
    App.dialog.prompt('重命名列', '新的列名', old).then(v => {
      if (v == null || !v.trim() || v.trim() === old) return;
      App.beginEdit('重命名列');
      sh.aoa[sh.headerRow][c] = v.trim();
      App.sheetApi.refreshCols(sh);
      App.commitEdit();
      renderAll(); App.markDirty && App.markDirty();
      App.toast('列名已改为：' + v.trim());
    });
  }
  function keepSelectedColumns() {
    const sh = sheet(), n = normSel(); if (!n) return;
    const count = n.c2 - n.c1 + 1;
    if (count >= sh.cols.length) { App.toast('已经只剩这些列了', 'warn'); return; }
    App.dialog.confirm('只保留选中列', `将删除其余 ${sh.cols.length - count} 列，只留下选中的 ${count} 列。`, { okText: '保留', danger: true }).then(ok => {
      if (!ok) return;
      App.beginEdit('只保留选中列');
      sh.aoa.forEach(row => { row.splice(n.c2 + 1); row.splice(0, n.c1); });
      sh.widths = sh.widths.slice(n.c1, n.c2 + 1);
      App.sheetApi.refreshCols(sh);
      App.commitEdit();
      App.state.selection = { r1: 0, c1: 0, r2: 0, c2: sh.cols.length - 1 };
      renderAll(); App.markDirty && App.markDirty();
      App.toast(`已只保留 ${count} 列`);
    });
  }
  function sortByColumn(c, dir) {
    const sh = sheet();
    if (!sh.cols[c]) return;
    App.beginEdit(dir === 'asc' ? '按列升序' : '按列降序');
    const rows = (sh.viewRows || []).slice();
    const type = sh.cols[c].type;
    const val = r => {
      const v = (sh.aoa[r] || [])[c];
      if (type === 'number') { const n = App.util.toNumber(v); return isNaN(n) ? -Infinity : n; }
      if (type === 'date') { const d = App.util.toDate(v); return d ? d.getTime() : -Infinity; }
      return App.util.cellText(v).toLowerCase();
    };
    const summary = rows.filter(r => App.sheetApi.isSummaryRow(sh, r));
    const normal = rows.filter(r => !App.sheetApi.isSummaryRow(sh, r));
    normal.sort((a, b) => {
      const va = val(a), vb = val(b);
      if (va === vb) return 0;
      const cmp = va < vb ? -1 : 1;
      return dir === 'asc' ? cmp : -cmp;
    });
    sh.viewRows = normal.concat(summary);
    sh.filtered = true;
    App.commitEdit();
    renderAll(); App.markDirty && App.markDirty();
    App.toast(dir === 'asc' ? '已按升序排列（当前视图）' : '已按降序排列（当前视图）');
  }
  grid.sortByColumn = sortByColumn;

  /* ---------------- 右键菜单 ---------------- */
  function closeCtx() { const c = $('#ctxMenu'); if (c) c.remove(); menuCtx = null; }
  function openCtx(x, y, html) {
    closeCtx();
    const el = document.createElement('div');
    el.id = 'ctxMenu'; el.className = 'ctx'; el.innerHTML = html;
    document.body.appendChild(el);
    el.style.left = Math.min(x, window.innerWidth - el.offsetWidth - 10) + 'px';
    el.style.top = Math.min(y, window.innerHeight - el.offsetHeight - 10) + 'px';
    $$('.item', el).forEach(b => b.addEventListener('click', () => {
      const a = b.dataset.a;
      const ctx = menuCtx;
      // 只移除菜单 DOM，保留 ctx 供动作读取，动作结束后再清空
      const menu = $('#ctxMenu'); if (menu) menu.remove();
      cleanupCtx();
      if (App.actions[a]) App.actions[a](ctx, b.dataset);
      menuCtx = null;
    }));
    setTimeout(() => {
      document.addEventListener('mousedown', outside);
      document.addEventListener('keydown', ctxKey);
      $('#gridBody') && $('#gridBody').addEventListener('scroll', closeCtxOnce, { once: true });
    }, 0);
  }
  function outside(e) { if (!e.target.closest || !e.target.closest('#ctxMenu')) closeCtx(); }
  function ctxKey(e) { if (e.key === 'Escape') closeCtx(); }
  function closeCtxOnce() { closeCtx(); }
  function cleanupCtx() {
    document.removeEventListener('mousedown', outside);
    document.removeEventListener('keydown', ctxKey);
  }
  const origClose = closeCtx;
  closeCtx = function () { origClose(); cleanupCtx(); };

  function openRowMenu(x, y, vr) {
    const sh = sheet();
    const ar = sh.viewRows[vr];
    menuCtx = { type: 'row', vr, ar, c: 0 };
    openCtx(x, y, `
      <div class="head">第 ${ar + 1} 行</div>
      <button class="item" data-a="insertRow"><i>＋</i>插入空白行</button>
      <button class="item" data-a="duplicateRows"><i>⧉</i>复制选中行</button>
      <button class="item danger" data-a="deleteRows"><i>✕</i>删除选中行</button>
      <div class="sep-h"></div>
      <button class="item" data-a="addSummary"><i>Σ</i>底部添加汇总行</button>
      <button class="item" data-a="batchEdit"><i>✎</i>批量编辑选中区域</button>
      <button class="item" data-a="copy"><i>⧉</i>复制</button>
      <button class="item" data-a="paste"><i>📋</i>粘贴</button>
    `);
  }
  function openColumnMenu(x, y, c) {
    const sh = sheet();
    menuCtx = { type: 'col', vr: 0, c, ar: sh.headerRow };
    openCtx(x, y, `
      <div class="head">${esc(sh.cols[c].name)} · 第 ${c + 1} 列</div>
      <button class="item" data-a="sortAsc"><i>↑</i>升序排列</button>
      <button class="item" data-a="sortDesc"><i>↓</i>降序排列</button>
      <button class="item" data-a="filterValues"><i>◍</i>只看这些值…</button>
      <div class="sep-h"></div>
      <button class="item" data-a="renameColumn"><i>✎</i>重命名列</button>
      <button class="item" data-a="insertColLeft"><i>＋</i>在左侧插入列</button>
      <button class="item" data-a="duplicateColumn"><i>⧉</i>复制这一列</button>
      <button class="item" data-a="typeConvert"><i>⇄</i>列类型转换…</button>
      <button class="item" data-a="columnStats"><i>Σ</i>列统计（求和 / 平均）…</button>
      <button class="item danger" data-a="deleteColumns"><i>✕</i>删除选中列</button>
    `);
  }
  function openCellMenu(x, y, vr, c) {
    const sh = sheet();
    menuCtx = { type: 'cell', vr, c, ar: sh.viewRows[vr] };
    openCtx(x, y, `
      <div class="head">${esc(sh.cols[c].name)} · 第 ${sh.viewRows[vr] + 1} 行</div>
      <button class="item" data-a="copy"><i>⧉</i>复制</button>
      <button class="item" data-a="paste"><i>📋</i>粘贴</button>
      <button class="item" data-a="clear"><i>⌫</i>清除内容</button>
      <div class="sep-h"></div>
      <button class="item" data-a="batchEdit"><i>✎</i>批量编辑选中区域</button>
      <button class="item" data-a="insertRow"><i>＋</i>在上方插入空白行</button>
      <button class="item" data-a="addSummary"><i>Σ</i>底部添加汇总行</button>
      <div class="sep-h"></div>
      <button class="item" data-a="openTools"><i>⚙</i>打开工具菜单…</button>
    `);
  }

  /* ---------------- 动作表 ---------------- */
  const actions = App.actions = App.actions || {};
  actions.insertRow = () => insertRow(menuCtx && menuCtx.vr != null ? menuCtx.vr : (sel() ? sel().r1 : 0));
  actions.duplicateRows = duplicateRows;
  actions.deleteRows = deleteRows;
  actions.addSummary = () => App.tools && App.tools.bottomSummary();
  actions.batchEdit = () => App.tools && App.tools.batchEdit();
  actions.copy = copySelection;
  actions.paste = pasteClipboard;
  actions.clear = clearSelection;
  actions.sortAsc = () => sortByColumn(menuCtx ? menuCtx.c : sel().c1, 'asc');
  actions.sortDesc = () => sortByColumn(menuCtx ? menuCtx.c : sel().c1, 'desc');
  actions.filterValues = () => App.tools && App.tools.valueFilter(menuCtx ? menuCtx.c : sel().c1);
  actions.renameColumn = () => renameColumn(menuCtx ? menuCtx.c : sel().c1);
  actions.insertColLeft = () => insertColumn(menuCtx ? menuCtx.c : sel().c1, true);
  actions.duplicateColumn = () => duplicateColumn(menuCtx ? menuCtx.c : sel().c1);
  actions.deleteColumns = () => deleteColumns();
  actions.typeConvert = () => App.tools && App.tools.typeConvert();
  actions.columnStats = () => App.tools && App.tools.columnStats();
  actions.openTools = () => App.tools && App.tools.moreMenu();

  grid.keepSelectedColumns = keepSelectedColumns;
  grid.insertRow = insertRow;
  grid.insertColumn = insertColumn;
  grid.duplicateColumn = duplicateColumn;
  grid.renameColumn = renameColumn;

  /* ---------------- 键盘与滚动 ---------------- */
  function handleGridKey(e) {
    if (App.state.modal) return;
    const tag = document.activeElement && document.activeElement.tagName;
    if (/INPUT|TEXTAREA|SELECT/.test(tag)) return;
    if (!sheet() || App.state.page !== 'table') return;
    if ((e.ctrlKey || e.metaKey) && !e.shiftKey && e.key.toLowerCase() === 'c') { e.preventDefault(); copySelection(); return; }
    if ((e.ctrlKey || e.metaKey) && !e.shiftKey && e.key.toLowerCase() === 'z') { e.preventDefault(); App.undo(); return; }
    if ((e.ctrlKey || e.metaKey) && (e.key.toLowerCase() === 'y' || (e.shiftKey && e.key.toLowerCase() === 'z'))) { e.preventDefault(); App.redo(); return; }
    if (e.key === 'F2') { e.preventDefault(); const s = sel(); if (s) editCell(s.r1, s.c1); return; }
    if (e.key === 'Delete' || e.key === 'Backspace') {
      if (!sel()) return;
      e.preventDefault(); clearSelection(); return;
    }
    const s = sel(); if (!s) return;
    let { r1: r, c1: c } = s;
    if (e.key === 'ArrowUp') { e.preventDefault(); setSelection(Math.max(0, r - 1), c); scrollToCell(Math.max(0, r - 1), c); }
    else if (e.key === 'ArrowDown') { e.preventDefault(); setSelection(Math.min(sheet().viewRows.length - 1, r + 1), c); scrollToCell(Math.min(sheet().viewRows.length - 1, r + 1), c); }
    else if (e.key === 'ArrowLeft') { e.preventDefault(); setSelection(r, Math.max(0, c - 1)); scrollToCell(r, Math.max(0, c - 1)); }
    else if (e.key === 'ArrowRight') { e.preventDefault(); setSelection(r, Math.min(sheet().cols.length - 1, c + 1)); scrollToCell(r, Math.min(sheet().cols.length - 1, c + 1)); }
    else if (e.key === 'Enter') { e.preventDefault(); editCell(r, c); }
    else if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
      // 直接打字进入编辑
      e.preventDefault(); editCell(r, c);
      setTimeout(() => {
        const inp = $('.cell-input'); if (inp) { inp.value = e.key; inp.select(); }
      }, 0);
    }
  }

  document.addEventListener('keydown', handleGridKey);
  document.addEventListener('paste', e => {
    if (App.state.modal || App.state.page !== 'table' || !sheet()) return;
    const tag = document.activeElement && document.activeElement.tagName;
    if (/INPUT|TEXTAREA|SELECT/.test(tag)) return;
    const text = e.clipboardData && e.clipboardData.getData('text/plain');
    if (!text) return;
    e.preventDefault();
    pasteText(text);
  });
  window.addEventListener('resize', () => { if (sheet()) renderAll(); });
  window.addEventListener('DOMContentLoaded', () => {
    const body = $('#gridBody');
    if (body) body.addEventListener('scroll', () => { renderBody(); syncHeadScroll(); });
    const search = $('#searchInput');
    if (search) {
      let timer;
      search.addEventListener('input', () => {
        clearTimeout(timer);
        timer = setTimeout(() => doSearch(search.value.trim()), 220);
      });
      search.addEventListener('keydown', e => {
        if (e.key === 'Enter') { e.preventDefault(); if (App.state.search.matches.length) nextMatch(); else doSearch(search.value.trim()); }
        if (e.key === 'Escape') { search.value = ''; doSearch(''); }
      });
    }
    const next = $('#searchNext');
    if (next) next.addEventListener('click', nextMatch);
  });

  grid.renderAll = renderAll;
  grid.renderBody = renderBody;
  grid.renderHead = renderHead;
  grid.syncHeadScroll = syncHeadScroll;
  grid.closeCtx = closeCtx;
})();
