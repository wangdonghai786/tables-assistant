/* 表格小助理 · 工具集
 * 筛选、清洗、统计、透视、模板、报表、美化、指南、背景
 */
(function () {
  'use strict';
  const App = window.App;
  const U = App.util;
  const $ = U.$;
  const $$ = U.$$;
  const esc = U.esc;
  const fmtCell = U.fmtCell;
  const cellText = U.cellText;

  const T = App.tools = {};
  const D = App.dialog;

  function sh() { return App.activeSheet(); }
  function cols() { return sh() ? sh().cols : []; }
  function dataRows() { return sh() ? (sh().viewRows || []) : []; }
  function isNumCol(c) { return c.type === 'number'; }
  function numCols() { return cols().filter(isNumCol); }
  function textCols() { return cols().filter(c => c.type !== 'number'); }

  function colCheckboxes(name, selected, onlyNumeric) {
    const list = onlyNumeric ? numCols() : cols();
    return list.map(c => `<label class="check"><input type="checkbox" name="${name}" value="${c.index}" ${selected && selected.includes(c.index) ? 'checked' : ''}><span>${esc(c.name)}</span></label>`).join('');
  }
  function getChecked(scope, name) {
    return $$('input[name="' + name + '"]:checked', scope).map(x => +x.value);
  }
  function targetSelect(id, def) {
    def = def || 'append';
    const o = (v, t) => `<option value="${v}" ${def === v ? 'selected' : ''}>${t}</option>`;
    return `<select class="input" id="${id}">
      ${o('append', '追加到当前表底部')}
      ${o('new', '新建一个工作表')}
      ${o('preview', '只看结果（不写表）')}
    </select>`;
  }

  function ensureWidth(arr, w) { while (arr.length < w) arr.push(''); return arr; }

  function previewTable(headers, rows, max) {
    max = max || 10;
    let h = '<div class="preview-scroll"><table class="preview-table"><thead><tr>';
    headers.forEach(x => h += `<th>${esc(x)}</th>`);
    h += '</tr></thead><tbody>';
    rows.slice(0, max).forEach(r => {
      h += '<tr>';
      headers.forEach((_, i) => {
        const v = r[i];
        h += `<td class="${typeof v === 'number' ? 'num' : ''}">${esc(fmtCell(v, typeof v === 'number' ? 'number' : 'text'))}</td>`;
      });
      h += '</tr>';
    });
    if (!rows.length) h += `<tr><td colspan="${headers.length}" style="text-align:center;color:var(--muted);padding:18px">没有符合条件的数据</td></tr>`;
    h += '</tbody></table></div>';
    return h;
  }

  function showResult(title, aoa, note) {
    App.openModal({
      title, sub: note || `共 ${Math.max(0, aoa.length - 1)} 行结果`,
      size: 'lg',
      body: `<div class="preview-wrap">${previewTable(aoa[0] || [], aoa.slice(1), 40)}</div>`,
      footer: [{ text: '关闭', kind: 'primary', id: 'ok', onClick: c => c() }]
    });
  }

  function writeBlock(title, aoa, target, sheetName, opts) {
    opts = opts || {};
    if (!aoa.length) { App.toast('没有结果可以写入', 'warn'); return; }
    if (target === 'preview') { showResult(title, aoa); return; }
    const s = sh();
    if (target === 'new') {
      const ns = App.sheetApi.createSheet(sheetName || title, aoa.map(r => r.slice()), 0);
      App.state.wb.sheets.push(ns);
      App.grid.switchSheet(App.state.wb.sheets.length - 1);
      App.toast(`已写入新工作表「${ns.name}」`, 'ok');
      return;
    }
    App.beginEdit('写入' + title);
    const width = s.cols.length;
    const need = Math.max(width, ...aoa.map(r => (r || []).length));
    // 结果比原表宽时，先把所有行补齐，避免新列被隐藏
    if (need > width) {
      s.aoa.forEach((row, ri) => {
        const old = row.length;
        ensureWidth(row, need);
        if (ri === s.headerRow) {
          for (let c = old; c < need; c++) row[c] = '列' + (c + 1);
        }
      });
      for (let c = width; c < need; c++) s.widths.push(110);
    }
    if (s.aoa.length && !s.aoa[s.aoa.length - 1].some(v => v !== '')) {
      // 已经有空行，不重复加
    } else {
      s.aoa.push(new Array(need).fill(''));
    }
    s.aoa.push(new Array(need).fill(''));
    aoa.forEach(r => {
      const row = ensureWidth((r || []).slice(), need);
      s.aoa.push(row);
    });
    App.sheetApi.refreshCols(s);
    App.sheetApi.resetView(s);
    App.commitEdit();
    App.grid.renderAll();
    App.markDirty && App.markDirty();
    App.toast(`已写入当前表底部：${title}`, 'ok');
  }

  function applyMutation(label, fn) {
    if (!sh()) return;
    App.beginEdit(label);
    const changed = fn();
    if (changed === false) { App.cancelEdit(); return; }
    App.sheetApi.refreshCols(sh());
    App.sheetApi.resetView(sh());
    App.commitEdit();
    App.grid.renderAll();
    App.markDirty && App.markDirty();
    return changed;
  }

  function detectSummaryRows(s) {
    const set = new Set();
    for (let r = s.dataStart; r < s.aoa.length; r++) {
      const row = s.aoa[r] || [];
      for (let c = 0; c < Math.min(row.length, 4); c++) if (U.isTotalText(row[c])) { set.add(r); break; }
    }
    s.summaryRows = set;
  }
  T.detectSummaryRows = detectSummaryRows;

  /* ---------------- 工具菜单 ---------------- */
  T.moreMenu = function () {
    App.openModal({
      title: '更多工具',
      sub: '透视表、条件统计、计算列、行列操作都收在这里；表格里右键还有一套。',
      size: 'lg',
      body: `<div class="tpl-grid">
        ${toolCard('pivot', '🧩', '交叉透视表', '行、列、数值三个维度，自动汇总')}
        ${toolCard('condStat', '🧮', '条件统计（SUMIF）', '按条件汇总某一列')}
        ${toolCard('calcColumn', '➕', '新增计算列', '用公式或四则运算生成新列')}
        ${toolCard('rowMath', '🧮', '行内四则运算', '两列相加、相减、相乘、相除')}
        ${toolCard('columnStats', '📊', '列统计', '求和、平均、最大、最小、中位数')}
        ${toolCard('typeConvert', '🔢', '列类型转换', '文本 / 数值 / 日期 / 整数')}
        ${toolCard('batchEdit', '✏️', '批量编辑选中区域', '固定值、填充、加前后缀')}
        ${toolCard('findReplace', '🔎', '查找替换', '整表或当前列，支持整格匹配')}
        ${toolCard('insertRow', '➕', '插入空白行', '在当前行上方插入一行')}
        ${toolCard('duplicateRows', '📋', '复制选中行', '把选中的行复制一份到下方')}
        ${toolCard('deleteRows', '❌', '删除选中行', '只删除选中的行')}
        ${toolCard('insertCol', '➕', '插入新列', '在当前列左侧插入一列')}
        ${toolCard('duplicateColumn', '📑', '复制一列', '复制当前列到右侧')}
        ${toolCard('renameColumn', '✏️', '重命名列', '给当前列换个名字')}
        ${toolCard('keepCols', '🎯', '只保留选中列', '其余列全部删除')}
      </div>`,
      footer: [{ text: '关闭', id: 'close', onClick: c => c() }],
      onMount: (ov, close) => {
        $$('[data-tool]', ov).forEach(b => b.addEventListener('click', () => {
          const k = b.dataset.tool;
          close();
          setTimeout(() => {
            if (k === 'insertRow') return App.grid.insertRow(App.state.selection ? App.state.selection.r1 : 0);
            if (k === 'duplicateRows') return App.actions.duplicateRows();
            if (k === 'deleteRows') return App.actions.deleteRows();
            if (k === 'insertCol') return App.grid.insertColumn(App.state.selection ? App.state.selection.c1 : 0, true);
            if (k === 'duplicateColumn') return App.grid.duplicateColumn(App.state.selection ? App.state.selection.c1 : 0);
            if (k === 'renameColumn') return App.grid.renameColumn(App.state.selection ? App.state.selection.c1 : 0);
            if (k === 'keepCols') return App.grid.keepSelectedColumns();
            if (T[k]) return T[k](App.state.selection ? App.state.selection.c1 : 0);
          }, 50);
        }));
      }
    });
  };
  function toolCard(key, icon, title, desc) {
    return `<button class="tpl-card" data-tool="${key}"><b>${icon} ${esc(title)}</b><p>${esc(desc)}</p></button>`;
  }

  /* ---------------- 筛选与排序 ---------------- */
  const OPS = [
    ['eq', '等于'], ['ne', '不等于'], ['contains', '包含'], ['notcontains', '不包含'],
    ['startswith', '开头是'], ['endswith', '结尾是'], ['gt', '大于'], ['lt', '小于'],
    ['gte', '大于等于'], ['lte', '小于等于'], ['between', '介于'], ['blank', '为空'], ['notblank', '不为空']
  ];
  function isBlank(v) { return v == null || v === '' || (typeof v === 'string' && v.trim() === ''); }
  function cmpValue(a, b, type) {
    if (type === 'number') { a = U.toNumber(a); b = U.toNumber(b); }
    else if (type === 'date') { a = U.toDate(a); a = a ? a.getTime() : NaN; b = U.toDate(b); b = b ? b.getTime() : NaN; }
    else { a = cellText(a).toLowerCase(); b = cellText(b).toLowerCase(); }
    if (a === b) return 0;
    if (a == null || (typeof a === 'number' && isNaN(a))) return 1;
    if (b == null || (typeof b === 'number' && isNaN(b))) return -1;
    return a < b ? -1 : 1;
  }
  function evalCond(row, cond) {
    const v = row[cond.col];
    const type = (cols()[cond.col] || {}).type || 'text';
    const s = cellText(v).toLowerCase();
    const q = String(cond.val == null ? '' : cond.val).toLowerCase();
    switch (cond.op) {
      case 'eq': return type === 'number' || type === 'date' ? cmpValue(v, cond.val, type) === 0 : s === q;
      case 'ne': return type === 'number' || type === 'date' ? cmpValue(v, cond.val, type) !== 0 : s !== q;
      case 'contains': return s.includes(q);
      case 'notcontains': return !s.includes(q);
      case 'startswith': return s.startsWith(q);
      case 'endswith': return s.endsWith(q);
      case 'gt': return cmpValue(v, cond.val, type) > 0;
      case 'lt': return cmpValue(v, cond.val, type) < 0;
      case 'gte': return cmpValue(v, cond.val, type) >= 0;
      case 'lte': return cmpValue(v, cond.val, type) <= 0;
      case 'between': return cmpValue(v, cond.val, type) >= 0 && cmpValue(v, cond.val2, type) <= 0;
      case 'blank': return isBlank(v);
      case 'notblank': return !isBlank(v);
      default: return true;
    }
  }
  function evalConds(row, conditions) {
    const active = conditions.filter(c => c.enabled && c.col >= 0);
    if (!active.length) return true;
    let ok = evalCond(row, active[0]);
    for (let i = 1; i < active.length; i++) {
      const c = active[i];
      ok = c.conn === 'or' ? (ok || evalCond(row, c)) : (ok && evalCond(row, c));
    }
    return ok;
  }
  function applySort(rows, levels) {
    const s = sh();
    const active = levels.filter(l => l.col >= 0).slice(0, 3);
    if (!active.length) return rows;
    const summary = rows.filter(r => App.sheetApi.isSummaryRow(s, r));
    const normal = rows.filter(r => !App.sheetApi.isSummaryRow(s, r));
    normal.sort((a, b) => {
      for (const l of active) {
        const t = (s.cols[l.col] || {}).type || 'text';
        const c = cmpValue((s.aoa[a] || [])[l.col], (s.aoa[b] || [])[l.col], t);
        if (c) return l.dir === 'desc' ? -c : c;
      }
      return a - b;
    });
    return normal.concat(summary);
  }

  T.filterSort = function () {
    const s = sh();
    let conditions = [{ enabled: true, conn: 'and', col: 0, op: 'contains', val: '', val2: '' }];
    let sortLevels = [{ col: 0, dir: 'asc' }, { col: -1, dir: 'asc' }, { col: -1, dir: 'asc' }];
    let valueCol = 0, valueSel = new Set(), valueSearch = '', topN = '', lastRows = [];
    const body = `<div class="tabs">
        <button class="tab active">① 条件筛选</button>
        <button class="tab">② 按列取值</button>
        <button class="tab">③ 多列排序</button>
      </div>
      <div class="tab-panel active" id="panelCond">
        <div class="hint-box" style="margin-bottom:12px">条件可以叠加：第一行直接生效，后面每行选择「并且 / 或者」。筛选完还可以在第三个页签排序、只留前 N 行。</div>
        <div class="cond-head"><span></span><span>启用</span><span>与上一条件</span><span>列</span><span>条件</span><span>值</span></div>
        <div id="condRows"></div>
        <button class="add-line" id="addCond">＋ 添加一行条件</button>
      </div>
      <div class="tab-panel" id="panelValue">
        <div class="form-grid">
          <div class="field"><label>选择列</label><select class="input" id="valueCol">${App.ui.optionList(cols(), 0)}</select></div>
          <div class="field"><label>在取值里搜索</label><input class="input" id="valueSearch" placeholder="输入关键字过滤"></div>
        </div>
        <div class="inline" style="margin-bottom:8px">
          <button class="btn small" id="valueAll">全选</button>
          <button class="btn small" id="valueNone">全不选</button>
          <span class="tiny muted" id="valueHint"></span>
        </div>
        <div class="value-list" id="valueList"></div>
        <div class="hint-box" style="margin-top:12px">勾选要保留的值；不勾任何值等于不按取值筛选。适合「只看华东区」「只看已完成」这种场景。</div>
      </div>
      <div class="tab-panel" id="panelSort">
        <div class="form-grid">
          <div class="field"><label>只保留前 N 行（可留空）</label><input class="input" id="topN" type="number" min="1" placeholder="例如 10"></div>
          <div class="field"><label>排序后合计行会留在最后</label><div class="tiny muted" style="padding-top:10px">合计 / 小计 / 总计行不参与排序。</div></div>
        </div>
        <div class="sort-row"><select class="input" id="sortCol0">${App.ui.optionList(cols(), 0)}</select><select class="input" id="sortDir0"><option value="asc">升序（小 → 大）</option><option value="desc">降序（大 → 小）</option></select><span></span></div>
        <div class="sort-row"><select class="input" id="sortCol1"><option value="-1">次要排序列（可不选）</option>${App.ui.optionList(cols(), -1)}</select><select class="input" id="sortDir1"><option value="asc">升序</option><option value="desc">降序</option></select><span></span></div>
        <div class="sort-row"><select class="input" id="sortCol2"><option value="-1">第三排序列（可不选）</option>${App.ui.optionList(cols(), -1)}</select><select class="input" id="sortDir2"><option value="asc">升序</option><option value="desc">降序</option></select><span></span></div>
        <div class="hint-box" style="margin-top:12px">多列排序：先按第一列，第一列相同再比第二列。比如「先按客户，再按金额降序」。</div>
      </div>
      <div class="preview-wrap">
        <div class="preview-head"><b>结果预览</b><span id="previewCount">—</span><span class="right" id="previewNote"></span></div>
        <div id="previewBox"></div>
      </div>`;
    App.openModal({
      title: '筛选与排序', sub: '条件可以叠加，筛完再排，一次到位。', size: 'xl', body,
      footer: [
        { text: '清空全部条件', id: 'reset', onClick: () => { conditions = []; renderConds(); updatePreview(); } },
        { text: '取消', id: 'cancel', onClick: c => c() },
        { text: '应用（替换当前视图）', kind: 'primary', id: 'apply', onClick: (close, ov) => {
          const rows = lastRows;
          App.beginEdit('筛选与排序');
          s.viewRows = rows;
          s.filtered = true;
          App.commitEdit();
          App.state.selection = null;
          App.grid.renderAll();
          close();
          App.toast(`已应用筛选：显示 ${rows.length} 行`, 'ok');
        } }
      ],
      onMount: (ov) => {
        App.ui.bindTabs(ov, i => { if (i === 1) renderValues(); });
        const rowsBox = $('#condRows', ov);
        function renderConds() {
          rowsBox.innerHTML = conditions.map((c, i) => `
            <div class="cond-row ${c.enabled ? '' : 'disabled'}">
              <label class="check"><input type="checkbox" data-ci="${i}" data-k="enabled" ${c.enabled ? 'checked' : ''}></label>
              <select class="input" data-ci="${i}" data-k="conn" ${i === 0 ? 'disabled' : ''}>
                <option value="and" ${c.conn === 'and' ? 'selected' : ''}>并且</option>
                <option value="or" ${c.conn === 'or' ? 'selected' : ''}>或者</option>
              </select>
              <select class="input" data-ci="${i}" data-k="col">${App.ui.optionList(cols(), c.col)}</select>
              <select class="input" data-ci="${i}" data-k="op">${OPS.map(o => `<option value="${o[0]}" ${c.op === o[0] ? 'selected' : ''}>${o[1]}</option>`).join('')}</select>
              <div class="inline"><input class="input" data-ci="${i}" data-k="val" value="${esc(c.val)}" placeholder="值" ${c.op === 'blank' || c.op === 'notblank' ? 'disabled' : ''}><input class="input" data-ci="${i}" data-k="val2" value="${esc(c.val2)}" placeholder="到（仅介于）" style="${c.op === 'between' ? '' : 'display:none'};max-width:96px"></div>
              <button class="del" data-del="${i}" title="删除这一行">✕</button>
            </div>`).join('') || '<div class="tiny muted" style="padding:10px 4px">还没有条件，点下面添加一行。</div>';
          $$('input,select', rowsBox).forEach(el => {
            el.addEventListener('change', () => {
              const i = +el.dataset.ci, k = el.dataset.k;
              if (!conditions[i]) return;
              conditions[i][k] = k === 'enabled' ? el.checked : (k === 'col' || k === 'op' || k === 'conn' ? el.value : el.value);
              if (k === 'col') conditions[i].col = +el.value;
              if (k === 'op') renderConds();
              updatePreview();
            });
            el.addEventListener('input', () => {
              const i = +el.dataset.ci, k = el.dataset.k; if (!conditions[i]) return;
              conditions[i][k] = el.value; updatePreview();
            });
          });
          $$('[data-del]', rowsBox).forEach(b => b.addEventListener('click', () => { conditions.splice(+b.dataset.del, 1); renderConds(); updatePreview(); }));
        }
        $('#addCond', ov).addEventListener('click', () => {
          conditions.push({ enabled: true, conn: 'and', col: 0, op: 'contains', val: '', val2: '' });
          renderConds(); updatePreview();
        });
        renderConds();

        // 按列取值
        function renderValues() {
          const c = +$('#valueCol', ov).value;
          const s2 = sh();
          const counts = new Map();
          for (const r of s2.viewRows) {
            if (App.sheetApi.isSummaryRow(s2, r)) continue;
            const v = (s2.aoa[r] || [])[c];
            const key = isBlank(v) ? '__blank' : cellText(v);
            counts.set(key, (counts.get(key) || 0) + 1);
          }
          const q = valueSearch.toLowerCase();
          const keys = Array.from(counts.keys()).sort((a, b) => String(a).localeCompare(String(b), 'zh-CN'));
          let html = '';
          keys.forEach(k => {
            if (q && !String(k).toLowerCase().includes(q)) return;
            html += `<label class="value-item"><input type="checkbox" data-vkey="${esc(k)}" ${valueSel.has(k) ? 'checked' : ''}><span>${esc(k === '__blank' ? '（空白）' : k)}</span><span class="cnt">${counts.get(k)}</span></label>`;
          });
          $('#valueList', ov).innerHTML = html || '<div class="tiny muted" style="padding:12px">没有匹配的取值</div>';
          $$('[data-vkey]', ov).forEach(cb => cb.addEventListener('change', () => {
            if (cb.checked) valueSel.add(cb.dataset.vkey); else valueSel.delete(cb.dataset.vkey);
            updatePreview();
          }));
          $('#valueHint', ov).textContent = `共 ${keys.length} 个不同取值${valueSel.size ? '，已选 ' + valueSel.size + ' 个' : ''}`;
          updatePreview();
        }
        $('#valueCol', ov).addEventListener('change', () => { valueSel.clear(); valueCol = +$('#valueCol', ov).value; renderValues(); });
        $('#valueSearch', ov).addEventListener('input', () => { valueSearch = $('#valueSearch', ov).value.trim(); renderValues(); });
        $('#valueAll', ov).addEventListener('click', () => {
          $$('[data-vkey]', ov).forEach(cb => { cb.checked = true; valueSel.add(cb.dataset.vkey); }); renderValues();
        });
        $('#valueNone', ov).addEventListener('click', () => { valueSel.clear(); renderValues(); });
        renderValues();

        function compute() {
          let rows = (s.viewRows || []).slice().filter(r => !App.sheetApi.isSummaryRow(s, r));
          rows = rows.filter(r => evalConds(s.aoa[r] || [], conditions));
          if (valueSel.size) {
            const c = +$('#valueCol', ov).value;
            rows = rows.filter(r => {
              const v = (s.aoa[r] || [])[c];
              const key = isBlank(v) ? '__blank' : cellText(v);
              return valueSel.has(key);
            });
          }
          const levels = [
            { col: +$('#sortCol0', ov).value, dir: $('#sortDir0', ov).value },
            { col: +$('#sortCol1', ov).value, dir: $('#sortDir1', ov).value },
            { col: +$('#sortCol2', ov).value, dir: $('#sortDir2', ov).value }
          ];
          rows = applySort(rows, levels);
          const n = parseInt($('#topN', ov).value, 10);
          if (n > 0) rows = rows.slice(0, n);
          return rows;
        }
        function updatePreview() {
          lastRows = compute();
          const rows = lastRows;
          const headers = s.cols.map(c => c.name);
          $('#previewCount', ov).textContent = `${rows.length} 行`;
          $('#previewNote', ov).textContent = rows.length ? '前 8 行预览' : '';
          $('#previewBox', ov).innerHTML = previewTable(headers, rows.slice(0, 8).map(r => s.aoa[r] || []), 8);
        }
        ['#sortCol0', '#sortDir0', '#sortCol1', '#sortDir1', '#sortCol2', '#sortDir2', '#topN'].forEach(sel => {
          const el = $(sel, ov); if (el) { el.addEventListener('change', updatePreview); el.addEventListener('input', updatePreview); }
        });
        updatePreview();
      }
    });
  };

  /* ---------------- 单列取值筛选 ---------------- */
  T.valueFilter = function (c) {
    const s = sh();
    let selected = new Set(), search = '';
    const counts = new Map();
    s.viewRows.forEach(r => {
      if (App.sheetApi.isSummaryRow(s, r)) return;
      const v = (s.aoa[r] || [])[c];
      const k = isBlank(v) ? '__blank' : cellText(v);
      counts.set(k, (counts.get(k) || 0) + 1);
    });
    const body = `<div class="hint-box" style="margin-bottom:12px">只看「${esc(s.cols[c].name)}」里勾选的取值，其他行会从当前视图里隐藏，数据本身不会被删除。</div>
      <div class="inline" style="margin-bottom:8px"><input class="input" id="vfSearch" placeholder="搜索取值"><button class="btn small" id="vfAll">全选</button><button class="btn small" id="vfNone">全不选</button></div>
      <div class="value-list" id="vfList"></div>`;
    App.openModal({
      title: '只看这些值', sub: '按某一列的取值筛选当前视图', body,
      footer: [
        { text: '取消', id: 'c', onClick: close => close() },
        { text: '应用', kind: 'primary', id: 'ok', onClick: close => {
          App.beginEdit('按列取值筛选');
          if (selected.size) {
            s.viewRows = s.viewRows.filter(r => {
              const v = (s.aoa[r] || [])[c];
              return selected.has(isBlank(v) ? '__blank' : cellText(v));
            });
          }
          s.filtered = true;
          App.commitEdit(); App.grid.renderAll(); close();
          App.toast(selected.size ? `已筛选：显示 ${s.viewRows.length} 行` : '未选择取值，视图保持不变', selected.size ? 'ok' : 'warn');
        } }
      ],
      onMount: ov => {
        function render() {
          const q = search.toLowerCase();
          const keys = Array.from(counts.keys()).sort((a, b) => String(a).localeCompare(String(b), 'zh-CN'));
          $('#vfList', ov).innerHTML = keys.filter(k => !q || String(k).toLowerCase().includes(q)).map(k =>
            `<label class="value-item"><input type="checkbox" data-k="${esc(k)}" ${selected.has(k) ? 'checked' : ''}><span>${esc(k === '__blank' ? '（空白）' : k)}</span><span class="cnt">${counts.get(k)}</span></label>`
          ).join('') || '<div class="tiny muted" style="padding:12px">没有匹配的取值</div>';
          $$('[data-k]', ov).forEach(cb => cb.addEventListener('change', () => {
            if (cb.checked) selected.add(cb.dataset.k); else selected.delete(cb.dataset.k);
          }));
        }
        $('#vfSearch', ov).addEventListener('input', e => { search = e.target.value; render(); });
        $('#vfAll', ov).addEventListener('click', () => { selected = new Set(counts.keys()); render(); });
        $('#vfNone', ov).addEventListener('click', () => { selected.clear(); render(); });
        render();
      }
    });
  };

  /* ---------------- 数据清洗 ---------------- */
  T.cleaning = function () {
    const body = `<div class="tabs">
      <button class="tab active">① 文本清洗</button><button class="tab">② 缺失值</button>
      <button class="tab">③ 重复与标记</button><button class="tab">④ 异常值</button><button class="tab">⑤ 列名规范</button>
    </div>
    <div class="tab-panel active" id="clText">
      <div class="panel"><h4>清理哪些列</h4><div class="inline" id="textCols">${colCheckboxes('tc', cols().map(c => c.index))}</div></div>
      <div class="panel" style="margin-top:12px"><h4>要做的处理 <span>可多选</span></h4>
        <div class="form-grid three">
          <label class="check"><input type="checkbox" id="txTrim" checked>去除首尾空格</label>
          <label class="check"><input type="checkbox" id="txSpaces">合并连续空格</label>
          <label class="check"><input type="checkbox" id="txInvisible">清除不可见字符</label>
          <label class="check"><input type="checkbox" id="txAllSpaces">删除所有空格</label>
          <label class="check"><input type="checkbox" id="txFullHalf">全角转半角</label>
          <label class="check"><input type="checkbox" id="txLower">英文转小写</label>
          <label class="check"><input type="checkbox" id="txUpper">英文转大写</label>
          <label class="check"><input type="checkbox" id="txNum">文本转数值</label>
          <label class="check"><input type="checkbox" id="txDate">文本转日期</label>
          <label class="check"><input type="checkbox" id="txBlank">统一空值（- / N/A / 无）</label>
        </div>
      </div>
      <div class="hint-box" style="margin-top:12px">「文本转数值」会把 ¥、逗号、% 一起处理；「文本转日期」支持 2026-12-01、2026/12/1、2026年12月1日。</div>
    </div>
    <div class="tab-panel" id="clMissing">
      <div class="form-grid"><div class="field"><label>检查哪些列</label><div class="inline">${colCheckboxes('mc', cols().map(c => c.index))}</div></div>
        <div class="field"><label>怎么处理缺失值</label><select class="input" id="missMethod">
          <option value="drop">删除这些行</option><option value="mean">用该列平均值填充</option><option value="median">用该列中位数填充</option>
          <option value="prev">用前一个值向下填充</option><option value="fixed">填充固定值</option></select></div></div>
      <div class="field" id="missFixedWrap" style="display:none"><label>固定值</label><input class="input" id="missFixed" placeholder="例如 0 或 未填写"></div>
      <div class="hint-box">平均值 / 中位数只对数字列有效；文本列会退回「用前一个值」或固定值。统计会跳过合计行。</div>
    </div>
    <div class="tab-panel" id="clDup">
      <div class="panel"><h4>按哪些列判断重复 <span>全不选 = 整行比较</span></h4><div class="inline">${colCheckboxes('dc', cols().map(c => c.index))}</div></div>
      <div class="form-grid" style="margin-top:12px">
        <div class="field"><label>处理方式</label><select class="input" id="dupAction"><option value="delete">删除重复，保留第一条</option><option value="mark">只标记，不删除（新增「重复」列）</option></select></div>
        <div class="field"><label>比较时</label><div class="inline" style="padding-top:8px"><label class="check"><input type="checkbox" id="dupCase" checked>忽略大小写</label><label class="check"><input type="checkbox" id="dupSpace" checked>忽略首尾空格</label></div></div>
      </div>
    </div>
    <div class="tab-panel" id="clOutlier">
      <div class="form-grid"><div class="field"><label>检查哪一列（数字列）</label><select class="input" id="outCol">${App.ui.optionList(numCols(), numCols()[0] ? numCols()[0].index : -1)}</select></div>
        <div class="field"><label>判断方法</label><select class="input" id="outMethod"><option value="iqr">1.5 倍四分位距（推荐）</option><option value="sigma">偏离平均值 3 个标准差</option><option value="range">超出指定范围</option></select></div></div>
      <div class="form-grid three" id="outRange" style="display:none"><div class="field"><label>最小值</label><input class="input" id="outMin" type="number"></div><div class="field"><label>最大值</label><input class="input" id="outMax" type="number"></div><div></div></div>
      <div class="field"><label>处理方式</label><select class="input" id="outAction"><option value="mark">标记异常（新增「异常」列）</option><option value="drop">删除异常行</option><option value="blank">把异常值改为空</option></select></div>
      <div class="hint-box" id="outHint">先选择一列数字，再点应用会显示异常区间和数量。</div>
    </div>
    <div class="tab-panel" id="clNames">
      <div class="panel"><h4>列名处理 <span>表头行会被改写</span></h4><div class="form-grid three">
        <label class="check"><input type="checkbox" id="nmTrim" checked>去除首尾空格</label>
        <label class="check"><input type="checkbox" id="nmNewline" checked>去除换行</label>
        <label class="check"><input type="checkbox" id="nmFullHalf" checked>全角转半角</label>
        <label class="check"><input type="checkbox" id="nmSpace">空格转下划线</label>
        <label class="check"><input type="checkbox" id="nmSpecial">去除特殊字符</label>
        <label class="check"><input type="checkbox" id="nmLower">英文转小写</label>
        <label class="check"><input type="checkbox" id="nmEmpty" checked>空列名补「列N」</label>
        <label class="check"><input type="checkbox" id="nmDup" checked>重复列名加序号</label>
      </div></div>
    </div>`;
    App.openModal({
      title: '数据清洗', sub: '文本、缺失值、重复、异常值、列名，五类问题一次过一遍。', size: 'xl', body,
      footer: [
        { text: '取消', id: 'c', onClick: close => close() },
        { text: '应用清洗', kind: 'primary', id: 'ok', onClick: (close, ov) => {
          const idx = $$('.tab', ov).findIndex(t => t.classList.contains('active'));
          const fn = [cleanText, cleanMissing, cleanDup, cleanOutlier, cleanNames][idx];
          const msg = fn(ov);
          if (msg === false) return;
          App.sheetApi.refreshCols(sh()); App.grid.renderAll();
          close();
          App.toast(msg, 'ok');
        } }
      ],
      onMount: ov => {
        App.ui.bindTabs(ov);
        const om = $('#outMethod', ov); if (om) om.addEventListener('change', () => { $('#outRange', ov).style.display = om.value === 'range' ? '' : 'none'; });
        const mm = $('#missMethod', ov); if (mm) mm.addEventListener('change', () => { $('#missFixedWrap', ov).style.display = mm.value === 'fixed' ? '' : 'none'; });
      }
    });

    function scopeCols(ov, name) {
      const ids = getChecked(ov, name);
      return ids.length ? ids : cols().map(c => c.index);
    }
    function cleanText(ov) {
      const ids = scopeCols(ov, 'tc');
      const opt = {
        trim: $('#txTrim', ov).checked, spaces: $('#txSpaces', ov).checked, invisible: $('#txInvisible', ov).checked,
        allSpaces: $('#txAllSpaces', ov).checked, fullHalf: $('#txFullHalf', ov).checked, lower: $('#txLower', ov).checked,
        upper: $('#txUpper', ov).checked, num: $('#txNum', ov).checked, date: $('#txDate', ov).checked, blank: $('#txBlank', ov).checked
      };
      if (!Object.values(opt).some(Boolean)) return '没有勾选任何处理项';
      let count = 0;
      App.beginEdit('文本清洗');
      const s = sh();
      for (const r of s.viewRows) {
        if (App.sheetApi.isSummaryRow(s, r)) continue;
        for (const c of ids) {
          let v = (s.aoa[r] || [])[c];
          if (v == null || v === '') continue;
          if (typeof v === 'number' || U.isDate(v)) continue;
          let x = String(v);
          let changed = false;
          if (opt.trim) { const y = x.trim(); if (y !== x) { x = y; changed = true; } }
          if (opt.spaces) { const y = x.replace(/\s+/g, ' '); if (y !== x) { x = y; changed = true; } }
          if (opt.invisible) { const y = x.replace(/[\u200B-\u200D\uFEFF\u0000-\u001F]/g, ''); if (y !== x) { x = y; changed = true; } }
          if (opt.allSpaces) { const y = x.replace(/\s+/g, ''); if (y !== x) { x = y; changed = true; } }
          if (opt.fullHalf) { const y = x.replace(/[\uFF01-\uFF5E]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0)).replace(/\u3000/g, ' '); if (y !== x) { x = y; changed = true; } }
          if (opt.lower) { const y = x.toLowerCase(); if (y !== x) { x = y; changed = true; } }
          if (opt.upper) { const y = x.toUpperCase(); if (y !== x) { x = y; changed = true; } }
          if (opt.blank) { if (/^(-|—|–|N\/A|NA|null|None|无|暂无|空)$/i.test(x.trim())) { s.aoa[r][c] = ''; count++; continue; } }
          if (opt.num) { const n = U.toNumber(x); if (!isNaN(n) && /^[¥￥$+\-\d,，.%％\s]*$/.test(x)) { s.aoa[r][c] = n; count++; continue; } }
          if (opt.date) { const d = U.toDate(x); if (d) { s.aoa[r][c] = d; count++; continue; } }
          if (changed) { s.aoa[r][c] = x; count++; }
        }
      }
      App.commitEdit();
      return `文本清洗完成，处理了 ${count} 个单元格`;
    }
    function cleanMissing(ov) {
      const ids = scopeCols(ov, 'mc');
      const method = $('#missMethod', ov).value;
      const fixed = $('#missFixed', ov).value;
      const s = sh();
      const toDrop = [];
      const stats = {};
      ids.forEach(c => {
        if (method === 'mean' || method === 'median') {
          const vals = [];
          for (const r of s.viewRows) {
            if (App.sheetApi.isSummaryRow(s, r)) continue;
            const n = U.toNumber((s.aoa[r] || [])[c]);
            if (!isNaN(n)) vals.push(n);
          }
          if (method === 'mean') stats[c] = vals.length ? vals.reduce((a, b) => a + b, 0) / vals.length : '';
          else stats[c] = median(vals);
        }
      });
      App.beginEdit('缺失值处理');
      let filled = 0;
      const prev = {};
      for (const r of s.viewRows) {
        if (App.sheetApi.isSummaryRow(s, r)) continue;
        const row = s.aoa[r] || [];
        const miss = ids.filter(c => isBlank(row[c]));
        if (!miss.length) {
          ids.forEach(c => { if (!isBlank(row[c])) prev[c] = row[c]; });
          continue;
        }
        if (method === 'drop') { toDrop.push(r); continue; }
        for (const c of miss) {
          let v = '';
          if (method === 'mean' || method === 'median') v = stats[c];
          else if (method === 'prev') v = prev[c] == null ? '' : prev[c];
          else if (method === 'fixed') v = fixed;
          if (v !== '') { row[c] = v; filled++; }
        }
        ids.forEach(c => { if (!isBlank(row[c])) prev[c] = row[c]; });
      }
      if (method === 'drop') {
        toDrop.sort((a, b) => b - a).forEach(r => s.aoa.splice(r, 1));
        App.sheetApi.refreshCols(s); App.sheetApi.resetView(s); App.commitEdit();
        return `删除了 ${toDrop.length} 行含缺失值的数据`;
      }
      App.commitEdit();
      return `缺失值处理完成，填充了 ${filled} 个单元格`;
    }
    function cleanDup(ov) {
      const ids = getChecked(ov, 'dc');
      const action = $('#dupAction', ov).value;
      const ignoreCase = $('#dupCase', ov).checked;
      const trim = $('#dupSpace', ov).checked;
      const s = sh();
      const useCols = ids.length ? ids : cols().map(c => c.index);
      const seen = new Map();
      const dupRows = [];
      const flags = new Map();
      for (const r of s.viewRows) {
        if (App.sheetApi.isSummaryRow(s, r)) continue;
        const row = s.aoa[r] || [];
        const key = useCols.map(c => {
          let v = cellText(row[c]);
          if (trim) v = v.trim();
          if (ignoreCase) v = v.toLowerCase();
          return v;
        }).join('\u0001');
        if (!key.replace(/\u0001/g, '')) continue;
        if (seen.has(key)) { dupRows.push(r); flags.set(r, true); }
        else seen.set(key, r);
      }
      if (!dupRows.length) return '没有发现重复行';
      App.beginEdit('处理重复');
      if (action === 'delete') {
        dupRows.sort((a, b) => b - a).forEach(r => s.aoa.splice(r, 1));
        App.sheetApi.refreshCols(s); App.sheetApi.resetView(s); App.commitEdit();
        return `删除了 ${dupRows.length} 行重复数据`;
      }
      // 标记：加一列
      const width = s.cols.length;
      s.aoa[s.headerRow].push('重复');
      s.aoa.forEach((row, r) => {
        while (row.length < width + 1) row.push('');
        if (r >= s.dataStart) row[width] = flags.has(r) ? '是' : '否';
      });
      s.widths.push(96);
      App.sheetApi.refreshCols(s); App.sheetApi.resetView(s); App.commitEdit();
      return `已标记 ${dupRows.length} 行重复数据`;
    }
    function cleanOutlier(ov) {
      const c = +$('#outCol', ov).value;
      const method = $('#outMethod', ov).value;
      const action = $('#outAction', ov).value;
      if (c < 0 || !sh().cols[c]) return '请选择一列数字';
      const s = sh();
      const vals = [];
      for (const r of s.viewRows) {
        if (App.sheetApi.isSummaryRow(s, r)) continue;
        const n = U.toNumber((s.aoa[r] || [])[c]);
        if (!isNaN(n)) vals.push({ r, v: n });
      }
      if (vals.length < 4) return '这一列的有效数字太少，无法判断异常值';
      let lo = -Infinity, hi = Infinity;
      if (method === 'sigma') {
        const mean = vals.reduce((a, b) => a + b.v, 0) / vals.length;
        const sd = Math.sqrt(vals.reduce((a, b) => a + (b.v - mean) ** 2, 0) / vals.length);
        lo = mean - 3 * sd; hi = mean + 3 * sd;
      } else if (method === 'range') {
        lo = parseFloat($('#outMin', ov).value); hi = parseFloat($('#outMax', ov).value);
        if (isNaN(lo)) lo = -Infinity; if (isNaN(hi)) hi = Infinity;
      } else {
        const sorted = vals.map(x => x.v).sort((a, b) => a - b);
        const q1 = quantile(sorted, 0.25), q3 = quantile(sorted, 0.75);
        const iqr = q3 - q1;
        lo = q1 - 1.5 * iqr; hi = q3 + 1.5 * iqr;
      }
      const bad = vals.filter(x => x.v < lo || x.v > hi);
      $('#outHint', ov).innerHTML = `异常区间：小于 <b>${isFinite(lo) ? lo.toFixed(2) : '不限'}</b> 或大于 <b>${isFinite(hi) ? hi.toFixed(2) : '不限'}</b>，共 <b>${bad.length}</b> 个。`;
      if (!bad.length) return '没有发现异常值';
      App.beginEdit('异常值处理');
      if (action === 'blank') {
        bad.forEach(x => { s.aoa[x.r][c] = ''; });
        App.commitEdit();
        return `已把 ${bad.length} 个异常值改为空`;
      }
      if (action === 'drop') {
        const rows = bad.map(x => x.r).sort((a, b) => b - a);
        rows.forEach(r => s.aoa.splice(r, 1));
        App.sheetApi.refreshCols(s); App.sheetApi.resetView(s); App.commitEdit();
        return `删除了 ${rows.length} 行异常数据`;
      }
      // mark
      const width = s.cols.length;
      s.aoa[s.headerRow].push('异常');
      s.aoa.forEach((row, r) => { while (row.length < width + 1) row.push(''); if (r >= s.dataStart) row[width] = bad.some(x => x.r === r) ? '是' : '否'; });
      s.widths.push(88);
      App.sheetApi.refreshCols(s); App.sheetApi.resetView(s); App.commitEdit();
      return `已标记 ${bad.length} 个异常值`;
    }
    function cleanNames(ov) {
      const opt = {
        trim: $('#nmTrim', ov).checked, newline: $('#nmNewline', ov).checked, fullHalf: $('#nmFullHalf', ov).checked,
        space: $('#nmSpace', ov).checked, special: $('#nmSpecial', ov).checked, lower: $('#nmLower', ov).checked,
        empty: $('#nmEmpty', ov).checked, dup: $('#nmDup', ov).checked
      };
      const s = sh();
      const row = s.aoa[s.headerRow] || [];
      const names = [];
      for (let c = 0; c < s.cols.length; c++) {
        let n = String(row[c] == null ? '' : row[c]);
        if (opt.newline) n = n.replace(/\r?\n/g, ' ');
        if (opt.trim) n = n.trim();
        if (opt.fullHalf) n = n.replace(/[\uFF01-\uFF5E]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0)).replace(/\u3000/g, ' ');
        if (opt.space) n = n.replace(/\s+/g, '_');
        if (opt.special) n = n.replace(/[^\w\u4e00-\u9fa5]/g, '');
        if (opt.lower) n = n.toLowerCase();
        if (opt.empty && !n) n = '列' + (c + 1);
        names.push(n);
      }
      const finalNames = opt.dup ? App.sheetApi.normalizeHeaderNames(names) : names;
      const changed = finalNames.some((n, i) => n !== row[i]);
      if (!changed) return '列名已经是规范的，没有需要改的地方';
      App.beginEdit('列名规范');
      s.aoa[s.headerRow] = finalNames;
      App.sheetApi.refreshCols(s);
      App.commitEdit();
      return '列名规范完成';
    }
  };

  function quantile(sorted, q) {
    if (!sorted.length) return 0;
    const pos = (sorted.length - 1) * q;
    const base = Math.floor(pos), rest = pos - base;
    return sorted[base + 1] !== undefined ? sorted[base] + rest * (sorted[base + 1] - sorted[base]) : sorted[base];
  }
  function median(vals) {
    if (!vals.length) return '';
    const s = vals.slice().sort((a, b) => a - b);
    const m = Math.floor(s.length / 2);
    return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
  }
  function aggValues(vals, kind) {
    const nums = vals.map(U.toNumber).filter(n => !isNaN(n));
    switch (kind) {
      case 'sum': return nums.reduce((a, b) => a + b, 0);
      case 'avg': return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : '';
      case 'count': return vals.filter(v => !isBlank(v)).length;
      case 'max': return nums.length ? Math.max(...nums) : '';
      case 'min': return nums.length ? Math.min(...nums) : '';
      case 'median': return median(nums);
      case 'std': return nums.length > 1 ? Math.sqrt(nums.reduce((a, b) => a + (b - nums.reduce((x, y) => x + y, 0) / nums.length) ** 2, 0) / nums.length) : 0;
      default: return '';
    }
  }
  T.aggValues = aggValues;

  /* ---------------- 计算与统计 ---------------- */
  const AGG_LABEL = { sum: '求和', avg: '平均值', count: '计数', max: '最大值', min: '最小值', median: '中位数', std: '标准差' };

  T.stats = function () {
    const body = `<div class="tabs"><button class="tab active">① 汇总统计</button><button class="tab">② 函数运算</button><button class="tab">③ 分组聚合</button><button class="tab">④ 分布分析</button></div>
      <div class="tab-panel active" id="stSum">
        <div class="panel"><h4>统计哪些列 <span>默认只列数字列</span></h4><div class="inline">${colCheckboxes('sc', numCols().map(c => c.index), true)}</div></div>
        <div class="panel" style="margin-top:12px"><h4>要哪些指标</h4><div class="form-grid three" id="sumAggs">
          <label class="check"><input type="checkbox" name="sa" value="sum" checked>求和</label>
          <label class="check"><input type="checkbox" name="sa" value="avg" checked>平均值</label>
          <label class="check"><input type="checkbox" name="sa" value="count">计数</label>
          <label class="check"><input type="checkbox" name="sa" value="max">最大值</label>
          <label class="check"><input type="checkbox" name="sa" value="min">最小值</label>
          <label class="check"><input type="checkbox" name="sa" value="median">中位数</label>
        </div></div>
        <div class="form-grid" style="margin-top:12px"><div class="field"><label>结果放到哪里</label>${targetSelect('sumTarget')}</div><div class="field"><label>新工作表名称</label><input class="input" id="sumSheetName" value="汇总统计"></div></div>
        <div class="hint-box">会自动跳过「合计 / 小计 / 总计 / 汇总」等行，避免重复计算。</div>
      </div>
      <div class="tab-panel" id="stFn">
        <div class="form-grid"><div class="field"><label>处理哪一列（数字列）</label><select class="input" id="fnCol">${App.ui.optionList(numCols(), numCols()[0] ? numCols()[0].index : -1)}</select></div>
          <div class="field"><label>函数</label><select class="input" id="fnType">
            <option value="round">四舍五入</option><option value="ceil">向上取整</option><option value="floor">向下取整</option>
            <option value="int">取整数部分</option><option value="abs">取绝对值</option><option value="neg">正负号取反</option>
            <option value="mod">取余数</option><option value="pow">乘方</option><option value="sqrt">开平方</option>
            <option value="mul">整列乘一个系数</option></select></div></div>
        <div class="form-grid three"><div class="field" id="fnParamWrap"><label id="fnParamLabel">小数位 / 参数</label><input class="input" id="fnParam" type="number" step="any" value="2"></div>
          <div class="field"><label>输出方式</label><select class="input" id="fnOut"><option value="new">新增一列</option><option value="overwrite">覆盖原列</option></select></div>
          <div class="field"><label>新列名（可留空）</label><input class="input" id="fnName" placeholder="自动命名"></div></div>
        <div class="hint-box">函数会作用在每个数据行上，合计行保持不动。开平方只对非负数生效。</div>
      </div>
      <div class="tab-panel" id="stGroup">
        <div class="form-grid three"><div class="field"><label>按哪一列分组</label><select class="input" id="grpCol">${App.ui.optionList(cols(), 0)}</select></div>
          <div class="field"><label>汇总哪一列</label><select class="input" id="grpVal">${App.ui.optionList(numCols(), numCols()[0] ? numCols()[0].index : 0)}</select></div>
          <div class="field"><label>算法</label><select class="input" id="grpAgg"><option value="sum">求和</option><option value="avg">平均</option><option value="count">计数</option><option value="max">最大</option><option value="min">最小</option><option value="median">中位数</option></select></div></div>
        <div class="form-grid"><div class="field"><label>结果放到哪里</label>${targetSelect('grpTarget')}</div><div class="field"><label>新工作表名称</label><input class="input" id="grpSheetName" value="分组聚合"></div></div>
        <div class="hint-box">适合「按客户汇总销售额」「按产线汇总产量」「按月份看订单数」。</div>
      </div>
      <div class="tab-panel" id="stDist">
        <div class="form-grid three"><div class="field"><label>分析哪一列（数字列）</label><select class="input" id="distCol">${App.ui.optionList(numCols(), numCols()[0] ? numCols()[0].index : -1)}</select></div>
          <div class="field"><label>分成几组</label><input class="input" id="distBins" type="number" min="3" max="20" value="8"></div>
          <div class="field"><label>结果放到哪里</label>${targetSelect('distTarget')}</div></div>
        <div class="preview-wrap"><div class="preview-head"><b>分布预览</b><span class="right">点「应用」前先看看</span></div><div id="distPreview" style="padding:14px"></div></div>
      </div>`;
    App.openModal({
      title: '计算与统计', sub: '求和、平均、计数、分组、分布，一次算完。', size: 'xl', body,
      footer: [
        { text: '取消', id: 'c', onClick: close => close() },
        { text: '应用', kind: 'primary', id: 'ok', onClick: (close, ov) => {
          const idx = $$('.tab', ov).findIndex(t => t.classList.contains('active'));
          const fn = [sumStats, fnMath, groupAgg, distribution][idx];
          const msg = fn(ov);
          if (msg === false) return;
          close(); App.toast(msg, 'ok');
        } }
      ],
      onMount: ov => {
        App.ui.bindTabs(ov, i => { if (i === 3) drawDist(); });
        $('#fnType', ov).addEventListener('change', () => {
          const t = $('#fnType', ov).value;
          const label = t === 'round' ? '保留几位小数' : t === 'mod' ? '除以几取余' : t === 'pow' ? '几次方' : t === 'mul' ? '乘以多少' : '参数（部分函数可忽略）';
          $('#fnParamLabel', ov).textContent = label;
        });
        ['#distCol', '#distBins'].forEach(id => { const el = $(id, ov); if (el) { el.addEventListener('change', drawDist); el.addEventListener('input', drawDist); } });
        drawDist();
        function drawDist() {
          const box = $('#distPreview', ov); if (!box) return;
          const c = +$('#distCol', ov).value;
          if (c < 0 || !sh().cols[c]) { box.innerHTML = '<span class="tiny muted">没有可分析的数字列</span>'; return; }
          const vals = [];
          for (const r of sh().viewRows) {
            if (App.sheetApi.isSummaryRow(sh(), r)) continue;
            const n = U.toNumber((sh().aoa[r] || [])[c]); if (!isNaN(n)) vals.push(n);
          }
          if (!vals.length) { box.innerHTML = '<span class="tiny muted">这一列没有数字</span>'; return; }
          const bins = Math.max(3, Math.min(20, parseInt($('#distBins', ov).value, 10) || 8));
          const lo = Math.min(...vals), hi = Math.max(...vals);
          const step = (hi - lo) / bins || 1;
          const counts = new Array(bins).fill(0);
          vals.forEach(v => { let i = Math.floor((v - lo) / step); if (i >= bins) i = bins - 1; if (i < 0) i = 0; counts[i]++; });
          const max = Math.max(...counts);
          box.innerHTML = counts.map((n, i) => {
            const from = lo + i * step, to = lo + (i + 1) * step;
            return `<div style="display:flex;align-items:center;gap:8px;margin-bottom:6px;font-size:11px">
              <span style="width:110px;color:var(--muted);text-align:right">${from.toFixed(1)} ~ ${to.toFixed(1)}</span>
              <div style="flex:1;height:14px;background:var(--input);border-radius:4px;overflow:hidden"><div style="width:${(n / max * 100).toFixed(1)}%;height:100%;background:var(--accent);opacity:.8"></div></div>
              <span style="width:38px;text-align:right">${n}</span></div>`;
          }).join('') + `<div class="tiny muted" style="margin-top:8px">样本 ${vals.length} 个 · 最小 ${lo.toFixed(2)} · 最大 ${hi.toFixed(2)} · 平均 ${(vals.reduce((a, b) => a + b, 0) / vals.length).toFixed(2)} · 中位数 ${median(vals).toFixed ? median(vals).toFixed(2) : median(vals)}</div>`;
        }
      }
    });

    function sumStats(ov) {
      const ids = getChecked(ov, 'sc');
      const aggs = $$('input[name="sa"]:checked', ov).map(x => x.value);
      if (!ids.length) return '至少选择一列';
      if (!aggs.length) return '至少选择一个指标';
      const s = sh();
      const aoa = [['统计项'].concat(ids.map(c => s.cols[c].name))];
      aggs.forEach(a => {
        const row = [AGG_LABEL[a] || a];
        ids.forEach(c => {
          const vals = [];
          for (const r of s.viewRows) {
            if (App.sheetApi.isSummaryRow(s, r)) continue;
            vals.push((s.aoa[r] || [])[c]);
          }
          row.push(aggValues(vals, a));
        });
        aoa.push(row);
      });
      const target = $('#sumTarget', ov).value;
      writeBlock('汇总统计', aoa, target, $('#sumSheetName', ov).value || '汇总统计');
      return '汇总统计完成';
    }
    function fnMath(ov) {
      const c = +$('#fnCol', ov).value, type = $('#fnType', ov).value, param = parseFloat($('#fnParam', ov).value);
      if (c < 0 || !sh().cols[c]) return '请选择一列数字';
      const s = sh();
      const out = $('#fnOut', ov).value;
      let name = $('#fnName', ov).value.trim() || (s.cols[c].name + '·' + ({ round: '四舍五入', ceil: '向上取整', floor: '向下取整', int: '取整', abs: '绝对值', neg: '取反', mod: '取余', pow: '乘方', sqrt: '开平方', mul: '乘系数' }[type]));
      const width = s.cols.length;
      const results = new Map();
      for (const r of s.viewRows) {
        if (App.sheetApi.isSummaryRow(s, r)) continue;
        let n = U.toNumber((s.aoa[r] || [])[c]);
        if (isNaN(n)) { results.set(r, ''); continue; }
        let v = n;
        switch (type) {
          case 'round': v = +n.toFixed(isNaN(param) ? 2 : Math.max(0, Math.min(10, param))); break;
          case 'ceil': v = Math.ceil(n); break;
          case 'floor': v = Math.floor(n); break;
          case 'int': v = Math.trunc(n); break;
          case 'abs': v = Math.abs(n); break;
          case 'neg': v = -n; break;
          case 'mod': v = isNaN(param) || param === 0 ? '' : n % param; break;
          case 'pow': v = Math.pow(n, isNaN(param) ? 2 : param); break;
          case 'sqrt': v = n < 0 ? '' : Math.sqrt(n); break;
          case 'mul': v = isNaN(param) ? n : n * param; break;
        }
        results.set(r, v);
      }
      App.beginEdit('函数运算');
      if (out === 'overwrite') {
        results.forEach((v, r) => { s.aoa[r][c] = v; });
        App.sheetApi.refreshCols(s);
      } else {
        s.aoa.forEach((row, r) => { while (row.length < width + 1) row.push(''); row[width] = r === s.headerRow ? name : (results.has(r) ? results.get(r) : ''); });
        s.widths.push(110);
        App.sheetApi.refreshCols(s); App.sheetApi.resetView(s);
      }
      App.commitEdit(); App.grid.renderAll();
      return `函数运算完成，处理了 ${results.size} 行`;
    }
    function groupAgg(ov) {
      const gc = +$('#grpCol', ov).value, vc = +$('#grpVal', ov).value, agg = $('#grpAgg', ov).value;
      if (gc < 0 || vc < 0) return '请选择分组列和汇总列';
      const s = sh();
      const groups = new Map();
      for (const r of s.viewRows) {
        if (App.sheetApi.isSummaryRow(s, r)) continue;
        const row = s.aoa[r] || [];
        const key = cellText(row[gc]) || '（空白）';
        if (!groups.has(key)) groups.set(key, []);
        groups.get(key).push(row[vc]);
      }
      const aoa = [['分组', `${s.cols[vc].name}·${AGG_LABEL[agg]}`]];
      const list = Array.from(groups.entries()).map(([k, vals]) => [k, aggValues(vals, agg), vals.length]);
      list.sort((a, b) => {
        const va = typeof a[1] === 'number' ? a[1] : -Infinity, vb = typeof b[1] === 'number' ? b[1] : -Infinity;
        return vb - va;
      });
      list.forEach(x => aoa.push([x[0], x[1]]));
      const target = $('#grpTarget', ov).value;
      writeBlock('分组聚合', aoa, target, $('#grpSheetName', ov).value || '分组聚合');
      return `分组聚合完成，共 ${list.length} 组`;
    }
    function distribution(ov) {
      const c = +$('#distCol', ov).value, bins = Math.max(3, Math.min(20, parseInt($('#distBins', ov).value, 10) || 8));
      if (c < 0) return '请选择一列数字';
      const s = sh();
      const vals = [];
      for (const r of s.viewRows) {
        if (App.sheetApi.isSummaryRow(s, r)) continue;
        const n = U.toNumber((s.aoa[r] || [])[c]); if (!isNaN(n)) vals.push(n);
      }
      if (vals.length < 3) return '有效数字太少';
      const lo = Math.min(...vals), hi = Math.max(...vals), step = (hi - lo) / bins || 1;
      const counts = new Array(bins).fill(0);
      vals.forEach(v => { let i = Math.floor((v - lo) / step); if (i >= bins) i = bins - 1; if (i < 0) i = 0; counts[i]++; });
      const aoa = [[s.cols[c].name + ' 区间', '频数', '占比']];
      counts.forEach((n, i) => {
        aoa.push([`${(lo + i * step).toFixed(2)} ~ ${(lo + (i + 1) * step).toFixed(2)}`, n, n / vals.length]);
      });
      aoa.push(['合计', vals.length, 1]);
      writeBlock('分布分析', aoa, $('#distTarget', ov).value, '分布分析');
      return `分布分析完成，共 ${vals.length} 个样本`;
    }
  };

  /* ---------------- 底部一键汇总行 ---------------- */
  T.bottomSummary = function () {
    if (!numCols().length) { App.toast('这张表没有识别到数字列，先在「列类型转换」里转一下', 'warn'); return; }
    const body = `<div class="panel"><h4>选择要汇总的列</h4><div class="inline">${colCheckboxes('bc', numCols().map(c => c.index), true)}</div></div>
      <div class="panel" style="margin-top:12px"><h4>要加哪些汇总行</h4><div class="form-grid three">
        <label class="check"><input type="checkbox" name="ba" value="sum" checked>求和</label>
        <label class="check"><input type="checkbox" name="ba" value="avg">平均值</label>
        <label class="check"><input type="checkbox" name="ba" value="count">计数</label>
        <label class="check"><input type="checkbox" name="ba" value="max">最大值</label>
        <label class="check"><input type="checkbox" name="ba" value="min">最小值</label>
        <label class="check"><input type="checkbox" name="ba" value="median">中位数</label>
      </div></div>
      <div class="hint-box" style="margin-top:12px">会先删掉之前加的汇总行，再追加新的，所以反复点也不会越来越长。原来的「合计」行也不会被重复计算。</div>`;
    App.openModal({
      title: '底部一键汇总行', sub: '在表格最下面加几行汇总，合计行自动跳过。', body,
      footer: [
        { text: '取消', id: 'c', onClick: close => close() },
        { text: '添加到表底', kind: 'primary', id: 'ok', onClick: (close, ov) => {
          const ids = getChecked(ov, 'bc');
          const aggs = $$('input[name="ba"]:checked', ov).map(x => x.value);
          if (!ids.length) { App.toast('至少选择一列', 'warn'); return; }
          if (!aggs.length) { App.toast('至少选择一个汇总指标', 'warn'); return; }
          const s = sh();
          App.beginEdit('底部汇总行');
          detectSummaryRows(s);
          // 先算好结果，再删旧汇总行，避免 viewRows 索引错位
          const stats = aggs.map(a => {
            const row = new Array(s.cols.length).fill('');
            row[0] = AGG_LABEL[a] || a;
            ids.forEach(c => {
              const vals = [];
              for (const r of s.viewRows) {
                if (App.sheetApi.isSummaryRow(s, r)) continue;
                vals.push((s.aoa[r] || [])[c]);
              }
              row[c] = aggValues(vals, a);
            });
            return row;
          });
          const remove = Array.from(s.summaryRows).sort((a, b) => b - a);
          remove.forEach(r => s.aoa.splice(r, 1));
          // 同时删掉末尾连续的合计行
          while (s.aoa.length > s.dataStart) {
            const row = s.aoa[s.aoa.length - 1] || [];
            if (row.slice(0, 4).some(v => U.isTotalText(v))) s.aoa.pop(); else break;
          }
          s.summaryRows = new Set();
          stats.forEach(row => { s.aoa.push(row); s.summaryRows.add(s.aoa.length - 1); });
          App.sheetApi.refreshCols(s); App.sheetApi.resetView(s);
          App.commitEdit(); App.grid.renderAll(); close();
          App.toast(`已在底部添加 ${stats.length} 行汇总`, 'ok');
        } }
      ]
    });
  };

  /* ---------------- 一键美化 ---------------- */
  const PALETTES = {
    blue: { key: 'blue', name: '商务蓝', header: '2F5D7C', ink: 'FFFFFF', zebra: 'EDF3F7', total: 'E8F0F6', title: '244B63' },
    green: { key: 'green', name: '墨绿', header: '3C5A4B', ink: 'FFFFFF', zebra: 'EEF4F0', total: 'E7F0EA', title: '2F4A3D' },
    camel: { key: 'camel', name: '暖驼', header: '9A6B45', ink: 'FFFFFF', zebra: 'F8F2EA', total: 'F4EBDF', title: '7B5234' },
    rose: { key: 'rose', name: '玫瑰灰', header: '9A6476', ink: 'FFFFFF', zebra: 'F9F1F3', total: 'F5E8EC', title: '7C4D5D' }
  };
  T.beautify = function () {
    const body = `<div class="panel"><h4>选择一套配色</h4><div class="palette-grid">
      ${Object.values(PALETTES).map((p, i) => `<label class="palette-card"><input type="radio" name="pal" value="${p.key}" ${i === 3 ? 'checked' : ''}><div class="palette-swatch" style="background:linear-gradient(135deg,#${p.header},#${p.header}cc)"></div><b>${p.name}</b></label>`).join('')}
    </div></div>
    <div class="form-grid" style="margin-top:12px"><div class="field"><label>表格标题（导出时加在最上方，可留空）</label><input class="input" id="btTitle" placeholder="例如 2026 年 12 月销售明细"></div>
      <div class="field"><label>选项</label><div class="inline" style="padding-top:8px"><label class="check"><input type="checkbox" id="btZebra" checked>隔行浅色</label><label class="check"><input type="checkbox" id="btTotal" checked>汇总行加粗</label></div></div></div>
    <div class="preview-wrap"><div class="preview-head"><b>效果预览</b><span class="right">导出 xlsx 时会保留这套样式</span></div>
      <div style="padding:14px;overflow:auto"><table class="preview-table" style="min-width:420px"><thead><tr><th style="background:#9A6476;color:#fff">日期</th><th style="background:#9A6476;color:#fff">客户</th><th style="background:#9A6476;color:#fff">金额</th></tr></thead><tbody>
        <tr><td>2026-12-01</td><td>林小满</td><td class="num">1,280.00</td></tr><tr><td>2026-12-02</td><td>周予安</td><td class="num">960.00</td></tr><tr><td>2026-12-03</td><td>许知夏</td><td class="num">2,340.00</td></tr>
        <tr style="font-weight:700"><td>合计</td><td></td><td class="num">4,580.00</td></tr></tbody></table></div></div>
    <div class="hint-box" style="margin-top:12px">美化会另存一个「-美化.xlsx」文件，不会覆盖原表。浏览器里看到的表格风格不受影响。</div>`;
    App.openModal({
      title: '一键美化排版', sub: '导出前统一观感：表头、隔行、汇总行、列宽。', size: 'lg', body,
      footer: [
        { text: '取消', id: 'c', onClick: close => close() },
        { text: '应用并导出 xlsx', kind: 'primary', id: 'ok', onClick: (close, ov) => {
          const palKey = ($$('input[name="pal"]:checked', ov)[0] || {}).value || 'rose';
          const pal = PALETTES[palKey];
          exportBeautified(pal, $('#btTitle', ov).value.trim(), $('#btZebra', ov).checked, $('#btTotal', ov).checked);
          close();
        } }
      ]
    });
  };
  function exportBeautified(pal, title, zebra, boldTotal) {
    const s = sh();
    const aoa = U.cloneAoa(s.aoa);
    const offset = title ? 1 : 0;
    if (title) aoa.unshift([title]);
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const range = XLSX.utils.decode_range(ws['!ref']);
    if (title) {
      ws['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: Math.max(0, s.cols.length - 1) } }];
      const cell = ws['A1'];
      if (cell) cell.s = { font: { name: 'Microsoft YaHei', sz: 18, bold: true, color: { rgb: pal.title } }, alignment: { horizontal: 'center', vertical: 'center' } };
      ws['!rows'] = [{ hpt: 34 }];
    }
    const headerR = s.headerRow + offset;
    const border = { top: { style: 'thin', color: { rgb: 'D9D2D5' } }, bottom: { style: 'thin', color: { rgb: 'D9D2D5' } }, left: { style: 'thin', color: { rgb: 'D9D2D5' } }, right: { style: 'thin', color: { rgb: 'D9D2D5' } } };
    for (let r = 0; r <= range.e.r; r++) {
      for (let c = 0; c <= range.e.c; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        if (!ws[addr]) ws[addr] = { t: 's', v: '' };
        const cell = ws[addr];
        if (r === 0 && title) continue;
        const isH = r === headerR;
        const isT = boldTotal && U.isTotalText((aoa[r] || [])[c]);
        const base = { font: { name: 'Microsoft YaHei', sz: 10.5, color: { rgb: '463C40' } }, border, alignment: { vertical: 'center' } };
        if (isH) { base.font = { name: 'Microsoft YaHei', sz: 10.5, bold: true, color: { rgb: pal.ink } }; base.fill = { fgColor: { rgb: pal.header } }; base.alignment = { horizontal: 'center', vertical: 'center' }; }
        else if (isT) { base.font = { name: 'Microsoft YaHei', sz: 10.5, bold: true, color: { rgb: pal.title } }; base.fill = { fgColor: { rgb: pal.total } }; }
        else if (zebra && r > headerR && (r - headerR) % 2 === 0) base.fill = { fgColor: { rgb: pal.zebra } };
        if (typeof cell.v === 'number') base.alignment = { horizontal: 'right', vertical: 'center' };
        cell.s = base;
      }
    }
    ws['!cols'] = s.widths.map(w => ({ wch: Math.max(8, Math.round(w / 7)) }));
    if (title) ws['!cols'] = s.widths.map(w => ({ wch: Math.max(8, Math.round(w / 7)) }));
    ws['!autofilter'] = { ref: XLSX.utils.encode_range({ s: { r: headerR, c: 0 }, e: { r: range.e.r, c: range.e.c } }) };
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, U.sanitizeName(s.name).slice(0, 31));
    const buf = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    U.downloadArrayBuffer(buf, U.sanitizeName(App.state.wb.base + '-美化') + '.xlsx');
    App.toast('已导出美化后的 Excel', 'ok');
  }

  /* ---------------- 列类型转换 ---------------- */
  T.typeConvert = function (c) {
    if (c == null) c = App.state.selection ? App.state.selection.c1 : 0;
    const body = `<div class="field"><label>选择要转换的列</label><select class="input" id="tcCol">${App.ui.optionList(cols(), c)}</select></div>
      <div class="field"><label>转换为目标类型</label><select class="input" id="tcType">
        <option value="text">文本（String）</option><option value="number">数值（Number）</option>
        <option value="date">日期（Date）</option><option value="int">整数（Integer）</option></select></div>
      <div class="hint-box">转换不了的单元格会变成空值，并提示数量。合计行会保持原样。</div>`;
    App.openModal({
      title: '列类型转换', sub: '把一列统一成文本、数值、日期或整数。', size: 'sm', body,
      footer: [
        { text: '取消', id: 'c', onClick: close => close() },
        { text: '转换', kind: 'primary', id: 'ok', onClick: (close, ov) => {
          const cc = +$('#tcCol', ov).value, type = $('#tcType', ov).value;
          const s = sh();
          App.beginEdit('列类型转换');
          let ok = 0, fail = 0;
          for (const r of s.viewRows) {
            if (App.sheetApi.isSummaryRow(s, r)) continue;
            const v = (s.aoa[r] || [])[cc];
            if (v == null || v === '') continue;
            if (type === 'text') { s.aoa[r][cc] = U.isDate(v) ? U.fmtDate(v) : String(v); ok++; }
            else if (type === 'number') { const n = U.toNumber(v); if (isNaN(n)) { s.aoa[r][cc] = ''; fail++; } else { s.aoa[r][cc] = n; ok++; } }
            else if (type === 'int') { const n = U.toNumber(v); if (isNaN(n)) { s.aoa[r][cc] = ''; fail++; } else { s.aoa[r][cc] = Math.trunc(n); ok++; } }
            else { const d = U.toDate(v); if (!d) { s.aoa[r][cc] = ''; fail++; } else { s.aoa[r][cc] = d; ok++; } }
          }
          App.sheetApi.refreshCols(s); App.commitEdit(); App.grid.renderAll(); close();
          App.toast(`转换完成：成功 ${ok} 个${fail ? '，失败 ' + fail + ' 个已置空' : ''}`, fail ? 'warn' : 'ok');
        } }
      ]
    });
  };

  /* ---------------- 批量编辑 ---------------- */
  T.batchEdit = function () {
    const n = App.state.selection ? {
      r1: Math.min(App.state.selection.r1, App.state.selection.r2), r2: Math.max(App.state.selection.r1, App.state.selection.r2),
      c1: Math.min(App.state.selection.c1, App.state.selection.c2), c2: Math.max(App.state.selection.c1, App.state.selection.c2)
    } : null;
    if (!n) { App.toast('先在表格里选中一块区域', 'warn'); return; }
    const body = `<div class="hint-box" style="margin-bottom:12px">当前选区：第 ${n.r1 + 1}–${n.r2 + 1} 行，第 ${n.c1 + 1}–${n.c2 + 1} 列，共 ${(n.r2 - n.r1 + 1) * (n.c2 - n.c1 + 1)} 个单元格。</div>
      <div class="field"><label>编辑方式</label><select class="input" id="beMode">
        <option value="set">设置成同一个值</option><option value="down">用选区内第一行向下填充</option>
        <option value="right">用选区内第一列向右填充</option><option value="affix">统一加前缀 / 后缀</option><option value="clear">清空选区</option></select></div>
      <div class="field" id="beValueWrap"><label>值</label><input class="input" id="beValue" placeholder="要填入的内容"></div>
      <div class="form-grid" id="beAffixWrap" style="display:none"><div class="field"><label>前缀</label><input class="input" id="bePrefix"></div><div class="field"><label>后缀</label><input class="input" id="beSuffix"></div></div>`;
    App.openModal({
      title: '批量编辑选中区域', sub: '一次改一块，不用一个个点。', body,
      footer: [
        { text: '取消', id: 'c', onClick: close => close() },
        { text: '应用', kind: 'primary', id: 'ok', onClick: (close, ov) => {
          const mode = $('#beMode', ov).value;
          const s = sh();
          App.beginEdit('批量编辑');
          if (mode === 'set') {
            const v = $('#beValue', ov).value;
            for (let vr = n.r1; vr <= n.r2; vr++) for (let c = n.c1; c <= n.c2; c++) s.aoa[s.viewRows[vr]][c] = parseForCol(v, c);
          } else if (mode === 'clear') {
            for (let vr = n.r1; vr <= n.r2; vr++) for (let c = n.c1; c <= n.c2; c++) s.aoa[s.viewRows[vr]][c] = '';
          } else if (mode === 'down') {
            const source = (s.aoa[s.viewRows[n.r1]] || []).slice(n.c1, n.c2 + 1);
            for (let vr = n.r1 + 1; vr <= n.r2; vr++) for (let c = n.c1; c <= n.c2; c++) s.aoa[s.viewRows[vr]][c] = source[c - n.c1];
          } else if (mode === 'right') {
            const source = [];
            for (let vr = n.r1; vr <= n.r2; vr++) source.push((s.aoa[s.viewRows[vr]] || [])[n.c1]);
            for (let vr = n.r1; vr <= n.r2; vr++) for (let c = n.c1 + 1; c <= n.c2; c++) s.aoa[s.viewRows[vr]][c] = source[vr - n.r1];
          } else if (mode === 'affix') {
            const pre = $('#bePrefix', ov).value, suf = $('#beSuffix', ov).value;
            for (let vr = n.r1; vr <= n.r2; vr++) for (let c = n.c1; c <= n.c2; c++) {
              const v = (s.aoa[s.viewRows[vr]] || [])[c];
              if (!U.isDate(v) && typeof v !== 'number') s.aoa[s.viewRows[vr]][c] = pre + String(v == null ? '' : v) + suf;
            }
          }
          App.sheetApi.refreshCols(s); App.commitEdit(); App.grid.renderAll(); close();
          App.toast('批量编辑完成', 'ok');
        } }
      ],
      onMount: ov => {
        $('#beMode', ov).addEventListener('change', e => {
          const m = e.target.value;
          $('#beValueWrap', ov).style.display = m === 'set' ? '' : 'none';
          $('#beAffixWrap', ov).style.display = m === 'affix' ? '' : 'none';
        });
      }
    });
    function parseForCol(v, c) {
      if ((sh().cols[c] || {}).type === 'number') { const n = U.toNumber(v); if (!isNaN(n)) return n; }
      if ((sh().cols[c] || {}).type === 'date') { const d = U.toDate(v); if (d) return d; }
      return v;
    }
  };

  /* ---------------- 列统计 ---------------- */
  T.columnStats = function (c) {
    if (c == null) c = App.state.selection ? App.state.selection.c1 : 0;
    const body = `<div class="form-grid"><div class="field"><label>统计哪一列</label><select class="input" id="csCol">${App.ui.optionList(cols(), c)}</select></div>
      <div class="field"><label>指标</label><select class="input" id="csAgg"><option value="sum">求和</option><option value="avg">平均值</option><option value="count">计数</option><option value="max">最大值</option><option value="min">最小值</option><option value="median">中位数</option><option value="std">标准差</option></select></div></div>
      <div class="field"><label>结果放到哪里</label>${targetSelect('csTarget')}</div>
      <div class="preview-wrap"><div class="preview-head"><b>结果</b><span class="right" id="csPreview"></span></div><div id="csBody" style="padding:16px"></div></div>`;
    App.openModal({
      title: '列统计', sub: '一列求和、平均、最大、最小、中位数。', body,
      footer: [
        { text: '取消', id: 'c', onClick: close => close() },
        { text: '应用', kind: 'primary', id: 'ok', onClick: (close, ov) => {
          const cc = +$('#csCol', ov).value, agg = $('#csAgg', ov).value;
          const s = sh();
          const vals = [];
          for (const r of s.viewRows) { if (!App.sheetApi.isSummaryRow(s, r)) vals.push((s.aoa[r] || [])[cc]); }
          const v = aggValues(vals, agg);
          writeBlock('列统计', [[s.cols[cc].name, AGG_LABEL[agg] || agg], [s.cols[cc].name, v]], $('#csTarget', ov).value, '列统计');
          close(); App.toast('列统计完成', 'ok');
        } }
      ],
      onMount: ov => {
        function update() {
          const cc = +$('#csCol', ov).value, agg = $('#csAgg', ov).value;
          const s = sh();
          const vals = [];
          for (const r of s.viewRows) { if (!App.sheetApi.isSummaryRow(s, r)) vals.push((s.aoa[r] || [])[cc]); }
          const v = aggValues(vals, agg);
          $('#csBody', ov).innerHTML = `<div style="font-size:26px;font-weight:700;color:var(--title)">${esc(fmtCell(v, 'number'))}</div><div class="tiny muted" style="margin-top:6px">${esc(s.cols[cc].name)} · ${AGG_LABEL[agg] || agg} · 有效 ${vals.filter(x => !isBlank(x)).length} 个</div>`;
        }
        $('#csCol', ov).addEventListener('change', update); $('#csAgg', ov).addEventListener('change', update); update();
      }
    });
  };

  /* ---------------- 交叉透视表 ---------------- */
  T.pivot = function () {
    const body = `<div class="form-grid"><div class="field"><label>行（放在左边）</label><select class="input" id="pvRow">${App.ui.optionList(cols(), 0)}</select></div>
      <div class="field"><label>列（放在上方，可留空）</label><select class="input" id="pvCol"><option value="-1">不拆列</option>${App.ui.optionList(cols(), -1)}</select></div>
      <div class="field"><label>数值（要汇总的列）</label><select class="input" id="pvVal">${App.ui.optionList(numCols(), numCols()[0] ? numCols()[0].index : 0)}</select></div>
      <div class="field"><label>算法</label><select class="input" id="pvAgg"><option value="sum">求和</option><option value="avg">平均值</option><option value="count">计数</option><option value="max">最大</option><option value="min">最小</option></select></div></div>
      <div class="field"><label>结果放到哪里</label>${targetSelect('pvTarget', 'new')}</div>
      <div class="hint-box">行、列、数值不能选同一列；列的唯一值太多时会自动截断到 30 个，避免表格过宽。</div>`;
    App.openModal({
      title: '交叉透视表', sub: '行、列、数值三个维度，自动汇总。', size: 'lg', body,
      footer: [
        { text: '取消', id: 'c', onClick: close => close() },
        { text: '生成透视表', kind: 'primary', id: 'ok', onClick: (close, ov) => {
          const rc = +$('#pvRow', ov).value, cc = +$('#pvCol', ov).value, vc = +$('#pvVal', ov).value, agg = $('#pvAgg', ov).value;
          if (rc === cc || rc === vc || cc === vc) { App.toast('行、列、数值不能选同一列', 'warn'); return; }
          const s = sh();
          const rowsMap = new Map(), colMap = new Map(), cells = new Map();
          for (const r of s.viewRows) {
            if (App.sheetApi.isSummaryRow(s, r)) continue;
            const row = s.aoa[r] || [];
            const rk = cellText(row[rc]) || '（空白）';
            const ck = cc < 0 ? '数值' : (cellText(row[cc]) || '（空白）');
            rowsMap.set(rk, (rowsMap.get(rk) || 0) + 1); colMap.set(ck, 1);
            const key = rk + '\u0001' + ck;
            if (!cells.has(key)) cells.set(key, []);
            cells.get(key).push(row[vc]);
          }
          let rowKeys = Array.from(rowsMap.keys()).sort((a, b) => a.localeCompare(b, 'zh-CN'));
          let colKeys = Array.from(colMap.keys()).sort((a, b) => a.localeCompare(b, 'zh-CN'));
          if (colKeys.length > 30) colKeys = colKeys.slice(0, 30);
          const aoa = [[(s.cols[rc].name + ' \\ ' + (cc < 0 ? s.cols[vc].name : s.cols[cc].name))].concat(colKeys).concat(['合计'])];
          rowKeys.forEach(rk => {
            const row = [rk];
            let total = [];
            colKeys.forEach(ck => { const vals = cells.get(rk + '\u0001' + ck) || []; row.push(aggValues(vals, agg)); total = total.concat(vals); });
            row.push(aggValues(total, agg));
            aoa.push(row);
          });
          const totalRow = ['合计'];
          const allVals = [];
          colKeys.forEach(ck => {
            const vals = [];
            rowKeys.forEach(rk => { const vv = cells.get(rk + '\u0001' + ck) || []; vals.push(...vv); });
            totalRow.push(aggValues(vals, agg)); allVals.push(...vals);
          });
          totalRow.push(aggValues(allVals, agg));
          aoa.push(totalRow);
          writeBlock('交叉透视表', aoa, $('#pvTarget', ov).value, '透视表');
          close(); App.toast(`已生成 ${rowKeys.length} 行 × ${colKeys.length} 列透视表`, 'ok');
        } }
      ]
    });
  };

  /* ---------------- 条件统计 ---------------- */
  T.condStat = function () {
    const body = `<div class="form-grid three"><div class="field"><label>条件列</label><select class="input" id="cs2Col">${App.ui.optionList(cols(), 0)}</select></div>
      <div class="field"><label>条件</label><select class="input" id="cs2Op">${OPS.map(o => `<option value="${o[0]}">${o[1]}</option>`).join('')}</select></div>
      <div class="field"><label>值</label><input class="input" id="cs2Val" placeholder="例如 华东"></div></div>
      <div class="form-grid three" style="margin-top:12px"><div class="field"><label>汇总列（数字）</label><select class="input" id="cs2Sum">${App.ui.optionList(numCols(), numCols()[0] ? numCols()[0].index : 0)}</select></div>
      <div class="field"><label>算法</label><select class="input" id="cs2Agg"><option value="sum">求和</option><option value="count">计数</option><option value="avg">平均</option></select></div>
      <div class="field"><label>结果放到哪里</label>${targetSelect('cs2Target')}</div></div>
      <div class="hint-box">先按条件筛出符合条件的行，再对汇总列求和。和 Excel 的 SUMIF 一个意思。</div>`;
    App.openModal({
      title: '条件统计（SUMIF）', sub: '符合某个条件的行，单独汇总。', size: 'lg', body,
      footer: [
        { text: '取消', id: 'c', onClick: close => close() },
        { text: '计算', kind: 'primary', id: 'ok', onClick: (close, ov) => {
          const s = sh();
          const c = +$('#cs2Col', ov).value, op = $('#cs2Op', ov).value, val = $('#cs2Val', ov).value;
          const sumC = +$('#cs2Sum', ov).value, agg = $('#cs2Agg', ov).value;
          const vals = [], matched = [];
          for (const r of s.viewRows) {
            if (App.sheetApi.isSummaryRow(s, r)) continue;
            const row = s.aoa[r] || [];
            const cond = { col: c, op, val };
            if (evalCond(row, cond)) { matched.push(r); vals.push(row[sumC]); }
          }
          const v = aggValues(vals, agg);
          const aoa = [['条件', '匹配行数', `${s.cols[sumC].name}·${AGG_LABEL[agg]}`], [`${s.cols[c].name} ${op} ${val}`, matched.length, v]];
          writeBlock('条件统计', aoa, $('#cs2Target', ov).value, '条件统计');
          close(); App.toast(`匹配 ${matched.length} 行，结果已生成`, 'ok');
        } }
      ]
    });
  };

  /* ---------------- 新增计算列 / 行内四则 ---------------- */
  T.calcColumn = function () { calcDialog('calc'); };
  T.rowMath = function () { calcDialog('row'); };
  function calcDialog(mode) {
    const body = `<div class="tabs"><button class="tab active">两列四则运算</button><button class="tab">自定义表达式</button></div>
      <div class="tab-panel active" id="calcSimple">
        <div class="form-grid three"><div class="field"><label>第一列</label><select class="input" id="cmA">${App.ui.optionList(numCols(), numCols()[0] ? numCols()[0].index : 0)}</select></div>
          <div class="field"><label>运算</label><select class="input" id="cmOp"><option value="+">加 +</option><option value="-">减 −</option><option value="*">乘 ×</option><option value="/">除 ÷</option></select></div>
          <div class="field"><label>第二列</label><select class="input" id="cmB">${App.ui.optionList(numCols(), numCols()[1] ? numCols()[1].index : 0)}</select></div></div>
        <div class="form-grid"><div class="field"><label>新列名</label><input class="input" id="cmName" value="计算结果"></div><div class="field"><label>小数位</label><input class="input" id="cmDigits" type="number" min="0" max="8" value="2"></div></div>
      </div>
      <div class="tab-panel" id="calcExpr">
        <div class="field"><label>表达式</label><input class="input" id="ceExpr" placeholder="例如 {数量} * {单价} 或 ROUND({金额} / {数量}, 2)"></div>
        <div class="form-grid two"><div class="field"><label>新列名</label><input class="input" id="ceName" value="计算结果"></div><div class="field"><label>小数位</label><input class="input" id="ceDigits" type="number" min="0" max="8" value="2"></div></div>
        <div class="hint-box">用 <b>{列名}</b> 引用当前行；支持 + − × ÷、括号、ROUND、ABS、MIN、MAX。例如 <b>{销售额} - {成本}</b>。</div>
        <div id="ceHelp" class="tiny muted" style="margin-top:8px"></div>
      </div>`;
    App.openModal({
      title: mode === 'row' ? '行内四则运算' : '新增计算列', sub: '按行计算，生成一列新数据。', size: 'lg', body,
      footer: [
        { text: '取消', id: 'c', onClick: close => close() },
        { text: '生成新列', kind: 'primary', id: 'ok', onClick: (close, ov) => {
          const idx = $$('.tab', ov).findIndex(t => t.classList.contains('active'));
          if (idx === 0) simpleCalc(ov, close); else exprCalc(ov, close);
        } }
      ],
      onMount: ov => { App.ui.bindTabs(ov); }
    });
    function simpleCalc(ov, close) {
      const s = sh();
      const a = +$('#cmA', ov).value, b = +$('#cmB', ov).value, op = $('#cmOp', ov).value;
      let name = $('#cmName', ov).value.trim() || '计算结果';
      const digits = parseInt($('#cmDigits', ov).value, 10) || 0;
      const width = s.cols.length;
      const vals = new Map();
      for (const r of s.viewRows) {
        if (App.sheetApi.isSummaryRow(s, r)) continue;
        const x = U.toNumber((s.aoa[r] || [])[a]), y = U.toNumber((s.aoa[r] || [])[b]);
        let v = '';
        if (!isNaN(x) && !isNaN(y)) {
          if (op === '+') v = x + y;
          else if (op === '-') v = x - y;
          else if (op === '*') v = x * y;
          else if (op === '/') v = y === 0 ? '' : x / y;
          if (typeof v === 'number') v = +v.toFixed(Math.max(0, Math.min(8, digits)));
        }
        vals.set(r, v);
      }
      App.beginEdit('新增计算列');
      s.aoa.forEach((row, r) => { while (row.length < width + 1) row.push(''); row[width] = r === s.headerRow ? name : (vals.has(r) ? vals.get(r) : ''); });
      s.widths.push(112);
      App.sheetApi.refreshCols(s); App.sheetApi.resetView(s); App.commitEdit();
      App.grid.renderAll(); close(); App.toast('已新增计算列：' + name, 'ok');
    }
    function exprCalc(ov, close) {
      const s = sh();
      const expr = $('#ceExpr', ov).value.trim();
      if (!expr) { App.toast('先写一个表达式', 'warn'); return; }
      let name = $('#ceName', ov).value.trim() || '计算结果';
      const digits = parseInt($('#ceDigits', ov).value, 10) || 0;
      // 把 {列名} 换成占位符，解析成字段索引
      const fields = [];
      const replaced = expr.replace(/\{([^}]+)\}/g, (m, nm) => {
        const found = s.cols.find(c => c.name === nm.trim());
        if (!found) throw new Error('找不到列：' + nm);
        fields.push(found.index);
        return '__v' + (fields.length - 1);
      });
      let test;
      try {
        const js = replaced.replace(/__v(\d+)/g, '1');
        test = new Function('ROUND', 'ABS', 'MIN', 'MAX', 'IF', 'return (' + js + ')');
        const r = test(round, Math.abs, Math.min, Math.max, ifFn);
        if (typeof r !== 'number' || !isFinite(r)) throw new Error('表达式结果不是数字');
      } catch (e) {
        App.toast('表达式有问题：' + e.message, 'err');
        return;
      }
      const width = s.cols.length;
      const vals = new Map();
      for (const r of s.viewRows) {
        if (App.sheetApi.isSummaryRow(s, r)) continue;
        const row = s.aoa[r] || [];
        const nums = fields.map(c => {
          const n = U.toNumber(row[c]);
          return isNaN(n) ? 0 : n;
        });
        let js = replaced;
        nums.forEach((n, i) => { js = js.replace(new RegExp('__v' + i + '\\b', 'g'), String(n)); });
        try {
          const fn = new Function('ROUND', 'ABS', 'MIN', 'MAX', 'IF', 'return (' + js + ')');
          let v = fn(round, Math.abs, Math.min, Math.max, ifFn);
          if (typeof v === 'number') v = +v.toFixed(Math.max(0, Math.min(8, digits)));
          vals.set(r, v);
        } catch (e) { vals.set(r, ''); }
      }
      App.beginEdit('新增计算列');
      s.aoa.forEach((row, r) => { while (row.length < width + 1) row.push(''); row[width] = r === s.headerRow ? name : (vals.has(r) ? vals.get(r) : ''); });
      s.widths.push(120);
      App.sheetApi.refreshCols(s); App.sheetApi.resetView(s); App.commitEdit();
      App.grid.renderAll(); close(); App.toast('已新增计算列：' + name, 'ok');
    }
    function round(x, d) { const p = Math.pow(10, d == null ? 0 : d); return Math.round(x * p) / p; }
    function ifFn(cond, a, b) { return cond ? a : b; }
  }

  /* ---------------- 查找替换 ---------------- */
  T.findReplace = function () {
    const s = sh();
    const body = `<div class="form-grid"><div class="field"><label>查找内容</label><input class="input" id="frFind" placeholder="要查找的文字或数字"></div>
      <div class="field"><label>替换为</label><input class="input" id="frRep" placeholder="留空表示删除"></div></div>
      <div class="form-grid"><div class="field"><label>范围</label><select class="input" id="frScope"><option value="all">整表</option><option value="col">当前列</option></select></div>
        <div class="field"><label>匹配方式</label><div class="inline" style="padding-top:8px"><label class="check"><input type="checkbox" id="frCase">区分大小写</label><label class="check"><input type="checkbox" id="frWhole">整格匹配</label></div></div></div>
      <div class="hint-box">「查找下一个」会选中并定位到第一个匹配；「全部替换」会直接改写当前表，可用 Ctrl+Z 撤销。</div>`;
    App.openModal({
      title: '查找替换', sub: '整表或当前列，一次替换全部匹配。', body,
      footer: [
        { text: '查找下一个', id: 'find', onClick: (close, ov) => {
          const q = $('#frFind', ov).value;
          if (!q) return;
          App.grid.doSearch(q);
          close();
        } },
        { text: '全部替换', kind: 'primary', id: 'rep', onClick: (close, ov) => {
          const find = $('#frFind', ov).value, rep = $('#frRep', ov).value;
          if (!find) return;
          const scope = $('#frScope', ov).value === 'col' ? (App.state.selection ? App.state.selection.c1 : 0) : -1;
          const cs = $('#frCase', ov).checked, whole = $('#frWhole', ov).checked;
          App.beginEdit('查找替换');
          let count = 0;
          for (const r of s.viewRows) {
            if (App.sheetApi.isSummaryRow(s, r)) continue;
            const startC = scope < 0 ? 0 : scope, endC = scope < 0 ? s.cols.length - 1 : scope;
            for (let c = startC; c <= endC; c++) {
              const v = (s.aoa[r] || [])[c];
              if (v == null || U.isDate(v)) continue;
              let txt = String(v);
              let hay = cs ? txt : txt.toLowerCase(), needle = cs ? find : find.toLowerCase();
              let hit = whole ? hay === needle : hay.includes(needle);
              if (!hit) continue;
              let out;
              if (whole) out = rep;
              else {
                if (cs) out = txt.split(find).join(rep);
                else {
                  out = '';
                  let idx = 0; const lower = txt.toLowerCase();
                  while (true) { const p = lower.indexOf(needle, idx); if (p < 0) { out += txt.slice(idx); break; } out += txt.slice(idx, p) + rep; idx = p + find.length; }
                }
              }
              s.aoa[r][c] = out; count++;
            }
          }
          App.sheetApi.refreshCols(s); App.commitEdit(); App.grid.renderAll(); close();
          App.toast(count ? `已替换 ${count} 个单元格` : '没有找到匹配内容', count ? 'ok' : 'warn');
        } }
      ]
    });
  };

  /* ---------------- 模板库 ---------------- */
  T.templates = function () {
    let activeCat = TEMPLATE_GROUPS[0].name;
    const body = `<div class="tpl-cats" id="tplCats">${TEMPLATE_GROUPS.map((g, i) => `<button class="tpl-cat ${i === 0 ? 'active' : ''}" data-cat="${esc(g.name)}">${g.icon} ${esc(g.name)} <span class="muted">${g.items.length}</span></button>`).join('')}</div>
      <div class="tpl-grid" id="tplGrid"></div>
      <div class="hint-box" style="margin-top:14px">点模板会生成一张带标题、表头、示例数据和合计行的 Excel，并直接载入当前工作台；也可以先下载再改。</div>`;
    App.openModal({
      title: '模板库', sub: '45 套常用表单，先有框架，再填自己的数据。', size: 'xl', body,
      footer: [{ text: '关闭', id: 'c', onClick: close => close() }],
      onMount: ov => {
        function render() {
          const g = TEMPLATE_GROUPS.find(x => x.name === activeCat) || TEMPLATE_GROUPS[0];
          $('#tplGrid', ov).innerHTML = g.items.map((t, i) => `<button class="tpl-card" data-tpl="${esc(g.name)}|${i}"><b>${esc(t.name)}</b><p>${esc(t.sub)}</p><div class="meta">${t.fields.length} 个字段 · 含示例与合计</div></button>`).join('');
          $$('[data-tpl]', ov).forEach(b => b.addEventListener('click', () => {
            const [cat, i] = b.dataset.tpl.split('|');
            const g2 = TEMPLATE_GROUPS.find(x => x.name === cat);
            useTemplate(g2.items[+i]);
          }));
        }
        $$('[data-cat]', ov).forEach(b => b.addEventListener('click', () => {
          activeCat = b.dataset.cat;
          $$('[data-cat]', ov).forEach(x => x.classList.toggle('active', x.dataset.cat === activeCat));
          render();
        }));
        render();
      }
    });
  };

  function sampleFor(field, i) {
    const names = ['林小满', '周予安', '许知夏', '陈知遥', '苏晚'];
    const depts = ['运营部', '设计部', '财务部', '生产部', '客服部'];
    const companies = ['云栖服饰', '一禾商贸', '山海供应链', '青禾工作室', '满亿服饰'];
    const products = ['针织连衣裙', '羊绒围巾', '厚底乐福鞋', '棉质打底衫', '羊毛半身裙'];
    const statuses = ['待处理', '进行中', '已完成', '已交付'];
    const date = new Date(2026, 11, 1 + i * 3);
    if (/日期|时间/.test(field)) return date;
    if (/月份/.test(field)) return '2026-' + String(7 + i).padStart(2, '0');
    if (/姓名|联系人|负责人|申请人|经办人|领用人|业务员|店长|检验员|盘点人|开发人员|讲师|候选人/.test(field)) return names[(i + field.length) % names.length];
    if (/部门/.test(field)) return depts[(i + field.length) % depts.length];
    if (/客户|供应商|店铺|门店/.test(field)) return companies[(i + field.length) % companies.length];
    if (/产品|品名|物料|商品|课程|物品/.test(field)) return products[(i + field.length) % products.length];
    if (/状态|结果|结论|等级|级别|渠道/.test(field)) return statuses[(i + field.length) % statuses.length];
    if (/电话|手机/.test(field)) return '138' + String(10000000 + i * 137 + field.length);
    if (/身份证/.test(field)) return '3101011995' + String(10101000 + i);
    if (/邮箱/.test(field)) return 'hello' + i + '@example.com';
    if (/单号|编号|编码|工单号|卡号|凭证号|批次号/.test(field)) return 'NO' + (20261201 + i) + String(field.length).padStart(2, '0');
    if (/率|百分比|完成度|进度|同比|环比|转化率/.test(field)) return (0.62 + i * 0.12).toFixed(2);
    if (/价|金额|成本|费用|预算|工资|运费|销售额|营业额|回款|利润|收入|支出|余额/.test(field)) return [1280, 960, 2340, 1580, 760][(i + field.length) % 5];
    if (/数量|产量|库存|件数|人数|工时|小时|天数|次数|分钟|重量|积分|得分|年龄/.test(field)) return [12, 8, 36, 24, 15][(i + field.length) % 5];
    if (/规格|颜色|单位|班次|岗位|类别|类型|来源|方式/.test(field)) return ['均码 / 米白', '标准 / 深灰', '中号 / 焦糖', 'A 班', '运营岗'][(i + field.length) % 5];
    return '示例' + (i + 1);
  }

  function useTemplate(tpl) {
    App.dialog.confirm('使用模板', `「${tpl.name}」会生成一张新表，并载入当前工作台。`, { okText: '生成' }).then(ok => {
      if (!ok) return;
      const w = tpl.fields.length;
      const title = tpl.name;
      const aoa = [];
      aoa.push([title]);
      aoa.push([tpl.sub + '　|　' + tpl.note]);
      aoa.push(tpl.fields.slice());
      for (let i = 0; i < 3; i++) aoa.push(tpl.fields.map(f => sampleFor(f, i)));
      // 合计行
      const total = tpl.fields.map((f, i) => {
        if (/数量|金额|价|成本|费用|预算|销售额|营业额|回款|利润|收入|支出|余额|工时|小时|天数|件数|重量|积分/.test(f) && !/率|百分比/.test(f)) return { f: `SUM(${XLSX.utils.encode_col(i)}4:${XLSX.utils.encode_col(i)}6)`, v: 0 };
        return '';
      });
      // 用实际示例值算合计，避免公式依赖
      const sumRow = ['合计'];
      for (let i = 0; i < w; i++) {
        if (i === 0) continue;
        const f = tpl.fields[i];
        if (/数量|金额|价|成本|费用|预算|销售额|营业额|回款|利润|收入|支出|余额|工时|小时|天数|件数|重量|积分/.test(f) && !/率|百分比/.test(f)) {
          let s = 0;
          for (let j = 0; j < 3; j++) { const n = U.toNumber(aoa[3 + j][i]); if (!isNaN(n)) s += n; }
          sumRow.push(s);
        } else sumRow.push('');
      }
      aoa.push(sumRow);
      aoa.push(new Array(w).fill(''));
      aoa.push(['制表人：____________', '', '审核：____________', '', '日期：____________']);
      const sheet = App.sheetApi.createSheet(tpl.name, aoa, 2);
      App.state.wb = {
        fileName: tpl.name + '.xlsx', base: tpl.name, ext: 'xlsx',
        sheets: [sheet], active: 0, sourceSize: 0
      };
      App.state.undo = []; App.state.redo = []; App.state.selection = null;
      // 先把标题合并视觉上居中：不加真正 merge，保持数据简单
      App.showTable();
      // 下载一份带样式
      try {
        const ws = XLSX.utils.aoa_to_sheet(aoa);
        ws['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: w - 1 } }, { s: { r: 1, c: 0 }, e: { r: 1, c: w - 1 } }];
        const pal = PALETTES.blue;
        const range = XLSX.utils.decode_range(ws['!ref']);
        for (let r = 2; r <= range.e.r; r++) for (let c = 0; c <= range.e.c; c++) {
          const ad = XLSX.utils.encode_cell({ r, c });
          if (!ws[ad]) ws[ad] = { t: 's', v: '' };
          const cell = ws[ad];
          const base = { font: { name: 'Microsoft YaHei', sz: 10.5, color: { rgb: '463C40' } }, border: { top: { style: 'thin', color: { rgb: 'DDD3D7' } }, bottom: { style: 'thin', color: { rgb: 'DDD3D7' } }, left: { style: 'thin', color: { rgb: 'DDD3D7' } }, right: { style: 'thin', color: { rgb: 'DDD3D7' } } }, alignment: { vertical: 'center' } };
          if (r === 2) { base.font = { name: 'Microsoft YaHei', sz: 10.5, bold: true, color: { rgb: 'FFFFFF' } }; base.fill = { fgColor: { rgb: pal.header } }; base.alignment = { horizontal: 'center', vertical: 'center' }; }
          if (r === 6) { base.font = { name: 'Microsoft YaHei', sz: 10.5, bold: true, color: { rgb: pal.title } }; base.fill = { fgColor: { rgb: pal.total } }; }
          if (typeof cell.v === 'number') base.alignment = { horizontal: 'right', vertical: 'center' };
          cell.s = base;
        }
        if (ws['A1']) ws['A1'].s = { font: { name: 'Microsoft YaHei', sz: 18, bold: true, color: { rgb: pal.title } }, alignment: { horizontal: 'center', vertical: 'center' } };
        if (ws['A2']) ws['A2'].s = { font: { name: 'Microsoft YaHei', sz: 9.5, color: { rgb: '8A7B81' } }, alignment: { horizontal: 'center', vertical: 'center' } };
        ws['!cols'] = tpl.fields.map(f => ({ wch: Math.max(10, Math.min(24, f.length * 2 + 6)) }));
        ws['!rows'] = [{ hpt: 34 }];
        const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, tpl.name.slice(0, 31));
        U.downloadArrayBuffer(XLSX.write(wb, { bookType: 'xlsx', type: 'array' }), U.sanitizeName(tpl.name) + '.xlsx');
      } catch (e) { console.error(e); }
      App.toast('模板已生成：' + tpl.name, 'ok');
    });
  }

  /* ---------------- 使用指南 ---------------- */
  T.guide = function () {
    let active = HELP_SECTIONS[0].key;
    const body = `<div class="guide-wrap"><div class="guide-nav" id="guideNav">${HELP_SECTIONS.map((s, i) => `<button class="${i === 0 ? 'active' : ''}" data-g="${s.key}">${esc(s.title)}</button>`).join('')}</div>
      <div class="guide-content" id="guideContent"></div></div>`;
    App.openModal({
      title: '使用指南', sub: '第一次用先看「从这里开始」，遇到问题直接翻最后一节。', size: 'xl', body,
      footer: [{ text: '知道了', kind: 'primary', id: 'ok', onClick: close => close() }],
      onMount: ov => {
        function render() {
          const sec = HELP_SECTIONS.find(s => s.key === active) || HELP_SECTIONS[0];
          let h = `<h3>${esc(sec.title)}</h3>`;
          if (sec.intro) h += `<div class="hint-box" style="margin-bottom:16px">${esc(sec.intro)}</div>`;
          if (sec.items) h += sec.items.map(it => `<div class="gitem"><b>${esc(it.h)}</b><p>${esc(it.p)}</p></div>`).join('');
          if (sec.groups) h += sec.groups.map(g => `<div class="gitem"><b>${esc(g.h)}</b><ul>${g.items.map(x => `<li>${esc(x)}</li>`).join('')}</ul></div>`).join('');
          $('#guideContent', ov).innerHTML = h;
        }
        $$('[data-g]', ov).forEach(b => b.addEventListener('click', () => {
          active = b.dataset.g;
          $$('[data-g]', ov).forEach(x => x.classList.toggle('active', x.dataset.g === active));
          render();
        }));
        render();
      }
    });
  };

  /* ---------------- 背景设置 ---------------- */
  T.backgrounds = function () {
    let file = App.state.bg.file, intensity = App.state.bg.intensity;
    const body = `<div class="field"><label>背景浓淡</label><div class="radio-row">
        <label class="radio-card"><input type="radio" name="bgInt" value="soft" ${intensity === 'soft' ? 'checked' : ''}>淡雅（推荐）</label>
        <label class="radio-card"><input type="radio" name="bgInt" value="normal" ${intensity === 'normal' ? 'checked' : ''}>标准</label>
        <label class="radio-card"><input type="radio" name="bgInt" value="deep" ${intensity === 'deep' ? 'checked' : ''}>浓郁</label></div></div>
      <div class="field"><label>选一张背景</label><div class="bg-grid">
        ${BACKGROUNDS.map((b, i) => `<label class="bg-card"><input type="radio" name="bgFile" value="${b.file}" ${file === b.file ? 'checked' : ''} style="display:none"><img src="assets/img/backgrounds/${b.file}" alt="${esc(b.name)}" loading="lazy"><span>${esc(b.name)}</span></label>`).join('')}
      </div></div>
      <div class="hint-box">背景只出现在首页，不挡表格阅读。图片都从原桌面版里带过来，离线也能用。</div>`;
    App.openModal({
      title: '背景设置', sub: '14 张风景照，换一种心情。', size: 'lg', body,
      footer: [
        { text: '取消', id: 'c', onClick: close => close() },
        { text: '应用', kind: 'primary', id: 'ok', onClick: (close, ov) => {
          App.state.bg = { file: ($('input[name="bgFile"]:checked', ov) || {}).value || file, intensity: ($('input[name="bgInt"]:checked', ov) || {}).value || intensity };
          App.saveBg && App.saveBg();
          close(); App.toast('背景已更新', 'ok');
        } }
      ]
    });
  };

  /* ---------------- 配色 ---------------- */
  T.appearance = function () {
    let key = App.state.theme;
    const body = `<div class="theme-grid">${Object.values(THEMES).map(t => `<label class="theme-card"><input type="radio" name="th" value="${t.key}" ${t.key === key ? 'checked' : ''} style="display:none">
      <div class="theme-preview"><div class="a" style="background:${t.bg}"></div><div class="b" style="background:${t.surface};border-left:5px solid ${t.accent}"></div></div>
      <b>${t.name}</b><span>${t.dark ? '深色' : '浅色'}</span></label>`).join('')}</div>
      <div class="hint-box" style="margin-top:14px">9 套主题：深色 6 套、浅色 3 套。点一下立刻切换，喜欢哪套用哪套。</div>`;
    App.openModal({
      title: '配色', sub: '深色 6 套、浅色 3 套，点一下就能换。', size: 'lg', body,
      footer: [{ text: '完成', kind: 'primary', id: 'ok', onClick: close => { App.applyTheme(key); close(); } }],
      onMount: ov => {
        $$('input[name="th"]', ov).forEach(r => r.addEventListener('change', () => { key = r.value; App.applyTheme(key); }));
      }
    });
  };

  /* ---------------- 报表导出 ---------------- */
  T.report = function () {
    const numeric = numCols();
    const body = `<div class="tabs"><button class="tab active">① 版式与内容</button><button class="tab">② 图表</button><button class="tab">③ 输出</button></div>
      <div class="tab-panel active" id="rpLayout">
        <div class="form-grid"><div class="field"><label>报表标题</label><input class="input" id="rpTitle" value="数据分析报表"></div>
          <div class="field"><label>副标题（可留空）</label><input class="input" id="rpSub" value="由表格小助理自动生成"></div></div>
        <div class="field"><label>包含哪些页</label><div class="inline"><label class="check"><input type="checkbox" id="rpCover" checked>封面概览</label><label class="check"><input type="checkbox" id="rpDetail" checked>明细数据</label><label class="check"><input type="checkbox" id="rpChart" checked>图表分析</label><label class="check"><input type="checkbox" id="rpConclude" checked>分析结论</label></div></div>
        <div class="hint-box">会跳过「合计 / 小计 / 总计」行，避免把汇总行当数据算进去。</div>
      </div>
      <div class="tab-panel" id="rpChartTab">
        <div class="form-grid three"><div class="field"><label>图表类型</label><select class="input" id="rpChartType"><option value="bar">条形图</option><option value="column" selected>柱形图</option><option value="line">折线图</option><option value="pie">饼图</option><option value="donut">环形图</option></select></div>
          <div class="field"><label>分类（横轴）</label><select class="input" id="rpX">${App.ui.optionList(cols(), textCols()[0] ? textCols()[0].index : 0)}</select></div>
          <div class="field"><label>数值（纵轴）</label><select class="input" id="rpY">${App.ui.optionList(numeric, numeric[0] ? numeric[0].index : 0)}</select></div></div>
        <div class="form-grid three"><div class="field"><label>汇总方式</label><select class="input" id="rpAgg"><option value="sum">求和</option><option value="avg">平均</option><option value="count">计数</option><option value="max">最大</option><option value="min">最小</option></select></div>
          <div class="field"><label>只取前 N 类</label><input class="input" id="rpTop" type="number" min="3" max="30" value="10"></div>
          <div class="field"><label>图表标题</label><input class="input" id="rpChartTitle" value="分类汇总"></div></div>
        <div class="preview-wrap"><div class="preview-head"><b>图表预览</b><span class="right" id="rpChartNote"></span></div><div id="rpChartPreview" style="padding:14px"></div></div>
      </div>
      <div class="tab-panel" id="rpOut">
        <div class="form-grid"><div class="field"><label>输出格式</label><select class="input" id="rpFormat"><option value="xlsx">Excel（xlsx，带样式）</option><option value="pdf">PDF（浏览器打印）</option><option value="csv">CSV（图表数据）</option></select></div>
          <div class="field"><label>文件名</label><input class="input" id="rpName" value="${esc(App.state.wb.base + '-分析报表')}"></div></div>
        <div class="hint-box">PDF 会打开一个新窗口并调用浏览器打印，选择「另存为 PDF」即可。Excel 报表每天都能重新生成。</div>
      </div>`;
    App.openModal({
      title: '报表导出', sub: '封面、明细、图表，一次生成一份能交出去的分析报表。', size: 'xl', body,
      footer: [
        { text: '取消', id: 'c', onClick: close => close() },
        { text: '生成报表', kind: 'primary', id: 'ok', onClick: (close, ov) => {
          try { generateReport(ov); close(); }
          catch (e) { console.error(e); App.toast('生成失败：' + e.message, 'err'); }
        } }
      ],
      onMount: ov => {
        App.ui.bindTabs(ov, i => { if (i === 1) drawPreview(); });
        ['#rpX', '#rpY', '#rpAgg', '#rpTop', '#rpChartType'].forEach(id => {
          const el = $(id, ov); if (el) { el.addEventListener('change', drawPreview); el.addEventListener('input', drawPreview); }
        });
        drawPreview();
        function drawPreview() {
          const aoa = reportChartData(ov);
          const box = $('#rpChartPreview', ov);
          if (!aoa.rows.length) { box.innerHTML = '<span class="tiny muted">没有可展示的数据</span>'; return; }
          $('#rpChartNote', ov).textContent = `${aoa.rows.length} 类 · ${AGG_LABEL[aoa.agg] || aoa.agg}`;
          box.innerHTML = chartHtml(aoa, readChartCfg(ov));
        }
      }
    });
  };

  function readChartCfg(ov) {
    return {
      type: $('#rpChartType', ov).value,
      x: +$('#rpX', ov).value,
      y: +$('#rpY', ov).value,
      agg: $('#rpAgg', ov).value,
      top: parseInt($('#rpTop', ov).value, 10) || 10,
      title: $('#rpChartTitle', ov).value
    };
  }
  function reportChartData(ov) {
    const s = sh();
    const cfg = readChartCfg(ov);
    const groups = new Map();
    for (const r of s.viewRows) {
      if (App.sheetApi.isSummaryRow(s, r)) continue;
      const row = s.aoa[r] || [];
      const xType = (s.cols[cfg.x] || {}).type || 'text';
      const key = xType === 'date' ? (U.fmtDate(row[cfg.x]) || '（空白）') : (cellText(row[cfg.x]) || '（空白）');
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key).push(row[cfg.y]);
    }
    let rows = Array.from(groups.entries()).map(([k, vals]) => ({ k, v: aggValues(vals, cfg.agg), count: vals.length }));
    rows.sort((a, b) => (typeof b.v === 'number' ? b.v : -Infinity) - (typeof a.v === 'number' ? a.v : -Infinity));
    if (rows.length > cfg.top) {
      const rest = rows.slice(cfg.top);
      const restVals = rest.reduce((a, b) => a + (typeof b.v === 'number' ? b.v : 0), 0);
      rows = rows.slice(0, cfg.top);
      rows.push({ k: '其他', v: cfg.agg === 'count' ? rest.reduce((a, b) => a + b.count, 0) : restVals });
    }
    return { rows, cfg, agg: cfg.agg };
  }

  function chartHtml(data, cfg, width) {
    const rows = data.rows;
    const max = Math.max(...rows.map(r => typeof r.v === 'number' ? r.v : 0), 1);
    const W = width || 760;
    if (cfg.type === 'pie' || cfg.type === 'donut') {
      const total = rows.reduce((a, b) => a + (typeof b.v === 'number' ? b.v : 0), 0) || 1;
      const colors = ['#c97d94', '#9fc4a8', '#9dbbdd', '#e0b46a', '#b7c98f', '#c2a6cf', '#76a8a8', '#d9a3a3', '#a9b8c9', '#cbb89a', '#9e9e9e'];
      let start = 0;
      const r = 90, cx = 140, cy = 120, inner = cfg.type === 'donut' ? 54 : 0;
      const arcs = rows.map((row, i) => {
        const frac = (typeof row.v === 'number' ? row.v : 0) / total;
        const a0 = start * Math.PI * 2 - Math.PI / 2, a1 = (start + frac) * Math.PI * 2 - Math.PI / 2;
        start += frac;
        const p = (a, rad) => `${cx + Math.cos(a) * rad},${cy + Math.sin(a) * rad}`;
        if (inner) {
          return `<path d="M${p(a0, r)} L${p(a0, inner)} L${p(a1, inner)} L${p(a1, r)} Z" fill="${colors[i % colors.length]}" stroke="#fff" stroke-width="1"/>`;
        }
        return `<path d="M${cx},${cy} L${p(a0, r)} A${r},${r} 0 0 1 ${p(a1, r)} Z" fill="${colors[i % colors.length]}" stroke="#fff" stroke-width="1"/>`;
      }).join('');
      const legend = rows.map((row, i) => `<div style="display:flex;align-items:center;gap:6px;font-size:11px;margin:3px 0"><span style="width:10px;height:10px;border-radius:50%;background:${colors[i % colors.length]}"></span><span style="flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${esc(row.k)}</span><b>${esc(fmtCell(row.v, 'number'))}</b></div>`).join('');
      return `<div style="display:flex;gap:16px;align-items:center;flex-wrap:wrap"><svg width="280" height="240" viewBox="0 0 280 240">${arcs}</svg><div style="flex:1;min-width:200px;max-width:340px">${legend}</div></div>`;
    }
    if (cfg.type === 'line') {
      const h = 200, pad = 30, step = (W - pad * 2) / Math.max(1, rows.length - 1);
      const pts = rows.map((r, i) => `${pad + i * step},${h - pad - ((typeof r.v === 'number' ? r.v : 0) / max) * (h - pad * 2)}`).join(' ');
      return `<svg width="100%" height="240" viewBox="0 0 ${W} 240" preserveAspectRatio="none">
        <polyline points="${pts}" fill="none" stroke="#c97d94" stroke-width="2.5"/>
        ${rows.map((r, i) => `<circle cx="${pad + i * step}" cy="${h - pad - ((typeof r.v === 'number' ? r.v : 0) / max) * (h - pad * 2)}" r="4" fill="#c97d94"/>`).join('')}
      </svg><div style="display:flex;justify-content:space-between;font-size:10px;color:#8a7b81">${rows.map(r => `<span style="max-width:80px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${esc(r.k)}</span>`).join('')}</div>`;
    }
    const horizontal = cfg.type === 'bar';
    const h = Math.min(360, 30 + rows.length * 30);
    let svg = `<svg width="100%" height="${h}" viewBox="0 0 ${W} ${h}" preserveAspectRatio="none">`;
    rows.forEach((r, i) => {
      const val = typeof r.v === 'number' ? r.v : 0;
      const len = Math.max(2, val / max * (horizontal ? W - 220 : 220));
      if (horizontal) {
        const y = 18 + i * 30;
        svg += `<text x="0" y="${y + 14}" font-size="11" fill="#6a5b61">${esc(String(r.k).slice(0, 12))}</text>
          <rect x="130" y="${y}" width="${len}" height="18" rx="4" fill="#c97d94" opacity="0.88"/>
          <text x="${136 + len}" y="${y + 13}" font-size="10.5" fill="#6a5b61">${esc(fmtCell(val, 'number'))}</text>`;
      } else {
        const bw = (W - 40) / Math.max(1, rows.length) - 12;
        const x = 20 + i * ((W - 40) / Math.max(1, rows.length));
        const bh = Math.max(2, val / max * 200);
        svg += `<rect x="${x}" y="${225 - bh}" width="${bw}" height="${bh}" rx="4" fill="#c97d94" opacity="0.88"/>
          <text x="${x + bw / 2}" y="${240}" font-size="10" fill="#6a5b61" text-anchor="middle">${esc(String(r.k).slice(0, 10))}</text>
          <text x="${x + bw / 2}" y="${220 - bh}" font-size="10" fill="#6a5b61" text-anchor="middle">${esc(fmtCell(val, 'number'))}</text>`;
      }
    });
    svg += '</svg>';
    return svg;
  }

  function reportData(ov) {
    const s = sh();
    const cfg = readChartCfg(ov);
    const chart = reportChartData(ov);
    const rows = [];
    s.viewRows.forEach(r => { if (!App.sheetApi.isSummaryRow(s, r)) rows.push((s.aoa[r] || []).slice(0, s.cols.length)); });
    const numeric = numCols();
    const totals = {};
    numeric.forEach(c => {
      const vals = rows.map(r => r[c.index]);
      totals[c.index] = { sum: aggValues(vals, 'sum'), avg: aggValues(vals, 'avg') };
    });
    // 期间
    let minD = null, maxD = null;
    s.cols.forEach((c, i) => {
      if (c.type !== 'date') return;
      rows.forEach(r => { const d = U.toDate(r[i]); if (d) { if (!minD || d < minD) minD = d; if (!maxD || d > maxD) maxD = d; } });
    });
    const top = chart.rows[0];
    const conclusions = [];
    const xName = (s.cols[cfg.x] || {}).name || '分组';
    if (top) conclusions.push(`${xName}里，「${top.k}」排第一，${AGG_LABEL[cfg.agg] || cfg.agg} ${fmtCell(top.v, 'number')}。`);
    if (numeric.length) {
      const main = numeric[0];
      conclusions.push(`${main.name}合计 ${fmtCell(totals[main.index].sum, 'number')}，平均 ${fmtCell(totals[main.index].avg, 'number')}。`);
    }
    if (minD && maxD) conclusions.push(`数据覆盖 ${U.fmtDate(minD)} 至 ${U.fmtDate(maxD)}，共 ${rows.length} 行。`);
    else conclusions.push(`本次共纳入 ${rows.length} 行数据。`);
    const chartTotal = chart.rows.reduce((a, b) => a + (typeof b.v === 'number' ? b.v : 0), 0);
    if (chartTotal && top && typeof top.v === 'number') conclusions.push(`第一名占比约 ${(top.v / chartTotal * 100).toFixed(1)}%。`);
    return { cfg, chart, rows, totals, numeric, minD, maxD, conclusions, s };
  }

  function generateReport(ov) {
    const s = sh();
    const fmt = $('#rpFormat', ov).value;
    const name = U.sanitizeName($('#rpName', ov).value || (App.state.wb.base + '-分析报表'));
    const title = $('#rpTitle', ov).value || '数据分析报表';
    const sub = $('#rpSub', ov).value;
    const incCover = $('#rpCover', ov).checked, incDetail = $('#rpDetail', ov).checked;
    const incChart = $('#rpChart', ov).checked, incConcl = $('#rpConclude', ov).checked;
    const data = reportData(ov);
    if (fmt === 'pdf') { exportReportPdf(data, { title, sub, incCover, incDetail, incChart, incConcl }); return; }
    if (fmt === 'csv') {
      const aoa = [['分类', `${s.cols[data.cfg.y] ? s.cols[data.cfg.y].name : '数值'}·${AGG_LABEL[data.cfg.agg] || data.cfg.agg}`, '占比']];
      const total = data.chart.rows.reduce((a, b) => a + (typeof b.v === 'number' ? b.v : 0), 0) || 1;
      data.chart.rows.forEach(r => aoa.push([r.k, r.v, (typeof r.v === 'number' ? r.v / total : 0)]));
      const ws = XLSX.utils.aoa_to_sheet(aoa);
      U.downloadBlob(new Blob(['\ufeff' + XLSX.utils.sheet_to_csv(ws)], { type: 'text/csv;charset=utf-8' }), name + '.csv');
      App.toast('已导出 CSV 图表数据', 'ok');
      return;
    }
    // xlsx
    const wb = XLSX.utils.book_new();
    const pal = PALETTES.blue;
    const border = { top: { style: 'thin', color: { rgb: 'DDD6D9' } }, bottom: { style: 'thin', color: { rgb: 'DDD6D9' } }, left: { style: 'thin', color: { rgb: 'DDD6D9' } }, right: { style: 'thin', color: { rgb: 'DDD6D9' } } };
    if (incCover) {
      const aoa = [];
      aoa.push([title]);
      aoa.push([sub]);
      aoa.push([]);
      aoa.push(['源文件', App.state.wb.fileName]);
      aoa.push(['工作表', s.name]);
      aoa.push(['数据行数', data.rows.length]);
      aoa.push(['数据期间', data.minD && data.maxD ? U.fmtDate(data.minD) + ' 至 ' + U.fmtDate(data.maxD) : '未识别日期']);
      aoa.push(['生成时间', U.fmtDate(new Date(), true)]);
      aoa.push([]);
      data.numeric.slice(0, 5).forEach(c => aoa.push([c.name + '·合计', data.totals[c.index].sum, c.name + '·平均', data.totals[c.index].avg]));
      aoa.push([]);
      if (incConcl) { aoa.push(['分析结论']); data.conclusions.forEach(c => aoa.push([c])); }
      const ws = XLSX.utils.aoa_to_sheet(aoa);
      ws['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 3 } }, { s: { r: 1, c: 0 }, e: { r: 1, c: 3 } }];
      ws['!cols'] = [{ wch: 18 }, { wch: 22 }, { wch: 18 }, { wch: 22 }];
      for (let r = 0; r <= 2; r++) { const ad = 'A' + (r + 1); if (ws[ad]) ws[ad].s = { font: { name: 'Microsoft YaHei', sz: r === 0 ? 20 : 11, bold: r === 0, color: { rgb: r === 0 ? pal.title : '8A7B81' } }, alignment: { horizontal: 'center', vertical: 'center' } }; }
      for (let r = 3; r < aoa.length; r++) for (let c = 0; c < 4; c++) { const ad = XLSX.utils.encode_cell({ r, c }); if (ws[ad]) ws[ad].s = { font: { name: 'Microsoft YaHei', sz: 10.5, color: { rgb: '463C40' } }, alignment: { vertical: 'center' } }; }
      XLSX.utils.book_append_sheet(wb, ws, '封面概览');
    }
    if (incDetail) {
      const aoa = [s.cols.map(c => c.name)].concat(data.rows);
      const totalRow = ['合计'];
      s.cols.forEach((c, i) => { if (i === 0) return; totalRow.push(c.type === 'number' ? data.totals[i].sum : ''); });
      aoa.push(totalRow);
      const ws = XLSX.utils.aoa_to_sheet(aoa);
      const range = XLSX.utils.decode_range(ws['!ref']);
      for (let r = 0; r <= range.e.r; r++) for (let c = 0; c <= range.e.c; c++) {
        const ad = XLSX.utils.encode_cell({ r, c }); if (!ws[ad]) ws[ad] = { t: 's', v: '' };
        const cell = ws[ad];
        const base = { font: { name: 'Microsoft YaHei', sz: 10.5, color: { rgb: '463C40' } }, border, alignment: { vertical: 'center' } };
        if (r === 0) { base.font = { name: 'Microsoft YaHei', sz: 10.5, bold: true, color: { rgb: 'FFFFFF' } }; base.fill = { fgColor: { rgb: pal.header } }; base.alignment = { horizontal: 'center', vertical: 'center' }; }
        else if (r === range.e.r) { base.font = { name: 'Microsoft YaHei', sz: 10.5, bold: true, color: { rgb: pal.title } }; base.fill = { fgColor: { rgb: pal.total } }; }
        else if (r % 2 === 0) base.fill = { fgColor: { rgb: pal.zebra } };
        if (typeof cell.v === 'number') base.alignment = { horizontal: 'right', vertical: 'center' };
        cell.s = base;
      }
      ws['!cols'] = s.widths.map(w => ({ wch: Math.max(9, Math.round(w / 7)) }));
      ws['!autofilter'] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: range.e.r - 1, c: range.e.c } }) };
      XLSX.utils.book_append_sheet(wb, ws, '明细数据');
    }
    if (incChart) {
      const total = data.chart.rows.reduce((a, b) => a + (typeof b.v === 'number' ? b.v : 0), 0) || 1;
      const aoa = [[data.cfg.title || '分类汇总', `${s.cols[data.cfg.y] ? s.cols[data.cfg.y].name : '数值'}·${AGG_LABEL[data.cfg.agg] || data.cfg.agg}`, '占比', '图示']];
      data.chart.rows.forEach(r => {
        const pct = typeof r.v === 'number' ? r.v / total : 0;
        aoa.push([r.k, r.v, pct, '█'.repeat(Math.max(1, Math.round(pct * 36)))]);
      });
      aoa.push(['合计', total, 1, '']);
      aoa.push([]);
      if (incConcl) { aoa.push(['分析结论']); data.conclusions.forEach(c => aoa.push([c])); }
      const ws = XLSX.utils.aoa_to_sheet(aoa);
      const range = XLSX.utils.decode_range(ws['!ref']);
      for (let r = 0; r <= range.e.r; r++) for (let c = 0; c <= 4; c++) {
        const ad = XLSX.utils.encode_cell({ r, c }); if (!ws[ad]) ws[ad] = { t: 's', v: '' };
        const cell = ws[ad];
        if (r === 0) cell.s = { font: { name: 'Microsoft YaHei', sz: 10.5, bold: true, color: { rgb: 'FFFFFF' } }, fill: { fgColor: { rgb: pal.header } }, alignment: { horizontal: 'center' }, border };
        else cell.s = { font: { name: 'Microsoft YaHei', sz: 10.5, color: { rgb: '463C40' } }, border, alignment: { vertical: 'center' } };
        if (typeof cell.v === 'number' && c === 1) cell.s.alignment = { horizontal: 'right' };
        if (c === 2) cell.s.numFmt = '0.0%';
      }
      ws['!cols'] = [{ wch: 24 }, { wch: 16 }, { wch: 10 }, { wch: 40 }, { wch: 8 }];
      XLSX.utils.book_append_sheet(wb, ws, '图表分析');
    }
    const buf = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    U.downloadArrayBuffer(buf, name + '.xlsx');
    App.toast('报表已生成：' + name + '.xlsx', 'ok');
  }

  function exportReportPdf(data, opt) {
    const s = data.s;
    const bg = '#fbf7f5', ink = '#3a3034', accent = '#9a6476', accent2 = '#c97d94', muted = '#8a7b81';
    const chartHtmlStr = chartHtml(data.chart, data.cfg, 760);
    const detailRows = data.rows.slice(0, 2000);
    const tableHead = s.cols.map(c => `<th>${esc(c.name)}</th>`).join('');
    const tableBody = detailRows.map(r => '<tr>' + s.cols.map((c, i) => `<td class="${c.type === 'number' ? 'num' : ''}">${esc(fmtCell(r[i], c.type))}</td>`).join('') + '</tr>').join('');
    const metrics = data.numeric.slice(0, 4).map(c => `<div class="metric"><span>${esc(c.name)} · 合计</span><b>${esc(fmtCell(data.totals[c.index].sum, 'number'))}</b><em>平均 ${esc(fmtCell(data.totals[c.index].avg, 'number'))}</em></div>`).join('');
    const conclusions = data.conclusions.map(c => `<li>${esc(c)}</li>`).join('');
    const html = `<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8"><title>${esc(opt.title)}</title>
      <style>
        *{box-sizing:border-box} body{margin:0;background:${bg};color:${ink};font-family:"Microsoft YaHei","PingFang SC",sans-serif}
        .page{max-width:900px;margin:0 auto;padding:36px 42px 50px;background:#fff;box-shadow:0 10px 40px rgba(80,50,50,.08)}
        .cover{padding:30px 0 26px;border-bottom:2px solid ${accent};margin-bottom:24px}
        h1{font-size:28px;margin:0 0 8px;letter-spacing:.5px;color:${accent}}
        .sub{color:${muted};font-size:12px}
        .meta{display:flex;gap:28px;flex-wrap:wrap;margin-top:16px;font-size:11px;color:${muted}}
        .meta b{color:${ink};font-weight:600}
        .metrics{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin:20px 0 26px}
        .metric{border:1px solid #eee4e6;border-radius:10px;padding:12px 14px;background:#fdf9fa}
        .metric span{font-size:10.5px;color:${muted};display:block}.metric b{font-size:20px;display:block;margin:5px 0 2px;color:${accent}}.metric em{font-size:10px;color:${muted};font-style:normal}
        h2{font-size:15px;margin:26px 0 12px;padding-left:10px;border-left:3px solid ${accent2};color:${accent}}
        .chart{border:1px solid #eee4e6;border-radius:12px;padding:16px;background:#fff}
        table{width:100%;border-collapse:collapse;font-size:10.5px}
        th{background:${accent};color:#fff;font-weight:600;padding:7px 6px;text-align:left;border:1px solid #8a5a69}
        td{padding:6px;border:1px solid #eee4e6} td.num{text-align:right}
        tr:nth-child(even) td{background:#fbf6f7}
        .concl{background:#fdf9fa;border:1px solid #eee4e6;border-radius:10px;padding:14px 18px;font-size:11.5px;line-height:1.8}
        .concl ul{margin:0;padding-left:18px}
        .foot{margin-top:28px;padding-top:12px;border-top:1px solid #eee4e6;font-size:10px;color:${muted};display:flex;justify-content:space-between}
        .pagebreak{page-break-before:always}
        @media print{body{background:#fff}.page{box-shadow:none;max-width:none;padding:0} @page{size:A4;margin:14mm}}
      </style></head><body><div class="page">
        <div class="cover"><h1>${esc(opt.title)}</h1><div class="sub">${esc(opt.sub)}</div>
          <div class="meta"><span>源文件：<b>${esc(App.state.wb.fileName)}</b></span><span>数据行数：<b>${data.rows.length}</b></span>
          <span>数据期间：<b>${data.minD && data.maxD ? esc(U.fmtDate(data.minD) + ' 至 ' + U.fmtDate(data.maxD)) : '未识别'}</b></span>
          <span>生成时间：<b>${esc(U.fmtDate(new Date(), true))}</b></span></div></div>
        ${metrics ? `<div class="metrics">${metrics}</div>` : ''}
        ${opt.incChart ? `<h2>${esc(data.cfg.title || '分类汇总')}</h2><div class="chart">${chartHtmlStr}</div>` : ''}
        ${opt.incConcl ? `<h2>分析结论</h2><div class="concl"><ul>${conclusions}</ul></div>` : ''}
        ${opt.incDetail ? `<div class="pagebreak"></div><h2>明细数据（前 2000 行）</h2><table><thead><tr>${tableHead}</tr></thead><tbody>${tableBody}</tbody></table>` : ''}
        <div class="foot"><span>由「表格小助理 · 网页版」生成</span><span>${esc(opt.title)}</span></div>
      </div></body></html>`;
    const w = window.open('', '_blank');
    if (!w) { App.toast('浏览器拦截了新窗口，请允许弹窗后再试', 'err'); return; }
    w.document.open(); w.document.write(html); w.document.close();
    setTimeout(() => { try { w.focus(); w.print(); } catch (e) { } }, 600);
    App.toast('PDF 报表已在新窗口打开，用浏览器打印即可另存', 'ok');
  }

  window.addEventListener('DOMContentLoaded', () => {
    // 首页快捷入口 / 顶部按钮在 main.js 绑定
  });
})();
