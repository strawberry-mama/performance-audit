/* 业绩补登审核台 · 交互与渲染 */
(function () {
  'use strict';

  var Core = window.AuditCore;
  var XLSX = window.XLSX;
  var SAMPLE = window.SAMPLE_DATA || { auditRows: [], youshuRows: [] };

  var $ = function (sel, root) { return (root || document).querySelector(sel); };
  var $$ = function (sel, root) { return Array.prototype.slice.call((root || document).querySelectorAll(sel)); };

  var ESC_MAP = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' };
  function esc(s) {
    return String(s === null || s === undefined ? '' : s).replace(/[&<>"']/g, function (c) { return ESC_MAP[c]; });
  }
  function fmt(n) { return Core.fmtNum(n); }
  function fmtPlain(n) { return (n === null || n === undefined || !isFinite(n)) ? '' : String(n); }
  function pad2(n) { return String(n).padStart(2, '0'); }
  function isNum(v) { return typeof v === 'number' && isFinite(v); }
  function truncate(s, n) { s = String(s || ''); return s.length > n ? s.slice(0, n - 1) + '…' : s; }

  var LINKS = {
    sales: 'https://shimo.youdao.com/sheets/qny4znQvB1YgH2WL/ZZneP',
    tutor: 'https://shimo.youdao.com/sheets/kKa0EdwZ4pRjUb9G/NspSU',
    youshu: 'https://youdata.inner.youdao.com/dash/folder/7?rid=1939'
  };

  var STEPS = {
    1: '第壹步 · 规则与入口',
    2: '第贰步 · 取数',
    3: '第叁步 · 回填匹配'
  };

  var ICONS = {
    copy: '<svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="5.5" y="5.5" width="8" height="8" rx="1"/><path d="M10.5 5.5V3.2a.7.7 0 0 0-.7-.7H3.2a.7.7 0 0 0-.7.7v6.6c0 .4.3.7.7.7h2.3"/></svg>',
    download: '<svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M8 2.5v8"/><path d="m4.8 7.5 3.2 3.2 3.2-3.2"/><path d="M2.8 12.2v1.3h10.4v-1.3"/></svg>',
    chevron: '<svg viewBox="0 0 16 16" width="11" height="11" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="m4 6 4 4 4-4"/></svg>',
    warn: '<svg class="banner__icon" viewBox="0 0 16 16" width="15" height="15" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M8 2.2 14.2 13H1.8L8 2.2Z"/><path d="M8 6.2v3.2"/><circle cx="8" cy="11.2" r=".5" fill="currentColor"/></svg>',
    info: '<svg class="banner__icon" viewBox="0 0 16 16" width="15" height="15" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="8" cy="8" r="6"/><path d="M8 7.2v3.4"/><circle cx="8" cy="4.9" r=".5" fill="currentColor"/></svg>'
  };

  var PREFS_KEY = 'perf-audit-prefs-v1';
  var reducedMotion = window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;

  var state = {
    step: 1,
    month: '',
    type: 'sales',
    audit: null,
    auditError: '',
    auditFileName: '',
    auditSource: '',
    selected: new Set(),
    showAllAudit: false,
    youshu: null,
    youshuError: '',
    youshuFileName: '',
    youshuSource: '',
    showZero: false,
    idFormat: 'newline',
    rowChoices: {},
    expanded: new Set(),
    filter: 'all',
    modalTarget: null
  };

  /* ───────────── 基础工具 ───────────── */

  function monthRange(ym) {
    var m = /^(\d{4})-(\d{2})$/.exec(ym || '') || [];
    var y = m[1] ? Number(m[1]) : new Date().getFullYear();
    var mo = m[2] ? Number(m[2]) : new Date().getMonth() + 1;
    var last = new Date(y, mo, 0).getDate();
    return {
      y: y, m: mo,
      start: y + '-' + pad2(mo) + '-01',
      end: y + '-' + pad2(mo) + '-' + pad2(last),
      label: y + ' 年 ' + mo + ' 月'
    };
  }

  function loadPrefs() {
    try { return JSON.parse(localStorage.getItem(PREFS_KEY) || '{}') || {}; } catch (e) { return {}; }
  }
  function savePrefs() {
    try { localStorage.setItem(PREFS_KEY, JSON.stringify({ month: state.month, type: state.type })); } catch (e) { /* ignore */ }
  }

  var toastTimer = null;
  function toast(msg) {
    var t = $('#toast');
    t.textContent = msg;
    t.classList.add('is-on');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { t.classList.remove('is-on'); }, 2800);
  }

  function fallbackCopy(text) {
    var ta = document.createElement('textarea');
    ta.value = text;
    ta.setAttribute('readonly', '');
    ta.style.position = 'fixed';
    ta.style.top = '-1000px';
    document.body.appendChild(ta);
    ta.select();
    var ok = false;
    try { ok = document.execCommand('copy'); } catch (e) { ok = false; }
    ta.remove();
    if (!ok) throw new Error('copy failed');
  }

  function copyText(text, okMsg) {
    function done() { toast(okMsg || '已复制'); }
    if (navigator.clipboard && window.isSecureContext) {
      navigator.clipboard.writeText(text).then(done, function () {
        try { fallbackCopy(text); done(); } catch (e) { toast('复制失败，请手动选择文本复制'); }
      });
    } else {
      try { fallbackCopy(text); done(); } catch (e) { toast('复制失败，请手动选择文本复制'); }
    }
  }

  function refocus(sel) {
    var el = document.querySelector(sel);
    if (el && typeof el.focus === 'function') el.focus({ preventScroll: true });
  }

  /* ───────────── 数据选择 ───────────── */

  function selectedIds() {
    if (!state.audit) return [];
    var seen = new Set(), ids = [];
    state.audit.rows.forEach(function (r) {
      if (!state.selected.has(r.sheetRow)) return;
      var k = Core.normKey(r.newId);
      if (!seen.has(k)) { seen.add(k); ids.push(r.newId); }
    });
    return ids;
  }

  function getResults() {
    if (!state.audit || !state.youshu) return null;
    return Core.matchRows(state.audit, state.youshu, state.selected, state.rowChoices);
  }

  function selectionContiguous() {
    var rows = Array.from(state.selected).sort(function (a, b) { return a - b; });
    if (rows.length < 2) return true;
    return rows[rows.length - 1] - rows[0] + 1 === rows.length;
  }

  /* ───────────── 导航 ───────────── */

  function goStep(n) {
    n = Number(n);
    if ([1, 2, 3].indexOf(n) < 0) return;
    state.step = n;
    $$('.view').forEach(function (v) { v.hidden = v.id !== 'view-' + n; });
    $$('.step-link').forEach(function (b) {
      var on = Number(b.dataset.step) === n;
      b.classList.toggle('is-active', on);
      if (on) b.setAttribute('aria-current', 'step'); else b.removeAttribute('aria-current');
    });
    $('#stepCrumb').textContent = STEPS[n];
    if (n === 2) { renderAuditCard(); renderIdPanel(); renderYoushuCard(); }
    if (n === 3) renderStep3();
    window.scrollTo({ top: 0, behavior: reducedMotion ? 'auto' : 'smooth' });
  }

  function renderNavBadges() {
    var b2 = $('#navBadge2'), b3 = $('#navBadge3');
    if (state.audit) {
      b2.hidden = false;
      b2.textContent = String(state.selected.size);
      b2.classList.remove('is-warn');
    } else {
      b2.hidden = true;
    }
    var results = getResults();
    if (results && results.length) {
      var sum = Core.summarize(results);
      b3.hidden = false;
      b3.textContent = sum.abnormal > 0 ? String(sum.abnormal) : '✓';
      b3.classList.toggle('is-warn', sum.abnormal > 0);
    } else {
      b3.hidden = true;
    }
  }

  /* ───────────── 第贰步渲染 ───────────── */

  function renderAuditCard() {
    var mount = $('#auditParsed');
    var a = state.audit;
    var prevWrap = $('#auditTableWrap', mount);
    var prevScroll = prevWrap ? prevWrap.scrollTop : 0;
    var html = '';

    if (state.auditError) {
      html += '<div class="banner banner--bad">' + ICONS.warn + '<div><b>补登表没有解析成功：</b>' + esc(state.auditError) + '</div></div>';
    }
    if (!a) {
      if (html) { mount.hidden = false; mount.innerHTML = html; } else { mount.hidden = true; mount.innerHTML = ''; }
      return;
    }

    var pendingRows = a.rows.filter(function (r) { return r.selectedDefault; });
    var pendingN = pendingRows.length;
    var ids = selectedIds();
    var allPendingSelected = pendingN > 0 && pendingRows.every(function (r) { return state.selected.has(r.sheetRow); });
    var visibleRows = a.rows.filter(function (r) { return r.selectedDefault || state.showAllAudit; });
    var hiddenCount = a.rows.length - visibleRows.length;

    if (a.idListMode) {
      html += '<div class="ps-grid">'
        + '<div class="ps-item"><span>解析方式</span><b class="small">ID 清单</b></div>'
        + '<div class="ps-item"><span>粘贴条数</span><b>' + a.rows.length + '<em>条</em></b></div>'
        + '<div class="ps-item"><span>本轮待审</span><b class="em">' + pendingN + '<em>条</em></b></div>'
        + '<div class="ps-item"><span>去重后 ID</span><b>' + ids.length + '<em>个</em></b></div>'
        + '</div>';
      html += '<p class="cutoff-note"><span class="cutoff-mark">ID 清单</span><span>未带表头，已按新用户账号ID 解析并全部勾选；只有 ID 时「是否通过」会标为待确认，需要校验成交金额请导入补登表文件或粘贴含表头的整块区域。</span></p>';
    } else {
      html += '<div class="ps-grid">'
        + '<div class="ps-item"><span>表头位置</span><b>第 ' + a.headerRowNumber + ' 行</b></div>'
        + '<div class="ps-item"><span>上次审核截止</span><b>' + (a.cutoffRowNumber > 0 ? '第 ' + a.cutoffRowNumber + ' 行' : '未找到红字行') + '</b></div>'
        + '<div class="ps-item"><span>本轮待审</span><b class="em">' + pendingN + '<em>条</em></b></div>'
        + '<div class="ps-item"><span>去重后 ID</span><b>' + ids.length + '<em>个</em></b></div>'
        + '</div>';

      if (a.cutoffText) {
        html += '<p class="cutoff-note"><span class="cutoff-mark">红字行</span><span>“' + esc(truncate(a.cutoffText, 88)) + '” — 默认只勾选它下面的行。</span></p>';
      } else if (a.rows.length) {
        html += '<p class="cutoff-note"><span class="cutoff-mark">未找到</span><span>没有找到红字截止行，默认勾选还没有「审核结果」的行；可勾选「显示已审核的历史行」手动补充。</span></p>';
      }
    }

    if (!a.rows.length) {
      html += '<div class="banner">' + ICONS.info + '<div>表头找到了，但没有识别到有效数据行。请确认「新用户账号ID」列下面有内容。</div></div>';
    }

    html += '<div class="table-tools">'
      + '<label class="check"><input type="checkbox" data-action="toggle-all-rows" ' + (allPendingSelected ? 'checked' : '') + (pendingN ? '' : ' disabled') + '> 全选待审行</label>'
      + '<label class="check"><input type="checkbox" data-action="toggle-show-all" ' + (state.showAllAudit ? 'checked' : '') + '> 显示已审核的历史行' + (hiddenCount > 0 ? '（' + hiddenCount + '）' : '') + '</label>'
      + '<span class="table-count">已选 <b>' + state.selected.size + '</b> / 本轮待审 ' + pendingN + ' 条</span>'
      + '</div>';

    if (visibleRows.length) {
      if (a.idListMode) {
        html += '<div class="table-wrap" id="auditTableWrap"><table class="data-table">'
          + '<thead><tr><th style="width:34px" aria-label="选择"></th><th>#</th><th>新用户账号ID</th></tr></thead><tbody>';
      } else {
        html += '<div class="table-wrap" id="auditTableWrap"><table class="data-table">'
          + '<thead><tr><th style="width:34px" aria-label="选择"></th><th>行</th><th>新用户账号ID</th><th>新用户手机号</th><th class="amount">成交金额</th><th>审核结果</th></tr></thead><tbody>';
      }
      visibleRows.forEach(function (r) {
        var checked = state.selected.has(r.sheetRow);
        var dealTxt;
        if (isNum(r.deal)) dealTxt = fmt(r.deal);
        else if (r.dealRaw) dealTxt = esc(r.dealRaw);
        else dealTxt = '<span class="muted">—</span>';
        var auditTag;
        if (!r.audit) auditTag = '<span class="tag tag--pending">待审</span>';
        else if (/通过/.test(r.audit)) auditTag = '<span class="tag tag--pass" title="' + esc(r.audit) + '">通过</span>';
        else if (/驳回|不通过|拒绝|退回/.test(r.audit)) auditTag = '<span class="tag tag--reject" title="' + esc(r.audit) + '">驳回</span>';
        else auditTag = '<span class="tag tag--plain" title="' + esc(r.audit) + '">' + esc(truncate(r.audit, 16)) + '</span>';

        if (a.idListMode) {
          html += '<tr>'
            + '<td><input type="checkbox" class="row-check" data-action="toggle-row" data-row="' + r.sheetRow + '" ' + (checked ? 'checked' : '') + ' aria-label="选择第 ' + r.sheetRow + ' 个 ID"></td>'
            + '<td class="num-cell">' + r.sheetRow + '</td>'
            + '<td class="mono">' + esc(r.newId) + '</td>'
            + '</tr>';
          return;
        }
        html += '<tr class="' + (r.selectedDefault ? '' : 'is-history') + '">'
          + '<td><input type="checkbox" class="row-check" data-action="toggle-row" data-row="' + r.sheetRow + '" ' + (checked ? 'checked' : '') + ' aria-label="选择第 ' + r.sheetRow + ' 行"></td>'
          + '<td class="num-cell">' + r.sheetRow + '</td>'
          + '<td class="mono">' + esc(r.newId) + '</td>'
          + '<td class="mono">' + (r.phone ? esc(r.phone) : '<span class="muted">—</span>') + '</td>'
          + '<td class="amount">' + dealTxt + '</td>'
          + '<td>' + auditTag + '</td>'
          + '</tr>';
      });
      html += '</tbody></table></div>';
    }

    var cols = a.columnLetters;
    if (a.idListMode) {
      html += '<p class="fine-print">来源：' + esc(state.auditFileName || '粘贴内容')
        + ' · 纯 ID 清单模式（未带表头），序号为粘贴顺序</p>';
    } else {
      html += '<p class="fine-print">文件：' + esc(state.auditFileName || '粘贴内容')
        + ' · 识别列：新用户账号ID' + (cols.newId ? '（' + cols.newId + ' 列）' : '')
        + '、新用户手机号' + (cols.phone ? '（' + cols.phone + ' 列）' : '（未找到）')
        + '、成交金额' + (cols.dealAmount ? '（' + cols.dealAmount + ' 列）' : '（未找到）')
        + ' · 行号为' + (state.auditSource === 'file' ? ' Excel 原表行号' : '粘贴内容内的相对行号') + '</p>';
    }

    mount.hidden = false;
    mount.innerHTML = html;
    var wrap = $('#auditTableWrap', mount);
    if (wrap && prevScroll) wrap.scrollTop = prevScroll;
  }

  function renderIdPanel() {
    var mount = $('#idPanel');
    var card = $('#cardIds');
    if (!state.audit) {
      card.classList.add('is-locked');
      mount.innerHTML = '<div class="placeholder"><b>等待补登表</b><span>导入后这里会生成去重后的用户 ID 清单，可一键复制到有数的「用户ID」筛选框。</span></div>';
      return;
    }
    card.classList.remove('is-locked');
    var ids = selectedIds();
    if (!ids.length) {
      mount.innerHTML = '<div class="placeholder"><b>还没有勾选任何行</b><span>回到本步第 1 张卡片，在补登表明细里勾选本轮要审核的行。</span></div>';
      return;
    }
    var f = state.idFormat;
    var sep = f === 'newline' ? '\n' : f === 'comma' ? ', ' : '; ';
    mount.innerHTML = '<div class="id-panel">'
      + '<div class="id-count"><span class="big-num">' + pad2(ids.length) + '</span><span>个用户 ID<br>已去重</span></div>'
      + '<div class="copy-row">'
      + '<div class="seg seg--sm" role="group" aria-label="ID 清单复制格式">'
      + '<button type="button" class="seg__btn ' + (f === 'newline' ? 'is-active' : '') + '" data-action="id-format" data-format="newline">换行</button>'
      + '<button type="button" class="seg__btn ' + (f === 'comma' ? 'is-active' : '') + '" data-action="id-format" data-format="comma">逗号</button>'
      + '<button type="button" class="seg__btn ' + (f === 'semicolon' ? 'is-active' : '') + '" data-action="id-format" data-format="semicolon">分号</button>'
      + '</div>'
      + '<button type="button" class="btn btn--primary" data-action="copy-ids">' + ICONS.copy + ' 复制 ID 清单</button>'
      + '</div>'
      + '<pre class="id-box" id="idBox">' + esc(ids.join(sep)) + '</pre>'
      + '<p class="fine-print">粘贴到有数「用户ID」筛选框后，核对已选数量应为 ' + ids.length + ' 个。</p>'
      + '</div>';
  }

  function renderYoushuCard() {
    var mount = $('#youshuParsed');
    var y = state.youshu;
    var prevWrap = $('#youshuTableWrap', mount);
    var prevScroll = prevWrap ? prevWrap.scrollTop : 0;
    var html = '';

    if (state.youshuError) {
      html += '<div class="banner banner--bad">' + ICONS.warn + '<div><b>有数导出没有解析成功：</b>' + esc(state.youshuError) + '</div></div>';
    }
    if (!y) {
      if (html) { mount.hidden = false; mount.innerHTML = html; } else { mount.hidden = true; mount.innerHTML = ''; }
      return;
    }

    html += '<div class="ps-grid">'
      + '<div class="ps-item"><span>导出记录</span><b>' + y.scannedCount + '<em>行</em></b></div>'
      + '<div class="ps-item"><span>剔除 0 元</span><b class="em">' + y.zeroRows.length + '<em>条</em></b></div>'
      + '<div class="ps-item"><span>保留记录</span><b>' + y.keepRows.length + '<em>条</em></b></div>'
      + '<div class="ps-item"><span>保留用户</span><b>' + y.keepUserCount + '<em>个</em></b></div>'
      + '</div>';

    if (!y.keepRows.length) {
      html += '<div class="banner banner--info">' + ICONS.info + '<div>剔除 0 元后没有剩下任何记录，请检查有数导出是否选对了时间和用户ID。</div></div>';
    }
    if (y.multiUsers.length) {
      var sample = y.multiUsers.slice(0, 3).map(function (k) {
        var n = y.keepRows.filter(function (r) { return Core.normKey(r.userId) === k; }).length;
        return esc(k) + '（' + n + ' 行）';
      }).join('、');
      html += '<div class="banner banner--info">' + ICONS.info + '<div><b>' + y.multiUsers.length + ' 个用户在剔除 0 元后仍命中多行</b>：' + sample + (y.multiUsers.length > 3 ? ' 等' : '') + '。第叁步会标为「多行待确认」，由你选择实际回填的行或合并合计。</div></div>';
    }
    if (y.invalidRows.length) {
      html += '<div class="banner banner--info">' + ICONS.info + '<div>另有 ' + y.invalidRows.length + ' 行净GMV无法识别为数字，已跳过。</div></div>';
    }

    var combined = y.keepRows.concat(state.showZero ? y.zeroRows : []).slice().sort(function (a, b) { return a.sheetRow - b.sheetRow; });
    var shown = combined.slice(0, 200);

    html += '<div class="table-tools">'
      + '<label class="check"><input type="checkbox" data-action="toggle-show-zero" ' + (state.showZero ? 'checked' : '') + (y.zeroRows.length ? '' : ' disabled') + '> 查看已剔除的 0 元记录（' + y.zeroRows.length + '）</label>'
      + '<span class="table-count">剔除总计 / 空行 <b>' + y.skippedCount + '</b> 行 · 保留 <b>' + y.keepRows.length + '</b> 条</span>'
      + '</div>';

    html += '<div class="table-wrap" id="youshuTableWrap"><table class="data-table" style="min-width:820px">'
      + '<thead><tr><th>有数行</th><th>用户ID</th><th class="amount">净GMV【市场】</th><th>一级渠道</th><th>outvendor</th></tr></thead><tbody>';
    shown.forEach(function (r) {
      var zero = r.gmv === 0;
      html += '<tr class="' + (zero ? 'is-history' : '') + '">'
        + '<td class="num-cell">' + r.sheetRow + '</td>'
        + '<td class="mono">' + esc(r.userId) + '</td>'
        + '<td class="amount">' + fmt(r.gmv) + '</td>'
        + '<td>' + (r.channel ? esc(r.channel) : '<span class="muted">—</span>') + '</td>'
        + '<td class="mono outvendor-cell" title="' + esc(r.outvendor) + '">' + (r.outvendor ? esc(r.outvendor) : '<span class="muted">—</span>') + '</td>'
        + '</tr>';
    });
    html += '</tbody></table></div>';
    if (combined.length > shown.length) {
      html += '<p class="fine-print">仅预览前 200 行，共 ' + combined.length + ' 行；完整数据会参与匹配并写入导出文件。</p>';
    }
    html += '<p class="fine-print">文件：' + esc(state.youshuFileName || '粘贴内容')
      + ' · 识别列：' + (y.headerNames.userId ? '「' + esc(y.headerNames.userId) + '」' : '用户ID')
      + '、' + (y.headerNames.gmv ? '「' + esc(y.headerNames.gmv) + '」' : '净GMV【市场】')
      + '、' + (y.headerNames.channel ? '「' + esc(y.headerNames.channel) + '」' : '一级渠道')
      + '、' + (y.headerNames.outvendor ? '「' + esc(y.headerNames.outvendor) + '」' : 'outvendor') + '</p>';

    mount.hidden = false;
    mount.innerHTML = html;
    var wrap = $('#youshuTableWrap', mount);
    if (wrap && prevScroll) wrap.scrollTop = prevScroll;
  }

  /* ───────────── 第叁步渲染 ───────────── */

  function verdict(r) {
    if (r.code === 'ok') return '通过';
    if (r.code === 'multi' || r.code === 'missing') return '待确认';
    return '不通过';
  }

  function rowDetail(r) {
    var hasHit = r.matchType !== 'none';
    var dealTxt = isNum(r.deal) ? '¥' + fmt(r.deal) : (r.dealRaw ? esc(r.dealRaw) : '<span class="muted">未填</span>');
    var diffTxt = '<span class="muted">—</span>';
    if (r.diff !== null && isNum(r.diff)) {
      var dcls = r.diff === 0 ? 'diff-zero' : r.diff < 0 ? 'diff-neg' : 'diff-pos';
      diffTxt = '<span class="' + dcls + '">' + (r.diff > 0 ? '+' : '') + fmt(r.diff) + '</span>';
    }
    var html = '<div class="detail-grid">'
      + '<div><span>原表行号</span><b>第 ' + r.sheetRow + ' 行</b></div>'
      + '<div class="detail-wide"><span>新用户账号ID</span><b class="mono">' + esc(r.newId) + '</b></div>'
      + '<div><span>新用户手机号</span><b class="mono">' + (r.phone ? esc(r.phone) : '—') + '</b></div>'
      + '<div><span>补登成交金额</span><b>' + dealTxt + '</b></div>'
      + '<div><span>差额（回填-补登）</span><b>' + diffTxt + '</b></div>'
      + '<div><span>匹配状态</span><b>' + esc(r.status) + '</b></div>';
    if (hasHit && r.hits.length === 1) {
      html += '<div><span>有数行号</span><b>第 ' + r.hits[0].sheetRow + ' 行</b></div>';
    }
    html += '</div>';
    return html;
  }

  function candidateBox(r) {
    var hits = r.hits;
    var sumHits = Core.round2(hits.reduce(function (a, b) { return a + b.gmv; }, 0));
    var chosen = r.chosenIndex;
    var html = '<div class="cand-box">'
      + '<div class="cand-box__head">'
      + '<span><b>有数命中 ' + hits.length + ' 行</b> · 默认按首行（同 XLOOKUP）取值，请确认实际回填哪一行</span>'
      + (r.resolved ? '<button type="button" class="text-btn" data-action="reset-choice" data-row="' + r.sheetRow + '">恢复默认（待确认）</button>' : '')
      + '</div>';
    hits.forEach(function (h, i) {
      html += '<label class="cand ' + (chosen === i ? 'is-checked' : '') + '">'
        + '<input type="radio" name="pick-' + r.sheetRow + '" data-action="pick" data-row="' + r.sheetRow + '" value="' + i + '" ' + (chosen === i ? 'checked' : '') + '>'
        + '<span class="cand__amt">¥' + fmt(h.gmv) + '</span>'
        + '<span class="cand__ch">' + (h.channel ? esc(h.channel) : '<span class="muted">—</span>') + '</span>'
        + '<span class="cand__ov mono" title="' + esc(h.outvendor) + '">' + (h.outvendor ? esc(h.outvendor) : '—') + '</span>'
        + '<span class="cand__src">有数第 ' + h.sheetRow + ' 行' + (i === 0 ? ' · 首行默认' : '') + '</span>'
        + '</label>';
    });
    html += '<label class="cand cand--sum ' + (chosen === 'sum' ? 'is-checked' : '') + '">'
      + '<input type="radio" name="pick-' + r.sheetRow + '" data-action="pick" data-row="' + r.sheetRow + '" value="sum" ' + (chosen === 'sum' ? 'checked' : '') + '>'
      + '<span class="cand__amt">¥' + fmt(sumHits) + '</span>'
      + '<span class="cand__ch">合并合计</span>'
      + '<span class="cand__ov">金额求和；渠道 / outvendor 取首行（' + esc(hits[0].channel || '—') + '）</span>'
      + '<span class="cand__src">' + hits.length + ' 行合计</span>'
      + '</label>'
      + '</div>';
    return html;
  }

  function sumCard(cls, label, value, small) {
    return '<div class="sum-card sum-card--' + cls + '"><span>' + label + '</span><b>' + value + '</b><small>' + small + '</small></div>';
  }

  function renderStep3() {
    var mount = $('#step3Body');
    var prevWrap = $('#resultWrap', mount);
    var prevScroll = prevWrap ? prevWrap.scrollTop : 0;

    if (!state.audit || !state.youshu) {
      var missing = [];
      if (!state.audit) missing.push('补登表');
      if (!state.youshu) missing.push('有数导出');
      mount.innerHTML = '<div class="empty">'
        + '<div class="empty__seal">待补全</div>'
        + '<h3>还差：' + missing.join(' 和 ') + '</h3>'
        + '<p>第贰步导入补登表和「层级营收」导出后，这里会自动匹配用户、标出异常，并生成可以回填的结果。</p>'
        + '<button type="button" class="btn btn--primary" data-action="goto" data-step="2">回到第贰步 <span aria-hidden="true">→</span></button>'
        + '</div>';
      return;
    }

    var results = getResults();
    var sum = Core.summarize(results);
    if (!results.length) {
      mount.innerHTML = '<div class="empty">'
        + '<div class="empty__seal">待勾选</div>'
        + '<h3>还没有选中要审核的行</h3>'
        + '<p>回到第贰步，在补登表明细里勾选本轮要回填的行，这里会立刻算出结果。</p>'
        + '<button type="button" class="btn btn--primary" data-action="goto" data-step="2">回到第贰步 <span aria-hidden="true">→</span></button>'
        + '</div>';
      return;
    }

    var html = '<div class="sum-grid">'
      + sumCard('total', '待审核', sum.total, '条 · 已勾选')
      + sumCard('ok', '一致', sum.ok, '条 · 净GMV = 成交金额')
      + sumCard('diff', '金额不一致', sum.diff, '条 · ' + (sum.diff ? '差额合计 ' + fmt(sum.diffAmount) : '无差额'))
      + sumCard('none', '未匹配', sum.none, '条 · 有数无有效记录')
      + sumCard('multi', '多行待确认', sum.multi, '条 · ' + (sum.multi ? '点「选行」确认' : '无'))
      + (sum.missing ? sumCard('missing', '补登金额为空', sum.missing, '条 · 需补填成交金额') : '')
      + '<div class="sum-card sum-card--amount"><span>回填金额合计</span><b>¥' + fmt(sum.totalAmount) + '</b><small>' + (sum.multi ? '含多行默认首行' : '净GMV 合计') + '</small></div>'
      + '</div>';

    if (sum.multi) {
      html += '<div class="banner">' + ICONS.warn + '<div><b>有 ' + sum.multi + ' 条多行命中待确认。</b>有数对同一用户命中了多条非 0 记录，默认暂按首行（同 XLOOKUP）取值。点状态下方的「选行」，选择实际要回填的那一行，或合并合计。</div></div>';
    }
    if (sum.none) {
      html += '<div class="banner banner--info">' + ICONS.info + '<div><b>有 ' + sum.none + ' 条未匹配。</b>其中有数仅有 0 元记录的，已按流程剔除；可以带上新用户账号ID 去哥伦布 / 教务系统继续核实（属于第 4 步以后）。</div></div>';
    }
    if (sum.duplicateIds.length) {
      html += '<div class="banner banner--info">' + ICONS.info + '<div><b>补登表里有 ' + sum.duplicateIds.length + ' 个 ID 重复出现：</b>' + sum.duplicateIds.slice(0, 4).map(esc).join('、') + (sum.duplicateIds.length > 4 ? ' 等' : '') + '。每条都会匹配到同一份有数数据，请确认是否都要保留。</div></div>';
    }
    if (!selectionContiguous()) {
      html += '<div class="banner banner--info">' + ICONS.info + '<div>所选的 <b>' + sum.total + '</b> 条在原表中不连续，直接粘贴四列会错位。建议用「复制含 ID 五列」核对后再粘贴，或导出 Excel 查看。</div></div>';
    }

    html += '<div class="toolbar">'
      + '<button type="button" class="btn btn--primary" data-action="export">' + ICONS.download + ' 导出 Excel</button>'
      + '<button type="button" class="btn btn--ghost" data-action="copy-backfill">' + ICONS.copy + ' 复制回填四列</button>'
      + '<button type="button" class="btn btn--ghost" data-action="copy-backfill-id">' + ICONS.copy + ' 复制含 ID 五列</button>'
      + '<span class="toolbar__spacer"></span>'
      + '<div class="seg seg--sm" role="group" aria-label="结果筛选">'
      + '<button type="button" class="seg__btn ' + (state.filter === 'all' ? 'is-active' : '') + '" data-action="filter" data-filter="all">全部 ' + results.length + '</button>'
      + '<button type="button" class="seg__btn ' + (state.filter === 'abnormal' ? 'is-active' : '') + '" data-action="filter" data-filter="abnormal">仅异常 ' + sum.abnormal + '</button>'
      + '</div>'
      + '</div>';

    var shown = state.filter === 'abnormal' ? results.filter(function (r) { return r.code !== 'ok'; }) : results;

    html += '<section class="card result-panel"><div class="table-wrap table-wrap--tall" id="resultWrap"><table class="data-table result-table">'
      + '<thead><tr>'
      + '<th>是否通过</th><th class="amount">金额</th><th>渠道</th><th>outvendor</th>'
      + '</tr></thead><tbody>';

    if (!shown.length) {
      html += '<tr><td colspan="4" class="empty-cell">当前筛选下没有记录' + (state.filter === 'abnormal' ? '，全部一致。' : '。') + '</td></tr>';
    }

    shown.forEach(function (r) {
      var isOpen = state.expanded.has(r.sheetRow);
      var hasHit = r.matchType !== 'none';
      var amountTxt = hasHit ? fmt(r.amount) : '<span class="muted">—</span>';
      var nullish = function (v) { return (v === '' || v === 'null') ? '<span class="muted">null</span>' : esc(v); };
      var multi = r.matchType === 'multi';

      html += '<tr class="res-row res-row--' + r.code + '" data-row="' + r.sheetRow + '">'
        + '<td class="status-cell">'
        + '<span class="stamp stamp--' + r.code + '">' + verdict(r) + '</span>'
        + (r.note ? '<div class="status-note">' + esc(r.note) + '</div>' : '')
        + '<button type="button" class="expand-btn ' + (isOpen ? 'is-open' : '') + '" data-action="expand" data-row="' + r.sheetRow + '" aria-expanded="' + isOpen + '">' + (isOpen ? '收起' : (multi ? '选行 · ' + r.hits.length + ' 条' : '详情')) + ' ' + ICONS.chevron + '</button>'
        + '</td>'
        + '<td class="amount"><strong>' + amountTxt + '</strong></td>'
        + '<td>' + (hasHit ? nullish(r.channel) : '<span class="muted">—</span>') + '</td>'
        + '<td class="mono outvendor-cell" title="' + esc(r.outvendor) + '">' + (hasHit ? nullish(r.outvendor) : '<span class="muted">—</span>') + '</td>'
        + '</tr>';

      if (isOpen) {
        html += '<tr class="detail-row"><td colspan="4">' + rowDetail(r) + (multi ? candidateBox(r) : '') + '</td></tr>';
      }
    });
    html += '</tbody></table></div></section>';

    var rowRef = state.auditSource === 'file' ? String(results[0].sheetRow) : '行号';
    html += '<details class="formula-box"><summary>想在石墨里手写 XLOOKUP？点开看公式</summary><div class="formula-box__body">'
      + '<p>按补登表的原始列位置（L = 新用户账号ID，AD = 有数用户ID，AE = 净GMV【市场】，AF = 一级渠道，AG = outvendor），以第 ' + rowRef + ' 行为例：</p>'
      + '<code>=XLOOKUP(L' + rowRef + ', AD:AD, AE:AE)   <b>→ 金额</b></code>'
      + '<code>=XLOOKUP(L' + rowRef + ', AD:AD, AF:AF)   <b>→ 渠道</b></code>'
      + '<code>=XLOOKUP(L' + rowRef + ', AD:AD, AG:AG)   <b>→ outvendor</b></code>'
      + '<p>注意：要先把有数导出里净GMV为 0 的行剔除，再粘贴到隐藏列 AD:AG；同一用户命中多行时 XLOOKUP 只会取第一条，未确认的多行请在表里选行或合并合计。</p>'
      + '</div></details>';

    html += '<section class="notes-card"><h3>口径与判定</h3><ul>'
      + '<li>结果表列与补登表统一为：是否通过、金额、渠道、outvendor；其中 金额 = 净GMV【市场】，渠道 = 一级渠道，outvendor = outvendor。</li>'
      + '<li>「是否通过」按匹配结果给出：一致 = 通过；多行待确认 / 补登金额为空 = 待确认；金额不一致 / 未匹配 = 不通过。点行内「详情」可看原表行号、新用户账号ID / 手机号、补登成交金额与差额。</li>'
      + '<li>按流程先剔除净GMV = 0 的记录再匹配；某用户只剩 0 元记录时会标为「未匹配」，并注明原因。</li>'
      + '<li>匹配逻辑等价于 XLOOKUP：同一用户命中多行时默认取首行，但会标为「多行待确认」，需要选一行或合并合计。</li>'
      + '<li>「金额不一致」只代表净GMV 与补登成交金额不同；是否通过，要结合哥伦布、教务系统与质检规则继续判定（不在本站前三步范围）。</li>'
      + '</ul></section>';

    mount.innerHTML = html;
    var wrap = $('#resultWrap', mount);
    if (wrap && prevScroll) wrap.scrollTop = prevScroll;
  }

  function refreshStep3() { renderNavBadges(); renderStep3(); }

  function renderAll() {
    renderNavBadges();
    renderAuditCard();
    renderIdPanel();
    renderYoushuCard();
    renderStep3();
  }

  /* ───────────── 导入与解析 ───────────── */

  function decodeText(buf) {
    var t = new TextDecoder('utf-8').decode(buf);
    if (t.indexOf('\uFFFD') >= 0) {
      try { t = new TextDecoder('gbk').decode(buf); } catch (e) { /* keep utf-8 */ }
    }
    return t.replace(/^\uFEFF/, '');
  }

  async function readTableForKind(file, kind) {
    var buf = await file.arrayBuffer();
    if (/\.(csv|tsv|txt)$/i.test(file.name)) {
      return Core.splitDelimited(decodeText(buf));
    }
    var wb = XLSX.read(new Uint8Array(buf), { type: 'array' });
    var fallback = null;
    for (var i = 0; i < wb.SheetNames.length; i++) {
      var ws = wb.Sheets[wb.SheetNames[i]];
      if (!ws || !ws['!ref']) continue;
      var rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });
      if (!rows.length) continue;
      if (!fallback) fallback = rows;
      var probe = kind === 'audit' ? Core.parseAuditRows(rows) : Core.parseYouShuRows(rows);
      if (probe.ok) return rows;
    }
    return fallback || [];
  }

  function applyAuditRows(rows, name, source) {
    var parsed = Core.parseAuditRows(rows);
    if (!parsed.ok) {
      state.auditError = parsed.error;
      renderAll();
      toast('补登表解析失败，请看卡片里的提示');
      return false;
    }
    state.auditError = '';
    state.audit = parsed;
    state.auditFileName = name || '粘贴内容';
    state.auditSource = source || 'paste';
    state.selected = new Set(parsed.defaultSelectedRows);
    state.rowChoices = {};
    state.expanded = new Set();
    state.showAllAudit = false;
    state.filter = 'all';
    renderAll();
    if (!parsed.rows.length) toast('没有识别到有效数据行');
    else if (parsed.idListMode) toast('已识别 ID 清单：粘贴 ' + parsed.rows.length + ' 条 · 去重后 ' + selectedIds().length + ' 个用户 ID');
    else if (!parsed.pendingCount) toast('已导入，但没有自动识别到待审行，请展开历史行手动勾选');
    else toast('已识别 ' + parsed.rows.length + ' 行 · 本轮待审 ' + parsed.pendingCount + ' 条 · 去重后 ' + selectedIds().length + ' 个 ID');
    return true;
  }

  function applyYoushuRows(rows, name, source) {
    var parsed = Core.parseYouShuRows(rows);
    if (!parsed.ok) {
      state.youshuError = parsed.error;
      renderAll();
      toast('有数导出解析失败，请看卡片里的提示');
      return false;
    }
    state.youshuError = '';
    state.youshu = parsed;
    state.youshuFileName = name || '粘贴内容';
    state.youshuSource = source || 'paste';
    state.showZero = false;
    state.rowChoices = {};
    state.expanded = new Set();
    renderAll();
    toast('有数导出：保留 ' + parsed.keepRows.length + ' 条 · 剔除 0 元 ' + parsed.zeroRows.length + ' 条');
    return true;
  }

  function setParseError(kind, msg) {
    if (kind === 'audit') { state.auditError = msg; renderAuditCard(); }
    else { state.youshuError = msg; renderYoushuCard(); }
    toast('解析失败，请看卡片里的提示');
  }

  async function handleFile(kind, file) {
    if (!file) return;
    if (!/\.(xlsx|xls|csv|tsv|txt)$/i.test(file.name)) {
      toast('只支持 .xlsx / .xls / .csv / .tsv / .txt 文件');
      return;
    }
    if (file.size > 40 * 1024 * 1024) {
      toast('文件超过 40MB，请先在 Excel 里精简后再导入');
      return;
    }
    try {
      var rows = await readTableForKind(file, kind);
      if (!rows.length) { setParseError(kind, '文件里没有读到内容'); return; }
      if (kind === 'audit') applyAuditRows(rows, file.name, 'file');
      else applyYoushuRows(rows, file.name, 'file');
    } catch (err) {
      console.error(err);
      setParseError(kind, '文件读取失败：' + (err && err.message ? err.message : '未知错误'));
    }
  }

  function loadDemo() {
    if (!SAMPLE.auditRows || !SAMPLE.auditRows.length || !SAMPLE.youshuRows || !SAMPLE.youshuRows.length) {
      toast('示例数据没有加载成功');
      return;
    }
    var ok = applyAuditRows(SAMPLE.auditRows, '示例 · 销售业绩补登表', 'demo');
    if (ok) applyYoushuRows(SAMPLE.youshuRows, '示例 · 有数 层级营收导出', 'demo');
    toast('已载入示例：9 条待审 · 有数保留 9 条、剔除 10 条 0 元 · 去第叁步看匹配结果');
  }

  /* ───────────── 粘贴弹窗 ───────────── */

  function openPaste(target) {
    state.modalTarget = target;
    var isAudit = target === 'audit';
    $('#modalTitle').textContent = isAudit ? '粘贴新用户 ID' : '粘贴有数导出单元格';
    $('#modalHint').textContent = isAudit
      ? '直接复制新用户账号ID 粘贴到这里就行，不用带表头：每行一个，或用逗号 / 空格分隔都可以。也可以粘贴带表头的整块补登表区域（至少包含「新用户账号ID」列），会自动按表解析。'
      : '在有数导出（或导出后的 Excel）里选中包含表头的区域（要有「用户ID」「净GMV【市场】」「一级渠道」「outvendor」），Ctrl+C 后粘贴到这里。';
    $('#modalText').placeholder = isAudit ? '在这里按 Ctrl+V 粘贴新用户 ID（或含表头的补登表区域）' : '在这里按 Ctrl+V 粘贴有数导出（含表头）';
    $('#modalText').value = '';
    $('#modal').hidden = false;
    document.body.style.overflow = 'hidden';
    setTimeout(function () { $('#modalText').focus(); }, 30);
  }

  function closeModal() {
    $('#modal').hidden = true;
    state.modalTarget = null;
    document.body.style.overflow = '';
  }

  function confirmPaste() {
    var text = $('#modalText').value;
    if (!text.trim()) { toast('还没有粘贴内容'); return; }
    var target = state.modalTarget;
    var rows = Core.splitDelimited(text);
    closeModal();
    if (!rows.length) { toast('没有从粘贴内容里读到表格'); return; }
    if (target === 'audit') applyAuditRows(rows, '粘贴内容', 'paste');
    else applyYoushuRows(rows, '粘贴内容', 'paste');
  }

  /* ───────────── 复制与导出 ───────────── */

  function copyIds() {
    var ids = selectedIds();
    if (!ids.length) { toast('还没有可复制的 ID'); return; }
    var f = state.idFormat;
    var sep = f === 'newline' ? '\n' : f === 'comma' ? ', ' : '; ';
    var label = f === 'newline' ? '换行' : f === 'comma' ? '逗号' : '分号';
    copyText(ids.join(sep), '已复制 ' + ids.length + ' 个用户 ID（' + label + '分隔）');
  }

  function copyBackfill(withId) {
    var results = getResults();
    if (!results || !results.length) { toast('没有可复制的结果'); return; }
    var head = withId ? ['新用户账号ID', '是否通过', '金额', '渠道', 'outvendor'] : ['是否通过', '金额', '渠道', 'outvendor'];
    var lines = [head.join('\t')];
    results.forEach(function (r) {
      var hasHit = r.matchType !== 'none';
      var cols = [verdict(r), hasHit ? fmtPlain(r.amount) : '', hasHit ? r.channel : '', hasHit ? r.outvendor : ''];
      lines.push((withId ? [r.newId].concat(cols) : cols).join('\t'));
    });
    copyText(lines.join('\n'), withId ? '已复制含 ID 的五列（是否通过 / 金额 / 渠道 / outvendor，' + results.length + ' 条）' : '已复制回填四列（是否通过 / 金额 / 渠道 / outvendor，' + results.length + ' 条）');
  }

  function exportExcel() {
    var results = getResults();
    if (!results || !results.length) { toast('没有可导出的结果'); return; }
    var sum = Core.summarize(results);
    var mr = monthRange(state.month);
    var typeLabel = state.type === 'sales' ? '销售' : '辅导';
    try {
      var head = ['原表行号', '新用户账号ID', '新用户手机号', '补登成交金额', '是否通过', '金额', '渠道', 'outvendor', '差额（回填-补登）', '匹配状态', '说明'];
      var aoa = [head];
      results.forEach(function (r) {
        var hasHit = r.matchType !== 'none';
        aoa.push([
          r.sheetRow, r.newId, r.phone,
          isNum(r.deal) ? r.deal : (r.dealRaw || ''),
          verdict(r),
          hasHit ? r.amount : '',
          hasHit ? r.channel : '',
          hasHit ? r.outvendor : '',
          r.diff === null ? '' : r.diff,
          r.status,
          r.note || ''
        ]);
      });
      var ws = XLSX.utils.aoa_to_sheet(aoa);
      ws['!cols'] = [{ wch: 8 }, { wch: 38 }, { wch: 14 }, { wch: 13 }, { wch: 10 }, { wch: 17 }, { wch: 10 }, { wch: 44 }, { wch: 15 }, { wch: 12 }, { wch: 50 }];

      var detailHead = ['用户ID', '净GMV【市场】', '一级渠道', 'outvendor'];
      var detail = [detailHead].concat(state.youshu.keepRows.map(function (r) { return [r.userId, r.gmv, r.channel, r.outvendor]; }));
      var wsDetail = XLSX.utils.aoa_to_sheet(detail);
      wsDetail['!cols'] = [{ wch: 40 }, { wch: 15 }, { wch: 11 }, { wch: 48 }];

      var zero = [detailHead].concat(state.youshu.zeroRows.map(function (r) { return [r.userId, r.gmv, r.channel, r.outvendor]; }));
      var wsZero = XLSX.utils.aoa_to_sheet(zero);
      wsZero['!cols'] = [{ wch: 40 }, { wch: 15 }, { wch: 11 }, { wch: 48 }];

      var meta = [
        ['项目', '值'],
        ['审核月份', mr.label],
        ['补登类型', typeLabel],
        ['补登表来源', state.auditFileName || '粘贴内容'],
        ['有数导出来源', state.youshuFileName || '粘贴内容'],
        ['待审核条数', sum.total],
        ['一致', sum.ok],
        ['金额不一致', sum.diff],
        ['未匹配', sum.none],
        ['多行待确认', sum.multi],
        ['补登金额为空', sum.missing],
        ['回填金额合计（含多行默认首行）', sum.totalAmount],
        ['生成时间', new Date().toLocaleString('zh-CN', { hour12: false })],
        ['口径', '回填金额=净GMV【市场】；渠道=一级渠道；outvendor=outvendor；已剔除净GMV=0的记录；匹配逻辑同XLOOKUP（多行命中默认取首行并标注待确认）。']
      ];
      var wsMeta = XLSX.utils.aoa_to_sheet(meta);
      wsMeta['!cols'] = [{ wch: 28 }, { wch: 100 }];

      var wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, '审核结果');
      XLSX.utils.book_append_sheet(wb, wsDetail, '有数明细(已剔0)');
      XLSX.utils.book_append_sheet(wb, wsZero, '剔除的0元记录');
      XLSX.utils.book_append_sheet(wb, wsMeta, '汇总与口径');

      var buf = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
      var blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      var now = new Date();
      var stamp = now.getFullYear() + pad2(now.getMonth() + 1) + pad2(now.getDate()) + '-' + pad2(now.getHours()) + pad2(now.getMinutes());
      var filename = '业绩补登回填_' + typeLabel + '_' + state.month + '_' + stamp + '.xlsx';
      var url = URL.createObjectURL(blob);
      var a = document.createElement('a');
      a.href = url; a.download = filename; a.style.display = 'none';
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
      toast('已导出 ' + filename);
    } catch (err) {
      console.error(err);
      toast('导出失败：' + (err && err.message ? err.message : '未知错误'));
    }
  }

  /* ───────────── 顶部控件 ───────────── */

  function setType(type) {
    if (type !== 'sales' && type !== 'tutor') return;
    state.type = type;
    savePrefs();
    syncTypeUI();
    renderStep3();
    toast(type === 'sales' ? '已切换到：销售业绩补登表' : '已切换到：规划师-转介绍业绩补登表');
  }

  function syncTypeUI() {
    $$('.seg__btn[data-action="set-type"]').forEach(function (b) {
      var on = b.dataset.type === state.type;
      b.classList.toggle('is-active', on);
      b.setAttribute('aria-pressed', on ? 'true' : 'false');
    });
    var tutor = state.type === 'tutor';
    $('#auditCardHint').textContent = tutor ? '规划师-转介绍业绩补登表' : '销售业绩补登表';
    $('#btnOpenSheet').href = tutor ? LINKS.tutor : LINKS.sales;
    $$('.dl-row[data-deadline]').forEach(function (r) {
      r.classList.toggle('is-current', r.dataset.deadline === state.type);
    });
  }

  function syncPeriodUI() {
    var r = monthRange(state.month);
    $('#opPeriod').textContent = r.start + ' ~ ' + r.end;
    $('#auditMonth').value = state.month;
  }

  /* ───────────── 事件 ───────────── */

  document.addEventListener('click', function (e) {
    var dz = e.target.closest && e.target.closest('.dropzone');
    if (dz && !(e.target.closest && e.target.closest('[data-action]'))) {
      e.preventDefault();
      var inp = dz.dataset.drop === 'audit' ? $('#fileAudit') : $('#fileYoushu');
      inp.value = '';
      inp.click();
      return;
    }
    var el = e.target.closest && e.target.closest('[data-action]');
    if (!el) return;
    var act = el.dataset.action;
    switch (act) {
      case 'goto': goStep(el.dataset.step); break;
      case 'set-type': setType(el.dataset.type); break;
      case 'paste-audit': openPaste('audit'); break;
      case 'paste-youshu': openPaste('youshu'); break;
      case 'demo': loadDemo(); break;
      case 'id-format': state.idFormat = el.dataset.format; renderIdPanel(); break;
      case 'copy-ids': copyIds(); break;
      case 'filter': state.filter = el.dataset.filter; refreshStep3(); break;
      case 'expand': {
        var row = Number(el.dataset.row);
        if (state.expanded.has(row)) state.expanded.delete(row); else state.expanded.add(row);
        renderStep3();
        break;
      }
      case 'reset-choice': delete state.rowChoices[Number(el.dataset.row)]; refreshStep3(); break;
      case 'copy-backfill': copyBackfill(false); break;
      case 'copy-backfill-id': copyBackfill(true); break;
      case 'export': exportExcel(); break;
      case 'modal-close': closeModal(); break;
      case 'modal-confirm': confirmPaste(); break;
    }
  });

  document.addEventListener('change', function (e) {
    var el = e.target.closest && e.target.closest('[data-action]');
    if (!el) return;
    var act = el.dataset.action;
    if (act === 'toggle-row') {
      var row = Number(el.dataset.row);
      if (el.checked) state.selected.add(row); else state.selected.delete(row);
      renderAll();
      refocus('.row-check[data-row="' + row + '"]');
    } else if (act === 'toggle-all-rows') {
      var rows = state.audit ? state.audit.rows.filter(function (r) { return r.selectedDefault; }) : [];
      rows.forEach(function (r) { if (el.checked) state.selected.add(r.sheetRow); else state.selected.delete(r.sheetRow); });
      renderAll();
      refocus('[data-action="toggle-all-rows"]');
    } else if (act === 'toggle-show-all') {
      state.showAllAudit = el.checked;
      renderAuditCard();
      refocus('[data-action="toggle-show-all"]');
    } else if (act === 'toggle-show-zero') {
      state.showZero = el.checked;
      renderYoushuCard();
      refocus('[data-action="toggle-show-zero"]');
    } else if (act === 'pick') {
      var prow = Number(el.dataset.row);
      var val = el.value;
      state.rowChoices[prow] = val === 'sum' ? 'sum' : Number(val);
      refreshStep3();
      refocus('input[data-action="pick"][data-row="' + prow + '"][value="' + val + '"]');
    }
  });

  document.addEventListener('keydown', function (e) {
    if (e.key === 'Escape' && !$('#modal').hidden) { closeModal(); return; }
    if ((e.key === 'Enter' || e.key === ' ') && e.target.classList && e.target.classList.contains('dropzone')) {
      e.preventDefault();
      e.target.click();
    }
  });

  document.addEventListener('dragover', function (e) {
    e.preventDefault();
    var dz = e.target.closest && e.target.closest('.dropzone');
    if (dz) dz.classList.add('is-over');
  });
  document.addEventListener('dragleave', function (e) {
    var dz = e.target.closest && e.target.closest('.dropzone');
    if (dz && !(e.relatedTarget && dz.contains(e.relatedTarget))) dz.classList.remove('is-over');
  });
  document.addEventListener('drop', function (e) {
    e.preventDefault();
    $$('.dropzone.is-over').forEach(function (x) { x.classList.remove('is-over'); });
    var dz = e.target.closest && e.target.closest('.dropzone');
    if (!dz) return;
    var files = e.dataTransfer && e.dataTransfer.files;
    if (files && files.length) handleFile(dz.dataset.drop, files[0]);
  });

  /* ───────────── 启动 ───────────── */

  function init() {
    var prefs = loadPrefs();
    var now = new Date();
    var curMonth = now.getFullYear() + '-' + pad2(now.getMonth() + 1);
    state.month = /^\d{4}-\d{2}$/.test(prefs.month || '') ? prefs.month : curMonth;
    state.type = prefs.type === 'tutor' ? 'tutor' : 'sales';

    $('#auditMonth').addEventListener('change', function () {
      if (!/^\d{4}-\d{2}$/.test(this.value)) return;
      state.month = this.value;
      savePrefs();
      syncPeriodUI();
      renderStep3();
    });
    $('#fileAudit').addEventListener('change', function (e) {
      var f = e.target.files && e.target.files[0];
      if (f) handleFile('audit', f);
    });
    $('#fileYoushu').addEventListener('change', function (e) {
      var f = e.target.files && e.target.files[0];
      if (f) handleFile('youshu', f);
    });

    syncTypeUI();
    syncPeriodUI();
    renderAll();
    goStep(1);
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
