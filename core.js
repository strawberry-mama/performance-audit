/*
 * 业绩补登审核台 · 核心解析 / 匹配逻辑
 * 纯函数，不依赖 DOM，可在浏览器与 Node 中直接复用。
 *
 * 流程口径（对应《三、业绩补登审核》）：
 *   补登表（新用户账号ID / 新用户手机号 / 成交金额）
 *     → 有数「层级营收」导出（用户ID / 净GMV【市场】 / 一级渠道 / outvendor）
 *     → 剔除净GMV=0 的行
 *     → 以 新用户账号ID 匹配 用户ID（等价 XLOOKUP 首行命中）
 *     → 回填 金额 / 渠道 / outvendor
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.AuditCore = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var NOTE_RE = /审核完毕|填写说明|以上.{0,24}截止/;
  var TOTAL_RE = /^(总计|合计|小计|汇总|总合计)$/;
  var EMPTY_AUDIT_RE = /^(待审|待审核|未审|未审核|未处理|-|—|–|\/)?$/;

  /* ---------- 基础工具 ---------- */

  function cleanCell(v) {
    if (v === null || v === undefined) return '';
    return String(v)
      .replace(/[\u200B-\u200D\uFEFF]/g, '')
      .replace(/\u00A0/g, ' ')
      .trim();
  }

  // 表头归一：去空白、转小写、统一括号
  function hkey(v) {
    return cleanCell(v)
      .replace(/\s+/g, '')
      .replace(/[（(]/g, '(')
      .replace(/[）)]/g, ')')
      .toLowerCase();
  }

  function normKey(v) {
    return cleanCell(v).toLowerCase();
  }

  function round2(n) {
    return Math.round((n + Number.EPSILON) * 100) / 100;
  }

  // 金额解析：支持数字、千分位、¥、括号负数、"5.33万"、"1.2亿"
  function parseAmount(v) {
    if (typeof v === 'number') return isFinite(v) ? v : NaN;
    var s = cleanCell(v);
    if (!s) return NaN;
    if (/^[-–—]+$/.test(s) || /^(null|n\/a|na|无|none)$/i.test(s)) return NaN;
    var neg = false;
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    s = s.replace(/[¥￥,，\s]/g, '').replace(/元$/, '');
    var mult = 1;
    if (/万$/.test(s)) { mult = 10000; s = s.slice(0, -1); }
    else if (/亿$/.test(s)) { mult = 1e8; s = s.slice(0, -1); }
    if (!/^[-+]?(\d+\.?\d*|\.\d+)$/.test(s)) return NaN;
    var n = parseFloat(s) * mult * (neg ? -1 : 1);
    return round2(n);
  }

  // 剪贴板 TSV / CSV 文本 → 二维数组（支持带引号单元格、单元格内换行）
  function splitDelimited(text) {
    if (!text) return [];
    text = String(text).replace(/^\uFEFF/, '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
    if (!text.trim()) return [];
    var firstLine = text.split('\n', 1)[0] || '';
    var tabs = (firstLine.match(/\t/g) || []).length;
    var commas = (firstLine.match(/,/g) || []).length;
    var delim = tabs > 0 && tabs >= commas ? '\t' : ',';
    var rows = [], row = [], cell = '', inQ = false;
    for (var i = 0; i < text.length; i++) {
      var ch = text[i];
      if (inQ) {
        if (ch === '"') {
          if (text[i + 1] === '"') { cell += '"'; i++; }
          else inQ = false;
        } else cell += ch;
      } else if (ch === '"' && cell === '') {
        inQ = true;
      } else if (ch === delim) {
        row.push(cell); cell = '';
      } else if (ch === '\n') {
        row.push(cell); rows.push(row); row = []; cell = '';
      } else {
        cell += ch;
      }
    }
    if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
    return rows.filter(function (r) {
      return r.some(function (c) { return cleanCell(c) !== ''; });
    });
  }

  /* ---------- 补登表解析 ---------- */

  function isNewIdHeader(h) {
    return h === '新用户账号id' || h === '新用户id' || h === '新用户账号' || h.includes('新用户账号id');
  }

  var ID_HEADER_WORDS = /^(新用户账号id|新用户id|用户id|用户账号id|id|用户|手机号|新用户手机号|成交金额|金额|序号)$/i;

  // 像不像一个新用户账号 ID（邮箱 / 带连接符的账号 / 字母数字混合串）
  function looksLikeId(s) {
    s = cleanCell(s);
    if (!s || s.length < 4 || s.length > 120) return false;
    if (/[\u4e00-\u9fff]/.test(s)) return false;
    if (ID_HEADER_WORDS.test(s)) return false;
    if (/^[-+¥￥]/.test(s)) return false;
    if (s.indexOf('@') >= 0) return true;
    if (/^[A-Za-z0-9._-]+$/.test(s) && /[A-Za-z]/.test(s) && /[._-]/.test(s)) return true;
    if (/^[A-Za-z0-9._-]{6,}$/.test(s) && /[A-Za-z]/.test(s) && /\d/.test(s)) return true;
    return false;
  }

  // 纯 ID 清单：不带表头，直接粘贴新用户账号ID（每行一个 / 逗号 / 空格分隔均可）
  function parseAuditIdList(rows) {
    var ids = [], seen = new Set(), numeric = [];
    (rows || []).forEach(function (r) {
      (r || []).forEach(function (c) {
        var parts = String(c === null || c === undefined ? '' : c).split(/[\s,，;；]+/);
        parts.forEach(function (p) {
          p = cleanCell(p);
          if (!p) return;
          if (looksLikeId(p)) {
            if (!seen.has(p)) { seen.add(p); ids.push(p); }
          } else if (/^\d{5,}$/.test(p)) {
            numeric.push(p);
          }
        });
      });
    });
    if (!ids.length && numeric.length) {
      numeric.forEach(function (p) { if (!seen.has(p)) { seen.add(p); ids.push(p); } });
    }
    if (!ids.length) return null;
    var out = ids.map(function (id, i) {
      return {
        sheetRow: i + 1,
        newId: id,
        phone: '',
        dealRaw: '',
        deal: NaN,
        audit: '',
        alreadyAudited: false,
        selectedDefault: true
      };
    });
    return {
      ok: true,
      idListMode: true,
      headerRow: -1,
      headerRowNumber: 0,
      columns: { newId: 0, phone: -1, dealAmount: -1, audit: -1 },
      columnLetters: { newId: '', phone: '', dealAmount: '', audit: '' },
      cutoffRow: -1,
      cutoffRowNumber: -1,
      cutoffText: '',
      rows: out,
      pendingCount: out.length,
      defaultSelectedRows: out.map(function (x) { return x.sheetRow; }),
      maxSheetRow: out.length
    };
  }

  function parseAuditRows(rows) {
    rows = rows || [];
    var headerRow = -1;
    for (var i = 0; i < Math.min(rows.length, 30); i++) {
      if ((rows[i] || []).some(function (c) { return isNewIdHeader(hkey(c)); })) { headerRow = i; break; }
    }
    if (headerRow < 0) {
      var idList = parseAuditIdList(rows);
      if (idList) return idList;
      return { ok: false, error: '没有找到表头，也没有识别到新用户 ID。可以直接粘贴新用户账号ID（每行一个，或用逗号 / 空格分隔）；如果要整表导入，表头需要包含「新用户账号ID」。' };
    }

    var header = rows[headerRow] || [];
    var cols = { newId: -1, phone: -1, dealAmount: -1, audit: -1 };
    var j, h;
    for (j = 0; j < header.length; j++) {
      h = hkey(header[j]);
      if (!h) continue;
      if (cols.newId < 0 && (h === '新用户账号id' || h === '新用户id' || h === '新用户账号')) cols.newId = j;
      if (cols.phone < 0 && (h.includes('新用户手机号') || h === '新用户手机')) cols.phone = j;
      if (cols.dealAmount < 0 && h.includes('成交金额')) cols.dealAmount = j;
    }
    if (cols.newId < 0) cols.newId = header.findIndex(function (c) { return isNewIdHeader(hkey(c)); });
    for (j = 0; j < header.length; j++) {
      h = hkey(header[j]);
      if (!h) continue;
      if (cols.audit < 0 && /^审核(结果|备注|说明|意见|状态)$/.test(h)) { cols.audit = j; break; }
    }
    if (cols.audit < 0) {
      for (j = 0; j < header.length; j++) {
        h = hkey(header[j]);
        if (/^审核/.test(h) && !/^审核(人|时间|日期|状态时间)$/.test(h)) { cols.audit = j; break; }
      }
    }
    if (cols.dealAmount < 0) cols.dealAmount = header.findIndex(function (c) { return hkey(c).includes('成交金额'); });
    if (cols.phone < 0) cols.phone = header.findIndex(function (c) { return hkey(c).includes('新用户手机'); });

    // 找「上次审核截止」红字行：整行说明文字，且新用户账号ID列为空
    var cutoffRow = -1, cutoffText = '';
    for (i = headerRow + 1; i < rows.length; i++) {
      var r0 = rows[i] || [];
      var idHere = cols.newId >= 0 ? cleanCell(r0[cols.newId]) : '';
      var joined = r0.map(cleanCell).filter(Boolean).join(' ');
      if (!idHere && (joined.includes('审核完毕') || /以上.{0,24}截止/.test(joined))) {
        cutoffRow = i; cutoffText = joined;
      }
    }

    var out = [];
    for (i = headerRow + 1; i < rows.length; i++) {
      var r = rows[i] || [];
      var newId = cleanCell(r[cols.newId]);
      if (!newId) continue;
      if (TOTAL_RE.test(newId) || newId.indexOf('总计') >= 0) continue;
      if (NOTE_RE.test(newId) || newId.charAt(0) === '《') continue;
      if (newId.length < 4 || isNewIdHeader(hkey(newId))) continue;

      var phone = cols.phone >= 0 ? cleanCell(r[cols.phone]) : '';
      if (/^\d+\.0$/.test(phone)) phone = phone.replace(/\.0$/, '');
      var dealRaw = cols.dealAmount >= 0 ? cleanCell(r[cols.dealAmount]) : '';
      var audit = cols.audit >= 0 ? cleanCell(r[cols.audit]) : '';
      var alreadyAudited = !EMPTY_AUDIT_RE.test(audit);
      var selectedDefault = cutoffRow >= 0 ? i > cutoffRow : !alreadyAudited;

      out.push({
        sheetRow: i + 1,          // Excel 行号（1 起）
        newId: newId,
        phone: phone,
        dealRaw: dealRaw,
        deal: parseAmount(dealRaw),
        audit: audit,
        alreadyAudited: alreadyAudited,
        selectedDefault: selectedDefault
      });
    }

    return {
      ok: true,
      headerRow: headerRow,
      headerRowNumber: headerRow + 1,
      columns: cols,
      columnLetters: {
        newId: colLetter(cols.newId),
        phone: colLetter(cols.phone),
        dealAmount: colLetter(cols.dealAmount),
        audit: colLetter(cols.audit)
      },
      cutoffRow: cutoffRow,
      cutoffRowNumber: cutoffRow >= 0 ? cutoffRow + 1 : -1,
      cutoffText: cutoffText,
      rows: out,
      pendingCount: out.filter(function (x) { return x.selectedDefault; }).length,
      defaultSelectedRows: out.filter(function (x) { return x.selectedDefault; }).map(function (x) { return x.sheetRow; }),
      maxSheetRow: rows.length
    };
  }

  function colLetter(idx) {
    if (idx < 0) return '';
    var s = '';
    idx = idx + 1;
    while (idx > 0) {
      var m = (idx - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      idx = Math.floor((idx - 1) / 26);
    }
    return s;
  }

  /* ---------- 有数导出解析 ---------- */

  function parseYouShuRows(rows) {
    rows = rows || [];
    var headerRow = -1;
    for (var i = 0; i < Math.min(rows.length, 30); i++) {
      var hs = (rows[i] || []).map(hkey);
      if (hs.some(function (x) { return x.indexOf('用户id') >= 0; }) && hs.some(function (x) { return x.indexOf('净gmv') >= 0; })) {
        headerRow = i; break;
      }
    }
    if (headerRow < 0) {
      return { ok: false, error: '没有找到「用户ID」和「净GMV【市场】」列。请确认这是从有数「层级营收」导出的 Excel，并且自定义指标勾选了：用户ID、净GMV【市场】、一级渠道、outvendor。' };
    }

    var header = rows[headerRow] || [];
    var cols = { userId: -1, gmv: -1, channel: -1, outvendor: -1 };
    var j, h;
    for (j = 0; j < header.length; j++) {
      h = hkey(header[j]);
      if (!h) continue;
      if (cols.userId < 0 && (h === '用户id' || h.indexOf('用户id') >= 0)) cols.userId = j;
      if (cols.gmv < 0 && h.indexOf('净gmv') >= 0) cols.gmv = j;
      if (cols.channel < 0 && h.indexOf('一级渠道') >= 0) cols.channel = j;
      if (cols.outvendor < 0 && h.indexOf('outvendor') >= 0) cols.outvendor = j;
    }
    if (cols.userId < 0 || cols.gmv < 0) {
      return { ok: false, error: '表头识别失败：缺少「用户ID」或「净GMV【市场】」列。' };
    }

    var data = [], zeroRows = [], invalidRows = [];
    for (i = headerRow + 1; i < rows.length; i++) {
      var r = rows[i] || [];
      var userId = cleanCell(r[cols.userId]);
      if (!userId) continue;
      if (TOTAL_RE.test(userId) || userId.indexOf('总计') >= 0 || userId.indexOf('合计') >= 0) continue;

      var gmvRaw = r[cols.gmv];
      var gmv = parseAmount(gmvRaw);
      var rec = {
        sheetRow: i + 1,
        userId: userId,
        gmv: gmv,
        gmvRaw: cleanCell(gmvRaw),
        channel: cols.channel >= 0 ? cleanCell(r[cols.channel]) : '',
        outvendor: cols.outvendor >= 0 ? cleanCell(r[cols.outvendor]) : ''
      };
      if (!isFinite(gmv)) { invalidRows.push(rec); continue; }
      if (gmv === 0) zeroRows.push(rec);
      else data.push(rec);
    }

    var scanned = rows.length - headerRow - 1;
    var counts = {};
    data.forEach(function (r) { var k = normKey(r.userId); counts[k] = (counts[k] || 0) + 1; });
    var multiUsers = Object.keys(counts).filter(function (k) { return counts[k] > 1; });
    var keepUsers = Object.keys(counts);

    return {
      ok: true,
      headerRow: headerRow,
      headerRowNumber: headerRow + 1,
      columns: cols,
      rows: data.concat(zeroRows).concat(invalidRows),
      keepRows: data,
      zeroRows: zeroRows,
      invalidRows: invalidRows,
      scannedCount: scanned,
      skippedCount: Math.max(0, scanned - data.length - zeroRows.length - invalidRows.length),
      keepUserCount: keepUsers.length,
      multiUsers: multiUsers,
      headerNames: {
        userId: cols.userId >= 0 ? cleanCell(header[cols.userId]) : '',
        gmv: cols.gmv >= 0 ? cleanCell(header[cols.gmv]) : '',
        channel: cols.channel >= 0 ? cleanCell(header[cols.channel]) : '',
        outvendor: cols.outvendor >= 0 ? cleanCell(header[cols.outvendor]) : ''
      }
    };
  }

  /* ---------- 匹配 ---------- */

  function buildYouShuIndex(ys) {
    var keep = new Map(), zero = new Map();
    function push(map, k, v) {
      if (!map.has(k)) map.set(k, []);
      map.get(k).push(v);
    }
    (ys.keepRows || []).forEach(function (r) { push(keep, normKey(r.userId), r); });
    (ys.zeroRows || []).forEach(function (r) { push(zero, normKey(r.userId), r); });
    return { keep: keep, zero: zero };
  }

  /**
   * @param auditParsed   parseAuditRows 的结果
   * @param ysParsed      parseYouShuRows 的结果
   * @param selectedRows  Set/Array，本次要回填的原表行号（sheetRow）
   * @param choices       { [sheetRow]: 'sum' | number } 多行命中时的人工选择
   */
  function matchRows(auditParsed, ysParsed, selectedRows, choices) {
    var selected = selectedRows instanceof Set ? selectedRows : new Set(selectedRows || []);
    choices = choices || {};
    var idx = buildYouShuIndex(ysParsed);
    var results = [];

    (auditParsed.rows || []).forEach(function (row) {
      if (!selected.has(row.sheetRow)) return;

      var key = normKey(row.newId);
      var hits = idx.keep.get(key) || [];
      var zeros = idx.zero.get(key) || [];
      var res = {
        sheetRow: row.sheetRow,
        newId: row.newId,
        phone: row.phone,
        dealRaw: row.dealRaw,
        deal: row.deal,
        audit: row.audit,
        hits: hits,
        zeroCount: zeros.length,
        matchType: 'none',
        resolved: false,
        chosenIndex: null,
        merged: false,
        amount: null,
        channel: '',
        outvendor: '',
        diff: null,
        equal: false,
        code: 'none',
        status: '未匹配',
        note: ''
      };

      if (!hits.length) {
        res.code = 'none';
        res.status = '未匹配';
        res.note = zeros.length
          ? '有数中仅有 ' + zeros.length + ' 条 0 元记录，已按规则剔除，需人工核实'
          : '有数结果中没有这个用户ID';
        results.push(res);
        return;
      }

      res.matchType = hits.length > 1 ? 'multi' : 'single';
      var chosen = hits[0];
      var c = choices[row.sheetRow];
      var resolved = hits.length === 1;
      var merged = false;

      if (hits.length > 1) {
        if (c === 'sum') {
          var sum = hits.reduce(function (a, b) { return a + b.gmv; }, 0);
          res.amount = round2(sum);
          res.channel = hits[0].channel;
          res.outvendor = hits[0].outvendor;
          res.resolved = true;
          res.merged = true;
          res.chosenIndex = 'sum';
          resolved = true;
          merged = true;
        } else if (typeof c === 'number' && c >= 0 && c < hits.length) {
          chosen = hits[c];
          res.resolved = true;
          res.chosenIndex = c;
          resolved = true;
        } else {
          res.chosenIndex = 0; // 默认首行，同 XLOOKUP，但标记待确认
        }
      }

      if (!merged) {
        res.amount = chosen.gmv;
        res.channel = chosen.channel;
        res.outvendor = chosen.outvendor;
        if (hits.length === 1) res.resolved = true;
      }

      var dealOK = isFinite(row.deal);
      res.equal = dealOK && Math.abs(res.amount - row.deal) < 0.005;
      res.diff = dealOK ? round2(res.amount - row.deal) : null;

      if (hits.length > 1 && !resolved) {
        res.code = 'multi';
        res.status = '多行待确认';
        res.note = '命中 ' + hits.length + ' 行，暂按首行取值';
      } else if (!dealOK) {
        res.code = 'missing';
        res.status = '补登金额为空';
        res.note = '补登表未填成交金额，仅有数净GMV ' + fmtNum(res.amount);
      } else if (res.equal) {
        res.code = 'ok';
        res.status = '一致';
        res.note = merged ? '已合并 ' + hits.length + ' 行，金额取合计，渠道 / outvendor 取首行' : '';
      } else {
        res.code = 'diff';
        res.status = '金额不一致';
        res.note = merged
          ? '已合并 ' + hits.length + ' 行，合计 ' + fmtNum(res.amount) + '，与补登金额相差 ' + fmtNum(res.diff)
          : '净GMV 与补登成交金额相差 ' + fmtNum(res.diff);
      }
      results.push(res);
    });

    return results;
  }

  function fmtNum(n) {
    if (n === null || n === undefined || !isFinite(n)) return '—';
    var abs = Math.abs(n);
    var s = abs % 1 === 0 ? String(abs) : abs.toFixed(2);
    s = s.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
    return (n < 0 ? '-' : '') + s;
  }

  function summarize(results) {
    var s = { total: results.length, ok: 0, diff: 0, none: 0, multi: 0, missing: 0, totalAmount: 0, diffAmount: 0 };
    var seen = new Map();
    results.forEach(function (r) {
      s[r.code] = (s[r.code] || 0) + 1;
      if (isFinite(r.amount)) s.totalAmount += r.amount;
      if (r.code === 'diff' && isFinite(r.diff)) s.diffAmount += r.diff;
      var k = normKey(r.newId);
      seen.set(k, (seen.get(k) || 0) + 1);
    });
    s.totalAmount = round2(s.totalAmount);
    s.diffAmount = round2(s.diffAmount);
    s.duplicateIds = [];
    seen.forEach(function (v, k) { if (v > 1) s.duplicateIds.push(k); });
    s.abnormal = s.diff + s.none + s.multi + s.missing;
    return s;
  }

  return {
    cleanCell: cleanCell,
    hkey: hkey,
    normKey: normKey,
    parseAmount: parseAmount,
    splitDelimited: splitDelimited,
    parseAuditRows: parseAuditRows,
    parseAuditIdList: parseAuditIdList,
    looksLikeId: looksLikeId,
    parseYouShuRows: parseYouShuRows,
    buildYouShuIndex: buildYouShuIndex,
    matchRows: matchRows,
    summarize: summarize,
    fmtNum: fmtNum,
    colLetter: colLetter,
    round2: round2
  };
});
