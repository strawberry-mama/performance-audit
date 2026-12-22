/* 用示例文件跑一遍核心逻辑，验证解析与匹配口径 */
const fs = require('fs');
const path = require('path');
const assert = require('assert');
const XLSX = require(path.join(__dirname, '..', 'vendor', 'xlsx.full.min.js'));
const core = require(path.join(__dirname, '..', 'core.js'));

function readSheet(file) {
  const buf = fs.readFileSync(path.join(__dirname, '..', 'samples', file));
  const wb = XLSX.read(buf, { type: 'buffer' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });
}

const audit = core.parseAuditRows(readSheet('销售业绩补登表_示例.xlsx'));
assert(audit.ok, audit.error);
console.log('headerRow', audit.headerRowNumber, 'cutoffRow', audit.cutoffRowNumber, 'rows', audit.rows.length, 'pending', audit.pendingCount);
assert.strictEqual(audit.headerRowNumber, 4);
assert.strictEqual(audit.cutoffRowNumber, 7);
assert.strictEqual(audit.rows.length, 11);
assert.strictEqual(audit.pendingCount, 9);
assert.deepStrictEqual(audit.defaultSelectedRows, [8, 9, 10, 11, 12, 13, 14, 15, 16]);
assert.strictEqual(audit.rows[0].alreadyAudited, true);
assert.strictEqual(audit.rows[2].alreadyAudited, false);
assert.strictEqual(audit.rows[2].deal, 4700);

const ys = core.parseYouShuRows(readSheet('有数_层级营收_示例.xlsx'));
assert(ys.ok, ys.error);
console.log('youshu keep', ys.keepRows.length, 'zero', ys.zeroRows.length, 'invalid', ys.invalidRows.length);
assert.strictEqual(ys.keepRows.length, 9);
assert.strictEqual(ys.zeroRows.length, 10);
assert.strictEqual(ys.invalidRows.length, 0);
assert.strictEqual(ys.keepRows[0].gmv, 15600);

let results = core.matchRows(audit, ys, new Set(audit.defaultSelectedRows), {});
let sum = core.summarize(results);
console.log('initial summary', JSON.stringify(sum));
assert.deepStrictEqual([sum.total, sum.ok, sum.diff, sum.none, sum.multi, sum.missing], [9, 6, 1, 1, 1, 0]);
const multi = results.find(r => r.newId.indexOf('7c3f9a2b41d0e5f6') >= 0);
assert.strictEqual(multi.code, 'multi');
assert.strictEqual(multi.amount, 3000);
assert.strictEqual(multi.hits.length, 2);
const none = results.find(r => r.newId.indexOf('0a1b2c3d4e5f6789') >= 0);
assert.strictEqual(none.code, 'none');
assert.strictEqual(none.zeroCount, 1);
const diff = results.find(r => r.newId.indexOf('9f8e7d6c5b4a3210') >= 0);
assert.strictEqual(diff.code, 'diff');
assert.strictEqual(diff.diff, -1000);
const after0 = results.find(r => r.newId.indexOf('860786b0f7cf4cdd8') >= 0);
assert.strictEqual(after0.amount, 7200);
assert.strictEqual(after0.code, 'ok');

// 多行命中：选择合并
const auditRow = multi.sheetRow;
let res2 = core.matchRows(audit, ys, new Set(audit.defaultSelectedRows), { [auditRow]: 'sum' });
let sum2 = core.summarize(res2);
console.log('merged summary', JSON.stringify(sum2));
assert.deepStrictEqual([sum2.ok, sum2.diff, sum2.none, sum2.multi, sum2.totalAmount], [7, 1, 1, 0, 67100]);
// 多行命中：选择第 2 行
res2 = core.matchRows(audit, ys, new Set(audit.defaultSelectedRows), { [auditRow]: 1 });
assert.strictEqual(res2.find(r => r.sheetRow === auditRow).amount, 2000);
assert.strictEqual(res2.find(r => r.sheetRow === auditRow).code, 'diff');

// 金额解析
assert.strictEqual(core.parseAmount('5.33万'), 53300);
assert.strictEqual(core.parseAmount('1,234.50'), 1234.5);
assert.strictEqual(core.parseAmount('¥2,000'), 2000);
assert.strictEqual(core.parseAmount('(300)'), -300);
assert.strictEqual(core.parseAmount('0.00'), 0);
assert(isNaN(core.parseAmount('')));
assert(isNaN(core.parseAmount('null')));

// TSV 粘贴（含表头）
const tsv = [
  '序号\t新用户账号ID\t新用户手机号\t成交金额\t审核结果',
  '1\turs-phoneyd.test0001@163.com\t13800000001\t1000\t通过',
  '2\turs-phoneyd.test0002@163.com\t13800000002\t2000\t'
].join('\n');
const parsedTsv = core.parseAuditRows(core.splitDelimited(tsv));
assert(parsedTsv.ok, parsedTsv.error);
assert.strictEqual(parsedTsv.rows.length, 2);
assert.strictEqual(parsedTsv.pendingCount, 1);
assert.strictEqual(parsedTsv.rows[1].sheetRow, 3);

// 纯 ID 清单粘贴（不带表头）
const idLines = core.parseAuditRows(core.splitDelimited([
  'urs-phoneyd.aaaa1111@163.com',
  'urs-phoneyd.bbbb2222@163.com',
  'urs-phoneyd.aaaa1111@163.com',
  ''
].join('\n')));
assert(idLines.ok, idLines.error);
assert.strictEqual(idLines.idListMode, true);
assert.deepStrictEqual(idLines.rows.map(r => r.newId), ['urs-phoneyd.aaaa1111@163.com', 'urs-phoneyd.bbbb2222@163.com']);
assert.strictEqual(idLines.pendingCount, 2);
assert.deepStrictEqual(idLines.defaultSelectedRows, [1, 2]);

const idComma = core.parseAuditRows(core.splitDelimited('urs-phoneyd.cccc3333@163.com, urs-phoneyd.dddd4444@163.com'));
assert(idComma.ok && idComma.idListMode);
assert.strictEqual(idComma.rows.length, 2);

// 无表头的多列粘贴：只保留像 ID 的列，不把手机号 / 金额当 ID
const noHeaderTable = core.parseAuditRows(core.splitDelimited([
  'urs-phoneyd.eeee5555@163.com\t13800000009\t3000\t转介绍',
  'urs-phoneyd.ffff6666@163.com\t13800000010\t4200\t转介绍'
].join('\n')));
assert(noHeaderTable.ok && noHeaderTable.idListMode);
assert.deepStrictEqual(noHeaderTable.rows.map(r => r.newId), ['urs-phoneyd.eeee5555@163.com', 'urs-phoneyd.ffff6666@163.com']);

console.log('ALL CORE TESTS PASSED');
