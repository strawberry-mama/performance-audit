/* 生成示例数据（结构与《业绩审核.docx》截图一致，便于演示与自测） */
const fs = require('fs');
const path = require('path');
const XLSX = require(path.join(__dirname, '..', 'vendor', 'xlsx.full.min.js'));
const writeXlsx = (wb, file) => fs.writeFileSync(file, XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }));

const OUT = path.join(__dirname, '..', 'samples');

/* ---------- 补登表示例 ---------- */
const auditHeader = [
  '序号', '提交日期', '销售姓名', '工号', '老用户账号ID', '老用户手机号',
  '报备原因', '新用户账号ID', '新用户手机号', '成交金额', '成交时间',
  '审核结果', '审核备注', '金额', '渠道', 'outvendor'
];
const auditRows = [
  ['销售业绩补登表（示例数据，非真实用户）'],
  ['填写说明：特殊情况报备后，将新用户账号、手机号、成交金额填在下方；审核结果与回填列由审核人处理。'],
  ['转介绍质检规则访问密码：ctwvdc'],
  auditHeader,
  // 上一轮已审核（红字截止行之上）
  [1, '2026-12-10', '张一', 'A001', 'urs-old.1@163.com', '13900000001', '老生家长转介绍', 'urs-phoneyd.oldcase001@163.com', '13811110001', 3000, '2026-12-08', '通过', '已审核', 3000, '转介绍', 'grow_xcg_zhuangjs_xiaoshou_gaozhong_zt'],
  [2, '2026-12-11', '李二', 'A002', 'urs-old.2@163.com', '13900000002', '同班同学转介绍', 'urs-phoneyd.oldcase002@163.com', '13811110002', 4500, '2026-12-09', '驳回', '无报备截图', 0, '未知', 'null'],
  ['《销售业绩补登表》以上截止12月17日15:00点审核完毕。如有完善信息及证明补充的在原业绩所在行补充，无需新增一遍。'],
  // 本轮待审（红字截止行之下）
  [3, '2026-12-18', '王三', 'A003', 'urs-old.3@163.com', '13900000003', '老生和新生是吉林朋友', 'urs-phoneyd.b55d8105255448769@163.com', '18779871773', 4700, '2026-12-15', '', '', '', '', ''],
  [4, '2026-12-18', '王三', 'A003', 'urs-old.4@163.com', '13900000004', '老生和新生是同学', 'urs-phoneyd.14ac4a9c0b0241ed9@163.com', '15013321015', 15200, '2026-12-15', '', '', '', '', ''],
  [5, '2026-12-18', '赵四', 'A004', 'urs-old.5@163.com', '13900000005', '系统没有绑定上', 'urs-phoneyd.db5c02c7ce4b47bcb@163.com', '13661617101', 4500, '2026-12-16', '', '', '', '', ''],
  [6, '2026-12-19', '赵四', 'A004', 'urs-old.6@163.com', '13900000006', '两个孩子同一个账号报名', 'urs-phoneyd.860786b0f7cf4cdd8@163.com', '15196469415', 7200, '2026-12-16', '', '', '', '', ''],
  [7, '2026-12-19', '孙五', 'A005', 'urs-old.7@163.com', '13900000007', '家长之间转介绍', 'urs-phoneyd.3241dd4f3f5645e8a@163.com', '13930240869', 6100, '2026-12-16', '', '', '', '', ''],
  [8, '2026-12-19', '孙五', 'A005', 'urs-old.8@163.com', '13900000008', '新老用户收货地址一致', 'urs-phoneyd.ae814ab93d1c44a38@163.com', '15380069307', 15600, '2026-12-17', '', '', '', '', ''],
  [9, '2026-12-20', '周六', 'A006', 'urs-old.9@163.com', '13900000009', '同一家庭两笔订单', 'urs-phoneyd.7c3f9a2b41d0e5f6@163.com', '13800001111', 5000, '2026-12-18', '', '', '', '', ''],
  [10, '2026-12-20', '周六', 'A006', 'urs-old.10@163.com', '13900000010', '有数只有 0 元记录', 'urs-phoneyd.0a1b2c3d4e5f6789@163.com', '13900002222', 5000, '2026-12-18', '', '', '', '', ''],
  [11, '2026-12-20', '吴七', 'A007', 'urs-old.11@163.com', '13900000011', '金额有差额', 'urs-phoneyd.9f8e7d6c5b4a3210@163.com', '13700003333', 9800, '2026-12-19', '', '', '', '', '']
];
const wsAudit = XLSX.utils.aoa_to_sheet(auditRows);
wsAudit['!cols'] = auditHeader.map((h, i) => ({ wch: [6, 12, 10, 8, 30, 14, 26, 34, 14, 10, 18, 10, 22, 10, 10, 38][i] || 12 }));
const wbAudit = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wbAudit, wsAudit, '销售业绩补登表');
writeXlsx(wbAudit, path.join(OUT, '销售业绩补登表_示例.xlsx'));

/* ---------- 有数导出示例 ---------- */
const yshHeader = ['用户ID', '净GMV【市场】', '一级渠道', 'outvendor'];
const yshRows = [
  yshHeader,
  ['总计', 67100, '', ''],
  ['urs-phoneyd.ae814ab93d1c44a38@163.com', 15600, '转介绍', 'grow_xcg_zhuangjs_xiaoshou_gaozhong_zt'],
  ['urs-phoneyd.14ac4a9c0b0241ed9@163.com', 15200, '转介绍', 'grow_xcg_zhuangjs_xiaoshou_gaozhong_zt'],
  ['urs-phoneyd.860786b0f7cf4cdd8@163.com', 7200, '转介绍', 'grow_xcg_zhuangjs_xiaoshou_gaozhong_zt'],
  ['urs-phoneyd.3241dd4f3f5645e8a@163.com', 6100, 'APP端', 'app_lingshi_login_xyh_gs_gsdlyn_xsxx_231115'],
  ['urs-phoneyd.b55d8105255448769@163.com', 4700, '转介绍', 'grow_xcg_zhuangjs_xiaoshou_gaozhong_zt'],
  ['urs-phoneyd.db5c02c7ce4b47bcb@163.com', 4500, '转介绍', 'grow_xcg_zhuangjs_xiaoshou_gaozhong_zt'],
  ['urs-phoneyd.7c3f9a2b41d0e5f6@163.com', 3000, '转介绍', 'grow_xcg_zhuangjs_xiaoshou_gaozhong_zt'],
  ['urs-phoneyd.7c3f9a2b41d0e5f6@163.com', 2000, '转介绍', 'grow_xcg_zhuangjs_xiaoshou_gaozhong_zt'],
  ['urs-phoneyd.9f8e7d6c5b4a3210@163.com', 8800, '转介绍', 'grow_xcg_zhuangjs_xiaoshou_gaozhong_zt'],
  // 以下为净GMV=0 的记录（导出原样保留，审核时剔除）
  ['urs-phoneyd.ae814ab93d1c44a38@163.com', 0, '未知', 'null'],
  ['urs-phoneyd.b55d8105255448769@163.com', 0, '未知', 'null'],
  ['urs-phoneyd.860786b0f7cf4cdd8@163.com', 0, '未知', 'null'],
  ['urs-phoneyd.3241dd4f3f5645e8a@163.com', 0, 'APP端', 'app_lingshi_login_xyh_gs_gsdlyn_xsxx_231115'],
  ['urs-phoneyd.0a1b2c3d4e5f6789@163.com', 0, '未知', 'null'],
  ['urs-phoneyd.db5c02c7ce4b47bcb@163.com', 0, '未知', 'null'],
  ['urs-phoneyd.ae814ab93d1c44a38@163.com', 0, 'APP端', 'app_lingshi_login_xyh_gs_gsdlyn_xsxx_231115'],
  ['urs-phoneyd.860786b0f7cf4cdd8@163.com', 0, 'APP端', 'app_qlantchuang_ata8_wanliu_2024'],
  ['urs-phoneyd.3241dd4f3f5645e8a@163.com', 0, '未知', 'null'],
  ['urs-phoneyd.14ac4a9c0b0241ed9@163.com', 0, '未知', 'null']
];
const wsYsh = XLSX.utils.aoa_to_sheet(yshRows);
wsYsh['!cols'] = [{ wch: 40 }, { wch: 16 }, { wch: 12 }, { wch: 48 }];
const wbYsh = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wbYsh, wsYsh, '层级营收');
writeXlsx(wbYsh, path.join(OUT, '有数_层级营收_示例.xlsx'));

/* ---------- 浏览器内「载入示例」用的同一份数据（file:// 下也能用） ---------- */
const sampleJs = '/* 自动生成：scripts/gen_samples.js · 仅用于「载入示例」演示，非真实用户数据 */\n'
  + 'window.SAMPLE_DATA = ' + JSON.stringify({ auditRows: auditRows, youshuRows: yshRows }) + ';\n';
fs.writeFileSync(path.join(__dirname, '..', 'sample-data.js'), sampleJs, 'utf8');

console.log('samples generated');
