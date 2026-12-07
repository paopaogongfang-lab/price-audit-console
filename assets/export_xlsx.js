/* ============================================================
 * Excel 产出：标注版 / 问题明细 / 标准模板
 * 依赖 xlsx.full.min.js、rules.js、engine.js
 * ============================================================ */

var LV_ORDER = { blocker: 0, major: 1, warn: 2, info: 3 };

function lvName(lv) { return LEVEL_META[lv] ? LEVEL_META[lv].name : lv; }

/* 按 sheet#row 归集问题 */
function groupIssuesByRow(issues) {
  var map = {};
  issues.forEach(function (it) {
    if (!it.row) return;
    var k = it.sheet + '#' + it.row;
    if (!map[k]) map[k] = [];
    map[k].push(it);
  });
  Object.keys(map).forEach(function (k) {
    map[k].sort(function (a, b) { return LV_ORDER[a.level] - LV_ORDER[b.level]; });
  });
  return map;
}

function shortAdvice(it) {
  return '[' + it.ruleId + '] ' + it.title + (it.extra ? '（' + it.extra + '）' : '');
}

/* ---------- 1. 标注版 ---------- */
function buildAnnotatedWorkbook(auditResult) {
  var out = XLSX.utils.book_new();

  /* 首页：审核结论 */
  var st = auditResult.stats;
  var vm = VERDICT_META[auditResult.verdict];
  var head = [
    ['物料历史价格统计表 · 自动审核结论'],
    [],
    ['文件名', auditResult.fileName],
    ['审核时间', new Date(auditResult.auditedAt).toLocaleString('zh-CN')],
    ['提交单位', (auditResult.meta && auditResult.meta.division) || ''],
    ['项目名称', (auditResult.meta && auditResult.meta.project) || ''],
    ['提交人', (auditResult.meta && auditResult.meta.submitter) || ''],
    [],
    ['健康分', auditResult.score + ' / 100'],
    ['审核结论', vm.text],
    [],
    ['等级', '数量', '说明'],
    ['阻断项 P0', st.blocker, LEVEL_META.blocker.desc],
    ['严重问题 P1', st.major, LEVEL_META.major.desc],
    ['一般问题 P2', st.warn, LEVEL_META.warn.desc],
    ['优化建议 P3', st.info, LEVEL_META.info.desc],
    [],
    ['有效数据行', auditResult.totalRows],
    ['采购金额（元）', auditResult.totalAmount === null ? '—（无数量列，不适用）' : Math.round(auditResult.totalAmount)],
    ['单价列合计（元）', Math.round(auditResult.priceSum || 0)],
    [],
    ['说明', '本表由系统自动生成。原始数据一字未改，问题以追加列标注，请按"整改建议"手工修正后重新提交。']
  ];
  if (auditResult.skipped.length) {
    head.push([]);
    head.push(['已跳过页签', '原因']);
    auditResult.skipped.forEach(function (s) { head.push([s.name, s.reason]); });
  }
  var ws0 = XLSX.utils.aoa_to_sheet(head);
  ws0['!cols'] = [{ wch: 16 }, { wch: 60 }, { wch: 46 }];
  XLSX.utils.book_append_sheet(out, ws0, '审核结论');

  /* 各原始页签：原样 + 追加标注列 */
  var byRow = groupIssuesByRow(auditResult.issues);
  auditResult.sheets.forEach(function (s) {
    if (s.skipped || !s.matrix) return;
    var matrix = s.matrix;
    var maxCols = 0;
    matrix.forEach(function (row) { if (row.length > maxCols) maxCols = row.length; });

    var outRows = matrix.map(function (row, idx) {
      var copy = row.slice();
      while (copy.length < maxCols) copy.push('');
      return copy;
    });

    // 表头（原表头行）追加 4 列
    var hIdx = s.headerRow;
    var headerAdd = ['问题编号', '问题级别', '问题描述', '整改建议'];
    var baseRow = outRows[hIdx] || [];
    while (baseRow.length < maxCols) baseRow.push('');
    baseRow.push('', '');
    headerAdd.forEach(function (h) { baseRow.push(h); });
    outRows[hIdx] = baseRow;

    // 数据行追加
    for (var i = hIdx + 1; i < outRows.length; i++) {
      var excelRow = i + 1;
      var key = s.name + '#' + excelRow;
      var list = byRow[key] || [];
      var row = outRows[i];
      while (row.length < maxCols) row.push('');
      if (!list.length) { row.push('', '', '', ''); continue; }
      var ids = list.map(function (x) { return x.ruleId; }).join(' ');
      var lv = list[0].level;
      var desc = list.map(function (x) { return '[' + x.ruleId + '] ' + x.title; }).join('；');
      var adv = list.map(function (x) { return x.advice; }).join('；');
      row.push('', '', ids, lvName(lv), desc, adv);
    }

    var ws = XLSX.utils.aoa_to_sheet(outRows);
    // 列宽
    var cols = [];
    for (var c = 0; c < maxCols; c++) cols.push({ wch: c === 0 ? 8 : 18 });
    cols.push({ wch: 3 }, { wch: 3 });
    cols.push({ wch: 14 }, { wch: 10 }, { wch: 42 }, { wch: 56 });
    ws['!cols'] = cols;

    var nm = s.name.replace(/[\\\/\?\*\[\]:]/g, '_').slice(0, 28);
    var used = out.SheetNames.indexOf(nm) >= 0 ? nm + '_标注' : nm;
    XLSX.utils.book_append_sheet(out, ws, used);
  });

  /* 问题明细：一条一行，方便筛选 */
  var det = [['页签', 'Excel行号', '问题编号', '问题级别', '问题类型', '涉及字段', '原值', '整改建议']];
  auditResult.issues.forEach(function (it) {
    det.push([
      it.sheet || '',
      it.row || '',
      it.ruleId,
      lvName(it.level),
      it.title,
      it.field ? (STD_FIELDS.filter(function (f) { return f.key === it.field; })[0] || {}).label || it.field : '—',
      it.row ? String(it.value || '').slice(0, 200) : '',
      it.advice
    ]);
  });
  var wsDet = XLSX.utils.aoa_to_sheet(det);
  wsDet['!cols'] = [{ wch: 16 }, { wch: 10 }, { wch: 9 }, { wch: 10 }, { wch: 24 }, { wch: 12 }, { wch: 34 }, { wch: 62 }];
  XLSX.utils.book_append_sheet(out, wsDet, '问题明细');

  /* 整改指引：按规则聚合 */
  var guide = [['问题编号', '问题级别', '问题类型', '本次条数', '涉及行数占比', '为什么必须改', '怎么改（整改方向）']];
  RULES.forEach(function (r) {
    var cnt = auditResult.stats.byRule[r.id] || 0;
    if (!cnt) return;
    var rowsSet = {};
    auditResult.issues.forEach(function (it) {
      if (it.ruleId === r.id && it.row) rowsSet[it.sheet + '#' + it.row] = 1;
    });
    var rowCnt = Object.keys(rowsSet).length;
    var pct = auditResult.totalRows ? (rowCnt / auditResult.totalRows * 100).toFixed(1) + '%' : '—';
    guide.push([r.id, lvName(r.level), r.title, cnt, r.row ? pct : '整表', r.why, r.fix]);
  });
  var wsG = XLSX.utils.aoa_to_sheet(guide);
  wsG['!cols'] = [{ wch: 9 }, { wch: 10 }, { wch: 26 }, { wch: 9 }, { wch: 12 }, { wch: 50 }, { wch: 66 }];
  XLSX.utils.book_append_sheet(out, wsG, '整改指引');

  return out;
}

function downloadAnnotated(auditResult) {
  var wb = buildAnnotatedWorkbook(auditResult);
  var base = (auditResult.fileName || '统计表').replace(/\.(xlsx|xls|csv)$/i, '');
  var stamp = new Date();
  var d = stamp.getFullYear() + String(stamp.getMonth() + 1).padStart(2, '0') + String(stamp.getDate()).padStart(2, '0');
  XLSX.writeFile(wb, base + '_审核标注版_' + d + '.xlsx');
}

/* ---------- 2. 标准填报模板 ---------- */
function downloadTemplate() {
  var wb = XLSX.utils.book_new();
  var header = STD_FIELDS.map(function (f) { return f.label; });
  var sample = [
    ['', '（示例）点型光电感烟探测器', 'JTY-GD-G3 智能型 含底座', '海湾', '个', 186, '示例消防设备有限公司', '火灾自动报警系统', '探测器', 'PJZK-20250101-01  示例市轨道交通A线机电设备采购项目', '2025-03-18', '本行为示例，填报前请删除'],
    ['', '', '', '', '', '', '', '', '', '', '', '']
  ];
  var ws = XLSX.utils.aoa_to_sheet([header].concat(sample));
  ws['!cols'] = header.map(function (h) {
    if (h === '物料名称' || h === '所属项目') return { wch: 34 };
    if (h === '规格型号') return { wch: 30 };
    if (h === '备注') return { wch: 26 };
    if (h === '供应商') return { wch: 28 };
    return { wch: 16 };
  });
  XLSX.utils.book_append_sheet(wb, ws, '物料价格台账');

  var guideRows = [
    ['字段', '必填', '填写口径', '常见错误'],
    ['物料编码', '否', '取 NC 系统编码；暂无法获取的统一留空，不要自行编造', '同一物料编了多个码'],
    ['物料名称', '是', '与合同/发票一致的物料全称，不加序号、不加项目名', '空值；同一物料多种叫法'],
    ['规格型号', '建议', '写清关键参数：容量/尺寸/精度/接口数；多参数用英文分号隔开', '只写“标准型”“定制”'],
    ['品牌', '建议', '品牌全称；无品牌填「通用」', '空值；品牌写成型号'],
    ['单位', '是', '只能填：个、块、台、套、米、平方米、千克、项', 'PCS、件、只、m、批'],
    ['采购单价(含税)', '是', '纯数字，含税单价，不带单位、不带￥、不填区间', '填 0；填总价；填“100-200”'],
    ['供应商', '建议', '工商登记全称，全表写法一致', '写简称（如“某某消防”）'],
    ['所属系统', '建议', '通信/综合监控/信号/AFC/门禁/FAS/BAS 等', '空值'],
    ['分类', '建议', '板卡/元器件/整机/线缆/成套/服务 等大类', '空值'],
    ['所属项目', '是', '工程全称，格式「PJZK-编号 + 项目全称」', '写简称、写“某某支线项目”'],
    ['采购日期', '建议', 'YYYY-MM-DD，如 2025-03-18', '2025.3.18、2025年3月、序列号'],
    ['备注', '否', '批次差异、含安装调试、成对计价、拆分说明', '空值导致特殊情况无从追溯']
  ];
  var ws2 = XLSX.utils.aoa_to_sheet(guideRows);
  ws2['!cols'] = [{ wch: 16 }, { wch: 8 }, { wch: 58 }, { wch: 34 }];
  XLSX.utils.book_append_sheet(wb, ws2, '填报口径说明');

  var unitRows = [
    ['标准单位（白名单 8 个）', '计量形态', '适用物料'],
    ['个', '可数单件', '元器件、功能模块、探测器、阀门、接头、紧固件、电池、管材配件'],
    ['块', '板卡件', 'PCB光板、回路卡、网卡、显示控制卡、CPU、各类接口板'],
    ['台', '独立整机', '机柜、机箱、模块箱、工作站、服务器、交换机、工控机、打印机、显示器'],
    ['套', '成套与软件', '联动套件、机柜成套辅料包、软件及授权、程序升级'],
    ['米', '按长度', '导线、电缆、光缆、感温电缆、管材、集流管、线槽'],
    ['平方米', '按面积', '板材、地板、保温材料、防火封堵材料'],
    ['千克', '按重量', '钢材、型材、焊丝、胶类、涂料'],
    ['项', '服务工程', '既有线改造、第三方检测、接口配合、安装调试（不参与物料基准价）'],
    [],
    ['非标单位', '改为', '单价处理'],
    ['PCS / pcs / PC', '个（板卡类→块，整机→台）', '单价不变'],
    ['件、只、支、把、条、张、根', '个', '单价不变'],
    ['m / M', '米', '单价不变'],
    ['百米', '米', '单价 ÷ 100'],
    ['对', '个', '单价 ÷ 2，规格中注明成对'],
    ['公斤 / kg', '千克', '单价不变'],
    ['㎡ / m2', '平方米', '单价不变'],
    ['批', '项（服务类）', '须拆分或按服务计'],
    ['吨', '千克', '单价需同步换算']
  ];
  var ws3 = XLSX.utils.aoa_to_sheet(unitRows);
  ws3['!cols'] = [{ wch: 34 }, { wch: 26 }, { wch: 56 }];
  XLSX.utils.book_append_sheet(wb, ws3, '单位口径对照');

  XLSX.writeFile(wb, '物料历史价格统计表_标准填报模板.xlsx');
}
