/* ============================================================
 * 审核引擎：表头识别 -> 逐行校验 -> 问题清单 -> 健康分
 * 依赖 rules.js
 * ============================================================ */

/* ---------- 文本工具 ---------- */
function toHalf(s) {
  if (s === null || s === undefined) return '';
  return String(s)
    .replace(/[\uFF01-\uFF5E]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); })
    .replace(/\u3000/g, ' ')
    .replace(/\u00A0/g, ' ');
}

/* 用于表头/键值比较：去所有空白、全角转半角、小写、去掉括号内补充说明 */
function normKey(s) {
  var t = toHalf(s).trim().toLowerCase();
  t = t.replace(/[（(]\s*[^）)]{0,12}[）)]/g, '');
  t = t.replace(/[\s\-_·•\/\u3001。，,.:：]/g, '');
  return t;
}

/* 仅去空格，保留原字符，用于字段值的清洗判断 */
function normVal(s) {
  return toHalf(s).replace(/\s+/g, '').toLowerCase();
}

function str(v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return fmtDate(v);
  return String(v);
}

function fmtDate(d) {
  var y = d.getFullYear(), m = d.getMonth() + 1, dd = d.getDate();
  return y + '-' + (m < 10 ? '0' + m : m) + '-' + (dd < 10 ? '0' + dd : dd);
}

/* 解析价格：容忍 元/￥/,/空格/全角数字 */
function parsePrice(v) {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number') return isFinite(v) ? v : null;
  if (v instanceof Date) return null;
  var t = toHalf(v).replace(/[\s,，￥$元]/g, '');
  if (t === '' || t === '-' || t === '—' || t === '/') return null;
  // 区间取第一段
  t = t.split(/[-~至]/)[0];
  if (!/^-?\d*\.?\d+$/.test(t)) return null;
  var n = parseFloat(t);
  return isFinite(n) ? n : null;
}

/* 解析日期 -> {value: 'YYYY-MM-DD'|'', ok: bool} */
function parseDateCell(v) {
  if (v === null || v === undefined || v === '') return { value: '', ok: false, empty: true };
  if (v instanceof Date) return { value: fmtDate(v), ok: true };
  if (typeof v === 'number') {
    // Excel 序列号
    if (v > 20000 && v < 80000) {
      var ms = Math.round((v - 25569) * 86400 * 1000);
      var d = new Date(ms);
      if (!isNaN(d.getTime())) return { value: fmtDate(d), ok: true };
    }
    return { value: String(v), ok: false };
  }
  var t = toHalf(v).trim();
  if (t === '') return { value: '', ok: false, empty: true };
  var m = t.match(/^(\d{4})[-\/年.](\d{1,2})[-\/月.](\d{1,2})/);
  if (m) {
    var y = +m[1], mo = +m[2], d2 = +m[3];
    if (mo >= 1 && mo <= 12 && d2 >= 1 && d2 <= 31) {
      var iso = y + '-' + (mo < 10 ? '0' + mo : mo) + '-' + (d2 < 10 ? '0' + d2 : d2);
      return { value: iso, ok: t === iso };
    }
  }
  var m2 = t.match(/^(\d{4})[-\/年.](\d{1,2})$/);
  if (m2) {
    var y2 = +m2[1], mo2 = +m2[2];
    if (mo2 >= 1 && mo2 <= 12) {
      // 只到年月属可接受精度（填报口径允许「格式 2024-03」），按合规处理
      return { value: y2 + '-' + (mo2 < 10 ? '0' + mo2 : mo2), ok: true, partial: true };
    }
  }
  return { value: t, ok: false };
}

/* ---------- 表头识别 ---------- */
/* 给一个表头单元格文本，返回最匹配的字段 key 与分数 */
function matchField(text) {
  var raw = toHalf(text).trim().toLowerCase();
  if (!raw) return null;
  var key = normKey(raw);
  if (!key) return null;

  var hasNegative = NEGATIVE_HINTS.some(function (n) { return raw.indexOf(n.toLowerCase()) >= 0; });
  var best = null;

  STD_FIELDS.forEach(function (f) {
    var score = 0;
    f.aliases.forEach(function (a) {
      var ak = normKey(a);
      if (!ak) return;
      var s = 0;
      if (key === ak) s = 100;
      else if (key.indexOf(ak) >= 0) s = 86 - Math.min(20, key.length - ak.length);
      else if (ak.indexOf(key) >= 0 && key.length >= 2) s = 62 - Math.min(20, ak.length - key.length);
      if (s > 0 && f.key === 'price' && raw.indexOf('含税') >= 0 && raw.indexOf('不含税') < 0) s += 8;
      if (s > score) score = s;
    });
    if (score > 0) {
      // 价格列里出现销售/投标/金额等，直接判为不是采购价
      if (f.key === 'price' && hasNegative) score -= 70;
      // 名称列排除“数量”“金额”
      if (f.key === 'name' && hasNegative && raw.indexOf('数量') >= 0) score -= 60;
      if (!best || score > best.score) best = { key: f.key, score: score, raw: raw };
    }
  });

  return best && best.score >= 40 ? best : null;
}

/* 在前 N 行里找表头行：命中字段数最多的一行 */
function detectHeader(matrix, scanRows) {
  var best = { row: -1, map: {}, hits: 0, score: 0 };
  var limit = Math.min(scanRows || 20, matrix.length);
  for (var i = 0; i < limit; i++) {
    var row = matrix[i] || [];
    var map = {}, hits = 0, score = 0, used = {};
    for (var c = 0; c < row.length; c++) {
      var t = str(row[c]).trim();
      if (!t) continue;
      var m = matchField(t);
      if (!m) continue;
      if (used[m.key]) continue;       // 同一字段只取第一个（最左）匹配列
      used[m.key] = true;
      map[m.key] = c;
      hits++;
      score += m.score;
    }
    if (hits > best.hits || (hits === best.hits && score > best.score)) {
      best = { row: i, map: map, hits: hits, score: score };
    }
  }
  return best;
}

/* 表头认不出时，抓一行样本回来给人对照：前 6 行里非空单元格最多的一行 */
function sampleRowOf(matrix) {
  var best = { excelRow: 0, cells: [] };
  for (var i = 0; i < Math.min(6, matrix.length); i++) {
    var cells = (matrix[i] || []).map(function (c) { return str(c).trim(); }).filter(function (s) { return s; });
    if (cells.length > best.cells.length) best = { excelRow: i + 1, cells: cells.slice(0, 14) };
  }
  return best.cells.length ? best : null;
}

/* ---------- 主审核函数 ---------- */
function auditSheet(matrix, sheetName, opts) {
  opts = opts || {};
  var today = new Date();
  var head = detectHeader(matrix, 25);

  var result = {
    name: sheetName,
    skipped: false,
    skipReason: '',
    headerRow: head.row,
    headers: head.row >= 0 ? (matrix[head.row] || []).map(str) : [],
    colMap: head.map,
    colMapDetail: {},
    headHits: head.hits || 0,
    sampleRow: null,
    rows: [],
    issues: [],
    rowCount: 0,
    amountTotal: 0,
    hasQty: false,
    hasContract: false,
    stats: null,
    score: 0,
    verdict: ''
  };

  if (head.row < 0 || head.hits < 3) {
    result.skipped = true;
    result.sampleRow = sampleRowOf(matrix);
    result.skipReason = head.hits > 0
      ? '表头只认出 ' + head.hits + ' 个标准列（至少要 3 个），无法定位数据区'
      : '前 25 行内没有任何标准列名（物料名称 / 采购单价 / 单位 …）';
    return result;
  }

  // 字段映射明细（用于展示）
  STD_FIELDS.forEach(function (f) {
    if (head.map[f.key] !== undefined) {
      result.colMapDetail[f.key] = {
        label: f.label,
        header: str(result.headers[head.map[f.key]]),
        index: head.map[f.key]
      };
    }
  });

  // 检查是否有数量 / 合同编号列
  var allHeaderText = result.headers.map(function (h) { return toHalf(h).toLowerCase(); }).join('|');
  result.hasQty = /数量|数目|工程量/.test(allHeaderText);
  result.hasContract = /合同编?号|合同号|采购单号|订单号/.test(allHeaderText);

  /* 定位数量列（不在 12 列标准字段里，单独识别，用于算采购金额） */
  result.qtyCol = -1;
  result.headers.forEach(function (h, i) {
    var t = toHalf(h).toLowerCase();
    if (/数量|数目|工程量/.test(t) && !/单价|金额|单位/.test(t)) {
      if (result.qtyCol < 0) result.qtyCol = i;
    }
  });

  var m = head.map;
  var add = function (ruleId, rowNo, field, value, advice, extra) {
    var rule = RULE_MAP[ruleId];
    if (!rule) return;
    result.issues.push({
      ruleId: ruleId,
      level: rule.level,
      title: rule.title,
      row: rowNo,
      field: field || '',
      value: value === undefined || value === null ? '' : String(value).slice(0, 120),
      advice: advice || rule.fix,
      extra: extra || ''
    });
  };

  /* --- 缺列检查（文件级） --- */
  if (m.name === undefined) add('B01', null, 'name', '');
  if (m.price === undefined) add('B02', null, 'price', '');

  if (m.name === undefined || m.price === undefined) {
    result.skipped = true;
    result.sampleRow = sampleRowOf(matrix);
    result.skipReason = (m.name === undefined && m.price === undefined)
      ? '缺少必需列（物料名称 / 采购单价），无法继续校验'
      : (m.name === undefined
        ? '认出了单价列，但找不到「物料名称」列'
        : '认出了名称列，但找不到「采购单价」列');
    // 缺硬性列时，"没有数量列/合同编号列"这类建议是噪音，不报
    result.stats = summarize(result.issues, 0);
    result.score = computeScore(result.issues, 0, result.stats);
    result.verdict = verdictOf(result.score, result.stats);
    return result;
  }

  if (!result.hasQty) add('S01', null, '');
  if (!result.hasContract) add('S02', null, '');
  if (m.note === undefined) add('S03', null, '');

  /* --- 逐行解析 --- */
  var rows = [];
  for (var r = head.row + 1; r < matrix.length; r++) {
    var raw = matrix[r] || [];
    var get = function (k) { return m[k] !== undefined ? raw[m[k]] : ''; };
    var rec = {
      r: r + 1,                       // Excel 行号（1 起）
      name: str(get('name')).trim(),
      spec: str(get('spec')).trim(),
      brand: str(get('brand')).trim(),
      unit: str(get('unit')).trim(),
      supplier: str(get('supplier')).trim(),
      system: str(get('system')).trim(),
      category: str(get('category')).trim(),
      project: str(get('project')).trim(),
      code: str(get('code')).trim(),
      note: str(get('note')).trim(),
      priceRaw: get('price'),
      dateRaw: get('date'),
      qtyRaw: result.qtyCol >= 0 ? raw[result.qtyCol] : '',
      price: null,
      qty: null,
      date: '',
      dateOk: false,
      dateEmpty: true,
      flags: []
    };
    rec.price = parsePrice(rec.priceRaw);
    rec.qty = parsePrice(rec.qtyRaw);
    if (rec.qty !== null && rec.qty <= 0) rec.qty = null;
    var pd = parseDateCell(rec.dateRaw);
    rec.date = pd.value;
    rec.dateOk = pd.ok;
    rec.dateEmpty = pd.empty;
    rows.push(rec);
  }

  /* --- 判断整行是否有内容 --- */
  var nonEmpty = rows.filter(function (x) {
    return x.name || x.spec || x.brand || x.unit || x.supplier || x.system ||
      x.category || x.project || x.code || x.note || x.price !== null || x.date;
  });

  if (!nonEmpty.length) {
    add('B06', null, '', '', '表头已经识别出来了，但表头下面一行数据都没有。请确认是漏填，还是数据放在了别的页签。');
    result.rows = [];
    result.stats = summarize(result.issues, 0);
    result.score = computeScore(result.issues, 0, result.stats);
    result.verdict = verdictOf(result.score, result.stats);
    return result;
  }

  /* --- 表尾/模板/说明/空行判定 --- */
  var INSTRUCTION_PAT = [/必填/, /选填/, /填写/, /格式\s*[:：]/, /示例/, /举例/, /请填/, /须填/, /要求\s*[:：]/, /说明\s*[:：]/, /注\s*[:：]/, /勿填/, /报送前/];
  function looksLikeInstruction(x) {
    if (x.price !== null) return false;      // 有数字单价的不是提示行
    var joined = [x.code, x.name, x.spec, x.brand, x.unit, x.supplier, x.system, x.category, x.project, x.note].join(' ');
    if (!joined.trim()) return false;
    return INSTRUCTION_PAT.some(function (p) { return p.test(joined); });
  }

  /* 打勾标记行：表头下方一排“√”，是填报要求说明，不是物料 */
  function looksLikeCheckRow(x) {
    if (x.price !== null) return false;
    var cells = [x.code, x.name, x.spec, x.brand, x.unit, x.supplier, x.system, x.category, x.project, x.note];
    var cnt = cells.filter(function (v) { return /^[√✓✔有是必须]$/.test(String(v).trim()); }).length;
    return cnt >= 3;
  }

  var dataRows = [];
  nonEmpty.forEach(function (x) {
    var nm = x.name;
    var nmKey = normKey(nm);
    var isFooter = !nm ? false : FOOTER_WORDS.some(function (w) { return toHalf(nm).indexOf(w) >= 0; }) && (x.price === null || !x.spec);
    var isTemplate = !nm ? false : TEMPLATE_NAMES.indexOf(nmKey) >= 0 || /^(示例|举例|例\d*$|xx+设备?$|某设备$|请填写|待填)/.test(toHalf(nm).toLowerCase());
    var isOnlyNote = !nm && !x.spec && (x.note || x.project) && x.price === null;

    if (isFooter) { add('M03', x.r, 'name', nm, RULE_MAP.M03.fix); return; }
    if (isTemplate) { add('M01', x.r, 'name', nm, RULE_MAP.M01.fix); return; }
    if (looksLikeCheckRow(x)) {
      add('M03', x.r, 'name', '√ 标记行',
        '这一行是表头下方的填报要求标记（打√），不是物料数据。请直接删除这一行。');
      return;
    }
    if (looksLikeInstruction(x)) {
      add('M03', x.r, 'name', [x.name, x.spec, x.unit, x.supplier].filter(Boolean).join(' / '),
        '这一行是填报提示（必填说明），不是物料数据。请把表头下方这类提示行删掉，或挪到表格最下方。');
      return;
    }
    if (isOnlyNote) { add('M03', x.r, 'name', nm || x.note, '该行没有名称和单价，只有说明文字，属说明行，应移出数据区'); return; }
    dataRows.push(x);
  });

  /* --- 逐行规则 --- */
  var dupIndex = {};
  var codeToNames = {}, nameSpecToCodes = {};
  var specGroups = {};

  dataRows.forEach(function (x) {
    // B03 名称为空
    if (!x.name) add('B03', x.r, 'name', '');

    // B04 / B05 单价
    if (x.priceRaw === '' || x.priceRaw === null || x.priceRaw === undefined) {
      add('B04', x.r, 'price', '', '单价为空。请补合同单价；若为分项报价，请拆分后填写。');
    } else if (x.price === null) {
      add('B04', x.r, 'price', str(x.priceRaw), '单价不是纯数字，去掉“元”“￥”、汉字、区间后只填数值。');
    } else if (x.price <= 0) {
      add('B05', x.r, 'price', str(x.price), RULE_MAP.B05.fix);
    } else if (x.price >= 100000 && Number.isInteger(x.price)) {
      add('W11', x.r, 'price', str(x.price), RULE_MAP.W11.fix);
    }

    // M04 项目名
    if (x.project) {
      if (x.project.indexOf('PJZK') < 0 && x.project.length < 40) {
        add('M04', x.r, 'project', x.project, RULE_MAP.M04.fix);
      }
    }

    // M07 单位
    if (!x.unit) {
      add('M07', x.r, 'unit', '', '单位为空。按口径填 8 个标准单位之一：个/块/台/套/米/平方米/千克/项。');
    } else {
      var u = toHalf(x.unit).trim();
      if (UNIT_WHITELIST.indexOf(u) < 0) {
        var cv = UNIT_CONVERT[u] || UNIT_CONVERT[u.toLowerCase()];
        var adv = cv
          ? '建议改为「' + cv.to + '」' + (cv.div !== 1 ? '，单价需除以 ' + cv.div + ' 后同步调整' : '') + '。' + cv.note
          : '不在标准单位内，请按范本口径归入 个/块/台/套/米/平方米/千克/项。';
        add('M07', x.r, 'unit', u, adv);
      }
    }

    // M08 供应商简称
    if (x.supplier) {
      var hasSuffix = SUPPLIER_SUFFIX.some(function (s) { return x.supplier.indexOf(s) >= 0; });
      if (!hasSuffix || x.supplier.length < 5) {
        add('M08', x.r, 'supplier', x.supplier, '该名称不含“公司/集团/厂/院”等主体后缀，疑似简称。请改为工商登记全称。');
      }
    }

    // W01-W03 空值
    if (!x.brand) add('W01', x.r, 'brand', '');
    if (!x.spec) add('W02', x.r, 'spec', '');
    if (x.dateEmpty) add('W03', x.r, 'date', '');
    else if (!x.dateOk) add('W04', x.r, 'date', str(x.dateRaw), RULE_MAP.W04.fix);
    if (!x.system) add('W06', x.r, 'system', '');
    if (!x.category) add('W07', x.r, 'category', '');
    if (!x.code) add('W08', x.r, 'code', '');

    // W05 日期异常
    if (x.date && /^\d{4}-\d{2}-\d{2}$/.test(x.date)) {
      if (x.date < '2000-01-01') add('W05', x.r, 'date', x.date, '日期早于 2000 年，大概率是录错年份。');
      else if (x.date > fmtDate(today)) add('W05', x.r, 'date', x.date, '日期晚于今天，请核对是否填错。');
    }

    // W09 异常符号（只判 OCR 乱码 / 首尾符号 / 连续标点，避免误伤正常中文写法）
    if (x.name) {
      var sym = '';
      if (/[囗■□█▇]|口口|\?\?|_{2,}/.test(x.name)) sym = '含疑似 OCR 识别乱码';
      else if (/^[^\w\u4e00-\u9fa5]+|[^\w\u4e00-\u9fa5）)]$/.test(x.name)) sym = '名称以符号开头或结尾';
      else if (/(，,){2,}|(。．){2,}|(：:){2,}|(\s{3,})/.test(x.name)) sym = '含连续重复标点或异常空白';
      if (sym) add('W09', x.r, 'name', x.name, sym + '，请核对是否为识别错误，并删除多余符号。');
    }

    // W10 首尾空格（原值里有）
    ['name', 'spec', 'brand', 'supplier', 'unit'].forEach(function (k) {
      var v = str(x[k]);
      if (v && v !== v.trim()) {
        add('W10', x.r, k, JSON.stringify(v), '该单元格首尾有空格或换行，清理后与其他记录才能匹配上。');
      }
    });

    // M02 完全重复（把日期计入 key：同物料不同批次不算重复）
    var dkey = [normVal(x.name), normVal(x.spec), x.price, normVal(x.supplier), x.date || '__ND__'].join('|');
    if (x.name && x.price !== null) {
      if (dupIndex[dkey]) {
        add('M02', x.r, '', x.name, '与第 ' + dupIndex[dkey] + ' 行完全相同');
      } else {
        dupIndex[dkey] = x.r;
      }
    }

    // M05 一物多码 / M06 一码多物
    if (x.code && x.name) {
      var nsKey = normVal(x.name) + '|' + normVal(x.spec);
      (nameSpecToCodes[nsKey] = nameSpecToCodes[nsKey] || []).push({ code: x.code, r: x.r });
      (codeToNames[x.code] = codeToNames[x.code] || []).push({ name: x.name, r: x.r });
    }

    // M09 价差分组
    if (x.name && x.price !== null && x.price > 0) {
      var g = normVal(x.name) + '|' + normVal(x.spec);
      (specGroups[g] = specGroups[g] || []).push(x);
    }
  });

  // M05
  Object.keys(nameSpecToCodes).forEach(function (k) {
    var arr = nameSpecToCodes[k];
    var codes = {};
    arr.forEach(function (o) { codes[o.code] = 1; });
    var uc = Object.keys(codes);
    if (uc.length > 1) {
      var first = arr[0];
      add('M05', first.r, 'code', uc.join(' / '),
        '同一物料出现 ' + uc.length + ' 个不同编码（共 ' + arr.length + ' 行），请统一为 NC 编码或全部留空。');
    }
  });

  // M06
  Object.keys(codeToNames).forEach(function (code) {
    var arr = codeToNames[code];
    var names = {};
    arr.forEach(function (o) { names[normVal(o.name)] = o.name; });
    var un = Object.keys(names);
    if (un.length > 1) {
      add('M06', arr[0].r, 'code', code,
        '编码 ' + code + ' 对应 ' + un.length + ' 个不同名称（' + un.slice(0, 3).map(function (n) { return names[n]; }).join('、') + '），请核实。');
    }
  });

  // M09 价差
  Object.keys(specGroups).forEach(function (k) {
    var arr = specGroups[k];
    if (arr.length < 2) return;
    var min = arr[0], max = arr[0];
    arr.forEach(function (x) {
      if (x.price < min.price) min = x;
      if (x.price > max.price) max = x;
    });
    if (min.price > 0 && max.price / min.price >= 10) {
      add('M09', max.r, 'price', String(max.price),
        '同名称同型号共 ' + arr.length + ' 行，最高 ' + max.price + ' 元、最低 ' + min.price + ' 元，相差 ' +
        (max.price / min.price).toFixed(1) + ' 倍（最低价在第 ' + min.r + ' 行）。请核对规格、单位或是否混入整套价。');
    }
  });

  // 排序：级别 -> 行号
  var lvOrder = { blocker: 0, major: 1, warn: 2, info: 3 };
  result.issues.sort(function (a, b) {
    if (lvOrder[a.level] !== lvOrder[b.level]) return lvOrder[a.level] - lvOrder[b.level];
    if (a.row === null && b.row !== null) return -1;
    if (b.row === null && a.row !== null) return 1;
    return (a.row || 0) - (b.row || 0);
  });

  result.rows = dataRows;
  result.rowCount = dataRows.length;
  result.priceSum = dataRows.reduce(function (s, x) {
    return s + (x.price !== null && x.price > 0 ? x.price : 0);
  }, 0);
  var pricedQtyRows = dataRows.filter(function (x) {
    return x.qty !== null && x.price !== null && x.price > 0;
  });
  result.qtyCoverage = dataRows.length ? pricedQtyRows.length / dataRows.length : 0;
  /* 数量覆盖过半才算得出可靠的采购金额，否则只给单价之和 */
  result.amountTotal = result.qtyCoverage >= 0.5
    ? pricedQtyRows.reduce(function (s, x) { return s + x.price * x.qty; }, 0)
    : null;

  result.stats = summarize(result.issues, dataRows.length);
  result.score = computeScore(result.issues, dataRows.length, result.stats);
  result.verdict = verdictOf(result.score, result.stats);
  return result;
}

/* ---------- 统计 ---------- */
function summarize(issues, rowCount) {
  var st = {
    blocker: 0, major: 0, warn: 0, info: 0,
    byRule: {},
    rowHits: { blocker: {}, major: {}, warn: {}, info: {} },
    rowsWithProblem: { blocker: 0, major: 0, warn: 0, info: 0 },
    total: 0
  };
  issues.forEach(function (it) {
    st[it.level] = (st[it.level] || 0) + 1;
    st.total++;
    st.byRule[it.ruleId] = (st.byRule[it.ruleId] || 0) + 1;
    if (it.row) st.rowHits[it.level][it.row] = 1;
  });
  ['blocker', 'major', 'warn', 'info'].forEach(function (lv) {
    st.rowsWithProblem[lv] = Object.keys(st.rowHits[lv]).length;
  });
  return st;
}

/* ---------- 健康分 ---------- */
function computeScore(issues, rowCount, st) {
  st = st || summarize(issues, rowCount);
  var n = Math.max(1, rowCount);

  // 阻断：每个文件级 20 分，每个行级 2 分，上限 55
  var fileBlocker = 0, rowBlocker = 0;
  issues.forEach(function (it) {
    if (it.level !== 'blocker') return;
    if (it.row) rowBlocker++; else fileBlocker++;
  });
  var pBlock = Math.min(55, fileBlocker * 20 + rowBlocker * 2);

  // 严重：有问题行占比 40 分封顶
  var ratioMajor = rowCount ? st.rowsWithProblem.major / n : (st.major ? 1 : 0);
  var pMajor = Math.min(40, ratioMajor * 40 + st.major * 0.05);

  // 警告：25 分封顶
  var ratioWarn = rowCount ? st.rowsWithProblem.warn / n : (st.warn ? 1 : 0);
  var pWarn = Math.min(25, ratioWarn * 25 + st.warn * 0.02);

  // 建议：5 分封顶
  var pInfo = Math.min(5, st.info * 1.2);

  var s = 100 - pBlock - pMajor - pWarn - pInfo;
  return Math.max(0, Math.round(s));
}

function verdictOf(score, st) {
  if (st && st.blocker > 0) return 'reject';
  if (score >= 85) return 'pass';
  if (score >= 65) return 'fix';
  return 'reject';
}

var VERDICT_META = {
  pass: { text: '可以入库', color: '#1a7f5a', bg: '#e7f6ef', icon: '✓' },
  fix: { text: '整改后入库', color: '#b7791f', bg: '#fdf6e3', icon: '!' },
  reject: { text: '退回重报', color: '#c0392b', bg: '#fdecea', icon: '×' }
};

/* ---------- 工作簿级审核 ---------- */
/* rawSheets: [{ name, matrix }] */
var SHEET_SKIP_WORDS = ['说明', '填报须知', '指引', '模板', '口径', '封面', '目录', '日志', '备查', '归并', '待确认', '索引'];

function auditBook(rawSheets, fileName) {
  var sheets = [];
  var skipped = [];

  rawSheets.forEach(function (raw) {
    var name = raw.name;
    var matrix = raw.matrix || [];
    // 去掉尾部连续空行
    while (matrix.length && !matrix[matrix.length - 1].some(function (c) { return str(c).trim(); })) matrix.pop();
    if (!matrix.length) { skipped.push({ name: name, reason: '空页签' }); return; }

    var res = auditSheet(matrix, name);
    res.matrix = matrix;

    if (res.skipped) {
      var isHelper = SHEET_SKIP_WORDS.some(function (w) { return name.indexOf(w) >= 0; });
      if (isHelper) res.skipReason = '是说明/辅助页签，不参与数据校验';
      skipped.push({ name: name, reason: res.skipReason });
      sheets.push(res);
      return;
    }
    // 说明类页签：即使能识别表头也不审
    if (SHEET_SKIP_WORDS.some(function (w) { return name.indexOf(w) >= 0; }) && res.rowCount <= 3) {
      res.skipped = true;
      res.skipReason = '是说明/辅助页签，不参与数据校验';
      skipped.push({ name: name, reason: res.skipReason });
      sheets.push(res);
      return;
    }
    sheets.push(res);
  });

  /* 副本/子集页签检测：某页签的记录大量出现在另一个更大页签里，判为副本 */
  var valid = sheets.filter(function (s) { return !s.skipped; });
  function rowKey(x) {
    return [normVal(x.name), normVal(x.spec), x.price, normVal(x.supplier), x.date || ''].join('|');
  }
  /* 判副本时不看日期：摘录页签常常丢日期，否则会漏判 */
  function rowKeyNoDate(x) {
    return [normVal(x.name), normVal(x.spec), x.price, normVal(x.supplier)].join('|');
  }
  var keySets = {};
  valid.forEach(function (s) {
    keySets[s.name] = {};
    s.rows.forEach(function (x) {
      if (!x.name || x.price === null || x.price <= 0) return;
      keySets[s.name][rowKeyNoDate(x)] = 1;
    });
  });
  var dropSet = {};
  valid.forEach(function (a) {
    if (dropSet[a.name]) return;
    var aKeys = Object.keys(keySets[a.name]);
    if (aKeys.length < 5) return;
    valid.forEach(function (b) {
      if (a === b || dropSet[b.name]) return;
      if (a.rowCount >= b.rowCount) return;
      var hit = 0;
      aKeys.forEach(function (k) { if (keySets[b.name][k]) hit++; });
      if (hit / aKeys.length >= 0.6) {
        a.skipped = true;
        a.skipReason = '内容有 ' + Math.round(hit / aKeys.length * 100) + '% 与「' + b.name + '」重合，判为重复/摘录页签，已跳过（避免重复计入）';
        skipped.push({ name: a.name, reason: a.skipReason });
        dropSet[a.name] = true;
      }
    });
  });

  valid = sheets.filter(function (s) { return !s.skipped; });

  var allIssues = [];
  valid.forEach(function (s) {
    s.issues.forEach(function (it) {
      allIssues.push(Object.assign({}, it, { sheet: s.name }));
    });
  });

  var totalRows = valid.reduce(function (a, s) { return a + s.rowCount; }, 0);
  var totalAmount = valid.reduce(function (a, s) { return a + (s.amountTotal || 0); }, 0);
  var anyAmount = valid.some(function (s) { return s.amountTotal !== null; });
  var priceSum = valid.reduce(function (a, s) { return a + (s.priceSum || 0); }, 0);

  /* 跨页签重复 */
  var crossDup = {};
  var crossIssues = [];
  valid.forEach(function (s) {
    s.rows.forEach(function (x) {
      if (!x.name || x.price === null || x.price <= 0) return;
      var k = rowKey(x);
      if (crossDup[k]) {
        crossIssues.push({
          ruleId: 'M02', level: 'major', title: '跨页签重复记录', row: x.r, sheet: s.name,
          field: '', value: x.name,
          advice: '与「' + crossDup[k].sheet + '」第 ' + crossDup[k].r + ' 行完全相同。多页签提交时请确认是不同项目/批次，否则删除。'
        });
      } else {
        crossDup[k] = { sheet: s.name, r: x.r };
      }
    });
  });
  allIssues = allIssues.concat(crossIssues);

  /* --- 认不出表头的页签：绝不能静默跳过，否则整表会被误判成“没问题” --- */
  var diagnostics = [];
  sheets.forEach(function (s) {
    if (!s.skipped) return;
    if (s.skipReason.indexOf('说明/辅助') >= 0) return;   // 说明页签，本来就不审
    if (s.skipReason === '空页签') return;
    if (/重合/.test(s.skipReason)) return;               // 副本/摘录页签，不算漏审
    diagnostics.push({
      sheet: s.name,
      reason: s.skipReason,
      headHits: s.headHits || 0,
      sample: s.sampleRow || null
    });
    // 页签内部已判出的文件级问题（缺名称列/单价列）不能丢
    (s.issues || []).forEach(function (it) {
      allIssues.push(Object.assign({}, it, { sheet: s.name }));
    });
  });

  var STD_HINT = '物料名称 / 规格型号 / 品牌 / 单位 / 采购单价 / 供应商 / 所属系统 / 分类 / 所属项目 / 采购日期';

  if (totalRows === 0) {
    var hasB06 = allIssues.some(function (it) { return it.ruleId === 'B06'; });
    var allHelper = !diagnostics.length && skipped.length > 0
      && skipped.every(function (s) { return s.reason.indexOf('说明/辅助') >= 0; });
    var noPriceCol = diagnostics.some(function (d) { return /缺少必需列|找不到/.test(d.reason); });
    var advice;
    if (hasB06) {
      advice = '';   // 页签级已给出更具体的说明，不再重复
    } else if (allHelper) {
      advice = '这份文件里只有说明类页签，没有物料数据页。请把数据单独放一个页签，'
        + '并且页签名不要带「说明」「模板」「口径」这类字（带这些字会被当成辅助页签跳过）。';
    } else if (!diagnostics.length) {
      advice = '文件里没有可解析的数据：可能整表为空、数据是图片，或数据区用了合并单元格。请确认表格有内容后重新上传。';
    } else if (noPriceCol) {
      advice = '表头能认出部分列，但缺「物料名称」或「采购单价」这两列硬性条件，整表无法入库。'
        + '如果表里确实有物料和价格，请把对应列名改成「物料名称」「采购单价」；'
        + '如果这张表本身不是物料价格统计表，请换正确的表填报。';
    } else {
      advice = '所有页签的表头都没对上标准列名。请对照「识别诊断」里系统看到的那一行，把列名改成标准写法（'
        + STD_HINT + '）后重新上传。列名不必一字不差，但至少要能认出「物料名称」和「采购单价」两列。';
    }
    if (advice) {
      allIssues.push({
        ruleId: 'B06', level: 'blocker', row: 0, sheet: '',
        title: '整份文件没有识别到有效数据行',
        field: '', value: '', advice: advice
      });
    }
  } else {
    diagnostics.forEach(function (d) {
      allIssues.push({
        ruleId: 'W12', level: 'warn', row: 0, sheet: d.sheet,
        title: '页签未参与校验',
        field: '', value: d.reason,
        advice: '「' + d.sheet + '」未参与本次校验：' + d.reason + '。'
          + '若这个页签也是要报送的数据，请把列名改成标准写法；若只是说明或草稿，可忽略。'
      });
    });
  }

  var stats = summarize(allIssues, totalRows);
  var score = computeScore(allIssues, totalRows, stats);
  if (totalRows === 0) score = 0;   // 一行都没识别到，不存在"健康"一说
  var verdict = verdictOf(score, stats);

  var levelRows = { blocker: {}, major: {}, warn: {}, info: {} };
  allIssues.forEach(function (it) {
    if (it.row) levelRows[it.level][it.sheet + '#' + it.row] = 1;
  });

  return {
    fileName: fileName || '',
    sheets: sheets,
    skipped: skipped,
    diagnostics: diagnostics,
    zeroRows: totalRows === 0,
    issues: allIssues,
    stats: stats,
    score: score,
    verdict: verdict,
    totalRows: totalRows,
    totalAmount: anyAmount ? totalAmount : null,
    priceSum: priceSum,
    hasQty: valid.some(function (s) { return s.hasQty; }),
    rowProblemRatio: {
      major: totalRows ? Object.keys(levelRows.major).length / totalRows : 0,
      warn: totalRows ? Object.keys(levelRows.warn).length / totalRows : 0
    },
    auditedAt: new Date().toISOString()
  };
}

function auditWorkbook(wb, fileName) {
  var raw = [];
  wb.SheetNames.forEach(function (sn) {
    var ws = wb.Sheets[sn];
    if (!ws || !ws['!ref']) { raw.push({ name: sn, matrix: [] }); return; }
    var matrix = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', blankrows: true });
    raw.push({ name: sn, matrix: matrix });
  });
  return auditBook(raw, fileName);
}
