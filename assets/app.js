/* ============================================================
 * 审核台 UI 逻辑
 * ============================================================ */

var State = {
  file: null,
  result: null,
  activeLevel: 'all',
  openGroups: {},
  user: null,
  records: []
};

/* ---------- 通用 ---------- */
function $(id) { return document.getElementById(id); }
function esc(s) {
  return String(s === null || s === undefined ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}
function fmtNum(n) {
  if (n === null || n === undefined || isNaN(n)) return '—';
  return Number(n).toLocaleString('zh-CN');
}
function fmtAmount(n) {
  if (!n) return '0';
  if (n >= 100000000) return (n / 100000000).toFixed(2) + ' 亿';
  if (n >= 10000) return (n / 10000).toFixed(1) + ' 万';
  return Math.round(n).toLocaleString('zh-CN');
}
function fmtTime(iso) {
  if (!iso) return '';
  var d = new Date(iso);
  if (isNaN(d.getTime())) return iso;
  var p = function (x) { return x < 10 ? '0' + x : x; };
  return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()) + ' ' + p(d.getHours()) + ':' + p(d.getMinutes());
}
function toast(msg, type) {
  var el = document.createElement('div');
  el.className = 'toast ' + (type || '');
  el.textContent = msg;
  $('toastWrap').appendChild(el);
  setTimeout(function () {
    el.style.transition = 'opacity .3s, transform .3s';
    el.style.opacity = '0';
    el.style.transform = 'translateX(18px)';
    setTimeout(function () { el.remove(); }, 320);
  }, type === 'err' ? 4200 : 2800);
}
function openModal(title, bodyHtml, footHtml) {
  $('modalTitle').textContent = title;
  $('modalBody').innerHTML = bodyHtml;
  $('modalFoot').innerHTML = footHtml || '<button class="btn" onclick="closeModal()">关闭</button>';
  $('modalMask').classList.add('on');
}
function closeModal() { $('modalMask').classList.remove('on'); }
$('modalMask').addEventListener('click', function (e) { if (e.target === this) closeModal(); });

/* ---------- 视图切换 ---------- */
function switchView(name) {
  document.querySelectorAll('.nav a').forEach(function (a) {
    a.classList.toggle('on', a.dataset.view === name);
  });
  document.querySelectorAll('.view').forEach(function (v) {
    v.classList.remove('on');
  });
  var el = $('view-' + name);
  if (el) el.classList.add('on');
  if (name === 'records') renderRecords();
  if (name === 'standard') renderStandard();
  window.scrollTo({ top: 0, behavior: 'smooth' });
  return false;
}
document.querySelectorAll('.nav a').forEach(function (a) {
  a.addEventListener('click', function (e) { e.preventDefault(); switchView(a.dataset.view); });
});

/* ---------- 上传 ---------- */
var dz = $('dropzone');
var fi = $('fileInput');

dz.addEventListener('click', function () { fi.click(); });
dz.addEventListener('dragover', function (e) { e.preventDefault(); dz.classList.add('over'); });
dz.addEventListener('dragleave', function () { dz.classList.remove('over'); });
dz.addEventListener('drop', function (e) {
  e.preventDefault(); dz.classList.remove('over');
  if (e.dataTransfer.files && e.dataTransfer.files.length) handleFile(e.dataTransfer.files[0]);
});
fi.addEventListener('change', function (e) {
  if (e.target.files && e.target.files.length) handleFile(e.target.files[0]);
  e.target.value = '';
});

function handleFile(file) {
  if (!/\.(xlsx|xls|csv)$/i.test(file.name)) {
    toast('只支持 Excel 文件（.xlsx / .xls）', 'err');
    return;
  }
  if (file.size > 40 * 1024 * 1024) {
    toast('文件超过 40MB，请拆分后再上传', 'err');
    return;
  }
  State.file = file;
  startAudit(file);
}

function startAudit(file) {
  $('panelUpload').classList.add('hide');
  $('panelResult').classList.add('hide');
  $('panelProgress').classList.remove('hide');
  $('progressText').textContent = '正在读取「' + file.name + '」…';
  $('progressSub').textContent = '文件只在本机解析，不会上传';

  setTimeout(function () {
    var reader = new FileReader();
    reader.onerror = function () {
      $('panelProgress').classList.add('hide');
      $('panelUpload').classList.remove('hide');
      toast('文件读取失败，请确认文件没有加密或损坏', 'err');
    };
    reader.onload = function (e) {
      try {
        $('progressText').textContent = '正在识别表头并逐行校验…';
        var wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array', cellDates: true });
        var result = auditWorkbook(wb, file.name);
        result.meta = {
          division: $('fDivision').value.trim(),
          project: $('fProject').value.trim(),
          submitter: $('fSubmitter').value.trim(),
          contact: $('fContact').value.trim()
        };
        State.result = result;
        State.activeLevel = result.stats.blocker > 0 ? 'blocker'
          : (result.stats.major > 0 ? 'major' : (result.stats.warn > 0 ? 'warn' : 'info'));
        State.openGroups = {};
        (result.sheets || []).forEach(function (s) {
          if (s.skipped) return;
          s.issues.slice(0, 1).forEach(function () {
            // 默认展开该级别的第一个分组
          });
        });
        $('panelProgress').classList.add('hide');
        $('panelResult').classList.remove('hide');
        renderResult();
        window.scrollTo({ top: 0, behavior: 'smooth' });
      } catch (err) {
        console.error(err);
        $('panelProgress').classList.add('hide');
        $('panelUpload').classList.remove('hide');
        toast('解析失败：' + (err && err.message ? err.message : '未知错误'), 'err');
      }
    };
    reader.readAsArrayBuffer(file);
  }, 60);
}

function resetAudit() {
  State.file = null;
  State.result = null;
  $('panelResult').classList.add('hide');
  $('panelResult').innerHTML = '';
  $('panelProgress').classList.add('hide');
  $('panelUpload').classList.remove('hide');
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

/* ---------- 渲染结果 ---------- */
function scoreColor(s) {
  if (s >= 85) return '#1a7f5a';
  if (s >= 65) return '#d97706';
  return '#c0392b';
}

function renderResult() {
  var r = State.result;
  var st = r.stats;
  var vm = VERDICT_META[r.verdict];
  var C = 2 * Math.PI * 54;

  var html = '';

  /* 顶部：分数 + 四级卡 */
  html += '<div class="result-top">';
  html += '<div class="score-card">';
  html += '<div class="score-ring">';
  html += '<svg width="128" height="128" viewBox="0 0 128 128">';
  html += '<circle cx="64" cy="64" r="54" fill="none" stroke="' + (r.score === 0 ? '#f6dbd7' : '#eef2f6') + '" stroke-width="10"/>';
  html += '<circle cx="64" cy="64" r="54" fill="none" stroke="' + scoreColor(r.score) + '" stroke-width="10" '
    + 'stroke-linecap="round" stroke-dasharray="' + C.toFixed(1) + '" stroke-dashoffset="'
    + (C * (1 - r.score / 100)).toFixed(1) + '"/>';
  html += '</svg>';
  html += '<div class="score-num"><b style="color:' + scoreColor(r.score) + '">' + r.score + '</b><span>健康分</span></div>';
  html += '</div>';
  html += '<div class="verdict-tag" style="background:' + vm.bg + ';color:' + vm.color + '">' + vm.icon + ' ' + vm.text + '</div>';
  html += '</div>';

  html += '<div class="level-cards">';
  ['blocker', 'major', 'warn', 'info'].forEach(function (lv) {
    var m = LEVEL_META[lv];
    html += '<div class="lv-card ' + lv + '">'
      + '<div class="lv-top"><span class="lv-name">' + m.name + '</span><span class="lv-code">' + m.short + '</span></div>'
      + '<div class="lv-num">' + (st[lv] || 0) + '</div>'
      + '<div class="lv-desc">' + m.tip + '</div>'
      + '</div>';
  });
  html += '</div>';
  html += '</div>';

  /* 文件信息条 */
  html += '<div class="file-bar">';
  html += '<span class="fi-name">' + esc(r.fileName) + '</span>';
  html += '<span class="dot"></span>';
  html += '<span>有效数据 <b class="fi-num">' + fmtNum(r.totalRows) + '</b> 行</span>';
  html += '<span class="dot"></span>';
  if (r.zeroRows) {
    html += '<span style="color:var(--c-blocker);font-weight:600">未读到数据</span>';
  } else if (r.totalAmount !== null) {
    html += '<span>采购金额 <b class="fi-num">' + fmtAmount(r.totalAmount) + '</b> 元</span>';
  } else {
    html += '<span>单价列合计 <b class="fi-num">' + fmtAmount(r.priceSum) + '</b>'
      + '<span style="color:var(--c-text-3);font-size:12px"> （无数量列，非采购金额）</span></span>';
  }
  html += '<span class="dot"></span>';
  html += '<span>校验页签 <b class="fi-num">' + r.sheets.filter(function (s) { return !s.skipped; }).length + '</b> 个</span>';
  html += '<span class="dot"></span>';
  html += '<span>共 ' + st.total + ' 条问题</span>';
  if (r.meta && r.meta.division) {
    html += '<span class="dot"></span><span>' + esc(r.meta.division) + '</span>';
  }
  html += '</div>';

  /* 两栏 */
  html += '<div class="result-main"><div>';

  /* 整表没读出来：最高优先级提示 */
  if (r.zeroRows) {
    var hasDiag = r.diagnostics && r.diagnostics.length;
    html += '<div class="notice err"><span>×</span><div><b>整份文件没有一行被识别为物料数据。</b>'
      + (hasDiag
        ? '系统按表头列名定位数据区，下面的「识别诊断」列出了它在各页签实际看到了什么。把列名改成标准写法后重新上传即可，或下载标准模板对照。'
        : '可能整表为空、数据是图片、或数据区用了合并单元格。请确认表格里确实有数据，必要时下载标准模板重新填写。')
      + '</div></div>';
  }

  /* 识别诊断：把"没认出来"这件事讲清楚，而不是静默跳过 */
  if (r.diagnostics && r.diagnostics.length) {
    html += '<div class="card" style="margin-bottom:16px"><div class="card-head"><h2>识别诊断</h2>'
      + '<span class="sub">以下页签未能参与校验</span></div><div class="diag-body">';
    r.diagnostics.forEach(function (d) {
      html += '<div class="diag-item">';
      html += '<div class="diag-head"><b>「' + esc(d.sheet) + '」</b>'
        + '<span class="diag-tag">' + esc(String(d.reason).replace(/，?无法继续校验$/, '')) + '</span></div>';
      if (d.sample && d.sample.cells && d.sample.cells.length) {
        html += '<div class="diag-row"><span class="diag-row-l">第 ' + d.sample.excelRow + ' 行</span>';
        d.sample.cells.forEach(function (c) { html += '<span class="diag-cell">' + esc(c) + '</span>'; });
        html += '</div>';
      }
      html += '<div class="diag-tip">把上面对应位置的列名换成标准写法就能识别：'
        + '物料名称、规格型号、品牌、单位、采购单价、供应商、所属系统、分类、所属项目、采购日期。'
        + '其中「物料名称」和「采购单价」两列必须能认出来。</div>';
      html += '</div>';
    });
    html += '</div></div>';
  }

  /* 页签状态：已在诊断卡里展示过的不再重复一遍 */
  var diagNames = (r.diagnostics || []).map(function (d) { return d.sheet; });
  var restSkipped = r.skipped.filter(function (s) { return diagNames.indexOf(s.name) < 0; });
  if (restSkipped.length) {
    html += '<div class="notice warn"><span>⚠</span><div><b>' + restSkipped.length
      + ' 个页签未参与校验：</b>' + restSkipped.map(function (s) { return esc(s.name) + '（' + esc(s.reason) + '）'; }).join('；')
      + '</div></div>';
  }

  /* 问题清单 */
  html += '<div class="card"><div class="card-head"><h2>问题清单</h2>'
    + '<span class="sub">点分组展开明细行号</span></div>';
  html += '<div class="tabs" id="tabs">';
  var levels = [
    { k: 'all', n: '全部', c: st.total },
    { k: 'blocker', n: '阻断', c: st.blocker },
    { k: 'major', n: '严重', c: st.major },
    { k: 'warn', n: '一般', c: st.warn },
    { k: 'info', n: '建议', c: st.info }
  ];
  levels.forEach(function (l) {
    if (l.k !== 'all' && l.c === 0) return;
    html += '<div class="tab ' + (State.activeLevel === l.k ? 'on' : '') + '" data-lv="' + l.k + '">'
      + l.n + '<span class="cnt">' + l.c + '</span></div>';
  });
  html += '</div>';
  html += '<div class="issue-list" id="issueList"></div>';
  html += '</div>';

  html += '</div><div class="side-col">';

  /* 操作卡 */
  html += '<div class="side-card"><div class="sc-head">下一步</div><div class="sc-body">';
  html += '<div class="action-list">';
  html += '<button class="btn primary" onclick="doDownload()">下载标注版 Excel</button>';
  html += '<button class="btn" onclick="doSubmit()">提交到汇总台账</button>';
  html += '<button class="btn" onclick="showGuide()">查看整改指引</button>';
  html += '<button class="btn" onclick="resetAudit()">重新上传</button>';
  html += '</div>';
  html += '<div class="action-note">标注版在原表右侧追加「问题编号 / 级别 / 描述 / 整改建议」四列，'
    + '原始数据一字不改，改完可直接再传一次复检。</div>';
  html += '</div></div>';

  /* 概况卡 */
  html += '<div class="side-card"><div class="sc-head">数据概况</div><div class="sc-body">';
  html += '<div class="kv"><span>有效数据行</span><b>' + fmtNum(r.totalRows) + '</b></div>';
  if (r.zeroRows) {
    html += '<div class="kv"><span>采购金额</span><b>—</b></div>';
  } else if (r.totalAmount !== null) {
    html += '<div class="kv"><span>采购金额</span><b>' + fmtAmount(r.totalAmount) + ' 元</b></div>';
  } else {
    html += '<div class="kv"><span>单价列合计</span><b>' + fmtAmount(r.priceSum) + ' 元</b></div>';
  }
  html += '<div class="kv"><span>问题条数</span><b>' + st.total + '</b></div>';
  html += '<div class="kv"><span>严重问题行占比</span><b>' + (r.rowProblemRatio.major * 100).toFixed(1) + '%</b></div>';
  html += '<div class="kv"><span>一般问题行占比</span><b>' + (r.rowProblemRatio.warn * 100).toFixed(1) + '%</b></div>';
  html += '<div style="margin-top:12px" class="sheet-chips">';
  r.sheets.forEach(function (s) {
    var cls = s.skipped ? 'skip' : ((s.stats && s.stats.blocker > 0) ? 'bad' : '');
    html += '<span class="sheet-chip ' + cls + '">' + esc(s.name) + (s.skipped ? '' : ' · ' + s.rowCount) + '</span>';
  });
  html += '</div>';
  html += '</div></div>';

  html += '</div></div>';

  $('panelResult').innerHTML = html;

  /* tab 事件 */
  $('panelResult').querySelectorAll('.tab').forEach(function (t) {
    t.addEventListener('click', function () {
      State.activeLevel = t.dataset.lv;
      State.openGroups = {};
      renderResult();
    });
  });

  renderIssueList();
}

function renderIssueList() {
  var r = State.result;
  var list = r.issues.filter(function (it) {
    return State.activeLevel === 'all' || it.level === State.activeLevel;
  });

  var box = $('issueList');
  if (!list.length) {
    box.innerHTML = '<div class="empty-state"><div class="es-icon">✓</div>'
      + '<div>' + (State.activeLevel === 'all' ? '没有发现问题，这张表可以直接入库。' : '该级别下没有问题。') + '</div></div>';
    return;
  }

  /* 按规则分组 */
  var groups = {};
  list.forEach(function (it) {
    if (!groups[it.ruleId]) {
      groups[it.ruleId] = { rule: RULE_MAP[it.ruleId], items: [] };
    }
    groups[it.ruleId].items.push(it);
  });
  var keys = Object.keys(groups).sort(function (a, b) {
    var la = LV_ORDER[groups[a].rule.level], lb = LV_ORDER[groups[b].rule.level];
    if (la !== lb) return la - lb;
    return groups[b].items.length - groups[a].items.length;
  });

  var html = '';
  keys.forEach(function (k, idx) {
    var g = groups[k];
    var lv = g.rule.level;
    var m = LEVEL_META[lv];
    var open = State.openGroups[k] !== undefined ? State.openGroups[k] : idx < 1;
    html += '<div class="issue-group ' + (open ? 'open' : '') + '" data-rule="' + k + '">';
    html += '<div class="ig-head">';
    html += '<svg class="ig-chev" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><polyline points="9 6 15 12 9 18"/></svg>';
    html += '<span class="ig-id">' + k + '</span>';
    html += '<span class="ig-title">' + esc(g.rule.title) + '</span>';
    html += '<span class="ig-cnt" style="background:' + m.bg + ';color:' + m.color + '">' + g.items.length + '</span>';
    html += '</div>';
    html += '<div class="ig-body">';
    html += '<div class="ig-why"><b>为什么要改：</b>' + esc(g.rule.why) + '</div>';

    /* 取值分布：一眼看出有哪几种写法，方便批量替换 */
    if (g.rule.row && g.rule.field) {
      var vc = {};
      g.items.forEach(function (it) {
        var v = String(it.value || '').trim();
        if (!v) return;
        vc[v] = (vc[v] || 0) + 1;
      });
      var tops = Object.keys(vc).sort(function (a, b) { return vc[b] - vc[a]; }).slice(0, 8);
      if (tops.length >= 2) {
        html += '<div style="margin-bottom:11px"><div style="font-size:12px;color:var(--c-text-3);margin-bottom:5px">'
          + '本次涉及 ' + tops.length + (Object.keys(vc).length > 8 ? '+' : '') + ' 种写法，出现最多的：</div>'
          + '<div class="sheet-chips">';
        tops.forEach(function (v) {
          html += '<span class="sheet-chip">' + esc(v.slice(0, 22)) + ' <b style="color:var(--c-primary-2)">×' + vc[v] + '</b></span>';
        });
        html += '</div></div>';
      }
    }

    html += '<div class="ig-items">';
    var show = g.items.slice(0, 12);
    show.forEach(function (it) {
      var loc = (it.sheet ? it.sheet + ' · ' : '') + (it.row ? '第 ' + it.row + ' 行' : '整表');
      var val = it.value ? esc(it.value) : '';
      var extra = (it.ruleId !== 'W09' && it.advice && it.advice !== g.rule.fix) ? it.advice : '';
      html += '<div class="ig-item"><span class="ig-loc">' + esc(loc) + '</span><span class="ig-val">'
        + (val ? '「' + val + '」' : '')
        + (extra ? '<span class="adv">' + esc(extra) + '</span>' : '')
        + '</span></div>';
    });
    html += '</div>';
    if (g.items.length > 12) {
      html += '<div class="ig-more" data-rule="' + k + '">还有 ' + (g.items.length - 12) + ' 条，点击展开全部</div>';
    }
    html += '</div></div>';
  });

  box.innerHTML = html;

  box.querySelectorAll('.ig-head').forEach(function (h) {
    h.addEventListener('click', function () {
      var g = h.parentElement;
      var k = g.dataset.rule;
      var isOpen = g.classList.toggle('open');
      State.openGroups[k] = isOpen;
    });
  });

  box.querySelectorAll('.ig-more').forEach(function (m) {
    m.addEventListener('click', function (e) {
      e.stopPropagation();
      var k = m.dataset.rule;
      var g = groups[k];
      var body = m.parentElement.querySelector('.ig-items');
      var shown = body.querySelectorAll('.ig-item').length;
      var more = g.items.slice(shown);
      var frag = '';
      more.forEach(function (it) {
        var loc = (it.sheet ? it.sheet + ' · ' : '') + (it.row ? '第 ' + it.row + ' 行' : '整表');
        var val = it.value ? '「' + esc(it.value) + '」' : '';
        var extra = (it.advice && it.advice !== g.rule.fix) ? '<span class="adv">' + esc(it.advice) + '</span>' : '';
        frag += '<div class="ig-item"><span class="ig-loc">' + esc(loc) + '</span><span class="ig-val">' + val + extra + '</span></div>';
      });
      body.insertAdjacentHTML('beforeend', frag);
      m.remove();
    });
  });
}

/* ---------- 下载 ---------- */
function doDownload() {
  if (!State.result) return;
  try {
    downloadAnnotated(State.result);
    toast('标注版已生成，原始数据未做任何修改', 'ok');
  } catch (e) {
    console.error(e);
    toast('生成失败：' + e.message, 'err');
  }
}

/* ---------- 整改指引 ---------- */
function showGuide() {
  var r = State.result;
  var st = r.stats;
  var rows = [];
  RULES.forEach(function (rule) {
    var cnt = st.byRule[rule.id] || 0;
    if (!cnt) return;
    rows.push({ rule: rule, cnt: cnt });
  });
  rows.sort(function (a, b) {
    var la = LV_ORDER[a.rule.level] - LV_ORDER[b.rule.level];
    return la !== 0 ? la : b.cnt - a.cnt;
  });

  var html = '<p style="margin:0 0 14px;color:var(--c-text-2);font-size:13px">'
    + '按优先级排序。建议从阻断项开始，逐条改完再上传复检，分数会实时反映改进效果。</p>';
  rows.forEach(function (o, i) {
    var m = LEVEL_META[o.rule.level];
    html += '<div style="border:1px solid var(--c-line-2);border-radius:8px;padding:13px 15px;margin-bottom:10px">';
    html += '<div style="display:flex;align-items:center;gap:8px;margin-bottom:6px">'
      + '<span class="badge" style="background:' + m.bg + ';color:' + m.color + '">' + m.short + '</span>'
      + '<b style="font-size:13.5px">' + (i + 1) + '. ' + esc(o.rule.title) + '</b>'
      + '<span style="margin-left:auto;font-size:12px;color:var(--c-text-3)">' + o.cnt + ' 条</span></div>';
    html += '<div style="font-size:12.5px;color:var(--c-text-2);margin-bottom:5px"><b>为什么：</b>' + esc(o.rule.why) + '</div>';
    html += '<div style="font-size:12.5px;color:var(--c-text);background:#f8fafc;padding:8px 11px;border-radius:6px;border-left:3px solid ' + m.color + '"><b>怎么改：</b>' + esc(o.rule.fix) + '</div>';
    html += '</div>';
  });
  if (!rows.length) html = '<p style="color:var(--c-text-2)">这张表没有需要整改的问题。</p>';

  openModal('整改指引 · ' + rows.length + ' 类问题', html,
    '<button class="btn" onclick="closeModal()">关闭</button>'
    + '<button class="btn primary" onclick="doDownload()">下载标注版对照改</button>');
}

/* ---------- 提交 ---------- */
async function doSubmit() {
  var r = State.result;
  if (!r) return;
  var division = $('fDivision').value.trim();
  if (!division) {
    toast('请先填写「事业部 / 单位」再提交', 'err');
    $('fDivision').focus();
    return;
  }
  if (location.protocol === 'file:') {
    openModal('本地文件无法提交',
      '<p style="margin:0 0 10px">你现在是用本地文件方式打开的页面，浏览器会拦截跨域请求。</p>'
      + '<p style="margin:0;color:var(--c-text-2);font-size:13px">请改用经营部分享的正式链接访问后再提交；'
      + '审核和下载标注版在本地不受影响。</p>');
    return;
  }

  var btnText = '提交中…';
  toast(btnText);

  var issueGroups = [];
  Object.keys(r.stats.byRule).forEach(function (rid) {
    issueGroups.push({ rule: rid, title: RULE_MAP[rid].title, level: RULE_MAP[rid].level, count: r.stats.byRule[rid] });
  });
  issueGroups.sort(function (a, b) { return b.count - a.count; });

  /* 问题明细只存前 800 条，避免单条记录过大 */
  var issues = r.issues.slice(0, 800).map(function (it) {
    return { s: it.sheet, r: it.row, id: it.ruleId, lv: it.level, f: it.field, v: String(it.value || '').slice(0, 100) };
  });

  var payload = {
    batch: new Date().toISOString().slice(0, 10),
    division: division,
    project: $('fProject').value.trim(),
    submitter: $('fSubmitter').value.trim(),
    contact: $('fContact').value.trim(),
    fileName: r.fileName,
    sheetNames: r.sheets.filter(function (s) { return !s.skipped; }).map(function (s) { return s.name; }),
    rowCount: r.totalRows,
    amountTotal: r.totalAmount,
    score: r.score,
    verdict: r.verdict,
    stats: r.stats,
    issueGroups: issueGroups,
    issues: issues,
    colMap: (function () {
      var o = {};
      if (r.sheets[0] && r.sheets[0].colMapDetail) {
        Object.keys(r.sheets[0].colMapDetail).forEach(function (k) {
          o[k] = r.sheets[0].colMapDetail[k].header;
        });
      }
      return o;
    })(),
    summary: {
      skipped: r.skipped,
      totalIssues: r.stats.total,
      rowProblemRatio: r.rowProblemRatio
    }
  };

  try {
    await Cloud.submit(payload);
    toast('已提交，经营部可在汇总里看到', 'ok');
    var b = document.querySelector('#panelResult .action-list .btn:nth-child(2)');
    if (b) { b.textContent = '已提交 ✓'; b.disabled = true; }
  } catch (e) {
    console.error(e);
    openModal('提交失败',
      '<p style="margin:0 0 10px">' + esc(e.message || '未知错误') + '</p>'
      + '<p style="margin:0;color:var(--c-text-2);font-size:13px">审核结论与标注版不受影响，可直接下载留存。'
      + '本演示版不含云端汇总功能，接入方式见 README。</p>');
  }
}

/* ---------- 登录 ---------- */
async function initAuth() {
  var cb = await Cloud.handleCallback();
  if (cb && cb.error) {
    toast(cb.error, 'err');
  }
  var s = await Cloud.restore();
  State.user = s && s.user ? s.user : null;
  renderUserChip();
  if (location.hash === '#records' && State.user) switchView('records');
}

function renderUserChip() {
  var box = $('topbarRight');
  if (State.user) {
    var nm = State.user.name || '已登录';
    box.innerHTML = '<div class="user-chip"><div class="user-avatar">'
      + esc(nm.slice(0, 1).toUpperCase()) + '</div><span>' + esc(nm) + '</span></div>'
      + '<button class="btn sm ghost-light" onclick="doSignOut()">退出</button>';
  } else {
    /* 未配置云服务时（演示版）不显示登录入口 */
    box.innerHTML = PUBLIC_CONFIG.publishableKey
      ? '<button class="btn sm ghost-light" onclick="doSignIn()">登录查看汇总</button>'
      : '';
  }
}

async function doSignIn() {
  if (location.protocol === 'file:') {
    openModal('请用正式链接登录',
      '<p style="margin:0">登录需要在经营部分享的正式域名下进行，本地打开的文件无法完成授权。</p>');
    return;
  }
  try {
    await Cloud.signIn();
  } catch (e) {
    toast(e.message || '登录失败', 'err');
  }
}

async function doSignOut() {
  await Cloud.signOut();
  State.user = null;
  renderUserChip();
  switchView('audit');
  toast('已退出登录');
}

/* ---------- 提交汇总 ---------- */
async function renderRecords() {
  var box = $('recordsBody');
  if (!State.user) {
    box.innerHTML = '<div class="card"><div class="card-body" style="text-align:center;padding:60px 24px">'
      + '<div style="font-size:34px;margin-bottom:12px;opacity:.3">🔒</div>'
      + '<div style="font-size:15px;font-weight:600;margin-bottom:6px">需要登录后查看</div>'
      + '<p style="color:var(--c-text-2);font-size:13px;max-width:420px;margin:0 auto 18px">'
      + '提交记录只对经营部开放。事业部提交后，经营部登录即可看到各单位报送进度与数据质量。'
      + '如需查看，请联系经营部开通。</p>'
      + '<button class="btn primary" onclick="doSignIn()">使用 WorkBuddy 登录</button>'
      + '</div></div>';
    return;
  }

  box.innerHTML = '<div class="card"><div class="card-body" style="text-align:center;padding:40px">'
    + '<div class="spinner" style="margin-bottom:14px"></div><div class="progress-text">正在加载提交记录…</div></div></div>';

  try {
    var rows = await Cloud.list(500);
    State.records = rows;
    renderRecordsTable(rows);
  } catch (e) {
    box.innerHTML = '<div class="notice warn"><span>⚠</span><div><b>加载失败：</b>' + esc(e.message)
      + '<br>请刷新页面重试，或联系经营部。</div></div>';
  }
}

function renderRecordsTable(rows) {
  var box = $('recordsBody');

  if (!rows.length) {
    box.innerHTML = '<div class="card"><div class="tbl-empty">'
      + '还没有提交记录。把审核台链接发给各事业部，他们提交后这里会实时出现。'
      + '</div></div>';
    return;
  }

  var divisions = {};
  var totalRows = 0, amount = 0, scoreSum = 0, reject = 0;
  rows.forEach(function (x) {
    divisions[x.division] = (divisions[x.division] || 0) + 1;
    totalRows += x.row_count || 0;
    amount += Number(x.amount_total) || 0;
    scoreSum += x.score || 0;
    if (x.verdict === 'reject') reject++;
  });
  var avg = Math.round(scoreSum / rows.length);

  var html = '<div class="stat-row">';
  html += '<div class="stat-box"><div class="sb-l">提交批次</div><div class="sb-v">' + rows.length + '<small>份</small></div></div>';
  html += '<div class="stat-box"><div class="sb-l">涉及单位</div><div class="sb-v">' + Object.keys(divisions).length + '<small>个</small></div></div>';
  html += '<div class="stat-box"><div class="sb-l">累计有效数据</div><div class="sb-v">' + fmtNum(totalRows) + '<small>行</small></div></div>';
  html += '<div class="stat-box"><div class="sb-l">平均健康分</div><div class="sb-v" style="color:' + scoreColor(avg) + '">' + avg
    + '<small>分</small></div></div>';
  html += '</div>';

  if (reject) {
    html += '<div class="notice warn"><span>⚠</span><div><b>' + reject
      + ' 份提交判定为「退回重报」</b>，存在阻断项，需联系对应事业部整改后重新提交。</div></div>';
  }

  html += '<div class="card"><div class="card-head"><h2>提交记录</h2>'
    + '<span class="sub">单价合计 ' + fmtAmount(amount) + ' 元</span></div>';
  html += '<div class="tbl-wrap"><table class="tbl"><thead><tr>'
    + '<th>提交时间</th><th>事业部</th><th>项目</th><th>文件</th>'
    + '<th style="text-align:right">行数</th><th style="text-align:right">单价合计</th>'
    + '<th>健康分</th><th>结论</th><th style="text-align:right">P0/P1</th>'
    + '</tr></thead><tbody>';

  rows.forEach(function (x) {
    var vm = VERDICT_META[x.verdict] || { text: x.verdict || '—', color: '#6b7280', bg: '#f3f4f6' };
    var sc = x.score || 0;
    html += '<tr>';
    html += '<td class="num" style="color:var(--c-text-3);font-size:12px">' + fmtTime(x.created_at) + '</td>';
    html += '<td><b>' + esc(x.division) + '</b>' + (x.submitter ? '<br><span style="font-size:11.5px;color:var(--c-text-3)">' + esc(x.submitter) + '</span>' : '') + '</td>';
    html += '<td style="font-size:12px;max-width:230px">' + esc(x.project || '—') + '</td>';
    html += '<td style="font-size:12px;max-width:200px;word-break:break-all">' + esc(x.file_name || '') + '</td>';
    html += '<td class="num" style="text-align:right">' + fmtNum(x.row_count) + '</td>';
    html += '<td class="num" style="text-align:right">' + fmtAmount(Number(x.amount_total) || 0) + '</td>';
    html += '<td><span class="score-mini"><span class="bar"><i style="width:' + sc + '%;background:' + scoreColor(sc) + '"></i></span>'
      + '<b style="color:' + scoreColor(sc) + '">' + sc + '</b></span></td>';
    html += '<td><span class="badge ' + (x.verdict || 'plain') + '">' + vm.text + '</span></td>';
    html += '<td class="num" style="text-align:right;font-size:12px">'
      + '<span style="color:' + (x.blocker_cnt ? '#c0392b' : '#9aa8b8') + '">' + (x.blocker_cnt || 0) + '</span> / '
      + '<span style="color:' + (x.major_cnt ? '#d97706' : '#9aa8b8') + '">' + (x.major_cnt || 0) + '</span></td>';
    html += '</tr>';
  });

  html += '</tbody></table></div></div>';

  /* 按事业部聚合 */
  var agg = {};
  rows.forEach(function (x) {
    if (!agg[x.division]) agg[x.division] = { cnt: 0, rows: 0, score: 0, amount: 0 };
    agg[x.division].cnt++;
    agg[x.division].rows += x.row_count || 0;
    agg[x.division].score += x.score || 0;
    agg[x.division].amount += Number(x.amount_total) || 0;
  });
  html += '<div class="card" style="margin-top:18px"><div class="card-head"><h2>按事业部汇总</h2></div>'
    + '<div class="tbl-wrap"><table class="tbl"><thead><tr>'
    + '<th>事业部</th><th style="text-align:right">提交份数</th><th style="text-align:right">累计行数</th>'
    + '<th style="text-align:right">单价合计</th><th>平均健康分</th>'
    + '</tr></thead><tbody>';
  Object.keys(agg).sort(function (a, b) { return agg[b].rows - agg[a].rows; }).forEach(function (d) {
    var a = agg[d];
    var s = Math.round(a.score / a.cnt);
    html += '<tr><td><b>' + esc(d) + '</b></td>'
      + '<td class="num" style="text-align:right">' + a.cnt + '</td>'
      + '<td class="num" style="text-align:right">' + fmtNum(a.rows) + '</td>'
      + '<td class="num" style="text-align:right">' + fmtAmount(a.amount) + '</td>'
      + '<td><span class="score-mini"><span class="bar"><i style="width:' + s + '%;background:' + scoreColor(s) + '"></i></span>'
      + '<b style="color:' + scoreColor(s) + '">' + s + '</b></span></td></tr>';
  });
  html += '</tbody></table></div></div>';

  box.innerHTML = html;
}

/* ---------- 填报口径页 ---------- */
var standardRendered = false;
function renderStandard() {
  if (standardRendered) return;
  standardRendered = true;

  var html = '';

  /* 字段说明 */
  html += '<div class="card" style="margin-bottom:18px"><div class="card-head"><h2>12 列标准字段</h2>'
    + '<span class="sub">表头用这些名字，系统自动识别</span></div>';
  html += '<div class="tbl-wrap"><table class="tbl"><thead><tr>'
    + '<th>顺序</th><th>标准列名</th><th>要求</th><th>也识别的别名</th><th>填写口径</th>'
    + '</tr></thead><tbody>';
  var reqMap = {
    name: ['必填', '#c0392b'], price: ['必填', '#c0392b'],
    unit: ['必填', '#c0392b'], project: ['必填', '#c0392b'],
    code: ['建议', '#a8862a'], supplier: ['建议', '#a8862a'], spec: ['建议', '#a8862a'],
    brand: ['建议', '#a8862a'], system: ['建议', '#a8862a'], category: ['建议', '#a8862a'],
    date: ['建议', '#a8862a'], note: ['可选', '#8595a8']
  };
  var fillTips = {
    code: '取 NC 系统编码；取不到的统一留空，不要自行编造',
    name: '与合同/发票一致的物料全称，不加序号、不加项目名',
    spec: '写清关键参数：容量/尺寸/精度/接口数',
    brand: '品牌全称；确实无品牌填「通用」',
    unit: '只能填：个、块、台、套、米、平方米、千克、项',
    price: '纯数字含税单价，不带单位/￥/区间',
    supplier: '工商登记全称，全表写法一致',
    system: '通信 / 综合监控 / 信号 / AFC / 门禁 / FAS / BAS',
    category: '板卡 / 元器件 / 整机 / 线缆 / 成套 / 服务',
    project: '工程全称，格式「PJZK-编号 + 项目全称」',
    date: 'YYYY-MM-DD，如 2025-03-18',
    note: '批次差异、含安装调试、成对计价等特殊情况说明'
  };
  STD_FIELDS.forEach(function (f, i) {
    var rq = reqMap[f.key] || ['—', '#8595a8'];
    var alias = f.aliases.filter(function (a) { return a !== f.label; }).slice(0, 4).join('、');
    html += '<tr><td class="num" style="color:var(--c-text-3)">' + (i + 1) + '</td>'
      + '<td><b>' + esc(f.label) + '</b></td>'
      + '<td><span class="badge plain" style="color:' + rq[1] + '">' + rq[0] + '</span></td>'
      + '<td style="font-size:12px;color:var(--c-text-2)">' + esc(alias) + (f.aliases.length > 5 ? ' 等' : '') + '</td>'
      + '<td style="font-size:12.5px">' + esc(fillTips[f.key] || '') + '</td></tr>';
  });
  html += '</tbody></table></div></div>';

  /* 单位表 */
  html += '<div class="upload-grid" style="margin-bottom:18px">';
  html += '<div class="card"><div class="card-head"><h2>标准计量单位（白名单 8 个）</h2></div>'
    + '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>单位</th><th>计量形态</th><th>适用物料</th></tr></thead><tbody>'
    + '<tr><td><b>个</b></td><td>可数单件</td><td style="font-size:12.5px">元器件、功能模块、探测器、阀门、接头、紧固件、管材配件</td></tr>'
    + '<tr><td><b>块</b></td><td>板卡件</td><td style="font-size:12.5px">PCB光板、回路卡、网卡、显示控制卡、CPU、各类接口板</td></tr>'
    + '<tr><td><b>台</b></td><td>独立整机</td><td style="font-size:12.5px">机柜、机箱、模块箱、工作站、服务器、交换机、工控机</td></tr>'
    + '<tr><td><b>套</b></td><td>成套与软件</td><td style="font-size:12.5px">联动套件、成套辅料包、软件及授权、程序升级</td></tr>'
    + '<tr><td><b>米</b></td><td>按长度</td><td style="font-size:12.5px">导线、电缆、光缆、感温电缆、管材、集流管、线槽</td></tr>'
    + '<tr><td><b>平方米</b></td><td>按面积</td><td style="font-size:12.5px">板材、地板、保温材料、防火封堵材料</td></tr>'
    + '<tr><td><b>千克</b></td><td>按重量</td><td style="font-size:12.5px">钢材、型材、焊丝、胶类、涂料</td></tr>'
    + '<tr><td><b>项</b></td><td>服务工程</td><td style="font-size:12.5px">既有线改造、第三方检测、接口配合、安装调试（不计入物料基准价）</td></tr>'
    + '</tbody></table></div></div>';

  html += '<div class="card"><div class="card-head"><h2>非标单位换算</h2></div>'
    + '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>非标单位</th><th>改为</th><th>单价处理</th></tr></thead><tbody>';
  var convs = [
    ['PCS / pcs / PC', '个（板卡类→块，整机→台）', '不变'],
    ['件、只、支、把、条、张、根、片', '个', '不变'],
    ['m / M', '米', '不变'],
    ['百米', '米', '单价 ÷ 100'],
    ['对', '个', '单价 ÷ 2，规格注明成对'],
    ['公斤 / kg', '千克', '不变'],
    ['㎡ / m2', '平方米', '不变'],
    ['批', '项（服务类）', '须拆分或按服务计'],
    ['吨', '千克', '单价同步换算'],
    ['组', '套 或 个', '不变']
  ];
  convs.forEach(function (c) {
    html += '<tr><td><code style="font-family:ui-monospace,Menlo,monospace;font-size:12px">' + esc(c[0]) + '</code></td>'
      + '<td><b>' + esc(c[1]) + '</b></td><td style="font-size:12.5px">' + esc(c[2]) + '</td></tr>';
  });
  html += '</tbody></table></div></div>';
  html += '</div>';

  /* 规则清单 */
  html += '<div class="card"><div class="card-head"><h2>审核规则清单（' + RULES.length + ' 条）</h2>'
    + '<span class="sub">标注版里用这个编号定位问题</span></div>';
  html += '<div class="tbl-wrap"><table class="tbl"><thead><tr>'
    + '<th>编号</th><th>级别</th><th>问题</th><th>判定依据</th><th>整改方向</th>'
    + '</tr></thead><tbody>';
  ['blocker', 'major', 'warn', 'info'].forEach(function (lv) {
    RULES.filter(function (r) { return r.level === lv; }).forEach(function (r) {
      var m = LEVEL_META[lv];
      html += '<tr><td><code style="font-family:ui-monospace,Menlo,monospace;font-size:11.5px;color:var(--c-text-3)">' + r.id + '</code></td>'
        + '<td><span class="badge" style="background:' + m.bg + ';color:' + m.color + '">' + m.short + '</span></td>'
        + '<td style="font-size:12.5px;font-weight:550">' + esc(r.title) + '</td>'
        + '<td style="font-size:12px;color:var(--c-text-2)">' + esc(r.why) + '</td>'
        + '<td style="font-size:12px;color:var(--c-text-2)">' + esc(r.fix) + '</td></tr>';
    });
  });
  html += '</tbody></table></div></div>';

  html += '<div style="margin-top:18px"><button class="btn primary" onclick="downloadTemplate()">下载标准填报模板</button></div>';

  $('standardBody').innerHTML = html;
}

/* ---------- 事业单位选择（可选可填） ---------- */
var DIVISION_OPTIONS = [
  '智慧产品事业部',
  '智慧交通事业群',
  '算力及运输事业部',
  '建筑数字化事业群',
  '福建城建智控'
];

function initDivisionCombo() {
  var wrap = $('fDivisionCombo');
  var input = $('fDivision');
  var list = $('fDivisionList');
  var btn = $('fDivisionBtn');
  if (!wrap || !input || !list) return;

  function render() {
    var q = input.value.trim();
    var matched = DIVISION_OPTIONS.filter(function (v) {
      return !q || v.indexOf(q) >= 0;
    });
    var html = '';
    matched.forEach(function (v) {
      html += '<div class="combo-item" data-v="' + esc(v) + '">' + esc(v) + '</div>';
    });
    // 输入了列表里没有的名称 → 允许直接采用
    if (q && DIVISION_OPTIONS.indexOf(q) < 0 && matched.length === 0) {
      html += '<div class="combo-item custom" data-v="' + esc(q) + '">使用自定义单位「' + esc(q) + '」</div>';
    }
    if (!html) html = '<div class="combo-empty">没有匹配的单位，可直接输入后点空白处</div>';
    list.innerHTML = html;
  }

  function open() {
    render();
    list.classList.remove('hide');
    wrap.classList.add('open');
  }
  function close() {
    list.classList.add('hide');
    wrap.classList.remove('open');
  }
  function pick(v) {
    input.value = v;
    close();
    input.focus();
  }

  input.addEventListener('focus', open);
  input.addEventListener('click', open);
  input.addEventListener('input', function () { open(); });
  input.addEventListener('keydown', function (e) {
    if (e.key === 'Escape') { close(); input.blur(); }
    if (e.key === 'Enter') {
      e.preventDefault();
      var first = list.querySelector('.combo-item');
      if (first && !list.classList.contains('hide')) pick(first.getAttribute('data-v'));
    }
  });
  btn.addEventListener('click', function (e) {
    e.preventDefault();
    e.stopPropagation();
    if (list.classList.contains('hide')) { input.focus(); open(); } else { close(); }
  });
  list.addEventListener('mousedown', function (e) {
    var it = e.target.closest('.combo-item');
    if (!it) return;
    e.preventDefault();
    pick(it.getAttribute('data-v'));
  });
  document.addEventListener('mousedown', function (e) {
    if (!wrap.contains(e.target)) close();
  });
}

/* ---------- 启动 ---------- */
(function boot() {
  initAuth();
  initDivisionCombo();
  // 规则条数从规则库实时取，避免和文档/代码不同步
  var rc = $('ruleCount');
  if (rc) rc.textContent = RULES.length + ' 条';
  document.addEventListener('keydown', function (e) {
    if (e.key === 'Escape') closeModal();
  });
})();
