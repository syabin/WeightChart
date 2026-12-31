/* 重量波动折线图分析 —— 纯前端离线版 */
(function () {
  'use strict';

  var APP_VERSION = '2026-12-31e';

  // ---------- 拖拽诊断日志（页面回显，便于定位「拖了没反应」）----------
  // 平时隐藏；出现 ✗ 类异常时自动现身；也可以点标题旁版本徽标手动开合。
  var dragLogs = [];
  function logDrag(msg, forceShow) {
    var t = new Date();
    var hh = ('0' + t.getHours()).slice(-2) + ':' + ('0' + t.getMinutes()).slice(-2) + ':' + ('0' + t.getSeconds()).slice(-2);
    dragLogs.push(hh + ' ' + msg);
    if (dragLogs.length > 4) dragLogs.shift();
    var el = document.getElementById('dragLog');
    if (el) {
      el.textContent = '拖拽日志：' + dragLogs.join(' ｜ ');
      if (forceShow) el.style.display = '';   // 异常时自动现身，不必手动点
    }
    try { console.log('[拖拽] ' + msg); } catch (e) { }
  }
  // 把 dataTransfer 的关键信息摊平成一行文本
  function dtInfo(e) {
    var dt = e && e.dataTransfer;
    if (!dt) return 'dataTransfer=无';
    var types = [];
    try { for (var i = 0; i < dt.types.length; i++) types.push(dt.types[i]); } catch (err) { }
    var kinds = [];
    try {
      for (var j = 0; j < dt.items.length; j++) kinds.push(dt.items[j].kind + '/' + (dt.items[j].type || '?'));
    } catch (err) { }
    var nf = dt.files ? dt.files.length : '?';
    return 'files=' + nf + ' types=[' + types.join(',') + '] items=[' + kinds.join(',') + ']';
  }

  // ---------- 全局状态 ----------
  var state = {
    workbook: null,
    rows: [],            // 当前工作表原始二维数组（含/不含表头行）
    hasHeader: false,
    timeCol: 0,
    weightCol: 1,
    auxCol: -1,         // -1 = 未启用
    auxCol2: -1,        // 第二辅助列，-1 = 未启用；独立右轴（绿色），量纲与辅助1不同
    aux1Name: '辅助1',  // 辅助1显示名（卡片标题双击可临时改，悬浮框/轴名/图例同步）
    aux2Name: '辅助2',  // 辅助2显示名
    trunc: null,        // {t1,t2} ms | null：数据截断窗口；激活时只保留区间内的点，其余直接丢弃
    truncTotal: null,   // 截断时的原始点数（仅用于提示展示）
    relativeTime: false,// true = 当前数据集时间列为纯 HH:mm:ss/mm:ss，走相对时间轴（+HH:mm:ss），不绑真实日历
    dateOrder: 'auto',  // 'auto' | 'dmy' | 'mdy'：非标日期顺序（自动按列内 >12 的段推断，默认日/月/年）
    nonStdFixed: 0,     // 本次解析中自动修复的非标时间行数（仅用于拖拽日志诊断）
    windowSec: 10,
    deltaKg: 0.01,
    highlightStable: true,
    followZoom: true,
    stepLine: false,        // true = 阶梯显示（step:end，数值保持到下一采样点再垂直跳变）
    // 手动坐标轴：null = 跟随默认（无余量），数字 = 手动值（全程保留，不随缩放重置）
    manualWMin: null, manualWMax: null,
    manualAMin: null, manualAMax: null,
    manualA2Min: null, manualA2Max: null,
    showBaseLine: false,    // 基准线默认不显示，点工具栏「基准线」按钮才显示
    baselineTime: null,     // Date | null，在图上点选得到；基准重量自动取该时间点重量
    initZoom: null,         // {start,end} 或 null：载入数据集时「初始缩放」快照；双击还原按钮回到这里
    setWeight: null,        // Number | null，设定重量（用于计算偏差比例）
    pickMode: false,        // true = 正在等待用户在图上点选基准时间
    rateMode: false,        // true = 速率点选模式（在图上点前后两个点算重量变化速率 kg/min）
    ratePick1: null,        // 第一个已选数据点 {t,w}；null = 等待选第一个点
    rateRange: null,        // {t1,t2} ms，最近一次点选的时间范围；null = 无框选，统计面板显示当前缩放窗口速率
    rateUnit: 'kg/s',       // 统计面板「变化速率」显示单位；点击卡片循环 kg/s → kg/min → g/s（缩放/框选等操作不重置）
    pins: [],               // [{t: ms}] Shift+点击 固定的多个悬浮标点；竖线+悬浮信息常驻，双击空白或「清除标点」全部移除
    pinsMax: 10,            // 标点数量上限，超出时移除最早的
    parsed: [],          // [{t:Date, w:Number, a:Number|null}]
    displayData: [],     // [[Number(ms), Number]] 用于 ECharts 绘制
    auxData: [],         // [[Number(ms), Number], ...] 辅助列绘制
    auxData2: [],        // [[Number(ms), Number], ...] 第二辅助列绘制
    isEvent: [],         // Boolean[]
    eventType: [],       // 'load'|'unload'|null
    stableFlags: [],     // Boolean[] true=平稳(噪声)
    stableRanges: [],    // [[startMs,endMs], ...]
    events: [],          // [{type,t,from,to,mag}] 聚合后的事件段
    stats: null,
    colCount: 0,
    source: 'xlsx',      // 'xlsx' | 'csv'：解析来源；CSV 走轻量文本解析以避开 XLSX 巨型对象 OOM
    header: null,        // 表头行（Array）或 null；列下拉标签共用，替代 rows[0]
    csvLines: null,      // CSV 原始行数组（字符串）；改列时重解析用，XLSX 路径恒为 null
    csvDelimiter: ','    // 文本数据实际分隔符（自动识别：逗号 / Tab / 分号 / 竖线）
  };

  var chart = null;

  // 坐标轴默认上下界：按数据跨度自适应选「好看」的台阶（1/2/5 × 10^k），
  // 再左右各留 2% 余量。关键：负值必须继续往下/往上取整，
  // 不能像旧版那样 v<=0 一律返回 0，否则负值数据（如流量 -0.007）会被坐标轴整段裁掉。
  function niceStep(span) {
    if (!(span > 0) || !isFinite(span)) return 1;
    var raw = span / 6;                       // 目标约 6 段刻度
    var mag = Math.pow(10, Math.floor(Math.log10(raw)));
    var n = raw / mag;
    var mult = n <= 1 ? 1 : n <= 2 ? 2 : n <= 5 ? 5 : 10;
    return mult * mag;
  }
  function roundToStep(v, step, dir) {
    if (!isFinite(v)) return v;
    if (!(step > 0)) step = 1;
    return (dir === 'up' ? Math.ceil(v / step) : Math.floor(v / step)) * step;
  }
  // 坐标轴标签小数位：由台阶大小决定（台阶 0.002 → 3 位；台阶 2 → 0 位）
  function stepDecimals(step) {
    if (!(step > 0)) return 2;
    var d = -Math.floor(Math.log10(step));
    return Math.max(0, Math.min(6, d));
  }

  // 大时间缺口断线：相邻两点间隔超过「中位采样间隔 × 60（至少 1 分钟）」时，
  // 在两点之间插入一个空值点。ECharts 默认 connectNulls:false，折线在此断开，
  // 不会再把相隔几十分钟/几小时的两个点连成一条误导性的长直线。
  function gapThreshold(data) {
    var gaps = [];
    for (var i = 1; i < data.length; i++) {
      var d = data[i][0] - data[i - 1][0];
      if (d > 0) gaps.push(d);
    }
    if (!gaps.length) return Infinity;
    gaps.sort(function (a, b) { return a - b; });
    var median = gaps[Math.floor(gaps.length / 2)];
    return Math.max(median * 60, 60000);   // 至少 1 分钟
  }
  // 最小缩放时间跨度（ms）：≈2 个采样间隔，防止超深放大到窗口内无点的退化状态。
  // 抽样估算中位数间隔，不排序全量数据，百万点也只 O(2000)。
  function minZoomSpan() {
    var n = state.parsed.length;
    if (n < 2) return 1;
    var step = Math.max(1, Math.floor(n / 2000));
    var gaps = [];
    for (var i = step; i < n; i += step) {
      var d = (state.parsed[i].t.getTime() - state.parsed[i - step].t.getTime()) / step;
      if (d > 0) gaps.push(d);
    }
    if (!gaps.length) return 1;
    gaps.sort(function (a, b) { return a - b; });
    return Math.max(1, Math.ceil(gaps[Math.floor(gaps.length / 2)] * 2));
  }

  function splitByGaps(data, threshold) {
    if (!isFinite(threshold) || data.length < 2) return data;
    var out = [];
    for (var i = 0; i < data.length; i++) {
      out.push(data[i]);
      if (i < data.length - 1 && data[i + 1][0] - data[i][0] > threshold) {
        out.push([data[i + 1][0], null]);   // 空值点 → 折线断开
      }
    }
    return out;
  }

  // 解析基准重量：按基准时间在 parsed 里取最近数据点的重量（基准重量 = 基准时间的重量）
  function resolveBaseline() {
    if (state.weightCol < 0 || !state.showBaseLine || state.baselineTime == null || !state.parsed.length) return null;
    var target = state.baselineTime.getTime();
    var idx = nearestIndexByTime(target);   // 二分取最近点，替代 O(n) 线性扫描（每次 tooltip 都会调用）
    if (idx < 0) return null;
    return state.parsed[idx].w;
  }

  // 退出点选模式（恢复默认光标）
  function disablePick() {
    state.pickMode = false;
    if (chart) { try { chart.getZr().setCursorStyle('default'); } catch (e) { } }
  }

  // ---------- 变化速率点选模式（点前后两个点）----------
  function showRateMark(pt) {
    var host = $('chart');
    if (!host) return;
    host.style.position = 'relative';
    var el = $('rateMark');
    if (!el) {
      el = document.createElement('div');
      el.id = 'rateMark';
      el.style.cssText = 'position:absolute; width:10px; height:10px; border-radius:50%;'
        + 'border:2px solid #2f6fed; background:#fff; pointer-events:none; z-index:5;'
        + 'margin-left:-7px; margin-top:-7px;';
      host.appendChild(el);
    }
    try {
      var pp = chart.convertToPixel({ gridIndex: 0 }, [pt.t.getTime(), pt.w]);
      if (!pp) return;
      el.style.display = 'block';
      el.style.left = pp[0] + 'px';
      el.style.top = pp[1] + 'px';
    } catch (e) { }
  }
  function hideRateMark() {
    var el = $('rateMark');
    if (el) el.style.display = 'none';
  }
  function enableRate() {
    if (!chart || !state.parsed.length || state.weightCol < 0) return;
    disablePick();
    state.rateMode = true;
    state.ratePick1 = null;
    try { chart.getZr().setCursorStyle('crosshair'); } catch (e) { }
  }
  function disableRate(keepRange) {
    state.rateMode = false;
    state.ratePick1 = null;
    hideRateMark();
    if (chart) { try { chart.getZr().setCursorStyle('default'); } catch (e) { } }
    if (!keepRange) {
      state.rateRange = null;            // 取消/退出 → 恢复当前缩放窗口的速率
      if (state.parsed.length) renderStats(getCurrentRange());
    }
  }
  // 点选速率端点：换算成时间 → 取最近数据点；第一次点记起点并打标记，第二次点算速率
  function pickRateAt(px, py) {
    if (!chart || !state.parsed.length) return;
    if (!chart.containPixel({ gridIndex: 0 }, [px, py])) return;
    var v = chart.convertFromPixel({ gridIndex: 0 }, [px, py]);
    if (!v || !isFinite(+v[0])) return;
    var tms = +v[0];
    var idx = nearestIndexByTime(tms);
    if (idx < 0) return;
    var best = state.parsed[idx];
    if (!state.ratePick1) {
      state.ratePick1 = best;
      showRateMark(best);
      return;
    }
    var p1 = state.ratePick1;
    if (p1 === best) return;             // 点了同一个点，忽略
    state.ratePick1 = null;
    hideRateMark();
    state.rateRange = {
      t1: Math.min(p1.t.getTime(), best.t.getTime()),
      t2: Math.max(p1.t.getTime(), best.t.getTime())
    };
    disableRate(true);                   // 退出点选模式但保留结果
    renderStats(getCurrentRange());
  }
  // 按时间范围取首末数据点，算速率 = Δ重量 / Δ时间(min)；返回 {rate,dw,mins,first,last} 或 null
  function calcRate(t1ms, t2ms) {
    if (!state.parsed.length) return null;
    var lo = Math.min(t1ms, t2ms), hi = Math.max(t1ms, t2ms);
    var first = null, last = null;
    for (var i = 0; i < state.parsed.length; i++) {
      var ms = state.parsed[i].t.getTime();
      if (ms < lo) continue;
      if (ms > hi) break;
      if (!first) first = state.parsed[i];
      last = state.parsed[i];
    }
    if (!first || !last || first === last) return null;
    var mins = (last.t.getTime() - first.t.getTime()) / 60000;
    if (!(mins > 0)) return null;
    var dw = last.w - first.w;
    return { rate: dw / mins, dw: dw, mins: mins, first: first, last: last };
  }
  // 「变化速率」单位换算：内部统一按 kg/min 存储，显示时按 state.rateUnit 换算
  // 支持单位与循环顺序：kg/s → kg/min → g/s（点击统计面板速率卡片切换）
  var RATE_UNITS = ['kg/s', 'kg/min', 'g/s'];
  function formatRateVal(ratePerMin) {
    var u = state.rateUnit || 'kg/s';
    var v = ratePerMin;
    if (u === 'kg/s') v = ratePerMin / 60;
    else if (u === 'g/s') v = ratePerMin * 1000 / 60;
    else u = 'kg/min';
    var s = v >= 0 ? '+' : '';
    return s + v.toFixed(3) + ' ' + u;
  }
  function cycleRateUnit() {
    var i = RATE_UNITS.indexOf(state.rateUnit || 'kg/s');
    state.rateUnit = RATE_UNITS[(i + 1) % RATE_UNITS.length];
  }
  function rateValHtml(r, color) {
    return '<span style="color:' + color + ';">' + formatRateVal(r.rate) + '</span>';
  }

  // 进入点选模式：光标变十字，等待用户在图上点击
  function enablePick() {
    if (!chart || !state.parsed.length || state.weightCol < 0) return;
    state.pickMode = true;
    try { chart.getZr().setCursorStyle('crosshair'); } catch (e) { }
  }

  // 在图上按像素位置点选基准：换算成时间 → 取最近数据点 → 基准时间 = 该点时间
  function pickBaselineAt(px, py) {
    if (!chart || !state.parsed.length) return;
    if (!chart.containPixel({ gridIndex: 0 }, [px, py])) return;   // 只在网格区内响应，避开工具栏/坐标轴
    var v = chart.convertFromPixel({ gridIndex: 0 }, [px, py]);
    if (!v || !isFinite(+v[0])) return;
    var tms = +v[0];
    var idx = nearestIndexByTime(tms);
    if (idx < 0) return;
    var best = state.parsed[idx];
    state.baselineTime = best.t;
    state.showBaseLine = true;
    disablePick();
    renderChart(true);
  }

  // ---------- 工具函数 ----------
  function $(id) { return document.getElementById(id); }

  function colLetter(c) {
    var s = '';
    c = c + 1;
    while (c > 0) {
      var m = (c - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      c = Math.floor((c - 1) / 26);
    }
    return s;
  }

  function pad(n) { return n < 10 ? '0' + n : '' + n; }

  function formatTime(d) {
    return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()) +
      ' ' + pad(d.getHours()) + ':' + pad(d.getMinutes()) + ':' + pad(d.getSeconds());
  }
  // 相对时间轴：固定本地零点作基准日，时间只表达「距首点的相对偏移」，不绑真实日历。
  // 首点 +00:00:00，跨午夜顺延后自然出现 +25:00:00 等，跨缩放/跨天打开结果完全一致。
  var REL_EPOCH = new Date(2000, 0, 1, 0, 0, 0).getTime();
  var DAY_MS = 86400000;
  var REL_TIME_RE = /^(\d{1,3}):(\d{2})(?::(\d{2})(?:\.(\d{1,3}))?)?$/;
  function parseRelTimeMs(v) {
    if (v == null) return null;
    var s = String(v).trim().replace(/^\+/, '');
    var m = REL_TIME_RE.exec(s);
    if (!m) return null;
    var h = +m[1], mi = +m[2], sec = m[3] ? +m[3] : 0;
    if (mi >= 60 || sec >= 60) return null;
    var ms = m[4] ? +m[4] + new Array(4 - m[4].length).join('0') : 0;
    return ((h * 60 + mi) * 60 + sec) * 1000 + ms;
  }
  function formatRelOffset(ms) {
    var off = Math.max(0, Math.round((ms - REL_EPOCH) / 1000));
    var h = Math.floor(off / 3600), m = Math.floor((off % 3600) / 60), s = off % 60;
    return '+' + pad(h) + ':' + pad(m) + ':' + pad(s);
  }
  function displayTime(ms) {
    return ms == null || !isFinite(ms) ? '—'
      : (state.relativeTime ? formatRelOffset(ms) : formatTime(new Date(ms)));
  }

  // 非标时间自动修复：31/12/2026 9.32.37 AM、12/31/2026 09:32:37 PM、2026-12-31 9.32.37 等
  // 兼容 . / - 分隔的日期与时.分.秒、AM/PM 12 小时制、可选毫秒；dmy=true 按日/月/年，false 按月/日/年
  var NONSTD_RE = /^(\d{1,4})[\/\-.](\d{1,2})[\/\-.](\d{1,4})(?:[ T]+(\d{1,2})[.:](\d{1,2})(?:[.:](\d{1,2})(?:[.](\d{1,3}))?)?\s*(AM|PM|am|pm)?)?$/;
  function parseNonStdTime(s, dmy) {
    var m = NONSTD_RE.exec(s);
    if (!m) return null;
    var p1 = +m[1], p2 = +m[2], p3 = +m[3], y, mo, d;
    if (p1 >= 1000) { y = p1; mo = p2; d = p3; }
    else if (p3 >= 1000) {
      y = p3;
      if (dmy === false) { mo = p1; d = p2; }
      else { mo = p2; d = p1; }
    } else return null;
    if (y < 100) y += (y < 70 ? 2000 : 1900);
    var h = m[4] ? +m[4] : 0, mi = m[5] ? +m[5] : 0, sec = m[6] ? +m[6] : 0;
    var ms = m[7] ? +m[7] + new Array(4 - m[7].length).join('0') : 0;
    var ap = m[8];
    if (ap) {
      if (h < 1 || h > 12) return null;
      if (ap.toUpperCase() === 'AM') { if (h === 12) h = 0; }
      else if (h !== 12) h += 12;
    }
    if (mo < 1 || mo > 12 || d < 1 || d > 31 || h > 23 || mi > 59 || sec > 59) return null;
    var dt = new Date(y, mo - 1, d, h, mi, sec, ms);
    if (dt.getFullYear() !== y || dt.getMonth() !== mo - 1 || dt.getDate() !== d) return null;
    return dt;
  }

  // 从整列抽样推断日/月顺序：出现第一段 >12 即 DMY，第二段 >12 即 MDY；全 ≤12 时默认 DMY
  function detectDateOrder(getRow, start, end, tCol) {
    for (var i = start; i < end && i < start + 300; i++) {
      var r = getRow(i);
      if (!r || r[tCol] == null) continue;
      var m = NONSTD_RE.exec(String(r[tCol]).trim());
      if (!m) continue;
      if (+m[1] > 12) return true;
      if (+m[2] > 12) return false;
    }
    return true;
  }

  // Excel 时间序列化 / 字符串 / Date 统一解析为 Date
  function parseTime(v, dmy) {
    if (v == null || v === '') return null;
    if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
    if (typeof v === 'number') {
      // Excel 序列号（含日期+时间的小数），1900 日期系统
      if (v > 0 && v < 100000) return new Date((v - 25569) * 86400000);
      var d = new Date(v);
      return isNaN(d.getTime()) ? null : d;
    }
    if (typeof v === 'string') {
      var s = v.trim();
      // 非标格式优先于 Date 构造，避免引擎按美式 MDY 误读
      var ns = parseNonStdTime(s, dmy !== false);
      if (ns) return ns;
      var d2 = new Date(s);
      if (!isNaN(d2.getTime())) return d2;
      var m = /^(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?$/.exec(s);
      if (m) {
        var base = new Date();
        base.setHours(0, 0, 0, 0);
        base.setHours(+m[1], +m[2], m[3] ? +m[3] : 0, 0);
        return base;
      }
      return null;
    }
    return null;
  }

  function parseWeight(v) {
    if (v == null) return NaN;
    if (typeof v === 'number') return v;
    var s = String(v).trim().replace(/,/g, '');
    if (s === '') return NaN;
    return parseFloat(s);
  }

  function colLabel(c) {
    if (state.hasHeader && state.header && state.header[c] != null && String(state.header[c]).trim() !== '') {
      return colLetter(c) + ' · ' + String(state.header[c]).trim();
    }
    return colLetter(c);
  }

  // ---------- 数据解析 ----------
  function showFileName(name) {
    var box = $('fileName');
    var hint = $('dropHint');
    if (!box) return;
    if (name) {
      $('fileNameVal').textContent = name;
      box.style.display = '';
      if (hint) hint.classList.add('hidden');
    } else {
      box.style.display = 'none';
      if (hint) hint.classList.remove('hidden');
    }
  }

  function handleFile(file) {
    showFileName(file && file.name ? file.name : null);
    var reader = new FileReader();
    reader.onload = function (e) {
      cachePut(file);   // 存入最近文件缓存（IndexedDB，最多 10 个）
      parseWorkbook(e.target.result, file && file.name ? file.name : '');
    };
    reader.onerror = function () {
      logDrag('✗ 文件读取失败（FileReader error）', true);
      alert('文件读取失败，请确认文件未被其他程序占用后重试。');
    };
    try {
      reader.readAsArrayBuffer(file);
    } catch (err) {
      logDrag('✗ readAsArrayBuffer 异常：' + err.message, true);
      alert('文件读取失败：' + err.message);
    }
  }

  // 从缓存加载：blob → ArrayBuffer → 走同一套解析流程，无需重新选择文件
  function loadFromCache(rec) {
    if (!rec || !rec.blob) return;
    showFileName(rec.name);
    try {
      rec.blob.arrayBuffer().then(function (buf) {
        parseWorkbook(buf, rec.name);
      }).catch(function (err) {
        alert('读取缓存文件失败：' + err.message);
      });
    } catch (e) {
      alert('读取缓存文件失败：' + e.message);
    }
  }

  function parseWorkbook(buf, name) {
    // CSV（含巨文件）：不走 XLSX.read（会把上百 MB 全解析成巨型 worksheet 对象导致 OOM），改用轻量文本解析
    if (isCsvFile(name, buf)) { parseCsv(buf, name); return; }
    try {
      var wb = XLSX.read(buf, { type: 'array', cellDates: true });
      state.workbook = wb;
      var names = wb.SheetNames;
      if (names.length > 1) {
        var sel = $('sheet');
        sel.innerHTML = '';
        names.forEach(function (n) {
          var o = document.createElement('option');
          o.value = n; o.textContent = n;
          sel.appendChild(o);
        });
        $('sheetField').style.display = '';
      } else {
        $('sheetField').style.display = 'none';
      }
      loadSheet(names[0]);
      logDrag('✓ 解析完成：' + name);
    } catch (err) {
      logDrag('✗ 解析失败：' + err.message, true);
      alert('读取文件失败：' + err.message);
    }
  }

  // ---------- CSV 轻量解析（纯性能优化：绕开 XLSX，避免巨文件 OOM） ----------
  function isCsvFile(name, buf) {
    // 二进制工作簿魔数优先：ZIP（PK\x03\x04，xlsx/xlsm）或 OLE2（\xD0\xCF\x11\xE0，老 xls）
    // 注意 buf 是 ArrayBuffer，必须先包成 Uint8Array 才能按下标取字节（直接 buf[0] 恒为 undefined）
    var u8 = null;
    try { u8 = new Uint8Array(buf); } catch (e) { }
    if (u8 && u8.length >= 4) {
      if (u8[0] === 0x50 && u8[1] === 0x4B) return false;                       // "PK" → xlsx 等 ZIP 容器
      if (u8[0] === 0xD0 && u8[1] === 0xCF && u8[2] === 0x11 && u8[3] === 0xE0) return false;  // OLE2 → xls
    }
    // .csv / .txt / .tsv 都走轻量文本解析（Excel「文本(制表符分隔)」另存为 .txt 常见）
    if (name && /\.(csv|txt|tsv)$/i.test(name)) return true;
    // 扩展名是工作簿但魔数不匹配（文件损坏/伪造）：仍交给 XLSX.read 报错，不按文本解析
    if (name && /\.(xlsx|xlsm|xls|xlsb|ods)$/i.test(name)) return false;
    // 其余（含纯文本表格）按文本解析
    return true;
  }

  // 通用分隔文本行解析：支持逗号 / Tab / 分号 / 竖线，处理双引号转义
  // （"" 表示字面引号；引号内的分隔符保留，不被当作列分隔）
  // delim 省略时沿用 state.csvDelimiter（由 detectDelimiter 自动识别，默认逗号）
  function splitCsvLine(line, delim) {
    var d = delim || state.csvDelimiter || ',';
    var out = [], cur = '', inQ = false;
    for (var i = 0; i < line.length; i++) {
      var ch = line[i];
      if (inQ) {
        if (ch === '"') { if (line[i + 1] === '"') { cur += '"'; i++; } else inQ = false; }
        else cur += ch;
      } else {
        if (ch === '"') inQ = true;
        else if (ch === d) { out.push(cur); cur = ''; }
        else cur += ch;
      }
    }
    out.push(cur);
    return out;
  }

  // 统计一行中「引号外」的分隔符个数（引号内的逗号/Tab 不算列分隔）
  function countOutsideQuotes(line, d) {
    var n = 0, inQ = false;
    for (var i = 0; i < line.length; i++) {
      var ch = line[i];
      if (ch === '"') {
        if (inQ && line[i + 1] === '"') i++;
        else inQ = !inQ;
      } else if (!inQ && ch === d) n++;
    }
    return n;
  }

  // 自动识别分隔符：先看首行（表头或首条数据）引号外的分隔符数量，
  // 首行看不出来再用前 20 行累计。Excel 直接粘贴的文本是 Tab 分隔。
  function detectDelimiter(lines) {
    var delims = ['\t', ',', ';', '|'];
    var first = lines[0] || '';
    var counts = delims.map(function (d) { return countOutsideQuotes(first, d); });
    var idx = -1, best = 0, i;
    for (i = 0; i < delims.length; i++) {
      if (counts[i] > best) { best = counts[i]; idx = i; }
    }
    if (idx >= 0) {
      // Tab 与逗号同时出现时优先 Tab：Excel 粘贴板里逗号常是数字千分位（如 1,234）
      if (counts[0] > 0 && counts[1] > 0 && best === counts[1]) return '\t';
      return delims[idx];
    }
    var totals = [0, 0, 0, 0];
    var scan = Math.min(lines.length, 20);
    for (var j = 0; j < scan; j++) {
      for (var k = 0; k < delims.length; k++) totals[k] += countOutsideQuotes(lines[j], delims[k]);
    }
    idx = -1; best = 0;
    for (i = 0; i < delims.length; i++) {
      if (totals[i] > best) { best = totals[i]; idx = i; }
    }
    return idx >= 0 ? delims[idx] : ',';
  }

  function delimName(d) {
    if (d === '\t') return 'Tab';
    if (d === ',') return '逗号';
    if (d === ';') return '分号';
    if (d === '|') return '竖线';
    return d;
  }

  function guessCsvColumns(header) {
    var timeCol = -1, weightCol = -1, auxCol = -1;
    for (var c = 0; c < header.length; c++) {
      var h = String(header[c] || '').toLowerCase();
      if (timeCol < 0 && /时间|time/.test(h)) timeCol = c;
      if (weightCol < 0 && /重量|weight|重/.test(h)) weightCol = c;
    }
    if (timeCol < 0) timeCol = 0;
    if (weightCol < 0) weightCol = Math.min(1, header.length - 1);
    for (var c2 = 0; c2 < header.length; c2++) {
      if (c2 !== timeCol && c2 !== weightCol) { auxCol = c2; break; }
    }
    return { timeCol: timeCol, weightCol: weightCol, auxCol: auxCol };
  }

  function parseCsv(buf, name) {
    try {
      ingestCsvText(decodeTableText(buf), name);
    } catch (err) {
      logDrag('✗ CSV 解码失败：' + err.message, true);
      alert('读取文件失败：' + err.message);
    }
  }

  // 表格文本解码：先严格 UTF-8；含中文 GBK/GB18030 字节时严格模式必抛错，回退 GBK 再解
  // （国内 Excel 另存的 CSV 大多不带 BOM、是 GBK 编码，按 UTF-8 硬解会满屏乱码）
  function decodeTableText(buf) {
    var u8 = buf instanceof Uint8Array ? buf : new Uint8Array(buf);
    // UTF-8 BOM → 肯定是 UTF-8
    if (u8.length >= 3 && u8[0] === 0xEF && u8[1] === 0xBB && u8[2] === 0xBF) {
      return new TextDecoder('utf-8').decode(u8);
    }
    try {
      return new TextDecoder('utf-8', { fatal: true }).decode(u8);
    } catch (e) {
      try { return new TextDecoder('gb18030').decode(u8); }
      catch (e2) { return new TextDecoder('utf-8').decode(u8); }
    }
  }

  // 从剪贴板文本导入：Excel 选中单元格 Ctrl+C 后，剪贴板里是 Tab 分隔文本
  function parseCsvText(text, name) {
    ingestCsvText(text, name);
  }

  // 文件与剪贴板共用的文本表格解析入口
  function ingestCsvText(text, name) {
    try {
      if (text.charCodeAt(0) === 0xFEFF) text = text.slice(1);   // 去 BOM
      var lines = text.split(/\r?\n/);
      text = null;   // 释放原始字符串，仅保留行数组
      while (lines.length && lines[lines.length - 1].trim() === '') lines.pop();
      if (!lines.length) { alert('数据为空'); return; }
      var delim = detectDelimiter(lines);
      state.csvDelimiter = delim;
      var header = splitCsvLine(lines[0], delim);
      var cc = header.length;
      var scan = Math.min(lines.length, 1000);
      for (var i = 1; i < scan; i++) { var cnt = splitCsvLine(lines[i], delim).length; if (cnt > cc) cc = cnt; }
      state.colCount = cc;
      var t0 = parseTime(header[0]);
      var w0 = parseWeight(header[1]);
      var guessHeader = (t0 == null && isNaN(w0));
      state.hasHeader = guessHeader;
      state.header = guessHeader ? header : null;
      state.csvLines = lines;
      state.source = 'csv';
      state.workbook = null;
      var g = guessCsvColumns(header);
      state.timeCol = g.timeCol;
      state.weightCol = g.weightCol;
      state.auxCol = g.auxCol;
      state.showBaseLine = false;
      state.baselineTime = null;
      disablePick();
      $('hasHeader').checked = guessHeader;
      buildColumnSelectors();
      $('timeCol').value = String(state.timeCol);
      $('weightCol').value = String(state.weightCol);
      $('auxCol').value = String(state.auxCol);
      state.auxCol2 = -1;
      $('auxCol2').value = '-1';
      state.trunc = null;        // 新数据集：截断状态一并清空
      state.truncTotal = null;
      state.pins = [];           // 新数据集：固定标点一并清空
      updateTruncHint();
      logDrag('✓ 解析完成：' + name + '（分隔符：' + delimName(delim) + '，' + lines.length + ' 行）');
      updateAll();
    } catch (err) {
      logDrag('✗ CSV 解析失败：' + err.message, true);
      alert('读取文件失败：' + err.message);
    }
  }

  // 统一构建 state.parsed（CSV 与 XLSX 共用）：
  // 先探测选中时间列是否全为纯 HH:mm:ss / mm:ss → 相对时间轴；
  // 相对模式按行序单调递增（回退即 +24h 顺延、同戳 +1ms 保序），不全局 sort；
  // 绝对日期模式保持原有 parseTime + sort 行为。时间随所选列动态重判。
  function buildParsedRows(getRow, start, end, tCol, wCol, aCol, a2Col) {
    var relative = true, seen = false;
    var offsets = [];
    for (var i = start; i < end && relative; i++) {
      var r0 = getRow(i);
      if (!r0) { offsets.push(null); continue; }
      var v0 = r0[tCol];
      if (v0 == null || v0 === '') { offsets.push(null); continue; }
      var off0 = parseRelTimeMs(v0);
      if (off0 == null) { relative = false; break; }
      offsets.push(off0); seen = true;
    }
    if (!seen) relative = false;
    state.relativeTime = relative;
    var dmy = state.dateOrder === 'mdy' ? false
            : state.dateOrder === 'dmy' ? true
            : detectDateOrder(getRow, start, end, tCol);
    state.nonStdFixed = 0;
    // 相对时间以首点为 +00:00:00：减去首点时钟偏移，格式化与截断输入都以此为零点
    var baseOff = 0;
    if (relative) {
      for (var b = 0; b < offsets.length; b++) {
        if (offsets[b] != null) { baseOff = offsets[b]; break; }
      }
    }

    var out = [], lastMs = null;
    for (var i = start; i < end; i++) {
      var r = getRow(i);
      if (!r) continue;
      var ms;
      if (relative) {
        var off = offsets[i - start];
        if (off == null) continue;
        ms = REL_EPOCH + off - baseOff;
        if (lastMs != null) {
          if (ms < lastMs) ms += DAY_MS;         // 源文件严格按时间序：回退即跨午夜顺延
          if (ms <= lastMs) ms = lastMs + 1;     // 同戳/残余倒退 +1ms 保序，防速率除零
        }
      } else {
        var rawT = r[tCol];
        var t = parseTime(rawT, dmy);
        if (t == null) continue;
        if (typeof rawT === 'string' && NONSTD_RE.test(rawT.trim())) state.nonStdFixed++;
        ms = t.getTime();
      }
      var w = wCol >= 0 ? parseWeight(r[wCol]) : null;
      if (wCol >= 0 && isNaN(w)) continue;
      var a = (aCol >= 0) ? parseWeight(r[aCol]) : null;
      var a2 = (a2Col >= 0) ? parseWeight(r[a2Col]) : null;
      out.push({
        t: new Date(ms), w: (wCol >= 0 && !isNaN(w)) ? w : null,
        a: (aCol >= 0 && !isNaN(a)) ? a : null,
        a2: (a2Col >= 0 && !isNaN(a2)) ? a2 : null
      });
      if (relative) lastMs = ms;
    }
    if (!relative) out.sort(function (a, b) { return a.t.getTime() - b.t.getTime(); });
    if (!relative && state.nonStdFixed > 0) {
      logDrag('✓ 已自动修复 ' + state.nonStdFixed + ' 行非标时间（' + (dmy ? '日/月/年' : '月/日/年') + '）');
    }
    state.parsed = applyTrunc(out);
  }

  // 从 CSV 行数组解析数据（仅取所选列），构建 state.parsed。改列时重复调用。
  function loadCsvData() {
    var lines = state.csvLines;
    if (!lines) return;
    buildParsedRows(
      function (i) { return splitCsvLine(lines[i], state.csvDelimiter); },
      state.hasHeader ? 1 : 0, lines.length,
      state.timeCol, state.weightCol, state.auxCol, state.auxCol2
    );
  }

  // 二分：数组内第一个时间 ≥ tms 的索引（-1 = 空数组）
  function nearestIdxIn(arr, tms) {
    if (!arr || !arr.length) return -1;
    var lo = 0, hi = arr.length - 1;
    while (lo < hi) {
      var mid = (lo + hi) >> 1;
      if (arr[mid].t.getTime() < tms) lo = mid + 1; else hi = mid;
    }
    return lo;
  }

  // 二分：[ms,...] 结构数组中距 tms 最近值的索引（-1 = 空数组）
  function nearestIdxInArr(arr, tms) {
    if (!arr || !arr.length) return -1;
    var lo = 0, hi = arr.length - 1;
    while (lo < hi) {
      var mid = (lo + hi) >> 1;
      if (arr[mid][0] < tms) lo = mid + 1; else hi = mid;
    }
    if (lo > 0 && Math.abs(arr[lo - 1][0] - tms) < Math.abs(arr[lo][0] - tms)) lo--;
    return lo;
  }

  // ---------- 悬浮框主体 HTML（tooltip 与 Shift+点击 固定标点共用） ----------
  function tipBodyHtml(time, wVal, aVal, a2Val) {
    var wActive = state.weightCol >= 0;
    var auxActive = state.auxCol >= 0;
    var aux2Active = state.auxCol2 >= 0;
    var aux1Nm = state.aux1Name || '辅助1';
    var aux2Nm = state.aux2Name || '辅助2';
    var html = '<div style="min-width:120px;">' +
      '<div style="color:#6b7686;">' + time + '</div>';
    if (wActive) {
      html += '<div style="margin-top:4px;"><i style="display:inline-block;width:8px;height:8px;border-radius:2px;background:#2f6fed;margin-right:6px;"></i>重量' + (wVal != null ? '：<b>' + wVal + ' kg</b>' : '') + '</div>';
    }
    if (auxActive) {
      html += '<div style="margin-top:3px;"><i style="display:inline-block;width:8px;height:8px;border-radius:2px;background:rgba(255,122,26,0.5);margin-right:6px;"></i>' + aux1Nm + (aVal != null ? '：<b>' + aVal + '</b>' : '') + '</div>';
    }
    if (aux2Active) {
      html += '<div style="margin-top:3px;"><i style="display:inline-block;width:8px;height:8px;border-radius:2px;background:rgba(47,158,111,0.75);margin-right:6px;"></i>' + aux2Nm + (a2Val != null ? '：<b>' + a2Val + '</b>' : '') + '</div>';
    }
    // 基准线：差值 = 悬浮处重量 − 基准线重量（正红负绿）
    // 偏差比例 = (|差值| − 设定重量) / 设定重量
    // 排版：基准 / 差值 / 偏差 各占一行，避免挤在一行看不全
    var bw = resolveBaseline();
    if (bw != null && wVal != null) {
      var curW = parseFloat(wVal);
      var diff = curW - bw;
      var dc = diff >= 0 ? '#e0533d' : '#2f9e6f';   // 正红负绿
      var sign = diff >= 0 ? '+' : '';
      var rows = '<div>基准 ' + bw.toFixed(3) + ' kg<span style="color:#9aa3b2;">（' + displayTime(state.baselineTime) + '）</span></div>';
      if (state.setWeight != null && !isNaN(state.setWeight) && state.setWeight !== 0) {
        var gap = Math.abs(diff) - state.setWeight;
        var gsign = gap >= 0 ? '+' : '';
        var ratio = (Math.abs(diff) - state.setWeight) / state.setWeight;
        var rsign = ratio >= 0 ? '+' : '';
        // 设定 / 差值 / 差距 / 偏差 分两列显示
        rows += '<div style="display:flex; gap:18px; margin-top:4px;">'
          + '<div style="flex:1;">设定 <b>' + state.setWeight.toFixed(3) + ' kg</b></div>'
          + '<div style="flex:1;">差值 <b style="color:' + dc + ';">' + sign + diff.toFixed(3) + ' kg</b></div>'
          + '</div>';
        rows += '<div style="display:flex; gap:18px; margin-top:3px;">'
          + '<div style="flex:1;">差距 <b>' + gsign + gap.toFixed(3) + ' kg</b></div>'
          + '<div style="flex:1;">偏差 <b>' + rsign + (ratio * 100).toFixed(3) + '%</b></div>'
          + '</div>';
      } else {
        rows += '<div style="margin-top:3px;">差值 <b style="color:' + dc + ';">' + sign + diff.toFixed(3) + ' kg</b></div>';
      }
      html += '<div style="margin-top:4px; border-top:1px dashed #e4e8f0; padding-top:4px;">' + rows + '</div>';
    }
    html += '</div>';
    return html;
  }

  // ---------- Shift+点击 固定标点 ----------
  // 在图上按住 Shift 点击：竖线 + 悬浮信息常驻（按固定时刻取最近数据点重建内容），
  // 可连续打多个（上限 pinsMax，超出移除最早）。双击图表空白区域或点「清除标点」全部移除。
  // 缩放时竖线跟随（数据坐标），悬浮框位置同步。
  function pinAt(px, py) {
    if (!chart || !state.displayData.length) return;
    try { if (!chart.containPixel({ gridIndex: 0 }, [px, py])) return; } catch (e) { }
    var v;
    try { v = chart.convertFromPixel({ gridIndex: 0 }, [px, py]); } catch (e) { return; }
    if (!v || v[0] == null || isNaN(v[0])) return;
    state.pins.push({ t: v[0] });
    if (state.pins.length > state.pinsMax) state.pins.shift();
    renderChart(true);
  }
  function clearPin() {
    if (!state.pins.length) return;
    state.pins = [];
    renderChart(true);
  }
  function hidePinTip() {
    var el = $('pinTips');
    if (el) { el.innerHTML = ''; }
  }
  // 重算全部固定标点悬浮框：内容（固定时刻最近数据点）+ 位置（固定时刻像素 x，缩放后跟随）
  function updatePinTip() {
    var wrap = $('pinTips');
    if (!wrap) return;
    if (!state.pins.length || !chart || !state.displayData.length) { hidePinTip(); return; }
    var html = '';
    for (var k = 0; k < state.pins.length; k++) {
      var px;
      try { px = chart.convertToPixel({ gridIndex: 0 }, [state.pins[k].t, 0])[0]; } catch (e) { continue; }
      if (px == null || !isFinite(px)) continue;
      // 各取固定时刻最近的数据点（重量/辅助1/辅助2 时间戳一致，分别二分）
      var wi = nearestIdxInArr(state.displayData, state.pins[k].t);
      var wVal = (wi >= 0 && state.displayData[wi][1] != null && !isNaN(state.displayData[wi][1])) ? (+state.displayData[wi][1]).toFixed(3) : null;
      var aVal = null, a2Val = null;
      if (state.auxCol >= 0 && state.auxData && state.auxData.length) {
        var ai = nearestIdxInArr(state.auxData, state.pins[k].t);
        if (ai >= 0 && state.auxData[ai][1] != null && !isNaN(state.auxData[ai][1])) aVal = (+state.auxData[ai][1]).toFixed(3);
      }
      if (state.auxCol2 >= 0 && state.auxData2 && state.auxData2.length) {
        var a2i = nearestIdxInArr(state.auxData2, state.pins[k].t);
        if (a2i >= 0 && state.auxData2[a2i][1] != null && !isNaN(state.auxData2[a2i][1])) a2Val = (+state.auxData2[a2i][1]).toFixed(3);
      }
      var time = displayTime(state.pins[k].t);
      html += '<div class="pin-tip">' +
        '<div class="cap">📌 标点' + (state.pins.length > 1 ? ' ' + (k + 1) : '') + ' · ' + time + '</div>' +
        tipBodyHtml(time, wVal, aVal, a2Val) +
        '</div>';
    }
    wrap.innerHTML = html;
    // 位置：各自竖线右侧 12px，顶部 40px；横向重叠时依次右移，超出右边缘回退到左侧/边缘
    var kids = wrap.children;
    var placed = [];   // {px, w}
    for (var j = 0; j < kids.length; j++) {
      var el = kids[j];
      var px2 = null;
      try { px2 = chart.convertToPixel({ gridIndex: 0 }, [state.pins[j].t, 0])[0]; } catch (e) { }
      if (px2 == null || !isFinite(px2)) px2 = 0;
      var left = px2 + 12;
      // 与左侧已放置的悬浮框重叠 → 依次右移
      for (var q = 0; q < placed.length; q++) {
        if (left < placed[q].left + placed[q].w + 8 && left + el.offsetWidth + 8 > placed[q].left) {
          left = placed[q].left + placed[q].w + 8;
        }
      }
      var cw2 = wrap.parentNode ? wrap.parentNode.clientWidth : 0;
      var w2 = el.offsetWidth;
      if (cw2 && left + w2 > cw2 - 8) left = Math.max(8, cw2 - w2 - 8);
      if (left < 8) left = 8;
      placed.push({ left: left, w: w2 });
      el.style.left = left + 'px';
      el.style.top = '40px';
    }
  }

  // ---------- 数据截断 ----------
  // 解析层生效：trunc 激活时只保留 [t1,t2] 内的点，区间外的数据直接丢弃，
  // 不参与图形绘制、统计、预览、速率等任何后续操作
  function applyTrunc(arr) {
    if (!state.trunc || !arr.length) return arr;
    var lo = nearestIdxIn(arr, state.trunc.t1);
    var hi = nearestIdxIn(arr, state.trunc.t2);
    if (hi >= 0 && hi < arr.length && arr[hi].t.getTime() <= state.trunc.t2) hi++;
    if (lo < 0) lo = 0;
    if (hi < lo) hi = lo;
    return arr.slice(lo, hi);
  }
  // 执行截断：t1/t2 可为 null（= 数据头/尾）；截断后缩放复位到全量（= 保留段）
  function doTruncate(t1, t2) {
    if (!state.parsed.length) return;
    var t0 = state.parsed[0].t.getTime();
    var tn = state.parsed[state.parsed.length - 1].t.getTime();
    if (t1 == null) t1 = t0;
    if (t2 == null) t2 = tn;
    if (t1 < t0) t1 = t0;
    if (t2 > tn) t2 = tn;
    if (!(t1 < t2)) { alert('截取区间无效：起始时间必须早于结束时间'); return; }
    state.truncTotal = state.parsed.length;   // 截断前点数
    state.trunc = { t1: t1, t2: t2 };
    updateAll(false);                          // 重解析并应用截断，缩放回全量
  }
  function cancelTrunc() {
    if (!state.trunc) return;
    state.trunc = null;
    state.truncTotal = null;
    updateTruncHint();
    updateAll(false);
  }
  // 按时间模式切换截断输入框：相对时间用 HH:mm:ss 文本，绝对日期沿用 datetime-local
  function syncTruncInputs() {
    var s = $('truncStart'), e = $('truncEnd');
    if (!s || !e) return;
    var rel = state.relativeTime;
    var want = rel ? 'text' : 'datetime-local';
    if (s.type !== want) {
      s.type = want; e.type = want;
      s.value = ''; e.value = '';
    }
    if (rel) {
      s.placeholder = '00:00:00'; e.placeholder = '00:00:00';
      s.title = '截取起点（相对时间 HH:mm:ss 或 mm:ss，留空 = 数据头）';
      e.title = '截取终点（相对时间 HH:mm:ss 或 mm:ss，留空 = 数据尾）';
    } else {
      s.placeholder = ''; e.placeholder = '';
      s.title = '截取起点（留空 = 数据头）';
      e.title = '截取终点（留空 = 数据尾）';
    }
  }
  function parseTruncRel(s) {
    var off = parseRelTimeMs(s);
    return off == null ? NaN : REL_EPOCH + off;
  }
  function updateTruncHint() {
    syncTruncInputs();
    var el = $('truncHint');
    if (!el) return;
    if (!state.trunc) { el.style.display = 'none'; el.innerHTML = ''; return; }
    var kept = state.parsed.length;
    // 紧凑文案：显示在「数据截断」组内，不再独占一行
    el.innerHTML = '<b style="color:#e0533d;">✂ 已截断</b> ' +
      displayTime(state.trunc.t1) + ' ~ ' + displayTime(state.trunc.t2) +
      ' · 保留 <b>' + kept.toLocaleString() + '</b>/' +
      (state.truncTotal != null ? state.truncTotal.toLocaleString() : '—') + ' 点';
    el.style.display = '';
  }
  // 取点用：时间上离 tms 最近的点索引（替代 O(n) 线性扫描）
  function nearestIndexByTime(tms) {
    var a = state.parsed;
    var idx = nearestIdxIn(a, tms);
    if (idx < 0) return -1;
    if (idx > 0 && Math.abs(a[idx - 1].t.getTime() - tms) <= Math.abs(a[idx].t.getTime() - tms)) idx--;
    return idx;
  }

  // ---------- 最近文件缓存（IndexedDB，最多 10 个，存原始文件字节） ----------
  var RECENT_MAX = 10;
  var recentDb = null;
  var recentMem = [];   // IndexedDB 不可用时的会话内兜底

  function recentOpen(cb) {
    if (recentDb) return cb(recentDb);
    try {
      if (!window.indexedDB) return cb(null);
      var done = false;
      var finish = function (db) { if (!done) { done = true; cb(db); } };
      var req = indexedDB.open('weightchart-cache', 1);
      req.onupgradeneeded = function (e) {
        var db = e.target.result;
        if (!db.objectStoreNames.contains('files')) db.createObjectStore('files', { keyPath: 'id' });
      };
      req.onsuccess = function (e) { recentDb = e.target.result; finish(recentDb); };
      req.onerror = function () { finish(null); };
      req.onblocked = function () { finish(null); };
      // file:// 等环境下 IndexedDB 可能既不 success 也不 error：超时退回内存兜底
      setTimeout(function () { finish(recentDb || null); }, 1200);
    } catch (e) { cb(null); }
  }

  function cachePut(file) {
    if (!file || !file.name) return;
    var rec = {
      id: file.name + '|' + file.size + '|' + (file.lastModified || 0),
      name: file.name, size: file.size || 0, lastModified: file.lastModified || 0,
      time: Date.now(), blob: file
    };
    recentOpen(function (db) {
      if (!db) {
        recentMem = recentMem.filter(function (r) { return r.id !== rec.id; });
        recentMem.unshift(rec);
        recentMem = recentMem.slice(0, RECENT_MAX);
        return;
      }
      try {
        var tx = db.transaction('files', 'readwrite');
        var st = tx.objectStore('files');
        st.put(rec);
        var gq = st.getAll();
        gq.onsuccess = function () {
          var all = (gq.result || []).sort(function (a, b) { return b.time - a.time; });
          for (var i = RECENT_MAX; i < all.length; i++) st.delete(all[i].id);   // 只留最近 10 个
        };
      } catch (e) { }
    });
  }

  function recentList(cb) {
    recentOpen(function (db) {
      if (!db) { cb(recentMem.slice()); return; }
      try {
        var gq = db.transaction('files').objectStore('files').getAll();
        gq.onsuccess = function () {
          cb((gq.result || []).sort(function (a, b) { return b.time - a.time; }).slice(0, RECENT_MAX));
        };
        gq.onerror = function () { cb([]); };
      } catch (e) { cb([]); }
    });
  }

  // 清空最近文件缓存（IndexedDB + 内存兜底）
  function cacheClear(done) {
    recentOpen(function (db) {
      if (db) {
        try {
          var tx = db.transaction('files', 'readwrite');
          tx.objectStore('files').clear();
        } catch (e) { }
      }
      recentMem = [];
      if (done) done();
    });
  }

  function renderRecentMenu() {
    var menu = $('recentMenu');
    if (!menu) return;
    recentList(function (list) {
      if (!list.length) {
        menu.innerHTML = '<div class="recent-empty">暂无最近文件</div>';
        return;
      }
      menu.innerHTML = list.map(function (r, idx) {
        var kb = r.size >= 1048576 ? (r.size / 1048576).toFixed(1) + ' MB'
               : Math.max(1, Math.round((r.size || 0) / 1024)) + ' KB';
        var d = new Date(r.time || 0);
        var when = r.lastModified ? new Date(r.lastModified).toLocaleDateString('zh-CN') + ' · ' : '';
        var cached = isNaN(d.getTime()) ? '' : pad(d.getMonth() + 1) + '-' + pad(d.getDate()) + ' ' + pad(d.getHours()) + ':' + pad(d.getMinutes());
        var safeName = String(r.name).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
        return '<button type="button" class="recent-item" data-idx="' + idx + '" title="' + safeName + '">'
          + '<div class="n">' + safeName + '</div>'
          + '<div class="m">' + kb + ' · ' + when + '缓存于 ' + cached + '</div></button>';
      }).join('')
        + '<button type="button" class="recent-clear" title="清空 IndexedDB 中的最近文件缓存">清除历史（' + list.length + ' 个）</button>';
      var items = menu.querySelectorAll('.recent-item');
      for (var i = 0; i < items.length; i++) {
        (function (el) {
          el.addEventListener('click', function () {
            menu.style.display = 'none';
            var rb = $('recentBtn'); if (rb) rb.setAttribute('aria-expanded', 'false');
            recentList(function (list2) {
              var rec = list2[+el.getAttribute('data-idx')];
              if (rec) loadFromCache(rec);
            });
          });
        })(items[i]);
      }
      // 清除历史入口（确认后清空，菜单显示「暂无最近文件」）
      var clr = menu.querySelector('.recent-clear');
      if (clr) {
        clr.addEventListener('click', function (e) {
          e.stopPropagation();
          if (!window.confirm('确定清除全部最近文件缓存吗？（共 ' + list.length + ' 个，清除后需重新选择文件）')) return;
          cacheClear(function () {
            menu.style.display = 'none';
            var rb = $('recentBtn'); if (rb) rb.setAttribute('aria-expanded', 'false');
          });
        });
      }
    });
  }

  function loadSheet(name) {
    if (!state.workbook) return;
    var ws = state.workbook.Sheets[name];
    // raw:true + cellDates:true -> 日期是 Date，数字保留完整精度
    var rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true, blankrows: false });
    while (rows.length && rows[rows.length - 1].every(function (c) { return c == null || c === ''; })) rows.pop();
    state.rows = rows;

    var cc = 0;
    rows.forEach(function (r) { if (r && r.length > cc) cc = r.length; });
    state.colCount = cc;
    state.source = 'xlsx';
    state.csvLines = null;
    if (rows.length) {
      var t0 = parseTime(rows[0][0]);
      var w0 = parseWeight(rows[0][1]);
      var guessHeader = (t0 == null && isNaN(w0)) && cc >= 2;
      $('hasHeader').checked = guessHeader;
      state.hasHeader = guessHeader;
    }
    // 表头行必须在 hasHeader 自动识别之后提取（勾选状态才与 header 一致）
    state.header = state.hasHeader ? (rows[0] || null) : null;

    buildColumnSelectors();
    state.timeCol = 0;
    state.weightCol = Math.min(1, cc - 1);
    state.auxCol = -1;
    state.showBaseLine = false;
    state.baselineTime = null;
    disablePick();
    $('timeCol').value = String(state.timeCol);
    $('weightCol').value = String(state.weightCol);
    $('auxCol').value = String(state.auxCol);
    state.auxCol2 = -1;
    $('auxCol2').value = '-1';
    state.trunc = null;          // 新数据集：截断状态一并清空
    state.truncTotal = null;
    state.pins = [];             // 新数据集：固定标点一并清空
    updateTruncHint();

    updateAll();
  }

  function buildColumnSelectors() {
    var tc = $('timeCol'), wc = $('weightCol'), ac = $('auxCol'), ac2 = $('auxCol2');
    tc.innerHTML = ''; wc.innerHTML = ''; ac.innerHTML = ''; ac2.innerHTML = '';
    // 重量列与辅助列第一项均为「无」（重量=无 时只画辅助列，不画重量线）
    var noOptW = document.createElement('option');
    noOptW.value = '-1'; noOptW.textContent = '无';
    wc.appendChild(noOptW);
    var noOpt = document.createElement('option');
    noOpt.value = '-1'; noOpt.textContent = '无';
    ac.appendChild(noOpt);
    var noOpt2 = document.createElement('option');
    noOpt2.value = '-1'; noOpt2.textContent = '无';
    ac2.appendChild(noOpt2);
    // 有表头时把列标题名带上（列字母·标题名），无表头退回纯列字母
    var header = (state.hasHeader && state.header) ? state.header : null;
    for (var c = 0; c < state.colCount; c++) {
      // colLabel(c) 已按「有表头→列字母·表头名 / 无表头→纯列字母」返回，勿再重复拼表头名
      var label = colLabel(c);
      var o1 = document.createElement('option'); o1.value = String(c); o1.textContent = label; o1.title = label;
      var o2 = document.createElement('option'); o2.value = String(c); o2.textContent = label; o2.title = label;
      var o3 = document.createElement('option'); o3.value = String(c); o3.textContent = label; o3.title = label;
      var o4 = document.createElement('option'); o4.value = String(c); o4.textContent = label; o4.title = label;
      tc.appendChild(o1); wc.appendChild(o2); ac.appendChild(o3); ac2.appendChild(o4);
    }
  }

  function parseData() {
    var rows = state.rows;
    buildParsedRows(
      function (i) { return rows[i]; },
      state.hasHeader ? 1 : 0, rows.length,
      state.timeCol, state.weightCol, state.auxCol, state.auxCol2
    );
  }

  // 窗口波动(range-window)检测 + 事件段聚合
  // 注意：必须用单调队列维护窗口 min/max，整体 O(n)。
  // 旧版在内层 for k=j..i 求窗口极值，连续稳定段会变成 O(n²)，百万行直接卡死。
  function analyzeData(data) {
    var T = state.windowSec * 1000;
    var D = state.deltaKg;
    var n = data.length;

    var disp = new Array(n);
    var isEvent = new Array(n).fill(false);
    var eventType = new Array(n).fill(null);
    var stable = new Array(n).fill(true);

    var ranges = [];
    var segStart = null;
    var runs = [];
    var run = null;

    function openRun(type, t, w, winMin, winMax) {
      run = { type: type, startT: t, endT: t, minW: winMin, maxW: winMax };
    }
    function extendRun(t, w) {
      run.endT = t;
      if (w < run.minW) run.minW = w;
      if (w > run.maxW) run.maxW = w;
    }
    function closeRun() {
      if (!run) return;
      var from = run.type === 'load' ? run.minW : run.maxW;
      var to = run.type === 'load' ? run.maxW : run.minW;
      runs.push({
        type: run.type, t: run.startT, endT: run.endT,
        from: from, to: to,
        mag: run.maxW - run.minW
      });
      run = null;
    }

    // 单调队列维护时间窗口 [j..i]（跨度 ≤ T）的 min/max，O(1) 均摊
    var dqMin = [], dqMax = [];
    var j = 0;

    for (var i = 0; i < n; i++) {
      var ti = data[i].t.getTime();
      var wi = data[i].w;
      // 左边界 j：保证窗口时间跨度 ≤ T
      while (j < i && ti - data[j].t.getTime() > T) {
        if (dqMin.length && dqMin[0] === j) dqMin.shift();
        if (dqMax.length && dqMax[0] === j) dqMax.shift();
        j++;
      }
      // 入队当前点（单调队列）
      while (dqMin.length && data[dqMin[dqMin.length - 1]].w >= wi) dqMin.pop();
      dqMin.push(i);
      while (dqMax.length && data[dqMax[dqMax.length - 1]].w <= wi) dqMax.pop();
      dqMax.push(i);

      var minW = data[dqMin[0]].w;
      var maxW = data[dqMax[0]].w;
      var range = maxW - minW;

      if (range >= D) {
        var diff = wi - data[j].w;
        var type = diff >= 0 ? 'load' : 'unload';
        isEvent[i] = true;
        eventType[i] = type;
        stable[i] = false;
        disp[i] = [ti, wi];

        if (!run || run.type !== type) { closeRun(); openRun(type, ti, wi, minW, maxW); }
        else { extendRun(ti, wi); }

        if (segStart !== null) { ranges.push([segStart, ti]); segStart = null; }
      } else {
        stable[i] = true;
        disp[i] = [ti, wi];
        closeRun();
        if (segStart === null) segStart = ti;
      }
    }
    closeRun();
    if (segStart !== null && n) ranges.push([segStart, data[n - 1].t.getTime()]);

    return {
      isEvent: isEvent,
      eventType: eventType,
      stableFlags: stable,
      stableRanges: ranges,
      events: runs,
      displayData: disp
    };
  }

  // 安全求最值：避免 Math.max.apply(null, 超大数组) 在数据量大时因参数压栈导致 Maximum call stack size exceeded
  function arrMaxW(data) { var m = -Infinity; for (var i = 0; i < data.length; i++) { if (data[i].w > m) m = data[i].w; } return m; }
  function arrMinW(data) { var m = Infinity; for (var i = 0; i < data.length; i++) { if (data[i].w < m) m = data[i].w; } return m; }
  function arrMaxMag(events) { var m = -Infinity; for (var i = 0; i < events.length; i++) { if (events[i].mag > m) m = events[i].mag; } return m; }

  function calcStats(data, events) {
    var n = data.length;
    var loads = events.filter(function (e) { return e.type === 'load'; });
    var unloads = events.filter(function (e) { return e.type === 'unload'; });
    return {
      count: events.length,
      loads: loads.length,
      unloads: unloads.length,
      net: n ? data[n - 1].w - data[0].w : 0,
      max: n ? arrMaxW(data) : 0,
      min: n ? arrMinW(data) : 0,
      maxMag: events.length ? arrMaxMag(events) : 0,
      points: n
    };
  }

  // 视图内事件判定：从视图起点往前多取 windowSec 秒作热启动上下文，
  // 保证视图内每个点的 [t-T,t] 窗口完整，事件/平稳标签与全量分析一致、不随缩放漂移。
  // 只汇总与视图有交集的事件段；offset = 视图起点在 ctx 中的下标偏移（供预览表取标签）。
  function analyzeViewRange(range, sIdx, eIdx) {
    var parsed = state.parsed;
    var ctxIdx = range ? nearestIdxIn(parsed, range[0] - state.windowSec * 1000) : 0;
    if (ctxIdx < 0) ctxIdx = 0;
    if (ctxIdx > sIdx) ctxIdx = sIdx;
    var res = analyzeData(parsed.slice(ctxIdx, eIdx + 1));
    var fromT = range ? range[0] : -Infinity;
    var toT = range ? range[1] : Infinity;
    var events = res.events.filter(function (e) {
      return e.t <= toT && (e.endT == null || e.endT >= fromT);
    });
    return { res: res, events: events, offset: sIdx - ctxIdx };
  }

  function compute() {
    if (state.weightCol < 0) {
      // 重量列=无：仅保留时间轴与辅助列，不做重量波动/事件/统计分析
      var disp = new Array(state.parsed.length);
      for (var i = 0; i < state.parsed.length; i++) disp[i] = [state.parsed[i].t.getTime(), null];
      state.displayData = disp;
      state.isEvent = []; state.eventType = []; state.stableFlags = []; state.stableRanges = []; state.events = [];
      state.stats = null;
      return;
    }
    var res = analyzeData(state.parsed);
    state.displayData = res.displayData;
    state.isEvent = res.isEvent;
    state.eventType = res.eventType;
    state.stableFlags = res.stableFlags;
    state.stableRanges = res.stableRanges;
    state.events = res.events;
    state.stats = calcStats(state.parsed, state.events);
  }

  // ---------- 渲染 ----------
  function initChart() {
    chart = echarts.init($('chart'));
    window.addEventListener('resize', function () { if (chart) chart.resize(); });
    // 满屏自适应布局：容器尺寸随页面变化时同步重算图表
    if (window.ResizeObserver) {
      try { new ResizeObserver(function () { if (chart) chart.resize(); }).observe($('chart')); } catch (e) { }
    }
    setTimeout(function () { if (chart) chart.resize(); }, 0);
  }

  function renderChart(keepZoom) {
    if (!chart) return;
    var savedZoom = null;
    if (keepZoom) {
      var currentOpt = chart.getOption();
      if (currentOpt.dataZoom && currentOpt.dataZoom.length) {
        savedZoom = { start: currentOpt.dataZoom[0].start, end: currentOpt.dataZoom[0].end };
      }
    }
    var data = state.displayData;
    var wActive = state.weightCol >= 0;
    var auxActive = state.auxCol >= 0;
    var auxData = [];
    if (auxActive) {
      // 基于 parsed 构建辅助列数据（时间 + 辅助值，跳过 NaN）
      for (var pi = 0; pi < state.parsed.length; pi++) {
        var p = state.parsed[pi];
        if (p.a != null && !isNaN(p.a)) auxData.push([p.t.getTime(), p.a]);
      }
    }
    state.auxData = auxData;
    // 第二辅助列（独立右轴，绿色）
    var aux2Active = state.auxCol2 >= 0;
    var auxData2 = [];
    if (aux2Active) {
      for (var pi2 = 0; pi2 < state.parsed.length; pi2++) {
        var p2 = state.parsed[pi2];
        if (p2.a2 != null && !isNaN(p2.a2)) auxData2.push([p2.t.getTime(), p2.a2]);
      }
    }
    state.auxData2 = auxData2;

    // 大时间缺口处断开折线：缺口两侧不再连成一条长直线（统计/预览仍用全量 parsed，不受影响）
    var gapThr = gapThreshold(state.displayData);
    var seriesData = splitByGaps(state.displayData, gapThr);
    var auxSeriesData = auxActive ? splitByGaps(auxData, gapThr) : auxData;
    var aux2SeriesData = aux2Active ? splitByGaps(auxData2, gapThr) : auxData2;

    // 默认上下界（无余量，仅按数据本身）：直接取 displayData 的真实 min/max
    function rawMinMax(arr) {
      var min = Infinity, max = -Infinity;
      for (var i = 0; i < arr.length; i++) {
        var v = arr[i][1];
        if (v == null || isNaN(v)) continue;
        if (v < min) min = v;
        if (v > max) max = v;
      }
      if (!isFinite(min) || !isFinite(max)) return null;
      return { min: min, max: max };
    }
    var wData = state.displayData;
    var wRaw = wActive ? rawMinMax(wData) : null;
    // 默认值：按数据跨度自适应台阶；数据前后各留 2% 余量后向两侧取整。
    // 这样负值/小量级数据也能完整落在轴上，不会被裁掉。
    var wMin, wMax, wStep;
    if (wRaw) {
      var wSpan = wRaw.max - wRaw.min;
      wStep = niceStep(wSpan);
      var wPad = wSpan > 0 ? wSpan * 0.02 : Math.abs(wRaw.max || 1) * 0.05;
      wMin = state.manualWMin != null ? state.manualWMin : roundToStep(wRaw.min - wPad, wStep, 'down');
      var wDefMax = roundToStep(wRaw.max + wPad, wStep, 'up');
      wMax = state.manualWMax != null ? state.manualWMax : wDefMax;
    } else { wMin = 0; wMax = 0; wStep = 1; }
    // 辅助轴
    var aMin, aMax, aStep;
    if (auxActive) {
      var aRaw = rawMinMax(auxData);
      if (aRaw) {
        var aSpan = aRaw.max - aRaw.min;
        aStep = niceStep(aSpan);
        var aPad = aSpan > 0 ? aSpan * 0.02 : Math.abs(aRaw.max || 1) * 0.05;
        aMin = state.manualAMin != null ? state.manualAMin : roundToStep(aRaw.min - aPad, aStep, 'down');
        aMax = state.manualAMax != null ? state.manualAMax : roundToStep(aRaw.max + aPad, aStep, 'up');
      } else { aMin = 0; aMax = 0; aStep = 1; }
    }
    // 第二辅助轴（独立 min/max，与辅助1量纲无关）
    var a2Raw, a2Min, a2Max, a2Step;
    if (aux2Active) {
      a2Raw = rawMinMax(auxData2);
      if (a2Raw) {
        var a2Span = a2Raw.max - a2Raw.min;
        a2Step = niceStep(a2Span);
        var a2Pad = a2Span > 0 ? a2Span * 0.02 : Math.abs(a2Raw.max || 1) * 0.05;
        a2Min = state.manualA2Min != null ? state.manualA2Min : roundToStep(a2Raw.min - a2Pad, a2Step, 'down');
        a2Max = state.manualA2Max != null ? state.manualA2Max : roundToStep(a2Raw.max + a2Pad, a2Step, 'up');
      } else { a2Min = 0; a2Max = 0; a2Step = 1; }
    }

    // 轴标签小数位随台阶自适应（小量级数据不再全显示 0.00；至少保留 2 位）
    var wDec = Math.max(2, stepDecimals(wStep));
    var aDec = Math.max(2, stepDecimals(aStep));
    var a2Dec = Math.max(2, stepDecimals(a2Step || 1));

    var series = {
      name: '重量',
      type: 'line',
      yAxisIndex: 0,
      showSymbol: false,
      smooth: false,
      step: state.stepLine ? 'end' : false,
      // 取消 large 自适应取点：不再按阈值切换绘制模式，始终画全部数据点。
      // progressiveThreshold 调大到 500 万 = 实际关闭分帧渲染：
      // 分帧渲染下缩放会打断/丢弃渲染任务，导致 toolbox/滑条等组件绘制丢失（223万点实测复现）。
      // 改为原子渲染（一次画完），初载稍慢但组件绝不缺失。
      progressive: 4000,
      progressiveThreshold: 5000000,
      connectNulls: false,   // 缺口空值点处断开，不跨缺口连线
      animation: false,
      data: seriesData,
      lineStyle: { width: 1.4, color: '#2f6fed' },
      itemStyle: { color: '#2f6fed' },
      areaStyle: { color: 'rgba(47,111,237,0.05)' }
    };

    var seriesArr = wActive ? [series] : [];
    var auxSeries = null;
    if (auxActive) {
      auxSeries = {
        name: state.aux1Name || '辅助1',
        type: 'line',
        yAxisIndex: wActive ? 1 : 0,
        showSymbol: false,
        smooth: false,
        step: state.stepLine ? 'end' : false,
        // 与重量线一致：关闭分帧渲染（缩放打断分帧任务会丢组件绘制），原子渲染
        progressive: 4000,
        progressiveThreshold: 5000000,
        connectNulls: false,
        animation: false,
        z: 2,                 // 放在重量线（z:3）下层，避免遮挡
        data: auxSeriesData,
        lineStyle: { width: 1.4, color: 'rgba(255,122,26,0.5)' },
        itemStyle: { color: 'rgba(255,122,26,0.5)' }
      };
      seriesArr.push(auxSeries);
      series.z = 3;          // 重量线在上层
    }
    // 第二辅助系列：独立右轴，绿色（z 与辅助1同级，都在重量线下层）
    var aux2Series = null;
    if (aux2Active) {
      aux2Series = {
        name: state.aux2Name || '辅助2',
        type: 'line',
        // y 轴索引动态：重量=无时辅助1顶到索引0；辅助1未启用时辅助2顶到下一根
        yAxisIndex: (wActive ? 1 : 0) + (auxActive ? 1 : 0),
        showSymbol: false,
        smooth: false,
        step: state.stepLine ? 'end' : false,
        progressive: 4000,
        progressiveThreshold: 5000000,
        connectNulls: false,
        animation: false,
        z: 2,
        data: aux2SeriesData,
        lineStyle: { width: 1.4, color: 'rgba(47,158,111,0.75)' },
        itemStyle: { color: 'rgba(47,158,111,0.75)' }
      };
      seriesArr.push(aux2Series);
      series.z = 3;
    }

    if (wActive && state.highlightStable && state.stableRanges.length) {
      series.markArea = {
        silent: true,
        itemStyle: { color: 'rgba(154,163,178,0.06)' },
        data: state.stableRanges.map(function (r) { return [{ xAxis: r[0] }, { xAxis: r[1] }]; })
      };
    }

    // 注：已按需求移除图上的「上料 ▲ / 出料 ▼」markPoint 标记（用户反馈不准确）。
    // 上料/出料判定仍在统计面板与数据预览表中保留。

    // markLine 合并：①基准线（y = 基准重量，红色横线，仅 showBaseLine 时）
    // ②Shift+点击 固定标点（x = 固定时刻，紫色竖线，数据坐标随缩放自动跟随）
    var baseW = resolveBaseline();
    var mlData = [];
    if (baseW != null) {
      mlData.push({
        yAxis: baseW, name: '基准',
        lineStyle: { color: 'rgba(255,59,48,0.5)', type: 'dashed', width: 1.6 },
        label: {
          show: true, position: 'insideEndTop', color: '#ff3b30', fontSize: 11,
          formatter: function () { return '基准 ' + baseW.toFixed(3) + ' kg'; }
        }
      });
    }
    if (state.pins.length) {
      for (var mk = 0; mk < state.pins.length; mk++) {
        mlData.push({
          xAxis: state.pins[mk].t, name: '标点' + (mk + 1),
          lineStyle: { color: 'rgba(123,97,255,0.75)', type: 'dashed', width: 1.4 },
          label: { show: false }
        });
      }
    }
    if (mlData.length && seriesArr.length) {
      // 挂到首个可见系列（重量=无 时挂到第一条辅助系列，保证标点竖线仍显示）
      seriesArr[0].markLine = {
        silent: true,
        symbol: ['none', 'none'],
        data: mlData
      };
    }

    if (wActive && state.events.length && state.events.length <= 300) {
      series.markPoint = {
        symbolSize: 9,
        data: state.events.map(function (e) {
          return {
            coord: [e.t, e.type === 'load' ? e.to : e.from],
            name: e.type === 'load' ? '上料' : '出料',
            symbol: e.type === 'load' ? 'triangle' : 'pin',
            itemStyle: { color: e.type === 'load' ? '#e0533d' : '#2f9e6f' }
          };
        }),
        label: { show: false }
      };
    }

    // 没有任何可见曲线（重量=无 且 辅助1/辅助2 均为无）：直接清空图表。
    // ECharts 5 对空 series/yAxis 调用 setOption 会抛 "Cannot read properties of undefined (reading 'master')"，
    // 且会破坏内部状态，导致之后重新选列也一直白屏、统计/预览停在上一次结果。
    if (!seriesArr.length) {
      chart.clear();
      hidePinTip();
      $('legendWWrap').style.display = 'none';
      $('legendAux').style.display = 'none';
      $('legendAux2').style.display = 'none';
      syncAxisInputs(null, null, null);
      return;
    }

    var opt = {
      backgroundColor: '#fff',
      grid: { left: wActive ? 60 : 24, right: (auxActive && aux2Active) ? 110 : (auxActive || aux2Active) ? 64 : 24, top: 34, bottom: 70 },
      tooltip: {
        trigger: 'axis',
        axisPointer: { type: 'line', lineStyle: { color: '#9aa3b2' } },
        backgroundColor: 'rgba(255,255,255,0.96)',
        borderColor: '#e4e8f0',
        textStyle: { color: '#1f2733' },
        // 自动避开折线：根据悬浮数据点的像素位置决定 tooltip 放上方还是下方，并做容器边缘翻转
        position: function (point, params, dom, rect, size) {
          var cw = size.contentSize[0], ch = size.contentSize[1];
          var vw = size.viewSize[0], vh = size.viewSize[1];
          var x = point[0] + 16, y = point[1] - 18;
          try {
            var p0 = params && params[0];
            if (p0 && p0.data && chart) {
              var pt = chart.convertToPixel({ seriesIndex: p0.seriesIndex }, [p0.data[0], p0.data[1]]);
              if (pt) {
                var py = pt[1];
                if (Math.abs(point[1] - py) < ch + 24) {
                  // 鼠标太靠近线：线在上 → tooltip 放下方；线在下 → 放上方
                  if (py < point[1]) y = point[1] + 18;
                  else y = point[1] - ch - 18;
                }
              }
            }
          } catch (e) { }
          if (x + cw > vw - 8) x = point[0] - cw - 16;   // 右边放不下 → 翻到左侧
          if (x < 8) x = 8;
          if (y + ch > vh - 8) y = point[1] - ch - 18;   // 下边放不下 → 翻到上方
          if (y < 8) y = 8;
          return [x, y];
        },
        formatter: function (params) {
          if (!params || !params.length) return '';
          // 缺口处插入了空值点：优先取有值的那一项来显示时间，避免显示到断点空值
          var p = params[0];
          for (var pi = 0; pi < params.length; pi++) {
            if (params[pi].value && params[pi].value[1] != null && !isNaN(params[pi].value[1])) { p = params[pi]; break; }
          }
          var time = displayTime(p.value[0]);
          // 固定行：时间 / 重量 / 辅助1 / 辅助2，无对应数据则该值显示 —
          var aux1Nm = state.aux1Name || '辅助1';
          var aux2Nm = state.aux2Name || '辅助2';
          var wVal = null, aVal = null, a2Val = null;
          for (var i = 0; i < params.length; i++) {
            var pp = params[i];
            var v = pp.value && pp.value[1];
            if (v == null || isNaN(v)) continue;
            if (pp.seriesName === aux1Nm) aVal = (+v).toFixed(3);
            else if (pp.seriesName === aux2Nm) a2Val = (+v).toFixed(3);
            else wVal = (+v).toFixed(3);
          }
          return tipBodyHtml(time, wVal, aVal, a2Val);
        }
      },
      toolbox: {
        left: 'center', top: 0,
        itemSize: 16,
        itemGap: 8,
        feature: {
          dataZoom: { yAxisIndex: 'none', title: { zoom: '框选放大' } },
          saveAsImage: { title: '保存图片', name: 'weight_chart' },
          myMarkLine: {
            show: true,
            title: '基准线',
            name: '基准线',
            icon: 'path://M2,14 L16,14 M10,8 L10,10 M10,18 L10,20',
            onclick: function () {
              if (state.baselineTime == null) {
                // 还没基准 → 进入图上点选模式
                enablePick();
              } else {
                // 已有基准 → 切换显隐
                state.showBaseLine = !state.showBaseLine;
                if (!state.showBaseLine) disablePick();
                renderChart(true);
              }
            }
          },
          myRate: {
            show: true,
            title: '变化速率',
            name: '变化速率',
            icon: 'path://M3,17 L15,5 M10,5 h5 v5',
            onclick: function () {
              if (state.rateMode) disableRate(false);
              else enableRate();
            }
          },
          myZoomReset: {
            show: true,
            title: '缩放还原',
            name: '缩放还原',
            icon: 'path://M10,1 L1,10 L10,19 L19,10 Z M10,5 L15,10 L10,15 L5,10 Z',
            onclick: function () {
              // 单击即可一键复位：把两个 dataZoom 都派回 0/100（全量时间轴），
              // 并同步刷新统计/预览。不再依赖双击图表顶部那条隐藏操作。
              restoreChartZoom();
            }
          }
        }
      },
      xAxis: {
        type: 'time',
        name: '时间',
        nameLocation: 'middle',
        nameGap: 34,
        axisLine: { lineStyle: { color: '#c7cedb' } },
        axisLabel: state.relativeTime
          ? { color: '#6b7686', formatter: function (v) { return formatRelOffset(+v); } }
          : { color: '#6b7686' }
      },
      yAxis: (function () {
        // y 轴动态构建：重量(左，仅 wActive) + 辅助1(右,橙) + 辅助2(右偏移,绿)
        var arr = [];
        if (wActive) {
          arr.push({
            type: 'value',
            name: '重量 (kg)',
            min: wMin,
            max: wMax,
            nameTextStyle: { color: '#6b7686' },
            axisLabel: { color: '#6b7686', formatter: function (v) { return v.toFixed(wDec); } },
            splitLine: { lineStyle: { color: '#eef1f6' } }
          });
        }
        if (auxActive) {
          arr.push({
            type: 'value',
            name: state.aux1Name || '辅助1',
            min: aMin,
            max: aMax,
            position: 'right',
            nameTextStyle: { color: '#ff7a1a' },
            axisLine: { show: true, lineStyle: { color: 'rgba(255,122,26,0.5)' } },
            axisLabel: { color: '#ff7a1a', formatter: function (v) { return v.toFixed(aDec); } },
            splitLine: { show: false }
          });
        }
        if (aux2Active) {
          arr.push({
            type: 'value',
            name: state.aux2Name || '辅助2',
            min: a2Min,
            max: a2Max,
            position: 'right',
            offset: auxActive ? 48 : 0,   // 与辅助1的轴错开，不叠在一起
            nameTextStyle: { color: '#2f9e6f' },
            axisLine: { show: true, lineStyle: { color: 'rgba(47,158,111,0.75)' } },
            axisTick: { show: false },
            axisLabel: { color: '#2f9e6f', formatter: function (v) { return v.toFixed(a2Dec); } },
            splitLine: { show: false }
          });
        }
        return arr;
      })(),
      // 超深缩放防崩：
      // 1) filterMode:'filter' 让 ECharts 先把窗口外数据裁掉再绘制，缩放耗时只与可见点数有关，
      //    不再每次滚轮都全量重绘几十万/上百万点（统计/预览/图例本来就基于 state.parsed 自行二分计算，不受影响）。
      // 2) minValueSpan 限制最小窗口 ≈ 2 个采样间隔，避免缩到亚毫秒级、窗口内 0 个点的退化状态。
      dataZoom: [
        { type: 'inside', filterMode: 'filter', minValueSpan: minZoomSpan(), start: savedZoom ? savedZoom.start : 0, end: savedZoom ? savedZoom.end : 100 },
        { type: 'slider', filterMode: 'filter', minValueSpan: minZoomSpan(), height: 22, bottom: 18, start: savedZoom ? savedZoom.start : 0, end: savedZoom ? savedZoom.end : 100 }
      ],
      series: seriesArr
    };
    // 轴数量/位置变化（如重量=无后辅助轴顶到索引 0）偶发 ECharts 内部状态残留，
    // 失败时清空后重试一次，保证图表和后续统计刷新不被中断。
    try { chart.setOption(opt, true); }
    catch (err) { chart.clear(); chart.setOption(opt, true); }
    // Shift+点击 固定标点：重渲染后悬浮框位置/内容同步（竖线是数据坐标，随缩放自动跟随）
    if (state.pins.length) updatePinTip(); else hidePinTip();
    // 图例里的「重量/辅助折线」随开关切换；名称跟随卡片双击改名
    var legendW2 = $('legendWWrap');
    if (legendW2) legendW2.style.display = wActive ? '' : 'none';
    var legendAux = $('legendAux');
    if (legendAux) legendAux.style.display = auxActive ? '' : 'none';
    var legendAux2 = $('legendAux2');
    if (legendAux2) legendAux2.style.display = aux2Active ? '' : 'none';
    var l1 = $('legendAux1Label');
    if (l1) l1.textContent = (state.aux1Name || '辅助1') + '（视图）：';
    var l2 = $('legendAux2Label');
    if (l2) l2.textContent = (state.aux2Name || '辅助2') + '（视图）：';
    // 同步坐标轴输入区默认值 + 越界标红
    syncAxisInputs(wRaw, aRaw, a2Raw);
    // 图例当前值（末点）
    updateLegendValues();
  }

  function updateLegendValues() {
    function rangeOf(arr) {
      if (!arr.length) return null;
      var mn = Infinity, mx = -Infinity;
      for (var i = 0; i < arr.length; i++) {
        var v = arr[i][1];
        if (v == null || isNaN(v)) continue;
        if (v < mn) mn = v;
        if (v > mx) mx = v;
      }
      if (!isFinite(mn)) return null;
      return { mn: mn, mx: mx };
    }
    var lw = $('legendW');
    var la = $('legendA');
    var wr = rangeOf(state.displayData);
    if (lw) lw.textContent = wr ? wr.mn.toFixed(2) + '~' + wr.mx.toFixed(2) + ' kg' : '—';
    var ar = rangeOf(state.auxData);
    if (la) la.textContent = ar ? ar.mn.toFixed(3) + '~' + ar.mx.toFixed(3) : '—';
    var la2 = $('legendA2');
    var ar2 = rangeOf(state.auxData2 || []);
    if (la2) la2.textContent = ar2 ? ar2.mn.toFixed(3) + '~' + ar2.mx.toFixed(3) : '—';
  }

  // 同步坐标轴手动输入框的值与越界标红状态
  function syncAxisInputs(wRaw, aRaw, a2Raw) {
    function fmt(v) { return v == null || !isFinite(v) ? '' : (Math.round(v * 100) / 100).toString(); }
    function setVal(id, val, raw, minField, maxField) {
      var el = $(id);
      if (!el) return;
      // 默认值 = 无余量（数据本身）
      if (el.dataset.synced !== '1') {
        el.value = fmt(val);
        el.dataset.synced = '1';
      }
      var v = parseFloat(el.value);
      var bad = false;
      if (!isNaN(v) && raw) {
        if (minField !== undefined && v > raw.min) bad = true;          // 手动最小 > 数据最小
        if (maxField !== undefined && v < raw.max) bad = true;         // 手动最大 < 数据最大
      }
      el.classList.toggle('axis-bad', bad);
    }
    // 重量（左轴）：重量列=无 时隐藏整组范围输入
    var wActive = state.weightCol >= 0;
    var wBox = $('weightAxisField'), wRow = $('weightAxisRow');
    if (wBox) wBox.style.display = wActive ? '' : 'none';
    if (wRow) wRow.style.display = wActive ? '' : 'none';
    setVal('wMin', state.manualWMin, wRaw, 0, undefined);
    setVal('wMax', state.manualWMax, wRaw, undefined, 0);
    // 辅助1（右轴）
    var auxOn = state.auxCol >= 0;
    var auxBox = $('auxAxisField');
    if (auxBox) auxBox.style.display = auxOn ? '' : 'none';
    var auxRow = $('auxAxisRow');
    if (auxRow) auxRow.style.display = auxOn ? '' : 'none';
    if (auxOn) {
      setVal('aMin', state.manualAMin, aRaw, 0, undefined);
      setVal('aMax', state.manualAMax, aRaw, undefined, 0);
    }
    // 辅助2（右轴，独立量纲）
    var aux2On = state.auxCol2 >= 0;
    var auxBox2 = $('auxAxisField2');
    if (auxBox2) auxBox2.style.display = aux2On ? '' : 'none';
    var auxRow2 = $('auxAxisRow2');
    if (auxRow2) auxRow2.style.display = aux2On ? '' : 'none';
    if (aux2On) {
      setVal('a2Min', state.manualA2Min, a2Raw, 0, undefined);
      setVal('a2Max', state.manualA2Max, a2Raw, undefined, 0);
    }
  }

  function renderStats(range) {
    var box = $('stats');
    if (state.weightCol < 0) { box.innerHTML = '<div class="empty" style="padding:18px;">未选择重量列</div>'; return; }
    var s, viewData;
    if (range && state.parsed.length) {
      // 二分定位视图起止索引，仅取子集分析（防全量遍历卡顿）；
      // 事件判定带 windowSec 前置上下文，只汇总视图内的事件段，保证标签不随缩放漂移
      var sIdx = nearestIdxIn(state.parsed, range[0]);
      var eIdx = nearestIdxIn(state.parsed, range[1]);
      if (sIdx < 0) sIdx = 0;
      if (eIdx < 0) eIdx = state.parsed.length - 1;
      viewData = state.parsed.slice(sIdx, eIdx + 1);
      var av = analyzeViewRange(range, sIdx, eIdx);
      s = calcStats(viewData, av.events);
    } else {
      s = state.stats;
    }
    if (!s || !s.points) { box.innerHTML = '<div class="empty" style="padding:18px;">无有效数据</div>'; return; }
    function stat(k, v, cls, attr) {
      return '<div class="stat"' + (attr || '') + '><div class="k">' + k + '</div><div class="v ' + (cls || '') + '">' + v + '</div></div>';
    }
    var suffix = range ? '（视图内）' : '';
    var lastStatsRange = range;   // 供单位点击切换后按同一范围重渲染
    var rateLabel, rateVal;
    if (state.rateRange) {
      var rr2 = calcRate(state.rateRange.t1, state.rateRange.t2);
      rateLabel = '变化速率（框选）';
      rateVal = rr2 ? rateValHtml(rr2, '#e0533d') : '—';
    } else if (range && viewData.length > 1) {
      var rf2 = viewData[0], rl2 = viewData[viewData.length - 1];
      var mins2 = (rl2.t.getTime() - rf2.t.getTime()) / 60000;
      rateLabel = '变化速率' + suffix;
      if (mins2 > 0) rateVal = rateValHtml({ rate: (rl2.w - rf2.w) / mins2 }, '#1f2733');
      else rateVal = '—';
    } else {
      rateLabel = '变化速率';
      rateVal = '—';
    }
    var html =
      stat('有效点数' + suffix, s.points) +
      stat('上料/出料事件' + suffix, s.loads + ' / ' + s.unloads) +
      stat('净重量变化' + suffix, (s.net >= 0 ? '+' : '') + s.net.toFixed(3) + ' kg', s.net >= 0 ? 'load' : 'unload') +
      stat('单次最大波动' + suffix, s.maxMag.toFixed(3) + ' kg') +
      stat('最大重量' + suffix, s.max.toFixed(3) + ' kg') +
      stat('最小重量' + suffix, s.min.toFixed(3) + ' kg') +
      stat(rateLabel, rateVal, '', ' data-rate-stat="1" role="button" tabindex="0" aria-label="点击切换变化速率单位" title="点击切换单位：kg/s → kg/min → g/s" style="cursor:pointer;"');
    if (s.points && s.count === 0) {
      html += '<div style="padding:10px 12px; margin-top:8px; background:#fff8e6; border:1px solid #ffe58f; border-radius:8px; color:#8a6d1b; font-size:12px;">当前阈值下未识别到上料/出料事件，所有点被判为平稳段（抖动&lt;阈值）。如需看到事件，请尝试<b>降低重量差阈值</b>或<b>缩小时间窗口</b>。</div>';
    }
    box.innerHTML = html;
    // 点击速率卡片循环单位 kg/s → kg/min → g/s → kg/s；
    // 单位存 state.rateUnit，缩放/框选/改列等重渲染都不会重置，仅有数据范围变化时按新范围重算数值
    var rateEl = box.querySelector('[data-rate-stat]');
    if (rateEl) {
      var toggleRate = function () {
        cycleRateUnit();
        renderStats(lastStatsRange);
      };
      rateEl.addEventListener('click', toggleRate);
      rateEl.addEventListener('keydown', function (e) {
        if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); toggleRate(); }
      });
    }
  }

  // 取图表当前 dataZoom 显示范围（毫秒），无缩放返回 null
  function getCurrentRange() {
    if (!chart || !state.parsed.length) return null;
    var opt = chart.getOption();
    var dz = (opt.dataZoom && opt.dataZoom[0]) || {};
    var n = state.parsed.length;
    var t0 = state.parsed[0].t.getTime();
    var t1 = state.parsed[n - 1].t.getTime();
    var s, e;
    if (dz.startValue != null && dz.endValue != null) {
      s = +dz.startValue; e = +dz.endValue;
    } else {
      var st = (dz.start == null ? 0 : +dz.start);
      var en = (dz.end == null ? 100 : +dz.end);
      s = t0 + (t1 - t0) * st / 100;
      e = t0 + (t1 - t0) * en / 100;
    }
    if (!isFinite(s) || !isFinite(e)) return null;
    if (s > e) { var tmp = s; s = e; e = tmp; }
    return [s, e];
  }

  // 还原到「初始缩放」：把 inside + slider 两个 dataZoom 都派回 0/100（全量时间轴），
  // 再同步刷新统计/预览（跟随放大开着时统计是跟当前视图走的，必须重算）。
  function restoreChartZoom() {
    if (!chart) return;
    chart.dispatchAction({ type: 'dataZoom', dataZoomIndex: 0, start: 0, end: 100 });
    chart.dispatchAction({ type: 'dataZoom', dataZoomIndex: 1, start: 0, end: 100 });
    var range = state.followZoom ? getCurrentRange() : null;
    renderStats(range);
    renderPreview(range);
  }

  function renderPreview(range) {
    var box = $('preview');
    var rows = state.parsed;
    if (!rows.length) { box.innerHTML = '<div class="empty" style="padding:24px;">无有效数据</div>'; return; }

    var limit = 1000;
    var viewData = [], viewIdx = [], sIdx = 0, eIdx = 0;
    if (range) {
      // 二分定位起点，仅取该范围内前 limit 行（不建全量数组）
      sIdx = nearestIdxIn(rows, range[0]);
      if (sIdx < 0) sIdx = 0;
      for (var i = sIdx; i < rows.length; i++) {
        var tms = rows[i].t.getTime();
        if (tms > range[1]) break;
        if (viewData.length < limit) { viewData.push(rows[i]); viewIdx.push(i); }
      }
      eIdx = viewIdx.length ? viewIdx[viewIdx.length - 1] : sIdx;
    } else {
      for (var j = 0; j < rows.length && j < limit; j++) { viewData.push(rows[j]); viewIdx.push(j); }
    }

    if (!viewData.length) {
      box.innerHTML = '<div class="empty" style="padding:24px;">当前视图范围内无数据</div>';
      return;
    }

    // 与统计面板共用带前置上下文的判定，保证预览行标记与事件统计一致
    var av = state.weightCol < 0 ? null : analyzeViewRange(range, sIdx, eIdx);
    var viewRes = av ? av.res : null;
    var off = av ? av.offset : 0;

    var html = '<table><thead><tr><th class="l">#</th><th class="l">时间</th><th>重量(kg)</th><th class="l">标记</th></tr></thead><tbody>';
    for (var k = 0; k < viewData.length; k++) {
      var idx = viewIdx[k];
      var role, cls;
      if (viewRes && viewRes.isEvent[k + off]) { role = viewRes.eventType[k + off] === 'load' ? '上料' : '出料'; cls = viewRes.eventType[k + off]; }
      else if (viewRes && viewRes.stableFlags[k + off]) { role = '平稳'; cls = 'stable'; }
      else { role = viewRes ? '起点' : '—'; cls = viewRes ? 'start' : 'stable'; }
      html += '<tr><td class="l">' + (idx + 1) + '</td><td class="l">' + displayTime(viewData[k].t.getTime()) +
        '</td><td>' + (viewData[k].w != null ? viewData[k].w.toFixed(3) : '—') + '</td><td class="l"><span class="pill ' + cls + '">' + role + '</span></td></tr>';
    }
    html += '</tbody></table>';
    html += '<div class="hint" style="padding:6px 10px;">（显示当前区域前 ' + limit + ' 行，共 ' + rows.length + ' 行）</div>';
    box.innerHTML = html;
  }

  function updateAll(keepZoom) {
    if (state.source === 'csv') loadCsvData();
    else parseData();
    compute();
    renderChart(keepZoom);
    var range = state.followZoom ? getCurrentRange() : null;
    renderStats(range);
    renderPreview(range);
    updateTruncHint();
  }

  // ---------- 坐标轴手动 min/max ----------
  // 改用 change 事件（失焦 / 回车退出编辑状态后）才提交并重渲染；
  // 以前绑 input 每敲一个数字就 updateAll 全量重绘，大图会卡
  function onAxisInput(id, stateKey) {
    return function (e) {
      var v = parseFloat(e.target.value);
      state[stateKey] = isNaN(v) ? null : v;   // 清空=默认
      e.target.dataset.synced = '1';          // 标记已同步，避免 renderChart 覆盖用户输入
      e.target.classList.remove('axis-bad');
      updateAll(true);
    };
  }

  // 卡片标题双击临时改名：标题处内联 input，回车/失焦提交，Esc 取消；
  // 名称存 state[key]，折线图系列名/悬浮框/轴名/图例一起更新（仅本会话有效，不持久化）
  function bindCapRename(id, key) {
    var el = $(id);
    if (!el) return;
    el.style.cursor = 'text';
    el.addEventListener('dblclick', function () {
      if (el.querySelector('input')) return;   // 已在编辑中
      var cancelled = false;
      var inp = document.createElement('input');
      inp.type = 'text';
      inp.value = state[key] || '';
      inp.maxLength = 20;
      inp.title = '回车确认，Esc 取消';
      inp.style.cssText = 'width:120px; height:22px; font-size:11.5px; font-weight:600; padding:0 5px; margin-left:4px;';
      el.textContent = '';
      el.appendChild(inp);
      inp.focus();
      inp.select();
      inp.addEventListener('keydown', function (ev) {
        if (ev.key === 'Enter') inp.blur();
        else if (ev.key === 'Escape') { cancelled = true; inp.blur(); }
        ev.stopPropagation();   // 防止触发页面级快捷键
      });
      inp.addEventListener('blur', function () {
        var v = cancelled ? '' : inp.value.trim();
        state[key] = v || state[key] || (key === 'aux1Name' ? '辅助1' : '辅助2');
        el.textContent = state[key];
        // 只需更新显示文字：重绘图表（保留缩放）+ 图例
        if (chart && state.parsed.length) renderChart(true);
      });
    });
  }
  function resetAxis(which) {
    var keys = which === 'w' ? ['manualWMin', 'manualWMax']
      : which === 'a2' ? ['manualA2Min', 'manualA2Max']
        : ['manualAMin', 'manualAMax'];
    keys.forEach(function (k) { state[k] = null; });
    var ids = which === 'w' ? ['wMin', 'wMax'] : which === 'a2' ? ['a2Min', 'a2Max'] : ['aMin', 'aMax'];
    ids.forEach(function (id) { var el = $(id); if (el) el.dataset.synced = '0'; });
    updateAll(true);
  }
  function clearAxisManual() {
    ['manualWMin', 'manualWMax', 'manualAMin', 'manualAMax', 'manualA2Min', 'manualA2Max'].forEach(function (k) { state[k] = null; });
    ['wMin', 'wMax', 'aMin', 'aMax', 'a2Min', 'a2Max'].forEach(function (id) {
      var el = $(id); if (el) { el.dataset.synced = '0'; el.classList.remove('axis-bad'); }
    });
  }

  // ---------- 事件绑定 ----------
  var statsTimer = null;   // 缩放统计刷新防抖
  function bind() {
    // 缩放/框选时实时刷新预览表为当前视图范围；手动坐标轴值不再被缩放重置
    if (chart) {
      chart.on('datazoom', function () {
        // 防抖 200ms：拖动过程不算统计，松手后再刷新（大视图统计可能上百 ms，高频触发会卡）
        if (statsTimer) clearTimeout(statsTimer);
        statsTimer = setTimeout(function () {
          statsTimer = null;
          var range = state.followZoom ? getCurrentRange() : null;
          renderStats(range);
          renderPreview(range);
        }, 200);
      });
      // 缩放时固定标点悬浮框跟随竖线移动（立即，不防抖；只是换算像素+innerHTML，开销小）
      chart.on('datazoom', function () { updatePinTip(); });
      // 点选基准 / 速率点选 / Shift+点击 固定标点
      chart.getZr().on('click', function (e) {
        if (state.pickMode) { pickBaselineAt(e.offsetX, e.offsetY); return; }
        if (state.rateMode) { pickRateAt(e.offsetX, e.offsetY); return; }
        var ev = e.event || {};
        if (ev.shiftKey) pinAt(e.offsetX, e.offsetY);
      });
      // 双击空白区域清除全部固定标点（点到折线/标记等元素上不清除，避免误触）
      chart.getZr().on('dblclick', function (e) {
        if (state.pins.length && e.target == null) clearPin();
      });
    }
    $('file').addEventListener('change', function (e) {
      if (e.target.files && e.target.files[0]) handleFile(e.target.files[0]);
    });
    // 「当前文件」旁的下拉箭头：展开最近 10 个文件（本地缓存，点选直接加载）
    var recentBtn = $('recentBtn');
    if (recentBtn) {
      recentBtn.addEventListener('click', function (e) {
        e.stopPropagation();
        var menu = $('recentMenu');
        if (!menu) return;
        var open = menu.style.display === 'none';
        if (open) { renderRecentMenu(); menu.style.display = ''; }
        else menu.style.display = 'none';
        recentBtn.setAttribute('aria-expanded', open ? 'true' : 'false');
      });
    }
    document.addEventListener('click', function (e) {
      var menu = $('recentMenu'), wrap = $('recentWrap');
      if (menu && wrap && menu.style.display !== 'none' && !wrap.contains(e.target)) {
        menu.style.display = 'none';
        if (recentBtn) recentBtn.setAttribute('aria-expanded', 'false');
      }
    });
    $('sheet').addEventListener('change', function (e) { loadSheet(e.target.value); });
    $('hasHeader').addEventListener('change', function (e) {
      state.hasHeader = e.target.checked;
      // 重新识别标题行：勾选=首行是表头（列下拉显示 列字母·标题名），取消=首行是数据（只显示列字母）
      if (state.source === 'csv' && state.csvLines && state.csvLines.length) {
        state.header = state.hasHeader ? splitCsvLine(state.csvLines[0], state.csvDelimiter) : null;
      } else if (state.rows && state.rows.length) {
        state.header = state.hasHeader ? (state.rows[0] || null) : null;
      }
      buildColumnSelectors();
      // 重建选项后回填当前选中列，避免下拉显示跳回第一项
      $('timeCol').value = String(state.timeCol);
      $('weightCol').value = String(state.weightCol);
      $('auxCol').value = String(state.auxCol);
      $('auxCol2').value = String(state.auxCol2);
      updateAll();
    });
    $('timeCol').addEventListener('change', function (e) { state.timeCol = +e.target.value; updateAll(); });
    // 非标时间日期顺序：自动识别（默认）/ 手动日-月-年 / 手动月-日-年
    $('timeFmt').addEventListener('change', function (e) {
      state.dateOrder = e.target.value;
      updateAll();
    });
    // 重量列切换：时间轴不变，保留当前缩放窗口，不让视图跳回全量
    $('weightCol').addEventListener('change', function (e) { state.weightCol = +e.target.value; updateAll(true); });
    $('auxCol').addEventListener('change', function (e) {
      state.auxCol = +e.target.value;
      updateAll(true);
    });
    // 辅助2：独立右轴（绿色）；切换时保留缩放
    $('auxCol2').addEventListener('change', function (e) {
      state.auxCol2 = +e.target.value;
      updateAll(true);
    });
    $('windowSec').addEventListener('input', function (e) {
      var v = parseFloat(e.target.value);
      if (isNaN(v) || v <= 0) { v = 1; e.target.value = v; }
      state.windowSec = v;
      updateAll(true);
    });
    $('deltaKg').addEventListener('input', function (e) {
      var v = parseFloat(e.target.value); state.deltaKg = isNaN(v) || v < 0 ? 0 : v; updateAll(true);
    });
    $('highlightStable').addEventListener('change', function (e) { state.highlightStable = e.target.checked; updateAll(true); });
    // 坐标轴手动 min/max（仅全量视图生效，缩放时自动切默认）
    // 坐标轴 min/max：change 事件 = 输入框退出编辑（失焦/回车）后触发，编辑过程中不实时重绘
    $('wMin').addEventListener('change', onAxisInput('wMin', 'manualWMin'));
    $('wMax').addEventListener('change', onAxisInput('wMax', 'manualWMax'));
    $('aMin').addEventListener('change', onAxisInput('aMin', 'manualAMin'));
    $('aMax').addEventListener('change', onAxisInput('aMax', 'manualAMax'));
    $('a2Min').addEventListener('change', onAxisInput('a2Min', 'manualA2Min'));
    $('a2Max').addEventListener('change', onAxisInput('a2Max', 'manualA2Max'));
    $('wAxisReset').addEventListener('click', function () { resetAxis('w'); });
    $('aAxisReset').addEventListener('click', function () { resetAxis('a'); });
    $('a2AxisReset').addEventListener('click', function () { resetAxis('a2'); });
    // 数据截断
    $('truncView').addEventListener('click', function () {
      if (!state.parsed.length) return;
      var range = getCurrentRange();
      if (!range) { alert('请先在图上缩放到要保留的区间'); return; }
      var t0 = state.parsed[0].t.getTime();
      var tn = state.parsed[state.parsed.length - 1].t.getTime();
      if (range[0] <= t0 && range[1] >= tn) { alert('当前已是全量视图：请先在图上缩放到要保留的区间，或在下方手动输入起止时间。'); return; }
      doTruncate(range[0], range[1]);
    });
    $('truncApply').addEventListener('click', function () {
      if (!state.parsed.length) return;
      var sv = $('truncStart').value, ev = $('truncEnd').value;
      var parseT = state.relativeTime ? parseTruncRel : function (s) { return new Date(s).getTime(); };
      var t1 = sv ? parseT(sv) : null;
      var t2 = ev ? parseT(ev) : null;
      if (t1 == null && t2 == null) { alert('请输入起始时间或结束时间（至少填一个，留空一侧表示保留到数据头/尾）'); return; }
      if ((t1 != null && isNaN(t1)) || (t2 != null && isNaN(t2))) { alert('时间格式无效'); return; }
      doTruncate(t1, t2);
    });
    $('truncCancel').addEventListener('click', cancelTrunc);
    // 辅助1/辅助2 卡片标题：双击临时改名，悬浮框/轴名/图例同步更新
    bindCapRename('aux1Cap', 'aux1Name');
    bindCapRename('aux2Cap', 'aux2Name');
    // 基准线：点选基准 / 清除 / 设定重量
    $('pickBaseline').addEventListener('click', function () {
      if (state.pickMode) { disablePick(); return; }
      enablePick();
    });
    $('clearBaseline').addEventListener('click', function () {
      state.showBaseLine = false;
      state.baselineTime = null;
      disablePick();
      renderChart(true);
    });
    // 清除 Shift+点击 固定的悬浮标点
    $('clearPin').addEventListener('click', clearPin);
    // 控制栏总开关：隐藏/显示整个控制区卡片（记忆到 localStorage，刷新保持）
    var ctrlCard = $('ctrlCard');
    var tcBtn = $('toggleControls');
    function setControlsVisible(v) {
      if (ctrlCard) ctrlCard.style.display = v ? '' : 'none';
      if (tcBtn) {
        tcBtn.textContent = v ? '隐藏控制栏 ▲' : '显示控制栏 ▼';
        tcBtn.setAttribute('aria-expanded', v ? 'true' : 'false');
      }
      try { localStorage.setItem('wcControlsVisible', v ? '1' : '0'); } catch (e) { }
    }
    if (tcBtn) {
      tcBtn.addEventListener('click', function () {
        setControlsVisible(!ctrlCard || ctrlCard.style.display === 'none');
      });
      try { if (localStorage.getItem('wcControlsVisible') === '0') setControlsVisible(false); } catch (e) { }
    }
    $('setWeight').addEventListener('input', function (e) {
      var v = parseFloat(e.target.value);
      state.setWeight = isNaN(v) ? null : v;   // tooltip 每次悬浮实时读取，无需重渲染
    });
    $('followZoom').addEventListener('change', function (e) {
      state.followZoom = e.target.checked;
      var range = e.target.checked ? getCurrentRange() : null;
      renderStats(range);
      renderPreview(range);
    });
    $('stepLine').addEventListener('change', function (e) {
      state.stepLine = e.target.checked;
      renderChart(true);
    });
    bindDropzone();
  }

  // ---------- 拖拽导入 ----------
  var dragDepth = 0;
  function bindDropzone() {
    var dz = $('dropzone');
    var accepts = /\.(xlsx|xls|csv|txt|tsv)$/i;
    document.addEventListener('dragenter', function (e) {
      e.preventDefault(); e.stopPropagation();
      dragDepth++;
      var ok = hasFile(e);
      if (ok && dz) dz.classList.add('show');
      // 拖进来的不是文件对象（例如从 Excel 拖单元格）→ 直接把日志亮出来
      logDrag('dragenter ' + dtInfo(e) + (ok ? ' · 识别为文件 ✓' : ' · 未识别为文件 ✗'), !ok);
    });
    document.addEventListener('dragover', function (e) {
      e.preventDefault(); e.stopPropagation();
      if (hasFile(e) && dz) dz.classList.add('show');
    });
    document.addEventListener('dragleave', function (e) {
      e.preventDefault(); e.stopPropagation();
      dragDepth = Math.max(0, dragDepth - 1);
      if (dragDepth === 0 && dz) dz.classList.remove('show');
    });
    document.addEventListener('drop', function (e) {
      e.preventDefault(); e.stopPropagation();
      dragDepth = 0;
      if (dz) dz.classList.remove('show');
      try {
        var all = collectFiles(e);
        logDrag('drop ' + dtInfo(e) + ' → 取到 ' + all.length + ' 个文件');
        if (!all.length) {
          // 常见误操作：从 Excel 里拖选中的单元格内容 —— 那不是文件，页面上收不到文件
          logDrag('✗ 没有文件对象，已终止', true);
          alert('没有检测到文件。\n请从「文件资源管理器 / 访达」里把 .xlsx / .xls / .csv 文件拖进页面；\n从 Excel 里拖选中的单元格不算文件。');
          return;
        }
        var f = null;
        for (var i = 0; i < all.length; i++) { if (accepts.test(all[i].name || '')) { f = all[i]; break; } }
        if (!f) {
          logDrag('✗ 类型不支持：' + (all[0].name || '未知'), true);
          alert('暂不支持该文件类型，请拖入 .xlsx / .xls / .csv 文件。\n（收到：' + (all[0].name || '未知文件') + '）');
          return;
        }
        if (all.length > 1) {
          logDrag('多选 ' + all.length + ' 个，取「' + f.name + '」，其余忽略');
        }
        logDrag('→ 交给解析：' + f.name + (f.size ? '（' + Math.round(f.size / 1024) + ' KB）' : ''));
        handleFile(f);
      } catch (err) {
        logDrag('✗ drop 处理出错：' + err.message, true);
        alert('拖拽导入出错：' + err.message);
      }
    });

    // 收集拖入的文件：优先 dataTransfer.files；网盘等虚拟文件走 items.getAsFile()
    function collectFiles(e) {
      var dt = e.dataTransfer;
      if (!dt) return [];
      var out = [];
      if (dt.files && dt.files.length) {
        out = Array.prototype.slice.call(dt.files, 0);
      } else if (dt.items) {
        for (var i = 0; i < dt.items.length; i++) {
          var it = dt.items[i];
          if (it && it.kind === 'file' && it.getAsFile) {
            var f = it.getAsFile();
            if (f) out.push(f);
          }
        }
      }
      return out;
    }

    // 是否真的拖了文件：types 含 'Files' 或 items 里有 kind=file
    function hasFile(e) {
      var dt = e.dataTransfer;
      if (!dt) return false;
      if (dt.types && Array.prototype.indexOf.call(dt.types, 'Files') >= 0) return true;
      if (dt.items && dt.items.length) {
        for (var i = 0; i < dt.items.length; i++) {
          if (dt.items[i] && dt.items[i].kind === 'file') return true;
        }
      }
      return false;
    }

    // 兜底入口：Ctrl+V 粘贴导入
    //  1) 资源管理器里 Ctrl+C 复制的文件 → 走文件读取
    //  2) Excel 里选中单元格 Ctrl+C → 剪贴板是 Tab 分隔文本 → 直接当表格导入
    // （Windows 下浏览器以管理员身份运行、或企业策略禁用跨窗口拖放时，拖拽会失效，粘贴仍可用）
    document.addEventListener('paste', function (e) {
      try {
        var cd = e.clipboardData;
        if (!cd) return;

        // 1) 粘贴的是文件
        if (cd.files && cd.files.length) {
          var f = null;
          for (var i = 0; i < cd.files.length; i++) {
            if (accepts.test(cd.files[i].name || '')) { f = cd.files[i]; break; }
          }
          if (!f) { logDrag('✗ 粘贴的文件类型不支持：' + (cd.files[0].name || '未知')); return; }
          logDrag('✓ 粘贴导入：' + f.name);
          handleFile(f);
          return;
        }

        // 2) 粘贴的是文本：别干扰页面上的输入框（坐标轴、阈值等）
        var el = e.target;
        while (el && el !== document) {
          if (el.nodeType === 1) {
            var tag = el.tagName.toLowerCase();
            if (tag === 'input' || tag === 'textarea' || tag === 'select' || el.isContentEditable) return;
          }
          el = el.parentNode;
        }

        var text = cd.getData('text/plain') || '';
        if (!text.trim()) return;
        var rows = text.split(/\r?\n/).filter(function (r) { return r.trim() !== ''; });
        var hasTab = text.indexOf('\t') >= 0;
        var hasDelim = hasTab || rows.some(function (r) { return /[,;|]/.test(r); });
        if (!hasDelim) return;                    // 普通文字，不是表格
        if (rows.length < 2 && !hasTab) return;   // 单列数据无法分时间/重量两列

        e.preventDefault();
        logDrag('✓ 粘贴表格数据：' + rows.length + ' 行');
        showFileName('剪贴板粘贴 · ' + rows.length + ' 行');
        parseCsvText(text, '剪贴板粘贴 · ' + rows.length + ' 行');
      } catch (err) { logDrag('✗ 粘贴处理出错：' + err.message, true); }
    });
  }

  // ---------- 启动 ----------
  // 注：index.html 用动态 <script> 带时间戳加载本文件（破 CDN 缓存），
  //     动态脚本可能在 DOMContentLoaded 之后才执行，故需按 readyState 判断。
  function start() {
    initChart();
    bind();
    var v = document.getElementById('appVer');
    if (v) {
      v.textContent = 'v' + APP_VERSION;
      // 版本徽标点一下可显示/隐藏拖拽日志（默认隐藏，排查问题时再叫出来）
      v.title = '点击显示 / 隐藏拖拽日志';
      v.style.cursor = 'pointer';
      v.addEventListener('click', function () {
        var el = document.getElementById('dragLog');
        if (el) el.style.display = (el.style.display === 'none' ? '' : 'none');
      });
    }
    try { console.log('[WeightChart] app.js v' + APP_VERSION + ' 已加载，拖拽监听已就绪（点标题旁版本徽标可显示拖拽日志）'); } catch (e) { }
    // URL 带 debug 时日志常显，例如 index.html?debug —— 方便远程排查
    try {
      if (location.search.indexOf('debug') >= 0 || location.hash.indexOf('debug') >= 0) {
        var dl = document.getElementById('dragLog');
        if (dl) dl.style.display = '';
      }
    } catch (e) { }
  }
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', start);
  } else {
    start();
  }
})();
