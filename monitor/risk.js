/* risk.js — 查验风险学习模块（独立，不影响原看板）
 * 归属规则（用户裁定）：
 *   国外查验：国家∈{德国,法国,英国} → 查我方；其他国家 → 代理层级
 *   国内查验：链接含"报关" → 查我方；链接空白 → 查货代层级
 * 风险分 = 贝叶斯平滑查验率 × 100，先验=当前筛选池查验率，伪计数 M=20
 */
(function (global) {
  'use strict';

  var FIELD = {
    biz: '客户', shop: '店铺名', country: '国家', mode: '类型',
    agent: '代理', attr: '产品属性', channel: '素芸物流渠道',
    shipDate: '仓库出货日期', arrDate: '到港日期', link: '链接',
    domStart: '国内开始查验时间', forStart: '国外开始查验时间'
  };
  var OUR_COUNTRIES = ['德国', '法国', '英国'];
  var M_PRIOR = 20;

  function norm(v) {
    if (v === null || v === undefined) return '';
    if (v instanceof Date) {
      return v.getFullYear() + '-' + String(v.getMonth() + 1).padStart(2, '0') + '-' + String(v.getDate()).padStart(2, '0');
    }
    return String(v).trim();
  }
  function monthOf(v) {
    var s = norm(v);
    var m = s.match(/^(\d{4})-(\d{2})/);
    if (m) return m[1] + '-' + m[2];
    var m2 = s.match(/^(\d{4})\/(\d{1,2})/);
    if (m2) return m2[1] + '-' + m2[2].padStart(2, '0');
    return '';
  }

  // 把 data.json 的对象行解析成风险记录
  function parseRows(rows) {
    var recs = [];
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      var domInsp = norm(r[FIELD.domStart]) !== '';
      var forInsp = norm(r[FIELD.forStart]) !== '';
      var country = norm(r[FIELD.country]);
      var link = norm(r[FIELD.link]);
      var ours = false, agent = false;
      if (forInsp) { if (OUR_COUNTRIES.indexOf(country) >= 0) ours = true; else agent = true; }
      if (domInsp) { if (link.indexOf('报关') >= 0) ours = true; else agent = true; }
      recs.push({
        biz: norm(r[FIELD.biz]), shop: norm(r[FIELD.shop]),
        country: country, mode: norm(r[FIELD.mode]), agent: norm(r[FIELD.agent]),
        attr: norm(r[FIELD.attr]), channel: norm(r[FIELD.channel]),
        shipMonth: monthOf(r[FIELD.shipDate]), arrMonth: monthOf(r[FIELD.arrDate]),
        inspected: domInsp || forInsp, domInsp: domInsp, forInsp: forInsp,
        ours: ours, agentLevel: agent
      });
    }
    return recs;
  }

  // 聚合：filters 逐字段筛选；groupBy 维度组合；attribution=all|ours|agent；timeField=shipMonth|arrMonth
  function aggregate(recs, opt) {
    var filters = opt.filters || {}, groupBy = opt.groupBy || [];
    var attribution = opt.attribution || 'all', timeField = opt.timeField || 'shipMonth';
    var timeVal = opt.timeVal || '全部', minSamples = opt.minSamples || 5;
    var pool = recs.filter(function (r) {
      for (var k in filters) {
        if (filters[k] && filters[k] !== '全部' && norm(r[k]) !== filters[k]) return false;
      }
      if (timeField === 'shipMonth' || timeField === 'arrMonth') {
        if (timeVal !== '全部' && r[timeField] !== timeVal) return false;
      }
      return true;
    });
    var cntKey = attribution === 'ours' ? 'ours' : attribution === 'agent' ? 'agentLevel' : 'inspected';
    var totalInsp = 0;
    pool.forEach(function (r) { if (r[cntKey]) totalInsp++; });
    var p0 = pool.length ? totalInsp / pool.length : 0;

    var map = {};
    pool.forEach(function (r) {
      var parts = groupBy.map(function (k) { return k === 'shipMonth' || k === 'arrMonth' ? r[k] : (r[k] || '(空)'); });
      var key = parts.join(' · ') || '全部';
      var g = map[key] || (map[key] = { key: key, n: 0, inspected: 0, ours: 0, agentLevel: 0 });
      g.n++;
      if (r.inspected) g.inspected++;
      if (r.ours) g.ours++;
      if (r.agentLevel) g.agentLevel++;
    });

    var out = [];
    for (var key in map) {
      var g = map[key];
      if (g.n < minSamples) continue;
      var k = g[cntKey];
      var rate = g.n ? k / g.n : 0;
      var smooth = (k + M_PRIOR * p0) / (g.n + M_PRIOR);
      out.push({
        key: g.key, n: g.n, k: k, rate: rate, smooth: smooth,
        score: Math.round(smooth * 100), oursN: g.ours, agentN: g.agentLevel, inspN: g.inspected
      });
    }
    out.sort(function (a, b) { return (b.score - a.score) || (b.n - a.n); });
    return { rows: out, p0: p0, totalN: pool.length, totalInsp: totalInsp };
  }

  function level(score) { return score >= 30 ? '高' : score >= 15 ? '中' : '低'; }

  global.RiskCore = {
    FIELD: FIELD, OUR_COUNTRIES: OUR_COUNTRIES, M_PRIOR: M_PRIOR,
    norm: norm, monthOf: monthOf, parseRows: parseRows, aggregate: aggregate, level: level
  };
})(typeof window !== 'undefined' ? window : globalThis);

if (typeof document !== 'undefined') {
  (function () {
    'use strict';
    var RC = window.RiskCore;
    var allRecs = [];
    var chart = null;
    var GROUP_FIELDS = [
      { k: 'country', label: '国家' }, { k: 'mode', label: '运输方式' },
      { k: 'agent', label: '货代' }, { k: 'attr', label: '产品属性' },
      { k: 'biz', label: '事业部' }, { k: 'shop', label: '店铺' },
      { k: 'channel', label: '物流渠道' }, { k: 'shipMonth', label: '出货月' }
    ];
    var DEFAULT_GROUP = ['country', 'mode', 'agent', 'attr'];

    function $(id) { return document.getElementById(id); }
    function esc(s) { return String(s).replace(/[&<>"]/g, function (c) { return ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]; }); }

    function uniqueVals(field) {
      var set = {};
      allRecs.forEach(function (r) { var v = RC.norm(r[field]); if (v) set[v] = 1; });
      return Object.keys(set).sort();
    }
    function fillSelect(id, vals, withAll) {
      var el = $(id); if (!el) return;
      var cur = el.value;
      var html = withAll ? '<option value="全部">全部</option>' : '';
      vals.forEach(function (v) { html += '<option value="' + esc(v) + '">' + esc(v) + '</option>'; });
      el.innerHTML = html;
      if (cur && vals.indexOf(cur) >= 0) el.value = cur;
    }

    function initFilters() {
      fillSelect('fBiz', uniqueVals('biz'), true);
      fillSelect('fShop', uniqueVals('shop'), true);
      fillSelect('fCountry', uniqueVals('country'), true);
      fillSelect('fMode', uniqueVals('mode'), true);
      fillSelect('fAgent', uniqueVals('agent'), true);
      var months = uniqueVals('shipMonth').filter(function (m) { return /^\d{4}-\d{2}$/.test(m); });
      fillSelect('fTime', months, true);
      var g = $('groupBox');
      if (g) {
        g.innerHTML = GROUP_FIELDS.map(function (f) {
          var checked = DEFAULT_GROUP.indexOf(f.k) >= 0 ? ' checked' : '';
          return '<label class="chk"><input type="checkbox" value="' + f.k + '"' + checked + '>' + f.label + '</label>';
        }).join('');
      }
    }

    function readOpt() {
      var filters = {
        biz: $('fBiz').value, shop: $('fShop').value, country: $('fCountry').value,
        mode: $('fMode').value, agent: $('fAgent').value
      };
      var groupBy = [];
      document.querySelectorAll('#groupBox input:checked').forEach(function (el) { groupBy.push(el.value); });
      if (!groupBy.length) groupBy = ['country', 'mode'];
      var p = document.querySelector('input[name="attr"]:checked');
      return {
        filters: filters, groupBy: groupBy,
        attribution: p ? p.value : 'all',
        timeField: 'shipMonth', timeVal: $('fTime').value,
        minSamples: parseInt($('fMin').value, 10) || 5
      };
    }

    function render() {
      if (!allRecs.length) return;
      var opt = readOpt();
      var res = RC.aggregate(allRecs, opt);
      var attrLabel = { all: '全部查验', ours: '查我方货', agent: '查货代层级' }[opt.attribution];
      $('riskSummary').innerHTML =
        '筛选池 <b>' + res.totalN.toLocaleString() + '</b> 票 ｜ ' + attrLabel + ' <b>' + res.totalInsp.toLocaleString() +
        '</b> 票 ｜ 基线查验率 <b>' + (res.p0 * 100).toFixed(1) + '%</b> ｜ 组合数 ' + res.rows.length +
        '（最少样本 ' + opt.minSamples + '）';
      var tb = $('riskTable');
      if (!res.rows.length) { tb.innerHTML = '<tr><td colspan="7">无满足条件的组合</td></tr>'; drawChart([]); return; }
      var html = '<tr><th>维度组合</th><th>票数</th><th>查验票</th><th>查验率</th><th>我方</th><th>货代</th><th>风险分</th></tr>';
      res.rows.slice(0, 60).forEach(function (r) {
        var lv = RC.level(r.score);
        var cls = lv === '高' ? 'rk-high' : lv === '中' ? 'rk-mid' : 'rk-low';
        html += '<tr><td>' + esc(r.key) + '</td><td>' + r.n + '</td><td>' + r.k + '</td>' +
          '<td>' + (r.rate * 100).toFixed(1) + '%</td><td>' + r.oursN + '</td><td>' + r.agentN + '</td>' +
          '<td class="' + cls + '">' + r.score + ' ' + lv + '</td></tr>';
      });
      tb.innerHTML = html;
      drawChart(res.rows.slice(0, 15));
    }

    function drawChart(rows) {
      var el = $('riskChart');
      if (!el) return;
      if (!rows.length) { el.innerHTML = '<div class="chart-empty">无数据</div>'; return; }
      if (!window.echarts) { el.innerHTML = '<div class="chart-empty">图表库未加载</div>'; return; }
      if (!chart) chart = window.echarts.init(el);
      var cats = rows.map(function (r) { return r.key; }).reverse();
      var vals = rows.map(function (r) { return r.score; }).reverse();
      chart.setOption({
        grid: { left: 190, right: 30, top: 10, bottom: 24 },
        xAxis: { type: 'value', max: 100, splitLine: { lineStyle: { opacity: .3 } } },
        yAxis: { type: 'category', data: cats, axisLabel: { width: 180, overflow: 'truncate' } },
        tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' } },
        series: [{
          type: 'bar', data: vals, barMaxWidth: 16,
          itemStyle: { color: function (p) { return p.value >= 30 ? '#d64545' : p.value >= 15 ? '#e0a020' : '#3a9d5d'; } },
          label: { show: true, position: 'right', formatter: '{c}' }
        }]
      }, true);
    }

    function setLoading(on, msg) {
      var b = $('loadError'); if (b) b.style.display = on ? 'block' : 'none';
      if (on) { var m = $('loadErrorMsg'); if (m) m.textContent = msg || '加载中…'; }
    }

    async function loadData(file) {
      setLoading(true, '正在加载 data.json…');
      try {
        var data;
        if (file) {
          var buf = await file.arrayBuffer();
          var wb = window.XLSX.read(buf, { type: 'array' });
          var ws = wb.Sheets[wb.SheetNames[0]];
          data = { rows: window.XLSX.utils.sheet_to_json(ws, { defval: '' }) };
        } else {
          var ctrl = new AbortController();
          var timer = setTimeout(function () { ctrl.abort(); }, 180000);
          var resp;
          try { resp = await fetch('data.json?v=' + Date.now(), { cache: 'no-store', signal: ctrl.signal }); }
          finally { clearTimeout(timer); }
          if (!resp.ok) throw new Error('HTTP ' + resp.status);
          data = await resp.json();
          if (Array.isArray(data.headers) && Array.isArray(data.rows) && data.rows.length && Array.isArray(data.rows[0])) {
            var h = data.headers;
            data.rows = data.rows.map(function (a) {
              var o = {}; for (var i = 0; i < h.length; i++) o[h[i]] = a[i]; return o;
            });
          }
        }
        var rows = Array.isArray(data.rows) ? data.rows : [];
        if (!rows.length) throw new Error('无记录');
        allRecs = RC.parseRows(rows);
        if (data.meta && data.meta.dataDate) $('hdrDate').textContent = '数据基准日 ' + data.meta.dataDate;
        setLoading(false);
        initFilters();
        render();
      } catch (e) {
        setLoading(true, '加载失败：' + (e && e.message ? e.message : String(e)) + '。可点重试或选择本地 xlsx 应急加载。');
      }
    }

    function bind() {
      $('btnLoad').addEventListener('click', function () { loadData(null); });
      $('retryBtn').addEventListener('click', function () { loadData(null); });
      $('fallback').addEventListener('change', function (e) { if (e.target.files[0]) loadData(e.target.files[0]); });
      ['fBiz', 'fShop', 'fCountry', 'fMode', 'fAgent', 'fTime', 'fMin'].forEach(function (id) {
        $(id).addEventListener('change', render);
      });
      $('groupBox').addEventListener('change', render);
      document.querySelectorAll('input[name="attr"]').forEach(function (el) { el.addEventListener('change', render); });
    }

    window.addEventListener('DOMContentLoaded', function () {
      bind();
      loadData(null);
    });
  })();
}
