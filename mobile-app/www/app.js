/**
 * 开封空气统计 App 前端视图控制器（5 页签合一）
 */
(function (global) {
  'use strict';

  const $ = (id) => document.getElementById(id);
  const Core = global.AirCore;
  const Storage = global.AirStorage;

  const TAB_TITLES = {
    daily: '按日统计 · 通许24小时',
    realtime: '实时盯盘 · 气象溯源 · 预警',
    citydaily: '全市71乡镇 · 按月日报',
    mrank: '全市71乡镇 · 月排名',
    wrank: '全市71乡镇 · 周排名',
  };

  let curTab = 'daily';
  let lastDailyData = null;
  let lastRtData = null;
  let curHourlyCat = 'tongxu_all';
  let rtTimer = null;

  let lastCDData = null;
  let lastMRData = null;
  let lastWRData = null;
  let isSyncing = false;

  function fmtVal(v) {
    return (v === null || v === undefined || v === '') ? '' : v;
  }

  function setStatus(id, msg, cls = '') {
    const el = $(id);
    if (!el) return;
    el.textContent = msg;
    el.className = 'status-bar' + (cls ? ' ' + cls : '');
  }

  function switchAppTab(name) {
    curTab = name;
    $('header-title').textContent = TAB_TITLES[name] || '开封空气统计';
    ['daily', 'realtime', 'citydaily', 'mrank', 'wrank'].forEach(t => {
      $('nav-' + t).classList.toggle('active', t === name);
      $('panel-' + t).classList.toggle('active', t === name);
    });
    window.scrollTo(0, 0);

    if (name === 'realtime' && !lastRtData) loadRealtime();
    if (name === 'citydaily' && !lastCDData) loadCityMonth();
    if (name === 'mrank' && !lastMRData) loadMonthRanking();
    if (name === 'wrank' && !lastWRData) loadWeekRanking();
  }

  // ==================== Tab 1: 按日24小时 ====================
  function initDailyTab() {
    $('daily-date').value = Core.formatYMD(Core.addDays(new Date(), -1));
  }

  function selectQuickDate(offsetDays) {
    $('daily-date').value = Core.formatYMD(Core.addDays(new Date(), offsetDays));
    loadDaily(false);
  }

  async function loadDaily(force) {
    const dateStr = $('daily-date').value;
    if (!dateStr) { setStatus('daily-status', '请先选择日期', 'err'); return; }
    $('btn-daily-load').disabled = true;
    $('btn-daily-force').disabled = true;
    setStatus('daily-status', force ? `正在补拉 ${dateStr} 缺失时段（已有数据保持不变）...` : `正在加载 ${dateStr} 24小时数据...`);
    try {
      const d = await Core.buildDailyResponse(dateStr, force, (done, total, h) => {
        setStatus('daily-status', `正在拉取 ${dateStr} 缺失时段：${done}/${total}（${String(h).padStart(2, '0')}:00）...`);
      });
      lastDailyData = d;
      const msg = d.fetched_hours > 0
        ? `${d.date} 加载完成（新拉 ${d.fetched_hours} 个缺失时段，保留 ${d.skipped_hours} 个已有时段）`
        : `${d.date} 加载完成（本地缓存，无需联网拉取）`;
      setStatus('daily-status', msg, 'ok');
      reRenderDaily();
    } catch (e) {
      setStatus('daily-status', '加载失败：' + (e.message || e), 'err');
    } finally {
      $('btn-daily-load').disabled = false;
      $('btn-daily-force').disabled = false;
    }
  }

  function reRenderDaily() {
    if (!lastDailyData) return;
    renderSingleTownHourly();
    renderTongxuHourly('tx-pm25-wrap', lastDailyData.rows, lastDailyData.ref_rows, lastDailyData.avg_row, 'pm25', 'avg_pm25', 'worst_pm25', 'worst_avg_pm25');
    renderTongxuHourly('tx-pm10-wrap', lastDailyData.rows, lastDailyData.ref_rows, lastDailyData.avg_row, 'pm10', 'avg_pm10', 'worst_pm10', 'worst_avg_pm10');
  }

  function renderSingleTownHourly() {
    if (!lastDailyData || !lastDailyData.rows || !lastDailyData.rows.length) return;
    const sel = $('single-town-select');
    const mn = sel ? sel.value : '849';
    const row = lastDailyData.rows.find(r => r.mn === mn) || lastDailyData.rows[0];
    $('single-town-title').textContent = `${row.short} 24 小时逐时数据`;
    let html = '<table><thead>';
    html += '<tr><th colspan="3" class="cz-seg-head">00:00 ~ 11:00</th><th colspan="3" class="cz-seg-head">12:00 ~ 23:00</th></tr>';
    html += '<tr><th>时段</th><th>PM2.5</th><th>PM10</th><th>时段</th><th>PM2.5</th><th>PM10</th></tr>';
    html += '</thead><tbody>';
    for (let i = 0; i < 12; i++) {
      const h1 = `${String(i).padStart(2, '0')}:00`;
      const h2 = `${String(i + 12).padStart(2, '0')}:00`;
      html += `<tr>
        <td>${h1}</td><td>${fmtVal(row.pm25[i])}</td><td>${fmtVal(row.pm10[i])}</td>
        <td>${h2}</td><td>${fmtVal(row.pm25[i + 12])}</td><td>${fmtVal(row.pm10[i + 12])}</td>
      </tr>`;
    }
    html += '</tbody></table>';
    $('cz-hourly-wrap').innerHTML = html;
  }

  function renderTongxuHourly(elId, rows, refRows, avgRow, key, avgKey, worstKey, worstAvgKey) {
    let html = '<table class="sticky-2"><thead><tr><th>序号</th><th class="left">乡镇</th>';
    for (let h = 0; h < 24; h++) html += `<th>${String(h).padStart(2, '0')}时</th>`;
    html += '<th>日均</th></tr></thead><tbody>';

    rows.forEach(r => {
      html += `<tr><td>${r.idx}</td><td class="left">${r.short}</td>`;
      r[key].forEach((v, h) => {
        const wr = r[worstKey] ? r[worstKey][h] : null;
        if (v !== null && v !== undefined && wr) {
          html += `<td class="worst-cell">${v}<span class="worst-rank">倒${wr}</span></td>`;
        } else {
          html += `<td>${fmtVal(v)}</td>`;
        }
      });
      const avgVal = r[avgKey];
      const wAvg = r[worstAvgKey];
      if (avgVal !== null && avgVal !== undefined && wAvg) {
        html += `<td class="worst-cell">${avgVal}<span class="worst-rank">倒${wAvg}</span></td></tr>`;
      } else {
        html += `<td><strong>${fmtVal(avgVal)}</strong></td></tr>`;
      }
    });

    if (avgRow) {
      html += '<tr class="avg-row"><td>-</td><td class="left">均值</td>';
      avgRow[key].forEach(v => { html += `<td>${fmtVal(v)}</td>`; });
      html += `<td>${fmtVal(avgRow[avgKey])}</td></tr>`;
    }

    if ($('chk-show-ref').checked && refRows && refRows.length) {
      html += '<tr class="ref-sep-row"><td colspan="27">县城及园区参照站点（不计入11乡镇均值与倒数排名）</td></tr>';
      refRows.forEach(r => {
        html += `<tr class="ref-row"><td>参${r.idx}</td><td class="left">${r.short}<span class="tag-ref">${r.tag}</span></td>`;
        r[key].forEach(v => { html += `<td>${fmtVal(v)}</td>`; });
        html += `<td><strong>${fmtVal(r[avgKey])}</strong></td></tr>`;
      });
    }
    html += '</tbody></table>';
    $(elId).innerHTML = html;
  }

  async function exportDaily11Excel() {
    const dateStr = $('daily-date').value;
    if (!dateStr) { setStatus('daily-status', '请先选择日期', 'err'); return; }
    $('btn-daily-excel').disabled = true;
    setStatus('daily-status', `正在生成 ${dateStr} 11乡镇小时统计 Excel...`);
    try {
      const d = (lastDailyData && lastDailyData.date === dateStr)
        ? lastDailyData
        : await Core.buildDailyResponse(dateStr, false);
      const { filename, bytes } = Core.buildDaily11TownsXlsxBytes(d);
      const res = await Storage.exportAndShareXlsx(filename, bytes);
      setStatus('daily-status', res.cancelled ? `已生成 ${filename}` : `已导出：${filename}`, 'ok');
    } catch (e) {
      setStatus('daily-status', '导出失败：' + (e.message || e), 'err');
    } finally {
      $('btn-daily-excel').disabled = false;
    }
  }

  async function exportChangzhiExcel() {
    const dateStr = $('daily-date').value;
    if (!dateStr) { setStatus('daily-status', '请先选择日期', 'err'); return; }
    const sel = $('single-town-select');
    const mn = sel ? sel.value : '849';
    const townName = sel && sel.options && sel.options[sel.selectedIndex] ? sel.options[sel.selectedIndex].text : '单乡镇';
    $('btn-cz-excel').disabled = true;
    setStatus('daily-status', `正在生成 ${townName} ${dateStr} 24小时 Excel...`);
    try {
      const d = (lastDailyData && lastDailyData.date === dateStr)
        ? lastDailyData
        : await Core.buildDailyResponse(dateStr, false);
      const { filename, bytes } = Core.buildChangzhi24hXlsxBytes(d, mn);
      const res = await Storage.exportAndShareXlsx(filename, bytes);
      setStatus('daily-status', res.cancelled ? `已生成 ${filename}` : `已导出：${filename}`, 'ok');
    } catch (e) {
      setStatus('daily-status', '导出失败：' + (e.message || e), 'err');
    } finally {
      $('btn-cz-excel').disabled = false;
    }
  }

  // ==================== Tab 2: 实时盯盘 ====================
  function initThresholds() {
    try {
      const p25 = localStorage.getItem('air_thr_pm25');
      const p10 = localStorage.getItem('air_thr_pm10');
      if (p25) $('thr-pm25').value = p25;
      if (p10) $('thr-pm10').value = p10;
    } catch (_e) { /* ignore */ }
  }

  function saveThresholds() {
    try {
      localStorage.setItem('air_thr_pm25', $('thr-pm25').value || '75');
      localStorage.setItem('air_thr_pm10', $('thr-pm10').value || '150');
    } catch (_e) { /* ignore */ }
    renderRealtime();
  }

  function toggleAutoRefresh() {
    if (rtTimer) { clearInterval(rtTimer); rtTimer = null; }
    if ($('chk-auto-rt').checked) {
      rtTimer = setInterval(() => {
        if (curTab === 'realtime') loadRealtime();
      }, 300000);
    }
  }

  async function loadRealtime() {
    $('btn-rt-refresh').disabled = true;
    setStatus('rt-status', '正在同步 5 分钟实时数据、气象五参数及最新整点 116 站数据...');
    try {
      const d = await Core.buildRealtimeOverview();
      lastRtData = d;
      setStatus('rt-status', `已刷新（${d.fetched_at}）· 最新整点发布：${d.hour_time}`, 'ok');
      renderRealtime();
    } catch (e) {
      setStatus('rt-status', '加载失败：' + (e.message || e), 'err');
    } finally {
      $('btn-rt-refresh').disabled = false;
    }
  }

  function setHourlyCat(cat) {
    curHourlyCat = cat;
    document.querySelectorAll('#rt-cat-pills .pill-btn').forEach(b => {
      b.classList.toggle('active', b.dataset.cat === cat);
    });
    renderHourlyBoard();
  }

  function renderRealtime() {
    if (!lastRtData) return;
    renderSummaryCards();
    renderAlerts();
    renderMinuteTable();
    renderHourlyBoard();
  }

  function renderSummaryCards() {
    const d = lastRtData;
    const cz = d.changzhi || {};
    const wx = d.weather || {};
    const up = d.upwind || {};

    const w25Badge = cz.tx_worst_pm25 ? `<span class="worst-rank">倒${cz.tx_worst_pm25}</span>` : '';
    const w10Badge = cz.tx_worst_pm10 ? `<span class="worst-rank">倒${cz.tx_worst_pm10}</span>` : '';
    const rankInfo = (cz.tx_rank_pm25 || cz.tx_rank_pm10)
      ? `通许11乡镇顺位：PM2.5 第${cz.tx_rank_pm25 || '--'}名 · PM10 第${cz.tx_rank_pm10 || '--'}名`
      : '暂无通许顺位';

    const card1 = `<div class="stat-card self">
      <div class="st-title"><span>长智镇最新整点状态</span><span class="st-time">${cz.rec_time || d.hour_time}</span></div>
      <div class="metric-row">
        <div class="metric-box"><div class="m-label">PM2.5</div><div class="m-val">${cz.pm25 ?? '--'}${w25Badge}</div></div>
        <div class="metric-box"><div class="m-label">PM10</div><div class="m-val">${cz.pm10 ?? '--'}${w10Badge}</div></div>
        <div class="metric-box"><div class="m-label">AQI</div><div class="m-val">${cz.aqi ?? '--'} <span class="aqi-pill ${cz.aqi_cls || 'aqi-none'}">${cz.aqi_level || '无'}</span></div></div>
      </div>
      <div class="diag-box">${rankInfo} · 首要污染物：<strong>${cz.primary || '无'}</strong></div>
    </div>`;

    const card2 = `<div class="stat-card wx">
      <div class="st-title"><span>通许实时气象五参数</span><span class="st-time">${wx.wind_time || ''}</span></div>
      <div class="metric-row">
        <div class="metric-box"><div class="m-label">风向 (${wx.source_wind || ''})</div><div class="m-val">${wx.dir_label || '--'}</div></div>
        <div class="metric-box"><div class="m-label">风速</div><div class="m-val">${wx.ws !== null && wx.ws !== undefined ? wx.ws + ' m/s' : '--'}</div></div>
        <div class="metric-box"><div class="m-label">湿度</div><div class="m-val">${wx.hu !== null && wx.hu !== undefined ? wx.hu + '%' : '--'}</div></div>
      </div>
      <div class="diag-box">市区气温：<strong>${wx.ta !== null && wx.ta !== undefined ? wx.ta + ' ℃' : '--'}</strong> · 气压：<strong>${wx.pa !== null && wx.pa !== undefined ? wx.pa + ' hPa' : '--'}</strong>${wx.wd !== null && wx.wd !== undefined ? ` · 风向角 ${wx.wd}°` : ''}</div>
    </div>`;

    let chipsHtml = '';
    (up.surround || []).forEach(s => {
      const cls = s.is_upwind ? 'compass-chip upwind-hit' : 'compass-chip';
      chipsHtml += `<span class="${cls}">${s.dir}·${s.name.replace('通许', '').replace('祥符', '').replace('杞县', '')}: ${s.pm25 ?? '--'}/${s.pm10 ?? '--'}</span>`;
    });

    const card3 = `<div class="stat-card upwind">
      <div class="st-title"><span>上风向传输溯源（以长智镇为中心）</span><span class="st-time">${up.dir_label || ''}</span></div>
      <div class="diag-box" style="margin-top:0">${up.diagnosis || ''}</div>
      <div class="compass-grid">${chipsHtml}</div>
    </div>`;

    $('rt-summary-cards').innerHTML = card1 + card2 + card3;
  }

  function renderAlerts() {
    const d = lastRtData;
    const thr25 = parseFloat($('thr-pm25').value || '75');
    const thr10 = parseFloat($('thr-pm10').value || '150');
    const scope = $('alert-scope').value;
    const inScope = (cat, isTx) => scope === 'all' || cat === 'tongxu_11' || cat === 'tongxu_ref' || isTx;

    const exceeds = [];
    d.hourly_stations.forEach(s => {
      if (!inScope(s.category, false)) return;
      if ((s.pm25 !== null && s.pm25 > thr25) || (s.pm10 !== null && s.pm10 > thr10)) {
        exceeds.push(`[整点] ${s.name}：PM2.5=${s.pm25 ?? '--'} / PM10=${s.pm10 ?? '--'}`);
      }
    });
    d.minute_rt.forEach(s => {
      if (!inScope('minute_rt', s.is_tongxu)) return;
      if ((s.pm25 !== null && s.pm25 > thr25) || (s.pm10 !== null && s.pm10 > thr10)) {
        exceeds.push(`[5分钟] ${s.name}：PM2.5=${s.pm25 ?? '--'} / PM10=${s.pm10 ?? '--'}`);
      }
    });

    const invs = d.anomalies.inversions.filter(x => inScope(x.category, x.mn === '83' || x.mn === '85'));
    const offs = d.anomalies.offlines.filter(x => inScope(x.category, false));
    const qcs = d.anomalies.qc_faults.filter(x => scope === 'all' || x.is_tongxu);

    const listOrNone = (arr, fn) => arr.length
      ? `<ul class="alert-list">${arr.map(x => `<li>${fn(x)}</li>`).join('')}</ul>`
      : '<div style="font-size:11.8px;color:#64748b">当前范围内无异常</div>';

    $('rt-alerts').innerHTML = `
      <div class="alert-col red">
        <h3>超标告警 (${exceeds.length})</h3>
        ${listOrNone(exceeds, x => x)}
      </div>
      <div class="alert-col orange">
        <h3>PM2.5 &gt; PM10 倒挂 (${invs.length})</h3>
        ${listOrNone(invs, x => `[${x.source}] ${x.name}：PM2.5=${x.pm25} &gt; PM10=${x.pm10}`)}
      </div>
      <div class="alert-col yellow">
        <h3>断线缺测 / 仪器质控 (${offs.length + qcs.length})</h3>
        ${listOrNone(
          offs.map(x => `[断线] ${x.name}（PM2.5/PM10均无数据）`).concat(qcs.map(x => `[质控] ${x.name}：${x.issues.join('，')}`)),
          x => x
        )}
      </div>
    `;
  }

  function renderMinuteTable() {
    const rows = lastRtData.minute_rt || [];
    if (!rows.length) { $('rt-minute-wrap').innerHTML = '<div class="empty">暂无 5 分钟实时数据</div>'; return; }
    let html = '<table><thead><tr><th class="left">站点</th><th>采集时间</th><th>PM2.5</th><th>PM10</th><th>O3</th><th>NO2</th><th>SO2</th><th>CO</th><th>风向/风速</th><th>湿度</th><th>质控状态</th></tr></thead><tbody>';
    rows.forEach(r => {
      const cls = r.is_tongxu ? ' class="self-row"' : '';
      const badges = [];
      if (r.inversion) badges.push('<span class="badge-inv">倒挂</span>');
      r.qc_issues.forEach(q => badges.push(`<span class="badge-warn">${q}</span>`));
      if (!badges.length) badges.push('<span class="badge-ok">正常</span>');
      const windStr = (r.ws !== null || r.wd !== null) ? `${r.dir_label} ${r.ws ?? '--'}m/s` : '--';
      html += `<tr${cls}>
        <td class="left">${r.name}${r.is_tongxu ? '<span class="tag-self">通许</span>' : ''}</td>
        <td>${r.rec_time}</td>
        <td><strong>${fmtVal(r.pm25)}</strong></td>
        <td><strong>${fmtVal(r.pm10)}</strong></td>
        <td>${fmtVal(r.o3)}</td><td>${fmtVal(r.no2)}</td><td>${fmtVal(r.so2)}</td><td>${fmtVal(r.co)}</td>
        <td>${windStr}</td>
        <td>${r.hu !== null ? r.hu + '%' : '--'}</td>
        <td>${badges.join(' ')}</td>
      </tr>`;
    });
    html += '</tbody></table>';
    $('rt-minute-wrap').innerHTML = html;
  }

  function renderHourlyBoard() {
    const d = lastRtData;
    if (!d) return;
    let rows = d.hourly_stations || [];
    if (curHourlyCat === 'tongxu_all') {
      rows = rows.filter(r => r.category === 'tongxu_11' || r.category === 'tongxu_ref');
    } else if (curHourlyCat !== 'all') {
      rows = rows.filter(r => r.category === curHourlyCat);
    }
    if (!rows.length) { $('rt-hourly-wrap').innerHTML = '<div class="empty">当前分类暂无站点数据</div>'; return; }

    const catLabels = { tongxu_11: '通许考核', tongxu_ref: '参照站点', county_town_park: '城关/园区', urban_other: '市区/乡办' };
    let html = '<table><thead><tr><th>MN</th><th class="left">站点名称</th><th>分类</th><th>AQI</th><th>首要污染物</th><th>PM2.5</th><th>PM10</th><th>O3(1H/8H)</th><th>NO2</th><th>SO2</th><th>CO</th><th>状态</th></tr></thead><tbody>';
    rows.forEach(r => {
      const cls = r.is_self ? ' class="self-row"' : '';
      const badges = [];
      if (r.tx_worst_pm25) badges.push(`<span class="worst-rank">2.5倒${r.tx_worst_pm25}</span>`);
      if (r.tx_worst_pm10) badges.push(`<span class="worst-rank">10倒${r.tx_worst_pm10}</span>`);
      if (r.inversion) badges.push('<span class="badge-inv">倒挂</span>');
      if (r.offline) badges.push('<span class="badge-warn">断线</span>');
      if (!badges.length) badges.push('<span class="badge-ok">正常</span>');
      const o3Str = (r.o3_1h !== null || r.o3_8h !== null) ? `${r.o3_1h ?? '--'} / ${r.o3_8h ?? '--'}` : '';
      html += `<tr${cls}>
        <td>${r.mn}</td>
        <td class="left">${r.name}${r.is_self ? '<span class="tag-self">本站</span>' : ''}</td>
        <td>${catLabels[r.category] || ''}</td>
        <td>${r.aqi !== null ? `${r.aqi} <span class="aqi-pill ${r.aqi_cls}">${r.aqi_level}</span>` : ''}</td>
        <td>${r.primary}</td>
        <td><strong>${fmtVal(r.pm25)}</strong></td>
        <td><strong>${fmtVal(r.pm10)}</strong></td>
        <td>${o3Str}</td>
        <td>${fmtVal(r.no2)}</td>
        <td>${fmtVal(r.so2)}</td>
        <td>${fmtVal(r.co)}</td>
        <td>${badges.join(' ')}</td>
      </tr>`;
    });
    html += '</tbody></table>';
    $('rt-hourly-wrap').innerHTML = html;
  }

  // ==================== Tab 3 / 4 / 5 公共辅助 ====================
  function fillYearMonthSelects(yId, mId) {
    const now = new Date();
    const ySel = $(yId), mSel = $(mId);
    ySel.innerHTML = '';
    mSel.innerHTML = '';
    for (let y = now.getFullYear(); y >= global.AirConfig.MIN_YEAR; y--) {
      const o = document.createElement('option');
      o.value = y;
      o.textContent = y + '年';
      ySel.appendChild(o);
    }
    for (let m = 1; m <= 12; m++) {
      const o = document.createElement('option');
      o.value = m;
      o.textContent = m + '月';
      mSel.appendChild(o);
    }
    ySel.value = now.getFullYear();
    mSel.value = now.getMonth() + 1;
  }

  function buildRankingHtml(d, county, sortMode) {
    let rows = county ? d.ranking.filter(r => r.county === county) : d.ranking.slice();
    if (sortMode === 'rank') {
      rows.sort((a, b) => (a.final_rank ?? 999) - (b.final_rank ?? 999) || a.idx - b.idx);
    } else {
      rows.sort((a, b) => a.idx - b.idx);
    }
    let html = `<div class="card"><h3 class="table-title">${d.title}</h3><div class="table-wrap"><table class="sticky-3"><thead>`;
    html += `<tr>
      <th class="grp-h" rowspan="2">序号</th><th class="grp-h" rowspan="2">县区</th><th class="grp-h" rowspan="2">乡镇</th>
      <th class="grp-h" colspan="2">${d.cur_year}年PM10</th>
      <th class="grp-h" colspan="2">${d.cur_year}年PM2.5</th>
      <th class="grp-h">${d.prev_year}年PM2.5</th>
      <th class="grp-h" colspan="2">同期PM2.5对比</th>
      <th class="grp-h" rowspan="2">得分</th><th class="grp-h" rowspan="2">排名</th>
    </tr><tr>
      <th class="sub-h">绝对值</th><th class="sub-h">排序</th>
      <th class="sub-h">绝对值</th><th class="sub-h">排序</th>
      <th class="sub-h">绝对值</th>
      <th class="sub-h">变化率</th><th class="sub-h">排序</th>
    </tr></thead><tbody>`;

    rows.forEach(r => {
      let rkCls = '';
      if (r.final_rank !== null && r.final_rank <= 10) rkCls = ' class="rank-top"';
      else if (r.final_rank !== null && r.final_rank >= 62) rkCls = ' class="rank-bad"';
      const pctTxt = r.ratio_pct !== null ? `${r.ratio_pct}%` : '';
      html += `<tr>
        <td>${r.idx}</td><td>${r.county}</td><td class="left">${r.name}</td>
        <td>${r.pm10_1dp !== null ? r.pm10_1dp.toFixed(1) : ''}</td><td>${fmtVal(r.rank_pm10)}</td>
        <td>${r.pm25_1dp !== null ? r.pm25_1dp.toFixed(1) : ''}</td><td>${fmtVal(r.rank_pm25)}</td>
        <td>${r.prev_pm25_1dp !== null ? r.prev_pm25_1dp.toFixed(1) : ''}</td>
        <td>${pctTxt}</td><td>${fmtVal(r.rank_ratio)}</td>
        <td class="score-col">${r.score !== null ? r.score.toFixed(1) : ''}</td>
        <td${rkCls}>${fmtVal(r.final_rank)}</td>
      </tr>`;
    });
    html += '</tbody></table></div></div>';
    return html;
  }

  // ==================== Tab 3: 全市按月日报 ====================
  async function loadCityMonth() {
    const y = parseInt($('cd-year').value, 10);
    const m = parseInt($('cd-month').value, 10);
    setStatus('cd-tip', `正在查询 ${y}年${m}月 本地日报缓存...`);
    try {
      const d = await Core.buildMonthPeriod(y, m);
      lastCDData = d;
      const miss = d.missing_cur.length + d.missing_prev.length;
      const cutoffNote = d.latest_publishable_date ? `截至 ${d.latest_publishable_date}，` : '';
      const missTxt = miss > 0
        ? `（${cutoffNote}今年缺 ${d.missing_cur.length} 天，去年同月缺 ${d.missing_prev.length} 天）`
        : `（${cutoffNote}数据完整）`;
      setStatus('cd-tip', `${y}年${m}月：今年已缓存 ${d.cur_days}/${d.total_cur_days} 天，去年同月 ${d.prev_days}/${d.total_prev_days} 天 ${missTxt}`, d.cur_days > 0 ? 'ok' : '');
      renderCityMonthDaily();
    } catch (e) {
      setStatus('cd-tip', '查询失败：' + (e.message || e), 'err');
    }
  }

  function renderCityMonthDaily() {
    if (!lastCDData) return;
    const d = lastCDData;
    const county = $('cd-county').value;
    const p25Rows = county ? d.pm25_daily.filter(r => r.county === county) : d.pm25_daily;
    const p10Rows = county ? d.pm10_daily.filter(r => r.county === county) : d.pm10_daily;

    let h1 = `<div class="card"><h3 class="table-title">PM2.5 日报（${d.period_label}）</h3><div class="table-wrap"><table class="sticky-3"><thead><tr>`;
    h1 += '<th class="grp-h" rowspan="2">序号</th><th class="grp-h" rowspan="2">县区</th><th class="grp-h" rowspan="2">乡镇</th>';
    if (d.prev_date_labels.length) h1 += `<th class="grp-h" colspan="${d.prev_date_labels.length}">${d.prev_year}年</th>`;
    h1 += `<th class="grp-h" colspan="${d.cur_date_labels.length}">${d.cur_year}年</th>`;
    h1 += '<th class="grp-h" colspan="2">均值</th></tr><tr>';
    d.prev_date_labels.forEach(lb => { h1 += `<th class="sub-h">${lb}</th>`; });
    d.cur_date_labels.forEach(lb => { h1 += `<th class="sub-h">${lb}</th>`; });
    h1 += `<th class="sub-h">${d.cur_yy}均值</th><th class="sub-h">${d.prev_yy}均值</th></tr></thead><tbody>`;

    p25Rows.forEach(r => {
      h1 += `<tr><td>${r.idx}</td><td>${r.county}</td><td class="left">${r.name}</td>`;
      r.prev_vals.forEach(v => { h1 += `<td>${v === null ? '' : (v === 0 ? '<span class="zero">0</span>' : v)}</td>`; });
      r.cur_vals.forEach(v => { h1 += `<td>${v === null ? '' : (v === 0 ? '<span class="zero">0</span>' : v)}</td>`; });
      h1 += `<td class="avg-col">${fmtVal(r.cur_avg_int)}</td><td class="avg-col">${fmtVal(r.prev_avg_int)}</td></tr>`;
    });
    h1 += '</tbody></table></div></div>';

    let h2 = `<div class="card"><h3 class="table-title">PM10 日报（${d.cur_year}年${d.month}月）</h3><div class="table-wrap"><table class="sticky-3"><thead><tr>`;
    h2 += '<th class="grp-h" rowspan="2">序号</th><th class="grp-h" rowspan="2">县区</th><th class="grp-h" rowspan="2">乡镇</th>';
    h2 += `<th class="grp-h" colspan="${d.cur_date_labels.length}">${d.cur_year}年</th><th class="grp-h">均值</th></tr><tr>`;
    d.cur_date_labels.forEach(lb => { h2 += `<th class="sub-h">${lb}</th>`; });
    h2 += '<th class="sub-h">均值</th></tr></thead><tbody>';
    p10Rows.forEach(r => {
      h2 += `<tr><td>${r.idx}</td><td>${r.county}</td><td class="left">${r.name}</td>`;
      r.cur_vals.forEach(v => { h2 += `<td>${v === null ? '' : (v === 0 ? '<span class="zero">0</span>' : v)}</td>`; });
      h2 += `<td class="avg-col">${fmtVal(r.cur_avg_int)}</td></tr>`;
    });
    h2 += '</tbody></table></div></div>';

    $('cd-result').innerHTML = h1 + h2;
  }

  async function syncCityMonth(force) {
    if (isSyncing) return;
    const y = parseInt($('cd-year').value, 10);
    const m = parseInt($('cd-month').value, 10);
    isSyncing = true;
    $('btn-cd-fill').disabled = true;
    $('btn-cd-force').disabled = true;
    setStatus('cd-tip', force ? `正在检查 ${y}年${m}月 缺测站点（已有数据保持不变）...` : `正在检查 ${y}年${m}月 及去年同月缺失日期...`);
    try {
      let targets;
      if (force) {
        targets = await Core.collectForceSyncTargetsForMonth(y, m);
      } else {
        const d = await Core.buildMonthPeriod(y, m);
        targets = [...d.missing_cur, ...d.missing_prev];
      }
      if (!targets.length) {
        setStatus('cd-tip', `${y}年${m}月 及去年同月全部站点均已完整，无需拉取。`, 'ok');
        await loadCityMonth();
        return;
      }
      const res = await Core.syncDatesBatch(targets, force, (st) => {
        setStatus('cd-tip', `正在联网拉取日报：${st.done}/${st.total}（成功 ${st.fetched}，失败 ${st.failed}，当前：${st.current}，单日约15秒）...`);
      });
      await loadCityMonth();
      if (lastMRData && lastMRData.year === y && lastMRData.month === m) loadMonthRanking();
      setStatus('cd-tip', `拉取完成：共 ${res.total} 天，成功 ${res.fetched} 天，失败 ${res.failed} 天。`, 'ok');
    } catch (e) {
      setStatus('cd-tip', '同步异常：' + (e.message || e), 'err');
    } finally {
      isSyncing = false;
      $('btn-cd-fill').disabled = false;
      $('btn-cd-force').disabled = false;
    }
  }

  async function exportCityMonth() {
    const y = parseInt($('cd-year').value, 10);
    const m = parseInt($('cd-month').value, 10);
    $('btn-cd-export').disabled = true;
    setStatus('cd-tip', `正在生成 ${y}年${m}月 3表合一动态公式 Excel...`);
    try {
      const d = await Core.buildMonthPeriod(y, m);
      const fn = `开封市乡镇空气质量月报_${y}年${m}月.xlsx`;
      const { bytes } = Core.buildPeriodWorkbookXlsxBytes(d, fn);
      const res = await Storage.exportAndShareXlsx(fn, bytes);
      setStatus('cd-tip', res.cancelled ? `已生成 ${fn}` : `已导出：${fn}`, 'ok');
    } catch (e) {
      setStatus('cd-tip', '导出失败：' + (e.message || e), 'err');
    } finally {
      $('btn-cd-export').disabled = false;
    }
  }

  // ==================== Tab 4: 月排名 ====================
  async function loadMonthRanking() {
    const y = parseInt($('mr-year').value, 10);
    const m = parseInt($('mr-month').value, 10);
    setStatus('mr-tip', `正在计算 ${y}年${m}月 71乡镇月排名...`);
    try {
      const d = await Core.buildMonthPeriod(y, m);
      lastMRData = d;
      const miss = d.missing_cur.length + d.missing_prev.length;
      const cutoffNote = d.latest_publishable_date ? `截至 ${d.latest_publishable_date}，` : '';
      const missTxt = miss > 0
        ? `（${cutoffNote}本月缺 ${d.missing_cur.length} 天，去年同月缺 ${d.missing_prev.length} 天）`
        : `（${cutoffNote}数据完整）`;
      setStatus('mr-tip', `${y}年${m}月：今年已统计 ${d.cur_days} 天，去年同月已统计 ${d.prev_days} 天 ${missTxt}`, d.cur_days > 0 ? 'ok' : '');
      renderMonthRanking();
    } catch (e) {
      setStatus('mr-tip', '计算失败：' + (e.message || e), 'err');
    }
  }

  function renderMonthRanking() {
    if (!lastMRData) return;
    $('mr-result').innerHTML = buildRankingHtml(lastMRData, $('mr-county').value, $('mr-sort').value);
  }

  async function syncMonthRanking() {
    if (isSyncing) return;
    const y = parseInt($('mr-year').value, 10);
    const m = parseInt($('mr-month').value, 10);
    isSyncing = true;
    $('btn-mr-sync').disabled = true;
    setStatus('mr-tip', `正在检查 ${y}年${m}月 及去年同期缺失日报...`);
    try {
      const d = await Core.buildMonthPeriod(y, m);
      const targets = [...d.missing_cur, ...d.missing_prev];
      if (!targets.length) {
        setStatus('mr-tip', `${y}年${m}月 及去年同期数据已完整。`, 'ok');
        await loadMonthRanking();
        return;
      }
      const res = await Core.syncDatesBatch(targets, false, (st) => {
        setStatus('mr-tip', `正在联网拉取日报：${st.done}/${st.total}（成功 ${st.fetched}，失败 ${st.failed}，当前：${st.current}）...`);
      });
      await loadMonthRanking();
      if (lastCDData && lastCDData.year === y && lastCDData.month === m) loadCityMonth();
      setStatus('mr-tip', `拉取完成：共 ${res.total} 天，成功 ${res.fetched} 天，失败 ${res.failed} 天。`, 'ok');
    } catch (e) {
      setStatus('mr-tip', '同步失败：' + (e.message || e), 'err');
    } finally {
      isSyncing = false;
      $('btn-mr-sync').disabled = false;
    }
  }

  async function exportMonthRanking() {
    const y = parseInt($('mr-year').value, 10);
    const m = parseInt($('mr-month').value, 10);
    $('btn-mr-export').disabled = true;
    setStatus('mr-tip', `正在生成 ${y}年${m}月 月排名 Excel...`);
    try {
      const d = await Core.buildMonthPeriod(y, m);
      const fn = `开封市71乡镇月排名_${y}年${m}月.xlsx`;
      const { bytes } = Core.buildPeriodWorkbookXlsxBytes(d, fn);
      const res = await Storage.exportAndShareXlsx(fn, bytes);
      setStatus('mr-tip', res.cancelled ? `已生成 ${fn}` : `已导出：${fn}`, 'ok');
    } catch (e) {
      setStatus('mr-tip', '导出失败：' + (e.message || e), 'err');
    } finally {
      $('btn-mr-export').disabled = false;
    }
  }

  // ==================== Tab 5: 周排名（周日~周六） ====================
  function initWeekSelectors() {
    const now = new Date();
    const ySel = $('wr-year');
    ySel.innerHTML = '';
    for (let y = now.getFullYear(); y >= global.AirConfig.MIN_YEAR; y--) {
      const o = document.createElement('option');
      o.value = y;
      o.textContent = y + '年';
      ySel.appendChild(o);
    }
    ySel.value = now.getFullYear();
    populateWeeks(false);
  }

  function populateWeeks(autoLoad, targetDateStr = null) {
    const y = parseInt($('wr-year').value, 10);
    const weeks = Core.listYearWeeks(y);
    const sel = $('wr-week');
    sel.innerHTML = '';
    weeks.forEach(w => {
      const o = document.createElement('option');
      o.value = w.start;
      o.textContent = w.label;
      sel.appendChild(o);
    });

    const refStr = targetDateStr || Core.formatYMD(Core.latestPublishableDay());
    let chosen = weeks[weeks.length - 1].start;
    for (const w of weeks) {
      if (w.start <= refStr && refStr <= w.end) {
        chosen = w.start;
        break;
      }
      if (w.start <= refStr) chosen = w.start;
    }
    sel.value = chosen;
    if (autoLoad) loadWeekRanking();
  }

  function selectQuickWeek(offsetWeeks) {
    const ref = Core.addDays(new Date(), offsetWeeks * 7);
    const sun = Core.addDays(ref, -ref.getDay());
    const y = sun.getFullYear();
    $('wr-year').value = y;
    populateWeeks(false, Core.formatYMD(sun));
    $('wr-week').value = Core.formatYMD(sun);
    loadWeekRanking();
  }

  async function loadWeekRanking() {
    const start = $('wr-week').value;
    if (!start) return;
    setStatus('wr-tip', `正在计算 ${start} 所在自然周 71乡镇周排名...`);
    try {
      const d = await Core.buildWeekPeriod(start);
      lastWRData = d;
      const miss = d.missing_cur.length + d.missing_prev.length;
      const cutoffNote = d.latest_publishable_date ? `截至 ${d.latest_publishable_date}，` : '';
      const missTxt = miss > 0
        ? `（${cutoffNote}本周缺 ${d.missing_cur.length} 天，去年同日缺 ${d.missing_prev.length} 天）`
        : `（${cutoffNote}数据完整）`;
      setStatus('wr-tip', `${d.start} ~ ${d.end}（对比去年 ${d.prev_range}）：今年已统计 ${d.cur_days} 天，去年同日 ${d.prev_days} 天 ${missTxt}`, d.cur_days > 0 ? 'ok' : '');
      renderWeekRanking();
    } catch (e) {
      setStatus('wr-tip', '计算失败：' + (e.message || e), 'err');
    }
  }

  function renderWeekRanking() {
    if (!lastWRData) return;
    $('wr-result').innerHTML = buildRankingHtml(lastWRData, $('wr-county').value, $('wr-sort').value);
  }

  async function syncWeekRanking() {
    if (isSyncing) return;
    const start = $('wr-week').value;
    if (!start) return;
    isSyncing = true;
    $('btn-wr-sync').disabled = true;
    setStatus('wr-tip', '正在检查本周及去年同日缺失日报...');
    try {
      const d = await Core.buildWeekPeriod(start);
      const targets = [...d.missing_cur, ...d.missing_prev];
      if (!targets.length) {
        setStatus('wr-tip', '本周及去年同日数据已完整。', 'ok');
        await loadWeekRanking();
        return;
      }
      const res = await Core.syncDatesBatch(targets, false, (st) => {
        setStatus('wr-tip', `正在联网拉取日报：${st.done}/${st.total}（成功 ${st.fetched}，失败 ${st.failed}，当前：${st.current}）...`);
      });
      await loadWeekRanking();
      setStatus('wr-tip', `拉取完成：共 ${res.total} 天，成功 ${res.fetched} 天，失败 ${res.failed} 天。`, 'ok');
    } catch (e) {
      setStatus('wr-tip', '同步失败：' + (e.message || e), 'err');
    } finally {
      isSyncing = false;
      $('btn-wr-sync').disabled = false;
    }
  }

  async function exportWeekRanking() {
    const start = $('wr-week').value;
    if (!start) return;
    $('btn-wr-export').disabled = true;
    setStatus('wr-tip', '正在生成周排名 3表合一 Excel...');
    try {
      const d = await Core.buildWeekPeriod(start);
      const fn = `开封市71乡镇周排名_${d.start}至${d.end}.xlsx`;
      const { bytes } = Core.buildPeriodWorkbookXlsxBytes(d, fn);
      const res = await Storage.exportAndShareXlsx(fn, bytes);
      setStatus('wr-tip', res.cancelled ? `已生成 ${fn}` : `已导出：${fn}`, 'ok');
    } catch (e) {
      setStatus('wr-tip', '导出失败：' + (e.message || e), 'err');
    } finally {
      $('btn-wr-export').disabled = false;
    }
  }

  // ==================== 暴露全局事件处理并初始化 ====================
  Object.assign(global, {
    switchAppTab,
    selectQuickDate,
    loadDaily,
    reRenderDaily,
    renderSingleTownHourly,
    exportDaily11Excel,
    exportChangzhiExcel,
    saveThresholds,
    toggleAutoRefresh,
    loadRealtime,
    setHourlyCat,
    renderRealtime,
    loadCityMonth,
    renderCityMonthDaily,
    syncCityMonth,
    exportCityMonth,
    loadMonthRanking,
    renderMonthRanking,
    syncMonthRanking,
    exportMonthRanking,
    populateWeeks,
    selectQuickWeek,
    loadWeekRanking,
    renderWeekRanking,
    syncWeekRanking,
    exportWeekRanking,
  });

  document.addEventListener('DOMContentLoaded', () => {
    $('env-badge').textContent = Storage.isNative() ? 'App直连模式' : '本机预览模式';
    initDailyTab();
    initThresholds();
    toggleAutoRefresh();
    fillYearMonthSelects('cd-year', 'cd-month');
    fillYearMonthSelects('mr-year', 'mr-month');
    initWeekSelectors();
    loadDaily(false);
  });
})(window);
