/**
 * 核心业务计算引擎与 Excel 报表生成器
 * 100% 对齐原双站点 Python 逻辑：
 *   - 增量补拉（已有非空小时值 / 正数日报值绝不覆盖）
 *   - 日报次日 09:00 发布前一日截止规则
 *   - 通许 11 乡镇逐时均值 + 后四名标红 + 6 参照站 + 长智镇两段式 24 小时表
 *   - 实时盯盘（5分钟标准站 + 气象五参数 + 长智镇上风向溯源 + 116 站分类看板）
 *   - 71 乡镇月排名 / 周排名（周日~周六对比去年同月同日，AVERAGE/VLOOKUP/RANK 动态公式 3-Sheet Excel）
 */
(function (global) {
  'use strict';

  const C = global.AirConfig;
  const Storage = global.AirStorage;
  const Soap = global.AirSoap;
  const { WorkbookBuilder, colLetter } = global.XlsxEngine;

  // ================= 数值与日期基础工具 =================
  function pad2(n) {
    return String(n).padStart(2, '0');
  }

  function formatYMD(dt) {
    return `${dt.getFullYear()}-${pad2(dt.getMonth() + 1)}-${pad2(dt.getDate())}`;
  }

  function formatNowStr(dt = new Date()) {
    return `${formatYMD(dt)} ${pad2(dt.getHours())}:${pad2(dt.getMinutes())}:${pad2(dt.getSeconds())}`;
  }

  function parseYMD(s) {
    const [y, m, d] = String(s).split('-').map(Number);
    return new Date(y, m - 1, d);
  }

  function addDays(dt, n) {
    const d = new Date(dt.getFullYear(), dt.getMonth(), dt.getDate());
    d.setDate(d.getDate() + n);
    return d;
  }

  function daysInMonth(year, month) {
    return new Date(year, month, 0).getDate();
  }

  function monthDateObjs(year, month) {
    const nd = daysInMonth(year, month);
    const arr = [];
    for (let d = 1; d <= nd; d++) arr.push(new Date(year, month - 1, d));
    return arr;
  }

  function sameMdLastYear(dt) {
    const y = dt.getFullYear() - 1;
    const m = dt.getMonth();
    const d = dt.getDate();
    const cand = new Date(y, m, d);
    if (cand.getMonth() !== m || cand.getDate() !== d) return null; // 2/29 闰年保护
    return cand;
  }

  function listYearWeeks(year) {
    // 自然周：周日为第一天（周日~周六）
    const jan1 = new Date(year, 0, 1);
    const dec31 = new Date(year, 11, 31);
    let curSun = addDays(jan1, -jan1.getDay()); // JS getDay(): 0=Sunday
    const weeks = [];
    let w = 1;
    while (curSun <= dec31) {
      const curSat = addDays(curSun, 6);
      const sm = pad2(curSun.getMonth() + 1), sd = pad2(curSun.getDate());
      const em = pad2(curSat.getMonth() + 1), ed = pad2(curSat.getDate());
      weeks.push({
        week: w,
        start: formatYMD(curSun),
        end: formatYMD(curSat),
        label: `第${pad2(w)}周 (${sm}/${sd}~${em}/${ed})`,
      });
      curSun = addDays(curSun, 7);
      w++;
    }
    return weeks;
  }

  function weekDatesFromStart(startStr) {
    const dt = parseYMD(startStr);
    const sun = addDays(dt, -dt.getDay());
    const arr = [];
    for (let i = 0; i < 7; i++) arr.push(addDays(sun, i));
    return arr;
  }

  function latestPublishableDay(now = new Date()) {
    // 次日 09:00 才发布前一日日报：09:00 前截止前天，09:00 及之后截止昨天
    const back = now.getHours() >= 9 ? -1 : -2;
    return addDays(now, back);
  }

  function toPosInt(val) {
    if (val === null || val === undefined || val === '') return null;
    const num = Number(val);
    if (!Number.isFinite(num) || num <= 0) return null;
    return Math.round(num);
  }

  function toPosFloat(val, ndigits = 3) {
    if (val === null || val === undefined || val === '') return null;
    const num = Number(val);
    if (!Number.isFinite(num) || num <= 0) return null;
    const f = Math.pow(10, ndigits);
    return Math.round(num * f) / f;
  }

  function toNonnegFloat(val, ndigits = 1) {
    if (val === null || val === undefined || val === '') return null;
    const num = Number(val);
    if (!Number.isFinite(num) || num < 0) return null;
    const f = Math.pow(10, ndigits);
    return Math.round(num * f) / f;
  }

  function toFloatAny(val, ndigits = 1) {
    if (val === null || val === undefined || val === '') return null;
    const num = Number(val);
    if (!Number.isFinite(num)) return null;
    const f = Math.pow(10, ndigits);
    return Math.round(num * f) / f;
  }

  function toIntZero(val) {
    if (val === null || val === undefined || val === '') return 0;
    const num = Number(val);
    if (!Number.isFinite(num) || num <= 0) return 0;
    return Math.round(num);
  }

  function roundN(num, ndigits = 1) {
    if (num === null || num === undefined || !Number.isFinite(num)) return null;
    const f = Math.pow(10, ndigits);
    return Math.round(num * f) / f;
  }

  function excelRoundHalfUp(num) {
    if (num === null || num === undefined || !Number.isFinite(num)) return null;
    return num >= 0 ? Math.floor(num + 0.5) : -Math.floor(-num + 0.5);
  }

  function calcExcelAvg(vals) {
    const valid = vals.filter(v => v !== null && v !== undefined);
    if (!valid.length) return null;
    return valid.reduce((a, b) => a + b, 0) / valid.length;
  }

  function calcCompRank(valueMap, ascending = true) {
    const entries = Object.entries(valueMap).filter(([, v]) => v !== null && v !== undefined && Number.isFinite(v));
    entries.sort((a, b) => ascending ? (a[1] - b[1]) : (b[1] - a[1]));
    const ranks = {};
    let prevVal = null;
    let prevRank = 0;
    entries.forEach(([k, v], i) => {
      const idx = i + 1;
      if (prevVal !== null && Math.abs(v - prevVal) < 1e-11) {
        ranks[k] = prevRank;
      } else {
        ranks[k] = idx;
        prevRank = idx;
        prevVal = v;
      }
    });
    return ranks;
  }

  function calcWorstNRanks(valueMap, topN = 4) {
    const entries = Object.entries(valueMap).filter(([, v]) => v !== null && v !== undefined && Number.isFinite(v));
    entries.sort((a, b) => b[1] - a[1]);
    const ranks = {};
    let prevVal = null;
    let prevRank = 0;
    for (let i = 0; i < entries.length; i++) {
      const [k, v] = entries[i];
      const idx = i + 1;
      let r;
      if (prevVal !== null && Math.abs(v - prevVal) < 1e-9) {
        r = prevRank;
      } else {
        r = idx;
        prevRank = idx;
        prevVal = v;
      }
      if (r <= topN) ranks[k] = r;
      else break;
    }
    return ranks;
  }

  function degToDir8(deg) {
    if (deg === null || deg === undefined || !Number.isFinite(deg)) return '未知';
    const dirs = ['北风', '东北风', '东风', '东南风', '南风', '西南风', '西风', '西北风'];
    const norm = ((deg % 360) + 360) % 360;
    const idx = Math.floor((norm + 22.5) / 45) % 8;
    return dirs[idx];
  }

  function aqiInfo(aqi) {
    if (aqi === null || aqi === undefined || aqi <= 0) return ['无', 'aqi-none'];
    if (aqi <= 50) return ['优', 'aqi-1'];
    if (aqi <= 100) return ['良', 'aqi-2'];
    if (aqi <= 150) return ['轻度污染', 'aqi-3'];
    if (aqi <= 200) return ['中度污染', 'aqi-4'];
    if (aqi <= 300) return ['重度污染', 'aqi-5'];
    return ['严重污染', 'aqi-6'];
  }

  function decodeQcIssues(rec, fields) {
    const issues = [];
    for (const [col, label] of fields) {
      const code = String(rec[col] || '').trim();
      if (code && code !== '0') {
        const desc = C.STAT_MAP[code] || `异常(${code})`;
        issues.push(`${label}:${desc}`);
      }
    }
    return issues;
  }

  // ================= 模块 1：通许 24 小时逐时统计 & Excel =================
  async function fetch24hTongxu(dateStr, force = false, onProgress = null) {
    const allTarget = [...C.TONGXU_STATIONS, ...C.REF_STATIONS];
    const targetMns = new Set(allTarget.map(s => s.mn));
    const hourly = {};
    for (const s of allTarget) {
      hourly[s.mn] = { pm25: new Array(24).fill(null), pm10: new Array(24).fill(null) };
    }

    const cacheKey = `hourly/${dateStr}`;
    let cached = await Storage.getJson(cacheKey);
    if (!(cached && cached.date === dateStr)) cached = null;

    if (cached && cached.hourly) {
      for (const s of allTarget) {
        const oldSt = cached.hourly[s.mn] || {};
        if (Array.isArray(oldSt.pm25) && oldSt.pm25.length === 24) {
          for (let h = 0; h < 24; h++) {
            if (oldSt.pm25[h] !== null && oldSt.pm25[h] !== undefined) hourly[s.mn].pm25[h] = oldSt.pm25[h];
          }
        }
        if (Array.isArray(oldSt.pm10) && oldSt.pm10.length === 24) {
          for (let h = 0; h < 24; h++) {
            if (oldSt.pm10[h] !== null && oldSt.pm10[h] !== undefined) hourly[s.mn].pm10[h] = oldSt.pm10[h];
          }
        }
      }
    }

    const now = new Date();
    const todayStr = formatYMD(now);
    let maxHour = 23;
    if (dateStr > todayStr) maxHour = -1;
    else if (dateStr === todayStr) maxHour = now.getHours();

    const hourHasMissing = (h) => allTarget.some(s => hourly[s.mn].pm25[h] === null || hourly[s.mn].pm10[h] === null);
    const hourIsEmpty = (h) => allTarget.every(s => hourly[s.mn].pm25[h] === null && hourly[s.mn].pm10[h] === null);

    let hoursToFetch = [];
    if (maxHour < 0) {
      hoursToFetch = [];
    } else if (!force && cached && cached.schema_v === C.CACHE_SCHEMA_V) {
      if (dateStr < todayStr) {
        hoursToFetch = [];
      } else {
        for (let h = 0; h <= maxHour; h++) if (hourIsEmpty(h)) hoursToFetch.push(h);
      }
    } else {
      for (let h = 0; h <= maxHour; h++) if (hourHasMissing(h)) hoursToFetch.push(h);
    }

    const skippedHours = maxHour >= 0 ? (maxHour + 1) - hoursToFetch.length : 0;
    if (!hoursToFetch.length) {
      return {
        hourly,
        fromCache: true,
        fetchedHours: 0,
        skippedHours,
        updatedAt: (cached && cached.updated_at) || '',
      };
    }

    let doneCnt = 0;
    await Soap.mapWithConcurrency(hoursToFetch, 3, async (h) => {
      const recs = await Soap.fetchHourFromServer(`${dateStr} ${pad2(h)}:00:00`);
      for (const r of recs) {
        const mn = String(r.MN || '').trim();
        if (targetMns.has(mn)) {
          const p25 = toPosInt(r.PM25_1H);
          const p10 = toPosInt(r.PM10_1H);
          if (hourly[mn].pm25[h] === null && p25 !== null) hourly[mn].pm25[h] = p25;
          if (hourly[mn].pm10[h] === null && p10 !== null) hourly[mn].pm10[h] = p10;
        }
      }
      doneCnt++;
      if (onProgress) onProgress(doneCnt, hoursToFetch.length, h);
    });

    const updatedAt = formatNowStr();
    const hasAny = Object.values(hourly).some(st => st.pm25.some(v => v !== null) || st.pm10.some(v => v !== null));
    if (hasAny) {
      await Storage.setJson(cacheKey, {
        schema_v: C.CACHE_SCHEMA_V,
        date: dateStr,
        updated_at: updatedAt,
        hourly,
      });
    }

    return {
      hourly,
      fromCache: false,
      fetchedHours: hoursToFetch.length,
      skippedHours,
      updatedAt,
    };
  }

  async function buildDailyResponse(dateStr, force = false, onProgress = null) {
    const res = await fetch24hTongxu(dateStr, force, onProgress);
    const { hourly } = res;

    function makeRow(idx, st, isRef = false) {
      const p25 = (hourly[st.mn] && hourly[st.mn].pm25) ? hourly[st.mn].pm25.slice() : new Array(24).fill(null);
      const p10 = (hourly[st.mn] && hourly[st.mn].pm10) ? hourly[st.mn].pm10.slice() : new Array(24).fill(null);
      const valid25 = p25.filter(v => v !== null);
      const valid10 = p10.filter(v => v !== null);
      return {
        idx,
        mn: st.mn,
        name: st.name,
        short: st.short,
        tag: st.tag || '',
        is_self: !!st.is_self,
        is_ref: isRef,
        pm25: p25,
        pm10: p10,
        avg_pm25: valid25.length ? roundN(valid25.reduce((a, b) => a + b, 0) / valid25.length, 1) : null,
        avg_pm10: valid10.length ? roundN(valid10.reduce((a, b) => a + b, 0) / valid10.length, 1) : null,
        valid_hours: Math.max(valid25.length, valid10.length),
        worst_pm25: new Array(24).fill(null),
        worst_pm10: new Array(24).fill(null),
        worst_avg_pm25: null,
        worst_avg_pm10: null,
      };
    }

    const rows = C.TONGXU_STATIONS.map((st, i) => makeRow(i + 1, st, false));
    const refRows = C.REF_STATIONS.map((st, i) => makeRow(i + 1, st, true));

    const avgHourly25 = [];
    const avgHourly10 = [];
    for (let h = 0; h < 24; h++) {
      const vals25 = rows.map(r => r.pm25[h]).filter(v => v !== null);
      const vals10 = rows.map(r => r.pm10[h]).filter(v => v !== null);
      avgHourly25.push(vals25.length ? roundN(vals25.reduce((a, b) => a + b, 0) / vals25.length, 1) : null);
      avgHourly10.push(vals10.length ? roundN(vals10.reduce((a, b) => a + b, 0) / vals10.length, 1) : null);

      const m25 = {}, m10 = {};
      rows.forEach(r => { m25[r.mn] = r.pm25[h]; m10[r.mn] = r.pm10[h]; });
      const w25 = calcWorstNRanks(m25, 4);
      const w10 = calcWorstNRanks(m10, 4);
      rows.forEach(r => {
        r.worst_pm25[h] = w25[r.mn] || null;
        r.worst_pm10[h] = w10[r.mn] || null;
      });
    }

    const validDaily25 = rows.map(r => r.avg_pm25).filter(v => v !== null);
    const validDaily10 = rows.map(r => r.avg_pm10).filter(v => v !== null);
    const overallAvg25 = validDaily25.length ? roundN(validDaily25.reduce((a, b) => a + b, 0) / validDaily25.length, 1) : null;
    const overallAvg10 = validDaily10.length ? roundN(validDaily10.reduce((a, b) => a + b, 0) / validDaily10.length, 1) : null;

    const dm25 = {}, dm10 = {};
    rows.forEach(r => { dm25[r.mn] = r.avg_pm25; dm10[r.mn] = r.avg_pm10; });
    const wd25 = calcWorstNRanks(dm25, 4);
    const wd10 = calcWorstNRanks(dm10, 4);
    rows.forEach(r => {
      r.worst_avg_pm25 = wd25[r.mn] || null;
      r.worst_avg_pm10 = wd10[r.mn] || null;
    });

    const cz25 = (hourly[C.SELF_MN] && hourly[C.SELF_MN].pm25) || new Array(24).fill(null);
    const cz10 = (hourly[C.SELF_MN] && hourly[C.SELF_MN].pm10) || new Array(24).fill(null);
    const seg1 = [], seg2 = [];
    for (let h = 0; h < 12; h++) seg1.push({ hour: `${pad2(h)}:00`, pm25: cz25[h], pm10: cz10[h] });
    for (let h = 12; h < 24; h++) seg2.push({ hour: `${pad2(h)}:00`, pm25: cz25[h], pm10: cz10[h] });

    return {
      date: dateStr,
      from_cache: res.fromCache,
      fetched_hours: res.fetchedHours,
      skipped_hours: res.skippedHours,
      updated_at: res.updatedAt,
      rows,
      ref_rows: refRows,
      avg_row: {
        pm25: avgHourly25,
        pm10: avgHourly10,
        avg_pm25: overallAvg25,
        avg_pm10: overallAvg10,
      },
      changzhi: { seg1, seg2 },
    };
  }

  function buildDaily11TownsXlsxBytes(data) {
    const dt = parseYMD(data.date);
    const y = dt.getFullYear(), m = dt.getMonth() + 1, d = dt.getDate();
    const wb = new WorkbookBuilder();

    const stTitle = { font: { bold: true, size: 14 }, align: 'center' };
    const stHdr = { font: { bold: true, size: 10, color: 'FFFFFF' }, fill: '1F3A5F', align: 'center', border: true, wrap: true };
    const stNormC = { font: { size: 10 }, align: 'center', border: true };
    const stNormL = { font: { size: 10 }, align: 'left', border: true };
    const stSelfC = { font: { bold: true, size: 10, color: '8A4B00' }, fill: 'FFF3CD', align: 'center', border: true };
    const stSelfL = { font: { bold: true, size: 10, color: '8A4B00' }, fill: 'FFF3CD', align: 'left', border: true };
    const stWorst = { font: { bold: true, size: 10, color: 'B91C1C' }, fill: 'FDE8E8', align: 'center', border: true };
    const stAvgC = { font: { bold: true, size: 10, color: '1B365D' }, fill: 'E8EEF5', align: 'center', border: true };
    const stAvgL = { font: { bold: true, size: 10, color: '1B365D' }, fill: 'E8EEF5', align: 'left', border: true };
    const stRefHdr = { font: { bold: true, size: 9.5, color: '475569' }, fill: 'F1F5F9', align: 'left', border: true };
    const stRefC = { font: { size: 10, color: '334155' }, fill: 'F8FAFC', align: 'center', border: true };
    const stRefL = { font: { size: 10, color: '334155' }, fill: 'F8FAFC', align: 'left', border: true };

    const specs = [
      ['PM2.5逐时统计', 'PM2.5', 'pm25', 'avg_pm25', 'worst_pm25', 'worst_avg_pm25'],
      ['PM10逐时统计', 'PM10', 'pm10', 'avg_pm10', 'worst_pm10', 'worst_avg_pm10'],
    ];

    for (const [sheetName, label, key, avgKey, wKey, wAvgKey] of specs) {
      const ws = wb.addSheet(sheetName);
      const ncols = 27;
      ws.merge(1, 1, 1, ncols);
      ws.setRowHeight(1, 28);
      ws.setCell(1, 1, `通许县11乡镇 ${y}年${m}月${d}日 ${label} 逐时统计（μg/m³）`, stTitle);

      ws.setRowHeight(2, 22);
      const headers = ['序号', '乡镇'];
      for (let h = 0; h < 24; h++) headers.push(`${pad2(h)}时`);
      headers.push('日均');
      headers.forEach((hText, idx) => ws.setCell(2, idx + 1, hText, stHdr));

      data.rows.forEach((row, idx) => {
        const r = 3 + idx;
        ws.setRowHeight(r, 21);
        ws.setCell(r, 1, row.idx, row.is_self ? stSelfC : stNormC);
        ws.setCell(r, 2, row.short, row.is_self ? stSelfL : stNormL);

        for (let h = 0; h < 24; h++) {
          const val = row[key][h];
          const wr = row[wKey][h];
          if (val === null || val === undefined) {
            ws.setCell(r, 3 + h, '', row.is_self ? stSelfC : stNormC);
          } else if (wr) {
            ws.setCell(r, 3 + h, `${val}(倒${wr})`, stWorst);
          } else {
            ws.setCell(r, 3 + h, val, row.is_self ? stSelfC : stNormC);
          }
        }

        const avgVal = row[avgKey];
        const wAvg = row[wAvgKey];
        if (avgVal === null || avgVal === undefined) {
          ws.setCell(r, 27, '', row.is_self ? stSelfC : stNormC);
        } else if (wAvg) {
          ws.setCell(r, 27, `${avgVal}(倒${wAvg})`, stWorst);
        } else {
          ws.setCell(r, 27, avgVal, row.is_self ? stSelfC : stNormC);
        }
      });

      const avgR = 3 + data.rows.length;
      ws.setRowHeight(avgR, 22);
      ws.setCell(avgR, 1, '-', stAvgC);
      ws.setCell(avgR, 2, '均值', stAvgL);
      for (let h = 0; h < 24; h++) {
        const v = data.avg_row[key][h];
        ws.setCell(avgR, 3 + h, v !== null && v !== undefined ? v : '', stAvgC);
      }
      const ov = data.avg_row[avgKey];
      ws.setCell(avgR, 27, ov !== null && ov !== undefined ? ov : '', stAvgC);

      const sepR = avgR + 1;
      ws.setRowHeight(sepR, 20);
      ws.merge(sepR, 1, sepR, ncols);
      for (let ci = 1; ci <= ncols; ci++) {
        ws.setCell(sepR, ci, ci === 1 ? '周边及县城参照站点（不计入11乡镇均值与倒数排名）' : '', stRefHdr);
      }

      data.ref_rows.forEach((ref, idx) => {
        const rr = sepR + 1 + idx;
        ws.setRowHeight(rr, 20);
        ws.setCell(rr, 1, `参${ref.idx}`, stRefC);
        ws.setCell(rr, 2, `${ref.short}(${ref.tag})`, stRefL);
        for (let h = 0; h < 24; h++) {
          const v = ref[key][h];
          ws.setCell(rr, 3 + h, v !== null && v !== undefined ? v : '', stRefC);
        }
        const av = ref[avgKey];
        ws.setCell(rr, 27, av !== null && av !== undefined ? av : '', stRefC);
      });

      ws.setColWidth(1, 6);
      ws.setColWidth(2, 16);
      for (let ci = 3; ci <= 26; ci++) ws.setColWidth(ci, 9.5);
      ws.setColWidth(27, 11);
      ws.freeze('C3');
    }

    return {
      filename: `通许县11乡镇_${y}年${m}月${d}日小时统计.xlsx`,
      bytes: wb.toUint8Array(),
    };
  }

  function buildChangzhi24hXlsxBytes(data) {
    const dt = parseYMD(data.date);
    const y = dt.getFullYear(), m = dt.getMonth() + 1, d = dt.getDate();
    const wb = new WorkbookBuilder();
    const ws = wb.addSheet(`${m}月${d}日24小时数据`);

    const stTitle = { font: { bold: true, size: 14 }, align: 'center' };
    const stSeg = { font: { bold: true, size: 11 }, fill: 'E8EEF5', align: 'center', border: true };
    const stHdr = { font: { bold: true, size: 10 }, fill: 'F2F4F8', align: 'center', border: true };
    const stCell = { font: { size: 10 }, align: 'center', border: true };

    ws.merge(1, 1, 1, 6);
    ws.setRowHeight(1, 28);
    ws.setCell(1, 1, `长智镇 ${y}年${m}月${d}日 24小时空气质量数据`, stTitle);

    ws.merge(2, 1, 2, 3);
    ws.merge(2, 4, 2, 6);
    ws.setRowHeight(2, 22);
    for (let ci = 1; ci <= 6; ci++) {
      const txt = ci === 1 ? '00:00 ~ 11:00' : (ci === 4 ? '12:00 ~ 23:00' : '');
      ws.setCell(2, ci, txt, stSeg);
    }

    ws.setRowHeight(3, 22);
    ['时段', 'PM2.5', 'PM10', '时段', 'PM2.5', 'PM10'].forEach((h, i) => {
      ws.setCell(3, i + 1, h, stHdr);
    });

    for (let i = 0; i < 12; i++) {
      const r = 4 + i;
      ws.setRowHeight(r, 20);
      const s1 = data.changzhi.seg1[i];
      const s2 = data.changzhi.seg2[i];
      const vals = [
        s1.hour,
        s1.pm25 !== null && s1.pm25 !== undefined ? s1.pm25 : '',
        s1.pm10 !== null && s1.pm10 !== undefined ? s1.pm10 : '',
        s2.hour,
        s2.pm25 !== null && s2.pm25 !== undefined ? s2.pm25 : '',
        s2.pm10 !== null && s2.pm10 !== undefined ? s2.pm10 : '',
      ];
      vals.forEach((v, ci) => ws.setCell(r, ci + 1, v, stCell));
    }

    [12, 11, 11, 12, 11, 11].forEach((w, i) => ws.setColWidth(i + 1, w));

    return {
      filename: `长智镇${y}年${m}月${d}日24小时数据.xlsx`,
      bytes: wb.toUint8Array(),
    };
  }

  // ================= 模块 2：实时盯盘 · 气象溯源 · 预警巡检 =================
  function classifyHourlyStation(mn) {
    if (C.TONGXU_11_MNS.has(mn)) return 'tongxu_11';
    if (C.REF_MNS.has(mn)) return 'tongxu_ref';
    if (C.COUNTY_TOWN_PARK_MNS.has(mn)) return 'county_town_park';
    return 'urban_other';
  }

  async function fetchLatestPublishedHour() {
    const now = new Date();
    now.setMinutes(0, 0, 0);
    for (let back = 0; back < 4; back++) {
      const dt = new Date(now.getTime() - back * 3600 * 1000);
      const dtStr = `${formatYMD(dt)} ${pad2(dt.getHours())}:00:00`;
      const recs = await Soap.fetchHourFromServer(dtStr);
      let validTowns = 0;
      for (const r of recs) {
        const mn = String(r.MN || '').trim();
        if (/^\d+$/.test(mn) && parseInt(mn, 10) >= 800) {
          if (toPosInt(r.PM25_1H) !== null || toPosInt(r.PM10_1H) !== null) validTowns++;
        }
      }
      if (validTowns >= 10) return [dtStr, recs];
    }
    return [`${formatYMD(now)} ${pad2(now.getHours())}:00:00`, []];
  }

  async function buildRealtimeOverview() {
    const [rtRaw, wxRaw, [hrTimeStr, hrRaw]] = await Promise.all([
      Soap.fetchMinuteRtData(),
      Soap.fetchWeather24h(),
      fetchLatestPublishedHour(),
    ]);

    const minuteRt = [];
    const rtByMn = {};
    for (const rec of rtRaw) {
      const mn = String(rec.MN || '').trim();
      if (!mn) continue;
      const pm25 = toPosInt(rec.PM25);
      const pm10 = toPosInt(rec.PM10);
      const ws = toNonnegFloat(rec.WS, 1);
      const wd = toPosFloat(rec.WD, 1);
      const hu = toPosFloat(rec.HU, 0);
      const qcIssues = decodeQcIssues(rec, [
        ['PM25STAT', 'PM2.5'],
        ['PM10STAT', 'PM10'],
        ['SO2STAT', 'SO2'],
        ['NO2STAT', 'NO2'],
        ['COSTAT', 'CO'],
        ['O3STAT', 'O3'],
        ['WSSTAT', '风速'],
        ['WDSTAT', '风向'],
      ]);
      const item = {
        mn,
        name: String(rec.PointName || '').trim() || `站点${mn}`,
        rec_time: String(rec.Rec_time || '').trim(),
        pm25,
        pm10,
        o3: toPosInt(rec.O3),
        no2: toPosInt(rec.NO2),
        so2: toPosInt(rec.SO2),
        co: toPosFloat(rec.CO, 2),
        ws,
        wd,
        dir_label: degToDir8(wd),
        hu: hu !== null ? Math.round(hu) : null,
        qc_issues: qcIssues,
        inversion: pm25 !== null && pm10 !== null && pm25 > pm10,
        offline: pm25 === null && pm10 === null,
        is_tongxu: mn === '83' || mn === '85',
      };
      minuteRt.push(item);
      rtByMn[mn] = item;
    }

    minuteRt.sort((a, b) => {
      if (a.is_tongxu !== b.is_tongxu) return a.is_tongxu ? -1 : 1;
      const na = /^\d+$/.test(a.mn) ? parseInt(a.mn, 10) : 9999;
      const nb = /^\d+$/.test(b.mn) ? parseInt(b.mn, 10) : 9999;
      return na - nb;
    });

    let txWxSrc = null;
    for (const cmn of ['83', '85', '61']) {
      const cand = rtByMn[cmn];
      if (cand && (cand.wd !== null || cand.hu !== null)) {
        txWxSrc = cand;
        break;
      }
    }

    let cityWxLatest = null;
    const wxSeriesByMn = {};
    for (const rec of wxRaw) {
      const mn = String(rec.MN || '').trim();
      const pa = toPosFloat(rec.PA, 1);
      const ta = pa !== null ? toFloatAny(rec.TA, 1) : null;
      const ws = toNonnegFloat(rec.SPEED, 1);
      const wd = toPosFloat(rec.DIR, 1);
      const hu = toPosFloat(rec.HU, 0);
      if (!wxSeriesByMn[mn]) wxSeriesByMn[mn] = [];
      wxSeriesByMn[mn].push({
        mn,
        rec_time: String(rec.Rec_Time || '').trim(),
        ta,
        pa,
        ws,
        wd,
        dir_label: degToDir8(wd),
        hu: hu !== null ? Math.round(hu) : null,
      });
    }

    const wxKeys = Object.keys(wxSeriesByMn);
    const chosenWxMn = wxSeriesByMn['61'] ? '61' : (wxKeys[0] || null);
    let weather24h = [];
    if (chosenWxMn) {
      weather24h = wxSeriesByMn[chosenWxMn].slice().sort((a, b) => a.rec_time.localeCompare(b.rec_time));
      for (let i = weather24h.length - 1; i >= 0; i--) {
        if (weather24h[i].pa !== null) {
          cityWxLatest = weather24h[i];
          break;
        }
      }
    }

    const localDir = txWxSrc ? txWxSrc.dir_label : (cityWxLatest ? cityWxLatest.dir_label : '未知');
    const localWd = txWxSrc ? txWxSrc.wd : (cityWxLatest ? cityWxLatest.wd : null);
    const localWs = txWxSrc ? txWxSrc.ws : (cityWxLatest ? cityWxLatest.ws : null);
    const localHu = txWxSrc ? txWxSrc.hu : (cityWxLatest ? cityWxLatest.hu : null);

    const weatherSummary = {
      source_wind: txWxSrc ? txWxSrc.name : '市区站',
      wind_time: txWxSrc ? txWxSrc.rec_time : (cityWxLatest ? cityWxLatest.rec_time : ''),
      dir_label: localDir,
      wd: localWd,
      ws: localWs,
      hu: localHu,
      ta: cityWxLatest ? cityWxLatest.ta : null,
      pa: cityWxLatest ? cityWxLatest.pa : null,
      city_source: chosenWxMn ? `站点${chosenWxMn}` : '',
      city_time: cityWxLatest ? cityWxLatest.rec_time : '',
      series_24h: weather24h.slice(-24),
    };

    const hourlyStations = [];
    const hourlyByMn = {};
    let cityAllRec = null;
    const seenMns = new Set();

    for (const rec of hrRaw) {
      const mn = String(rec.MN || '').trim();
      if (!mn) continue;
      const pm25 = toPosInt(rec.PM25_1H);
      const pm10 = toPosInt(rec.PM10_1H);
      const aqi = toPosInt(rec.AQI_1H);
      if (mn === 'all') {
        if ((pm25 !== null || pm10 !== null) && !cityAllRec) {
          const [aqiLvl, aqiCls] = aqiInfo(aqi);
          cityAllRec = {
            mn: 'all',
            name: '全市均值',
            pm25,
            pm10,
            aqi,
            aqi_level: aqiLvl,
            aqi_cls: aqiCls,
            o3_1h: toPosInt(rec.O3_1H),
            o3_8h: toPosInt(rec.O3_8H),
            no2: toPosInt(rec.NO2_1H),
            so2: toPosInt(rec.SO2_1H),
            co: toPosFloat(rec.CO_1H, 2),
            primary: String(rec.PRIMARY_POLLUTANTS || '').trim(),
          };
        }
        continue;
      }
      if (seenMns.has(mn)) continue;
      seenMns.add(mn);

      const [aqiLvl, aqiCls] = aqiInfo(aqi);
      let pri = String(rec.PRIMARY_POLLUTANTS || '').trim();
      if (pri === '-' || pri === 'allhour') pri = '';
      const cat = classifyHourlyStation(mn);
      const item = {
        mn,
        name: String(rec.POINTNAME || '').trim() || `站点${mn}`,
        area: String(rec.AREA || '').trim(),
        rec_time: String(rec.Rec_Time || '').trim() || hrTimeStr,
        category: cat,
        is_self: mn === C.SELF_MN,
        pm25,
        pm10,
        o3_1h: toPosInt(rec.O3_1H),
        o3_8h: toPosInt(rec.O3_8H),
        no2: toPosInt(rec.NO2_1H),
        so2: toPosInt(rec.SO2_1H),
        co: toPosFloat(rec.CO_1H, 2),
        aqi,
        aqi_level: aqiLvl,
        aqi_cls: aqiCls,
        primary: pri,
        inversion: pm25 !== null && pm10 !== null && pm25 > pm10,
        offline: pm25 === null && pm10 === null,
      };
      hourlyStations.push(item);
      hourlyByMn[mn] = item;
    }

    const catOrder = { tongxu_11: 0, tongxu_ref: 1, county_town_park: 2, urban_other: 3 };
    hourlyStations.sort((a, b) => {
      const ca = catOrder[a.category] ?? 9;
      const cb = catOrder[b.category] ?? 9;
      if (ca !== cb) return ca - cb;
      if (a.is_self !== b.is_self) return a.is_self ? -1 : 1;
      const na = /^\d+$/.test(a.mn) ? parseInt(a.mn, 10) : 9999;
      const nb = /^\d+$/.test(b.mn) ? parseInt(b.mn, 10) : 9999;
      return na - nb;
    });

    const tx11Items = C.TONGXU_STATIONS.map(s => hourlyByMn[s.mn]).filter(Boolean);
    const m25Now = {}, m10Now = {};
    tx11Items.forEach(x => { m25Now[x.mn] = x.pm25; m10Now[x.mn] = x.pm10; });
    const w25Now = calcWorstNRanks(m25Now, 4);
    const w10Now = calcWorstNRanks(m10Now, 4);

    const txSorted25 = tx11Items.filter(x => x.pm25 !== null).slice().sort((a, b) => a.pm25 - b.pm25);
    const txSorted10 = tx11Items.filter(x => x.pm10 !== null).slice().sort((a, b) => a.pm10 - b.pm10);
    const rankGood25 = {}, rankGood10 = {};
    txSorted25.forEach((x, i) => { rankGood25[x.mn] = i + 1; });
    txSorted10.forEach((x, i) => { rankGood10[x.mn] = i + 1; });

    tx11Items.forEach(x => {
      x.tx_worst_pm25 = w25Now[x.mn] || null;
      x.tx_worst_pm10 = w10Now[x.mn] || null;
      x.tx_rank_pm25 = rankGood25[x.mn] || null;
      x.tx_rank_pm10 = rankGood10[x.mn] || null;
    });

    const czNow = hourlyByMn[C.SELF_MN] || null;
    const upwindDefs = C.UPWIND_MAP[localDir] || [];
    const czP25 = czNow ? czNow.pm25 : null;
    const czP10 = czNow ? czNow.pm10 : null;
    const upwindStations = upwindDefs.map(u => {
      const stRec = hourlyByMn[u.mn];
      const u25 = stRec ? stRec.pm25 : null;
      const u10 = stRec ? stRec.pm10 : null;
      return {
        mn: u.mn,
        name: u.name,
        dir: u.dir,
        pm25: u25,
        pm10: u10,
        diff_pm25: (u25 !== null && czP25 !== null) ? (u25 - czP25) : null,
        diff_pm10: (u10 !== null && czP10 !== null) ? (u10 - czP10) : null,
      };
    });

    const surroundRows = C.SURROUND_COMPASS.map(c => {
      const stRec = hourlyByMn[c.mn];
      return {
        dir: c.dir,
        mn: c.mn,
        name: c.name,
        pm25: stRec ? stRec.pm25 : null,
        pm10: stRec ? stRec.pm10 : null,
        is_upwind: upwindDefs.some(u => u.mn === c.mn),
      };
    });

    let diagnosis = '暂无风向或长智镇整点数据，请稍后刷新。';
    if (localDir !== '未知' && czNow && upwindStations.length) {
      const higher25 = upwindStations.filter(u => u.diff_pm25 !== null && u.diff_pm25 >= 10).map(u => u.name);
      const higher10 = upwindStations.filter(u => u.diff_pm10 !== null && u.diff_pm10 >= 15).map(u => u.name);
      const names = Array.from(new Set([...higher25, ...higher10]));
      const wsTxt = localWs !== null ? localWs : '--';
      if (names.length) {
        diagnosis = `当前吹${localDir}（${wsTxt} m/s），上风向 ${names.join('、')} 明显高于长智镇，存在区域传输输入风险。`;
      } else {
        diagnosis = `当前吹${localDir}（${wsTxt} m/s），上风向站点浓度与长智镇接近或更低，若长智镇偏高需重点排查本地扬尘或燃烟。`;
      }
    }

    const anomalies = {
      inversions: [
        ...hourlyStations.filter(x => x.inversion).map(x => ({ source: '整点', mn: x.mn, name: x.name, category: x.category, pm25: x.pm25, pm10: x.pm10 })),
        ...minuteRt.filter(x => x.inversion).map(x => ({ source: '5分钟', mn: x.mn, name: x.name, category: 'minute_rt', pm25: x.pm25, pm10: x.pm10 })),
      ],
      offlines: hourlyStations.filter(x => x.offline).map(x => ({ source: '整点', mn: x.mn, name: x.name, category: x.category })),
      qc_faults: minuteRt.filter(x => x.qc_issues.length > 0).map(x => ({ mn: x.mn, name: x.name, issues: x.qc_issues, is_tongxu: x.is_tongxu })),
    };

    return {
      fetched_at: formatNowStr(),
      hour_time: hrTimeStr,
      city_all: cityAllRec,
      changzhi: czNow,
      tongxu_count: tx11Items.length,
      weather: weatherSummary,
      upwind: {
        dir_label: localDir,
        stations: upwindStations,
        surround: surroundRows,
        diagnosis,
      },
      anomalies,
      minute_rt: minuteRt,
      hourly_stations: hourlyStations,
    };
  }

  // ================= 模块 3/4/5：全市 71 乡镇日报、月排名、周排名 & 3-Sheet 动态公式 Excel =================
  function dayKey(dateStr) {
    return `daily/${dateStr}`;
  }

  async function loadDay(dateStr) {
    return Storage.getJson(dayKey(dateStr));
  }

  async function saveDay(dateStr, data) {
    await Storage.setJson(dayKey(dateStr), data);
  }

  function dayHasMissing(dayDict) {
    if (!dayDict || typeof dayDict !== 'object') return true;
    for (const st of C.ALL_STATIONS) {
      const item = dayDict[st.mn] || {};
      if (toIntZero(item.pm25) <= 0 || toIntZero(item.pm10) <= 0) return true;
    }
    return false;
  }

  async function fetchAndSaveDay(dateStr, force = false) {
    const existing = await loadDay(dateStr);
    const cutoffStr = formatYMD(latestPublishableDay());
    if (dateStr > cutoffStr) return existing;
    if (existing) {
      if (!force) return existing;
      if (!dayHasMissing(existing)) return existing;
    }

    const records = await Soap.fetchDayReportFromServer(dateStr);
    if (!records || !records.length) return existing;

    const byMn = {};
    for (const r of records) {
      const mn = String(r.MN || '').trim();
      if (mn) byMn[mn] = r;
    }

    const result = {};
    let valid = 0;
    let changed = !existing;
    for (const st of C.ALL_STATIONS) {
      const mn = st.mn;
      const oldItem = (existing && existing[mn]) || {};
      const old25 = toIntZero(oldItem.pm25);
      const old10 = toIntZero(oldItem.pm10);
      const rec = byMn[mn];
      const p25 = old25 > 0 ? old25 : (rec ? toIntZero(rec.PM25_24H) : 0);
      const p10 = old10 > 0 ? old10 : (rec ? toIntZero(rec.PM10_24H) : 0);
      if (p25 > 0 || p10 > 0) valid++;
      if (p25 !== old25 || p10 !== old10) changed = true;
      result[mn] = { pm25: p25, pm10: p10 };
    }

    if (valid > 0) {
      if (changed) await saveDay(dateStr, result);
      return result;
    }
    return existing;
  }

  async function syncDatesBatch(targetDates, force = false, onProgress = null) {
    const uniq = Array.from(new Set(targetDates));
    let done = 0, fetched = 0, failed = 0;
    if (!uniq.length) return { total: 0, done: 0, fetched: 0, failed: 0 };

    await Soap.mapWithConcurrency(uniq, 2, async (ds) => {
      if (onProgress) onProgress({ total: uniq.length, done, fetched, failed, current: ds, finished: false });
      const res = await fetchAndSaveDay(ds, force);
      done++;
      if (res) fetched++;
      else failed++;
      if (onProgress) onProgress({ total: uniq.length, done, fetched, failed, current: ds, finished: done === uniq.length });
    });

    return { total: uniq.length, done, fetched, failed };
  }

  async function collectForceSyncTargetsForMonth(year, month) {
    const cutoffStr = formatYMD(latestPublishableDay());
    const curCandidates = monthDateObjs(year, month).map(formatYMD).filter(ds => ds <= cutoffStr);
    const prevCandidates = monthDateObjs(year - 1, month).map(formatYMD).filter(ds => ds <= cutoffStr);
    const targets = [];
    for (const ds of [...curCandidates, ...prevCandidates]) {
      const cached = await loadDay(ds);
      if (dayHasMissing(cached)) targets.push(ds);
    }
    return targets;
  }

  async function buildPeriodData(curDts, prevDts, curYear, prevYear, periodLabel, rankSheetName) {
    const cutoffStr = formatYMD(latestPublishableDay());
    const curMap = {};
    const missingCur = [];
    for (const dt of curDts) {
      const ds = formatYMD(dt);
      const cached = await loadDay(ds);
      if (cached) curMap[ds] = cached;
      else if (ds <= cutoffStr) missingCur.push(ds);
    }

    const prevMap = {};
    const missingPrev = [];
    for (const pdt of prevDts) {
      if (!pdt) continue;
      const pds = formatYMD(pdt);
      const cached = await loadDay(pds);
      if (cached) prevMap[pds] = cached;
      else if (pds <= cutoffStr) missingPrev.push(pds);
    }

    const curDateStrs = curDts.map(formatYMD);
    const prevDateStrs = prevDts.map(p => (p ? formatYMD(p) : null));

    const pm25DailyRows = [];
    const pm10DailyRows = [];
    const curPm25Raw = {};
    const curPm10Raw = {};
    const prevPm25Raw = {};
    const ratioRaw = {};

    C.ALL_STATIONS.forEach((st, i) => {
      const idx = i + 1;
      const mn = st.mn;
      const isSelf = mn === C.SELF_MN;

      const p25PrevVals = prevDateStrs.filter(Boolean).map(pds =>
        prevMap[pds] ? toIntZero((prevMap[pds][mn] || {}).pm25) : null
      );
      const p25CurVals = curDateStrs.map(ds =>
        curMap[ds] ? toIntZero((curMap[ds][mn] || {}).pm25) : null
      );
      const p10CurVals = curDateStrs.map(ds =>
        curMap[ds] ? toIntZero((curMap[ds][mn] || {}).pm10) : null
      );

      const c25 = calcExcelAvg(p25CurVals);
      const p25 = calcExcelAvg(p25PrevVals);
      const c10 = calcExcelAvg(p10CurVals);
      const rt = (c25 !== null && p25 !== null && p25 > 0) ? (c25 / p25) : null;

      curPm25Raw[mn] = c25;
      prevPm25Raw[mn] = p25;
      curPm10Raw[mn] = c10;
      ratioRaw[mn] = rt;

      pm25DailyRows.push({
        idx,
        mn,
        county: st.county,
        name: st.name,
        is_self: isSelf,
        prev_vals: p25PrevVals,
        cur_vals: p25CurVals,
        cur_avg_raw: c25,
        prev_avg_raw: p25,
        cur_avg: c25 !== null ? roundN(c25, 1) : null,
        prev_avg: p25 !== null ? roundN(p25, 1) : null,
        cur_avg_int: excelRoundHalfUp(c25),
        prev_avg_int: excelRoundHalfUp(p25),
      });

      pm10DailyRows.push({
        idx,
        mn,
        county: st.county,
        name: st.name,
        is_self: isSelf,
        cur_vals: p10CurVals,
        cur_avg_raw: c10,
        cur_avg: c10 !== null ? roundN(c10, 1) : null,
        cur_avg_int: excelRoundHalfUp(c10),
      });
    });

    const rPm10 = calcCompRank(curPm10Raw, true);
    const rPm25 = calcCompRank(curPm25Raw, true);
    const rRatio = calcCompRank(ratioRaw, true);

    const scores = {};
    for (const st of C.ALL_STATIONS) {
      const mn = st.mn;
      const rk10 = rPm10[mn];
      const rk25 = rPm25[mn];
      const rkRt = rRatio[mn];
      if (rk10 === undefined || rk25 === undefined) {
        scores[mn] = null;
      } else if (rkRt === undefined) {
        scores[mn] = roundN((rk10 * 0.4 + rk25 * 0.4) / 0.8, 2);
      } else {
        scores[mn] = roundN(rk10 * 0.4 + rk25 * 0.4 + rkRt * 0.2, 2);
      }
    }

    const rFinal = calcCompRank(scores, true);
    const rankingRows = C.ALL_STATIONS.map((st, i) => {
      const mn = st.mn;
      const c10 = curPm10Raw[mn];
      const c25 = curPm25Raw[mn];
      const p25 = prevPm25Raw[mn];
      const rt = ratioRaw[mn];
      return {
        idx: i + 1,
        mn,
        county: st.county,
        name: st.name,
        is_self: mn === C.SELF_MN,
        pm10_raw: c10,
        pm10: c10 !== null ? roundN(c10, 2) : null,
        pm10_1dp: c10 !== null ? roundN(c10, 1) : null,
        rank_pm10: rPm10[mn] ?? null,
        pm25_raw: c25,
        pm25: c25 !== null ? roundN(c25, 2) : null,
        pm25_1dp: c25 !== null ? roundN(c25, 1) : null,
        rank_pm25: rPm25[mn] ?? null,
        prev_pm25_raw: p25,
        prev_pm25: p25 !== null ? roundN(p25, 2) : null,
        prev_pm25_1dp: p25 !== null ? roundN(p25, 1) : null,
        ratio: rt,
        ratio_pct: rt !== null ? excelRoundHalfUp(rt * 100) : null,
        rank_ratio: rRatio[mn] ?? null,
        score: scores[mn],
        final_rank: rFinal[mn] ?? null,
      };
    });

    const validPrevDts = prevDts.filter(Boolean);
    return {
      cur_year: curYear,
      prev_year: prevYear,
      cur_yy: pad2(curYear % 100),
      prev_yy: pad2(prevYear % 100),
      period_label: periodLabel,
      rank_sheet_name: rankSheetName,
      cur_dates: curDateStrs,
      prev_dates: prevDateStrs.filter(Boolean),
      cur_date_labels: curDts.map(dt => `${dt.getMonth() + 1}/${dt.getDate()}`),
      prev_date_labels: validPrevDts.map(dt => `${dt.getMonth() + 1}/${dt.getDate()}`),
      cur_days: Object.keys(curMap).length,
      total_cur_days: curDts.length,
      prev_days: Object.keys(prevMap).length,
      total_prev_days: validPrevDts.length,
      missing_cur: missingCur,
      missing_prev: missingPrev,
      latest_publishable_date: cutoffStr,
      pm25_daily: pm25DailyRows,
      pm10_daily: pm10DailyRows,
      ranking: rankingRows,
    };
  }

  async function buildMonthPeriod(year, month) {
    const curDts = monthDateObjs(year, month);
    const prevDts = monthDateObjs(year - 1, month);
    const label = `${year - 1}/${year}年 ${month}月`;
    const data = await buildPeriodData(curDts, prevDts, year, year - 1, label, '月排名');
    data.year = year;
    data.month = month;
    data.title = `开封市71乡镇 ${year}年${month}月 空气质量月报与月排名`;
    return data;
  }

  async function buildWeekPeriod(startStr) {
    const curDts = weekDatesFromStart(startStr);
    const prevDts = curDts.map(sameMdLastYear);
    const sunStart = curDts[0];
    const satEnd = curDts[curDts.length - 1];
    const prevValid = prevDts.filter(Boolean);
    const label = `${sunStart.getFullYear() - 1}/${sunStart.getFullYear()}年 ${sunStart.getMonth() + 1}月${sunStart.getDate()}日~${satEnd.getMonth() + 1}月${satEnd.getDate()}日`;
    const data = await buildPeriodData(curDts, prevValid, sunStart.getFullYear(), sunStart.getFullYear() - 1, label, '周排名');
    data.start = formatYMD(sunStart);
    data.end = formatYMD(satEnd);
    data.prev_range = prevValid.length ? `${formatYMD(prevValid[0])} ~ ${formatYMD(prevValid[prevValid.length - 1])}` : '';
    data.title = `开封市71乡镇 ${data.start} ~ ${data.end} 周报与周排名`;
    return data;
  }

  function buildPeriodWorkbookXlsxBytes(data, filename) {
    const wb = new WorkbookBuilder();

    const stTitle = { font: { bold: true, size: 13, color: 'FFFFFF' }, fill: '2F5597', align: 'center', wrap: true };
    const stHdr = { font: { bold: true, size: 10, color: 'FFFFFF' }, fill: '4472C4', align: 'center', border: true, wrap: true };
    const stSub = { font: { bold: true, size: 10, color: '1F3864' }, fill: 'D9E2F3', align: 'center', border: true, wrap: true };
    const stSubDate = { font: { bold: true, size: 10, color: '1F3864' }, fill: 'D9E2F3', align: 'center', border: true, numFmt: 'm/d/yyyy' };

    const makeBodyStyle = (isSelf, align = 'center', numFmt = '') => ({
      font: { bold: !!isSelf, size: 10, color: '000000' },
      fill: isSelf ? '9BBB59' : '',
      align,
      border: true,
      numFmt,
    });

    const nPrev = data.prev_dates.length;
    const nCur = data.cur_dates.length;

    // ---------- Sheet 1: PM2.5日报 ----------
    const ws1 = wb.addSheet('PM2.5日报');
    const prevStartCol = 4;
    const prevEndCol = 3 + nPrev;
    const curStartCol = prevEndCol + 1;
    const curEndCol = prevEndCol + nCur;
    const curAvgCol = curEndCol + 1;
    const prevAvgCol = curAvgCol + 1;

    const prevStartLet = colLetter(prevStartCol);
    const prevEndLet = colLetter(Math.max(prevStartCol, prevEndCol));
    const curStartLet = colLetter(curStartCol);
    const curEndLet = colLetter(Math.max(curStartCol, curEndCol));
    const curAvgLet = colLetter(curAvgCol);
    const prevAvgLet = colLetter(prevAvgCol);

    ws1.merge(1, 1, 1, prevAvgCol);
    ws1.setRowHeight(1, 28);
    ws1.setCell(1, 1, `乡镇 PM2.5 日报数据（${data.period_label}）`, stTitle);

    ws1.setRowHeight(2, 22);
    ws1.setRowHeight(3, 22);
    [[1, '序号'], [2, '县区'], [3, '乡镇']].forEach(([ci, lb]) => {
      ws1.merge(2, ci, 3, ci);
      ws1.setCell(2, ci, lb, stHdr);
      ws1.setCell(3, ci, '', stHdr);
    });

    if (nPrev > 0) {
      if (prevEndCol > prevStartCol) ws1.merge(2, prevStartCol, 2, prevEndCol);
      for (let ci = prevStartCol; ci <= prevEndCol; ci++) {
        ws1.setCell(2, ci, ci === prevStartCol ? `${data.prev_year}年` : '', stHdr);
      }
    }
    if (nCur > 0) {
      if (curEndCol > curStartCol) ws1.merge(2, curStartCol, 2, curEndCol);
      for (let ci = curStartCol; ci <= curEndCol; ci++) {
        ws1.setCell(2, ci, ci === curStartCol ? `${data.cur_year}年` : '', stHdr);
      }
    }

    [[curAvgCol, `${data.cur_yy}均值`], [prevAvgCol, `${data.prev_yy}均值`]].forEach(([ci, lb]) => {
      ws1.setCell(2, ci, '', stHdr);
      ws1.setCell(3, ci, lb, stSub);
    });

    data.prev_dates.forEach((ds, i) => ws1.setCell(3, prevStartCol + i, { date: ds }, stSubDate));
    data.cur_dates.forEach((ds, i) => ws1.setCell(3, curStartCol + i, { date: ds }, stSubDate));

    data.pm25_daily.forEach((row, idx) => {
      const ri = 4 + idx;
      ws1.setRowHeight(ri, 19);
      const stC = makeBodyStyle(row.is_self, 'center');
      const stL = makeBodyStyle(row.is_self, 'left');
      const stAvg = makeBodyStyle(row.is_self, 'center', '0_ ');

      ws1.setCell(ri, 1, row.idx, stC);
      ws1.setCell(ri, 2, row.county, stC);
      ws1.setCell(ri, 3, row.name, stL);

      row.prev_vals.forEach((v, i) => ws1.setCell(ri, prevStartCol + i, v !== null ? v : '', stC));
      row.cur_vals.forEach((v, i) => ws1.setCell(ri, curStartCol + i, v !== null ? v : '', stC));

      ws1.setCell(ri, curAvgCol, {
        formula: `IF(COUNT(${curStartLet}${ri}:${curEndLet}${ri})=0,"",AVERAGE(${curStartLet}${ri}:${curEndLet}${ri}))`,
        result: row.cur_avg_raw !== null ? row.cur_avg_raw : '',
      }, stAvg);

      if (nPrev > 0) {
        ws1.setCell(ri, prevAvgCol, {
          formula: `IF(COUNT(${prevStartLet}${ri}:${prevEndLet}${ri})=0,"",AVERAGE(${prevStartLet}${ri}:${prevEndLet}${ri}))`,
          result: row.prev_avg_raw !== null ? row.prev_avg_raw : '',
        }, stAvg);
      } else {
        ws1.setCell(ri, prevAvgCol, '', stAvg);
      }
    });

    ws1.setColWidth(1, 6);
    ws1.setColWidth(2, 9);
    ws1.setColWidth(3, 14);
    for (let ci = 4; ci <= prevAvgCol; ci++) ws1.setColWidth(ci, ci < curAvgCol ? 10.5 : 8.5);
    ws1.freeze('D4');

    // ---------- Sheet 2: PM10日报 ----------
    const ws2 = wb.addSheet('PM10日报');
    const p10StartCol = 4;
    const p10EndCol = 3 + nCur;
    const p10AvgCol = p10EndCol + 1;
    const p10StartLet = colLetter(p10StartCol);
    const p10EndLet = colLetter(Math.max(p10StartCol, p10EndCol));
    const p10AvgLet = colLetter(p10AvgCol);

    ws2.merge(1, 1, 1, p10AvgCol);
    ws2.setRowHeight(1, 28);
    ws2.setCell(1, 1, `乡镇 PM10 日报数据（${data.period_label}）`, stTitle);

    ws2.setRowHeight(2, 22);
    ws2.setRowHeight(3, 22);
    [[1, '序号'], [2, '县区'], [3, '乡镇']].forEach(([ci, lb]) => {
      ws2.merge(2, ci, 3, ci);
      ws2.setCell(2, ci, lb, stHdr);
      ws2.setCell(3, ci, '', stHdr);
    });

    if (nCur > 0) {
      if (p10EndCol > p10StartCol) ws2.merge(2, p10StartCol, 2, p10EndCol);
      for (let ci = p10StartCol; ci <= p10EndCol; ci++) {
        ws2.setCell(2, ci, ci === p10StartCol ? `${data.cur_year}年` : '', stHdr);
      }
    }
    ws2.setCell(2, p10AvgCol, '', stHdr);
    ws2.setCell(3, p10AvgCol, '均值', stSub);
    data.cur_dates.forEach((ds, i) => ws2.setCell(3, p10StartCol + i, { date: ds }, stSubDate));

    data.pm10_daily.forEach((row, idx) => {
      const ri = 4 + idx;
      ws2.setRowHeight(ri, 19);
      const stC = makeBodyStyle(row.is_self, 'center');
      const stL = makeBodyStyle(row.is_self, 'left');
      const stAvg = makeBodyStyle(row.is_self, 'center', '0_ ');

      ws2.setCell(ri, 1, row.idx, stC);
      ws2.setCell(ri, 2, row.county, stC);
      ws2.setCell(ri, 3, row.name, stL);
      row.cur_vals.forEach((v, i) => ws2.setCell(ri, p10StartCol + i, v !== null ? v : '', stC));
      ws2.setCell(ri, p10AvgCol, {
        formula: `IF(COUNT(${p10StartLet}${ri}:${p10EndLet}${ri})=0,"",AVERAGE(${p10StartLet}${ri}:${p10EndLet}${ri}))`,
        result: row.cur_avg_raw !== null ? row.cur_avg_raw : '',
      }, stAvg);
    });

    ws2.setColWidth(1, 6);
    ws2.setColWidth(2, 9);
    ws2.setColWidth(3, 14);
    for (let ci = 4; ci <= p10AvgCol; ci++) ws2.setColWidth(ci, ci < p10AvgCol ? 10.5 : 8.5);
    ws2.freeze('D4');

    // ---------- Sheet 3: 月排名 / 周排名 ----------
    const ws3 = wb.addSheet(data.rank_sheet_name);
    ws3.setRowHeight(1, 24);
    ws3.setRowHeight(2, 22);

    [[1, '序号'], [2, '县区'], [3, '乡镇'], [11, '得分'], [12, '排名']].forEach(([ci, lb]) => {
      ws3.merge(1, ci, 2, ci);
      ws3.setCell(1, ci, lb, stHdr);
      ws3.setCell(2, ci, '', stHdr);
    });

    ws3.merge(1, 4, 1, 5);
    ws3.merge(1, 6, 1, 7);
    ws3.merge(1, 9, 1, 10);

    [
      [4, `${data.cur_year}年PM10`, '绝对值', '排序'],
      [6, `${data.cur_year}年PM2.5`, '绝对值', '排序'],
      [9, '同期PM2.5对比', '变化率', '排序'],
    ].forEach(([sc, topT, s1, s2]) => {
      ws3.setCell(1, sc, topT, stHdr);
      ws3.setCell(1, sc + 1, '', stHdr);
      ws3.setCell(2, sc, s1, stSub);
      ws3.setCell(2, sc + 1, s2, stSub);
    });

    ws3.setCell(1, 8, `${data.prev_year}年PM2.5`, stHdr);
    ws3.setCell(2, 8, '绝对值', stSub);

    const pm10Offset = p10AvgCol - 2;
    const pm25CurOffset = curAvgCol - 2;
    const pm25PrevOffset = prevAvgCol - 2;

    data.ranking.forEach((row, idx) => {
      const ri = 3 + idx;
      ws3.setRowHeight(ri, 20);
      const stC = makeBodyStyle(row.is_self, 'center');
      const stL = makeBodyStyle(row.is_self, 'left');
      const st1dp = makeBodyStyle(row.is_self, 'center', '0.0');
      const stPct = makeBodyStyle(row.is_self, 'center', '0%');

      ws3.setCell(ri, 1, row.idx, stC);
      ws3.setCell(ri, 2, row.county, stC);
      ws3.setCell(ri, 3, row.name, stL);

      ws3.setCell(ri, 4, {
        formula: `VLOOKUP(C${ri},'PM10日报'!C:${p10AvgLet},${pm10Offset},0)`,
        result: row.pm10_raw !== null ? row.pm10_raw : '',
      }, st1dp);
      ws3.setCell(ri, 5, {
        formula: `IF(D${ri}="","",RANK(D${ri},$D$3:$D$73,1))`,
        result: row.rank_pm10 !== null ? row.rank_pm10 : '',
      }, stC);

      ws3.setCell(ri, 6, {
        formula: `VLOOKUP(C${ri},'PM2.5日报'!C:${curAvgLet},${pm25CurOffset},0)`,
        result: row.pm25_raw !== null ? row.pm25_raw : '',
      }, st1dp);
      ws3.setCell(ri, 7, {
        formula: `IF(F${ri}="","",RANK(F${ri},$F$3:$F$73,1))`,
        result: row.rank_pm25 !== null ? row.rank_pm25 : '',
      }, stC);

      if (nPrev > 0) {
        ws3.setCell(ri, 8, {
          formula: `VLOOKUP(C${ri},'PM2.5日报'!C:${prevAvgLet},${pm25PrevOffset},0)`,
          result: row.prev_pm25_raw !== null ? row.prev_pm25_raw : '',
        }, st1dp);
      } else {
        ws3.setCell(ri, 8, '', st1dp);
      }

      ws3.setCell(ri, 9, {
        formula: `IF(OR(F${ri}="",H${ri}="",H${ri}=0),"",F${ri}/H${ri})`,
        result: row.ratio !== null ? row.ratio : '',
      }, stPct);
      ws3.setCell(ri, 10, {
        formula: `IF(I${ri}="","",RANK(I${ri},$I$3:$I$73,1))`,
        result: row.rank_ratio !== null ? row.rank_ratio : '',
      }, stC);
      ws3.setCell(ri, 11, {
        formula: `IF(OR(E${ri}="",G${ri}=""),"",IF(J${ri}="",(E${ri}*0.4+G${ri}*0.4)/0.8,E${ri}*0.4+G${ri}*0.4+J${ri}*0.2))`,
        result: row.score !== null ? row.score : '',
      }, st1dp);
      ws3.setCell(ri, 12, {
        formula: `IF(K${ri}="","",RANK(K${ri},$K$3:$K$73,1))`,
        result: row.final_rank !== null ? row.final_rank : '',
      }, stC);
    });

    [6, 9, 14, 10, 7, 10, 7, 12, 9, 7, 8, 8].forEach((w, i) => ws3.setColWidth(i + 1, w));
    ws3.freeze('D3');

    return {
      filename,
      bytes: wb.toUint8Array(),
    };
  }

  global.AirCore = {
    formatYMD,
    addDays,
    listYearWeeks,
    latestPublishableDay,
    buildDailyResponse,
    buildDaily11TownsXlsxBytes,
    buildChangzhi24hXlsxBytes,
    buildRealtimeOverview,
    buildMonthPeriod,
    buildWeekPeriod,
    syncDatesBatch,
    collectForceSyncTargetsForMonth,
    buildPeriodWorkbookXlsxBytes,
  };
})(window);
