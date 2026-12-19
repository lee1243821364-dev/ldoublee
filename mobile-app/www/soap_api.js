/**
 * 开封空气质量 SOAP 原生网络请求层
 * - iOS / Android 原生环境：走 CapacitorHttp 原生系统网络栈（无跨域限制，配合明文 HTTP 放行直接访问 211.142.110.42:9874）
 * - Mac 浏览器本机预览环境：自动走本地预览服务的 /api/soap_proxy 转发
 */
(function (global) {
  'use strict';

  const { SOAP_URL, SOAP_USER, SOAP_PASS } = global.AirConfig;

  function unescapeXml(str) {
    return String(str || '').replace(/&(amp|lt|gt|quot|apos|#\d+|#x[0-9a-fA-F]+);/g, (full, ent) => {
      switch (ent) {
        case 'amp': return '&';
        case 'lt': return '<';
        case 'gt': return '>';
        case 'quot': return '"';
        case 'apos': return "'";
        default:
          if (ent.startsWith('#x') || ent.startsWith('#X')) {
            return String.fromCodePoint(parseInt(ent.slice(2), 16));
          }
          if (ent.startsWith('#')) {
            return String.fromCodePoint(parseInt(ent.slice(1), 10));
          }
          return full;
      }
    });
  }

  function parseSoapPayload(xmlText, resultTag) {
    if (!xmlText) return null;
    const re = new RegExp(`<(?:\\w+:)?${resultTag}[^>]*>([\\s\\S]*?)<\\/(?:\\w+:)?${resultTag}>`);
    const m = re.exec(xmlText);
    if (!m || !m[1] || !m[1].trim()) return null;
    const raw = unescapeXml(m[1].trim());
    return JSON.parse(raw);
  }

  function extractHeadRecords(payload) {
    if (!payload) return [];
    let head = [];
    if (Array.isArray(payload)) {
      head = payload;
    } else if (typeof payload === 'object') {
      head = payload.Head ?? [];
      if (typeof head === 'string') {
        head = JSON.parse(unescapeXml(head));
      }
      if (head && !Array.isArray(head) && typeof head === 'object') {
        head = head.Head ?? [head];
      }
    }
    if (typeof head === 'string') {
      head = JSON.parse(unescapeXml(head));
    }
    return Array.isArray(head) ? head.filter(r => r && typeof r === 'object') : [];
  }

  function buildSoapEnvelope(op, bodyInner) {
    return (
      '<v:Envelope xmlns:i="http://www.w3.org/2001/XMLSchema-instance" '
      + 'xmlns:d="http://www.w3.org/2001/XMLSchema" '
      + 'xmlns:c="http://schemas.xmlsoap.org/soap/encoding/" '
      + 'xmlns:v="http://schemas.xmlsoap.org/soap/envelope/">'
      + '<v:Header><n0:AirSoapHeader xmlns:n0="http://www.comleader.com/">'
      + `<n0:UserName>${SOAP_USER}</n0:UserName><n0:Password>${SOAP_PASS}</n0:Password>`
      + '</n0:AirSoapHeader></v:Header>'
      + `<v:Body><${op} xmlns="http://www.comleader.com/" id="o0" c:root="1">`
      + bodyInner
      + `</${op}></v:Body></v:Envelope>`
    );
  }

  function sleep(ms) {
    return new Promise(r => setTimeout(r, ms));
  }

  async function postSoapRaw(op, soapBody, timeoutSec) {
    const capHttp = global.Capacitor && global.Capacitor.Plugins && global.Capacitor.Plugins.CapacitorHttp;
    if (global.AirStorage.isNative() && capHttp) {
      const resp = await capHttp.request({
        url: SOAP_URL,
        method: 'POST',
        headers: {
          'User-Agent': 'kSOAP/2.0',
          'SOAPAction': `http://www.comleader.com/${op}`,
          'Content-Type': 'text/xml; charset=utf-8',
        },
        data: soapBody,
        responseType: 'text',
        connectTimeout: timeoutSec * 1000,
        readTimeout: timeoutSec * 1000,
      });
      if (resp.status < 200 || resp.status >= 300) {
        throw new Error(`HTTP ${resp.status}`);
      }
      return typeof resp.data === 'string' ? resp.data : JSON.stringify(resp.data || '');
    }

    // 浏览器本机预览转发
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), (timeoutSec + 5) * 1000);
    try {
      const r = await fetch('/api/soap_proxy', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ op, soap_body: soapBody, timeout: timeoutSec }),
        signal: ctrl.signal,
      });
      const j = await r.json();
      if (!r.ok || j.error) throw new Error(j.error || `HTTP ${r.status}`);
      return j.xml || '';
    } finally {
      clearTimeout(timer);
    }
  }

  async function callSoapJson(op, bodyInner, timeoutSec = 25, retries = 2) {
    const soapBody = buildSoapEnvelope(op, bodyInner);
    let lastErr = null;
    for (let attempt = 0; attempt < Math.max(1, retries); attempt++) {
      try {
        const xmlText = await postSoapRaw(op, soapBody, timeoutSec);
        return parseSoapPayload(xmlText, `${op}Result`);
      } catch (e) {
        lastErr = e;
        if (attempt < retries - 1) {
          await sleep(500 * (attempt + 1));
        }
      }
    }
    if (lastErr) {
      console.warn(`[SOAP ${op}] failed:`, lastErr);
    }
    return null;
  }

  async function fetchHourFromServer(datetimeStr) {
    const inner = '<MN i:type="d:string"></MN>'
      + `<UserName i:type="d:string">${SOAP_USER}</UserName>`
      + `<Password i:type="d:string">${SOAP_PASS}</Password>`
      + '<pointtype i:type="d:string">all</pointtype>'
      + '<timetype i:type="d:string">hour</timetype>'
      + `<datetime i:type="d:string">${datetimeStr}</datetime>`;
    const payload = await callSoapJson('WebGetPublishLatestData', inner, 30, 2);
    return extractHeadRecords(payload);
  }

  async function fetchDayReportFromServer(dateStr) {
    const inner = '<MN i:type="d:string"></MN>'
      + `<UserName i:type="d:string">${SOAP_USER}</UserName>`
      + `<Password i:type="d:string">${SOAP_PASS}</Password>`
      + '<pointtype i:type="d:string">all</pointtype>'
      + '<timetype i:type="d:string">day</timetype>'
      + `<datetime i:type="d:string">${dateStr}</datetime>`;
    const payload = await callSoapJson('WebGetPublishDayData', inner, 60, 2);
    return extractHeadRecords(payload);
  }

  async function fetchMinuteRtData() {
    const inner = '<MN i:type="d:string"></MN>'
      + `<UserName i:type="d:string">${SOAP_USER}</UserName>`
      + `<Password i:type="d:string">${SOAP_PASS}</Password>`;
    const payload = await callSoapJson('GetLatestRtData', inner, 20, 2);
    return extractHeadRecords(payload);
  }

  async function fetchWeather24h() {
    const inner = `<UserName i:type="d:string">${SOAP_USER}</UserName>`
      + `<Password i:type="d:string">${SOAP_PASS}</Password>`;
    const payload = await callSoapJson('GetWeather24HourData', inner, 20, 2);
    return extractHeadRecords(payload);
  }

  async function mapWithConcurrency(items, limit, workerFn) {
    const results = new Array(items.length);
    let nextIdx = 0;
    async function runner() {
      while (nextIdx < items.length) {
        const i = nextIdx++;
        results[i] = await workerFn(items[i], i);
      }
    }
    const workers = [];
    for (let w = 0; w < Math.min(limit, items.length); w++) {
      workers.push(runner());
    }
    await Promise.all(workers);
    return results;
  }

  global.AirSoap = {
    fetchHourFromServer,
    fetchDayReportFromServer,
    fetchMinuteRtData,
    fetchWeather24h,
    mapWithConcurrency,
  };
})(window);
