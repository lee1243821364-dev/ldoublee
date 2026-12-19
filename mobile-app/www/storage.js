/**
 * 本地持久化存储与原生 Excel 导出分享模块
 * - iOS / Android 原生环境：使用 @capacitor/filesystem (Directory.Data) 永久存储缓存数据，使用 @capacitor/share 调起原生系统分享面板（发微信/存文件/用WPS打开）
 * - 浏览器本机预览环境：自动退化为 IndexedDB + 浏览器直接下载
 */
(function (global) {
  'use strict';

  const memCache = new Map();
  let idbPromise = null;

  function isNative() {
    return !!(global.Capacitor && typeof global.Capacitor.isNativePlatform === 'function' && global.Capacitor.isNativePlatform());
  }

  function getFsPlugin() {
    return global.Capacitor && global.Capacitor.Plugins && global.Capacitor.Plugins.Filesystem;
  }

  function getSharePlugin() {
    return global.Capacitor && global.Capacitor.Plugins && global.Capacitor.Plugins.Share;
  }

  function openIdb() {
    if (idbPromise) return idbPromise;
    idbPromise = new Promise((resolve) => {
      if (!global.indexedDB) { resolve(null); return; }
      try {
        const req = global.indexedDB.open('kaifeng_air_app_v1', 1);
        req.onupgradeneeded = () => {
          const db = req.result;
          if (!db.objectStoreNames.contains('kv')) {
            db.createObjectStore('kv');
          }
        };
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => resolve(null);
      } catch (_e) {
        resolve(null);
      }
    });
    return idbPromise;
  }

  async function getJson(key) {
    if (memCache.has(key)) {
      return memCache.get(key);
    }

    const fs = isNative() ? getFsPlugin() : null;
    if (fs) {
      try {
        const res = await fs.readFile({
          path: `air_cache/${key}.json`,
          directory: 'DATA',
          encoding: 'utf8',
        });
        if (res && res.data) {
          const parsed = typeof res.data === 'string' ? JSON.parse(res.data) : res.data;
          memCache.set(key, parsed);
          return parsed;
        }
      } catch (_e) {
        return null;
      }
      return null;
    }

    const db = await openIdb();
    if (db) {
      const val = await new Promise((resolve) => {
        try {
          const tx = db.transaction('kv', 'readonly');
          const req = tx.objectStore('kv').get(key);
          req.onsuccess = () => resolve(req.result ?? null);
          req.onerror = () => resolve(null);
        } catch (_e) {
          resolve(null);
        }
      });
      if (val !== null) {
        memCache.set(key, val);
        return val;
      }
    }

    try {
      const raw = global.localStorage.getItem('air_kv_' + key);
      if (raw) {
        const parsed = JSON.parse(raw);
        memCache.set(key, parsed);
        return parsed;
      }
    } catch (_e) { /* ignore */ }
    return null;
  }

  async function setJson(key, obj) {
    memCache.set(key, obj);
    const fs = isNative() ? getFsPlugin() : null;
    if (fs) {
      await fs.writeFile({
        path: `air_cache/${key}.json`,
        data: JSON.stringify(obj),
        directory: 'DATA',
        encoding: 'utf8',
        recursive: true,
      });
      return;
    }

    const db = await openIdb();
    if (db) {
      const ok = await new Promise((resolve) => {
        try {
          const tx = db.transaction('kv', 'readwrite');
          tx.objectStore('kv').put(obj, key);
          tx.oncomplete = () => resolve(true);
          tx.onerror = () => resolve(false);
        } catch (_e) {
          resolve(false);
        }
      });
      if (ok) return;
    }

    try {
      global.localStorage.setItem('air_kv_' + key, JSON.stringify(obj));
    } catch (_e) { /* ignore */ }
  }

  async function exportAndShareXlsx(filename, uint8Bytes) {
    const fs = isNative() ? getFsPlugin() : null;
    const share = isNative() ? getSharePlugin() : null;

    if (fs) {
      const b64 = global.XlsxEngine.uint8ToBase64(uint8Bytes);
      // 1. 写入 CACHE 目录供系统分享面板直接读取（Android 10-15 / iOS 均免存储权限弹窗）
      const cacheRes = await fs.writeFile({
        path: filename,
        data: b64,
        directory: 'CACHE',
        recursive: true,
      });

      // 2. 同时顺手存一份到 DOCUMENTS/开封空气统计（iOS「文件」App 内可直接看到）
      try {
        await fs.writeFile({
          path: `开封空气统计/${filename}`,
          data: b64,
          directory: 'DOCUMENTS',
          recursive: true,
        });
      } catch (_e) { /* Android 某些机型可能限制 DOCUMENTS，忽略不影响分享 */ }

      if (share && cacheRes && cacheRes.uri) {
        try {
          await share.share({
            title: filename,
            files: [cacheRes.uri],
            dialogTitle: '分享或用 WPS / Excel 打开',
          });
          return { shared: true, filename };
        } catch (err) {
          const msg = String((err && err.message) || err || '');
          if (/cancel|dismiss|abort/i.test(msg)) {
            return { shared: false, cancelled: true, filename };
          }
          throw err;
        }
      }
      return { shared: false, filename };
    }

    // 桌面浏览器预览环境：直接触发文件下载
    const blob = new Blob([uint8Bytes], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => {
      a.remove();
      URL.revokeObjectURL(url);
    }, 1500);
    return { shared: true, browserDownload: true, filename };
  }

  global.AirStorage = {
    isNative,
    getJson,
    setJson,
    exportAndShareXlsx,
  };
})(window);
