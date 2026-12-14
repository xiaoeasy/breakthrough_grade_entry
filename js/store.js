/**
 * 學生成績登記系統 — 雙模資料存取層 (localStorage + Google Apps Script 雲端同步)
 *
 * - 單機模式（預設）：即時讀寫 localStorage，鍵名 gradeSystem_v1_<pageKey>。
 * - 雲端模式（GRADE_CONFIG.apiUrl 非空）：本機立即寫入快取，並以 text/plain;charset=utf-8
 *   非同步 POST 至 Google Apps Script（避免 CORS preflight），並支援 syncFromCloud() 拉取最新資料。
 */
(function (global) {
  'use strict';

  var STORAGE_PREFIX = 'gradeSystem_v1_';
  var memoryFallback = {};

  function getConfig() {
    return global.GRADE_CONFIG || { apiUrl: '', pollIntervalMs: 8000 };
  }

  function getApiUrl() {
    var cfg = getConfig();
    return String(cfg.apiUrl || '').trim();
  }

  function isCloudEnabled() {
    return getApiUrl().length > 0;
  }

  function storageKey(pageKey) {
    return STORAGE_PREFIX + String(pageKey || '').trim();
  }

  function readStorageRaw(key) {
    try {
      if (typeof localStorage !== 'undefined') {
        return localStorage.getItem(key);
      }
    } catch (e) {
      // Fallback to memory if storage is unavailable
    }
    return memoryFallback.hasOwnProperty(key) ? memoryFallback[key] : null;
  }

  function writeStorageRaw(key, val) {
    memoryFallback[key] = val;
    try {
      if (typeof localStorage !== 'undefined') {
        localStorage.setItem(key, val);
      }
    } catch (e) {
      // Ignore quota / privacy mode errors
    }
  }

  function generateId() {
    return 'rec_' + Date.now() + '_' + Math.random().toString(36).slice(2, 8);
  }

  function normalizeRecord(pageKey, raw) {
    var schema = global.GRADE_SCHEMAS ? global.GRADE_SCHEMAS.getPage(pageKey) : null;
    var fields = schema ? schema.fields : [];
    var src = (raw && typeof raw === 'object') ? raw : {};
    var rawScores = (src.scores && typeof src.scores === 'object') ? src.scores : {};
    var scores = {};

    for (var i = 0; i < fields.length; i++) {
      var k = fields[i].key;
      var v = rawScores.hasOwnProperty(k) ? rawScores[k] : (src.hasOwnProperty(k) ? src[k] : '');
      scores[k] = (v === null || v === undefined) ? '' : String(v).trim();
    }

    if (fields.length === 0) {
      Object.keys(rawScores).forEach(function (k) {
        scores[k] = rawScores[k] === null || rawScores[k] === undefined ? '' : String(rawScores[k]).trim();
      });
    }

    return {
      id: String(src.id || '').trim() || generateId(),
      examPeriod: String(src.examPeriod || '').trim(),
      school: String(src.school || '').trim(),
      grade: String(src.grade || '').trim(),
      studentName: String(src.studentName || '').trim(),
      scores: scores,
      classRank: String(src.classRank === undefined || src.classRank === null ? '' : src.classRank).trim(),
      schoolRank: String(src.schoolRank === undefined || src.schoolRank === null ? '' : src.schoolRank).trim(),
      otherRank: String(src.otherRank === undefined || src.otherRank === null ? '' : src.otherRank).trim(),
      createdAt: String(src.createdAt || '').trim() || new Date().toISOString(),
      updatedAt: String(src.updatedAt || '').trim() || ''
    };
  }

  function getAll(pageKey) {
    var raw = readStorageRaw(storageKey(pageKey));
    if (!raw) return [];
    try {
      var parsed = JSON.parse(raw);
      if (!Array.isArray(parsed)) return [];
      return parsed.map(function (item) {
        return normalizeRecord(pageKey, item);
      });
    } catch (e) {
      return [];
    }
  }

  function saveLocal(pageKey, records) {
    var list = Array.isArray(records) ? records.map(function (r) {
      return normalizeRecord(pageKey, r);
    }) : [];
    writeStorageRaw(storageKey(pageKey), JSON.stringify(list));
    return list;
  }

  function postCloud(payload) {
    var url = getApiUrl();
    if (!url || typeof fetch !== 'function') {
      return Promise.resolve({ ok: true, mode: 'local' });
    }
    return fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(payload)
    }).then(function (resp) {
      if (!resp.ok) {
        throw new Error('HTTP ' + resp.status);
      }
      return resp.json();
    }).then(function (data) {
      if (data && data.ok && Array.isArray(data.records) && payload.pageKey) {
        saveLocal(payload.pageKey, data.records);
      }
      return data || { ok: false, message: '雲端回應為空' };
    }).catch(function (err) {
      return {
        ok: false,
        mode: 'cloud-error',
        message: String(err && err.message ? err.message : err)
      };
    });
  }

  function add(pageKey, record) {
    var list = getAll(pageKey);
    var rec = normalizeRecord(pageKey, record);
    rec.createdAt = rec.createdAt || new Date().toISOString();
    list.push(rec);
    saveLocal(pageKey, list);

    var cloudPromise = isCloudEnabled()
      ? postCloud({ action: 'add', pageKey: pageKey, record: rec })
      : Promise.resolve({ ok: true, mode: 'local', records: list });

    return {
      ok: true,
      record: rec,
      records: list,
      cloudPromise: cloudPromise
    };
  }

  function update(pageKey, id, record) {
    var targetId = String(id || '').trim();
    var list = getAll(pageKey);
    var idx = -1;
    for (var i = 0; i < list.length; i++) {
      if (list[i].id === targetId) {
        idx = i;
        break;
      }
    }
    if (idx === -1) {
      return {
        ok: false,
        message: '找不到要修改的紀錄',
        records: list,
        cloudPromise: Promise.resolve({ ok: false, message: '找不到要修改的紀錄' })
      };
    }

    var prev = list[idx];
    var next = normalizeRecord(pageKey, record);
    next.id = prev.id;
    next.createdAt = prev.createdAt || next.createdAt;
    next.updatedAt = new Date().toISOString();

    list[idx] = next;
    saveLocal(pageKey, list);

    var cloudPromise = isCloudEnabled()
      ? postCloud({ action: 'update', pageKey: pageKey, id: targetId, record: next })
      : Promise.resolve({ ok: true, mode: 'local', records: list });

    return {
      ok: true,
      record: next,
      records: list,
      cloudPromise: cloudPromise
    };
  }

  function remove(pageKey, id, password) {
    var targetId = String(id || '').trim();
    var list = getAll(pageKey);
    var nextList = list.filter(function (item) {
      return item.id !== targetId;
    });
    saveLocal(pageKey, nextList);

    var cloudPromise = isCloudEnabled()
      ? postCloud({
          action: 'remove',
          pageKey: pageKey,
          id: targetId,
          password: String(password === undefined || password === null ? '' : password)
        })
      : Promise.resolve({ ok: true, mode: 'local', records: nextList });

    return {
      ok: true,
      records: nextList,
      cloudPromise: cloudPromise
    };
  }

  function clear(pageKey, password) {
    saveLocal(pageKey, []);
    var cloudPromise = isCloudEnabled()
      ? postCloud({ action: 'clear', pageKey: pageKey, password: String(password === undefined || password === null ? '' : password) })
      : Promise.resolve({ ok: true, mode: 'local', records: [] });

    return {
      ok: true,
      records: [],
      cloudPromise: cloudPromise
    };
  }

  function syncFromCloud(pageKey) {
    var url = getApiUrl();
    if (!url || typeof fetch !== 'function') {
      return Promise.resolve({
        ok: true,
        mode: 'local',
        records: getAll(pageKey)
      });
    }

    var sep = url.indexOf('?') === -1 ? '?' : '&';
    var fullUrl = url + sep + 'action=list&pageKey=' + encodeURIComponent(pageKey) + '&_t=' + Date.now();
    return fetch(fullUrl, { method: 'GET' })
      .then(function (resp) {
        if (!resp.ok) throw new Error('HTTP ' + resp.status);
        return resp.json();
      })
      .then(function (data) {
        if (data && data.ok && Array.isArray(data.records)) {
          var saved = saveLocal(pageKey, data.records);
          return { ok: true, mode: 'cloud', records: saved };
        }
        return {
          ok: false,
          mode: 'cloud-error',
          records: getAll(pageKey),
          message: (data && data.message) || '雲端讀取失敗'
        };
      })
      .catch(function (err) {
        return {
          ok: false,
          mode: 'cloud-error',
          records: getAll(pageKey),
          message: String(err && err.message ? err.message : err)
        };
      });
  }

  function syncAllFromCloud() {
    var url = getApiUrl();
    var schemas = global.GRADE_SCHEMAS;
    if (!url || typeof fetch !== 'function' || !schemas) {
      return Promise.resolve({ ok: true, mode: 'local' });
    }
    var sep = url.indexOf('?') === -1 ? '?' : '&';
    var fullUrl = url + sep + 'action=listAll&_t=' + Date.now();
    return fetch(fullUrl, { method: 'GET' })
      .then(function (resp) {
        if (!resp.ok) throw new Error('HTTP ' + resp.status);
        return resp.json();
      })
      .then(function (data) {
        if (data && data.ok && data.byPage && typeof data.byPage === 'object') {
          schemas.pageOrder.forEach(function (k) {
            if (Array.isArray(data.byPage[k])) {
              saveLocal(k, data.byPage[k]);
            }
          });
          return { ok: true, mode: 'cloud' };
        }
        return { ok: false, mode: 'cloud-error', message: (data && data.message) || '雲端同步失敗' };
      })
      .catch(function (err) {
        return { ok: false, mode: 'cloud-error', message: String(err && err.message ? err.message : err) };
      });
  }

  function getCount(pageKey) {
    return getAll(pageKey).length;
  }

  function getDeptCount(deptKey) {
    var schemas = global.GRADE_SCHEMAS;
    if (!schemas) return 0;
    var dept = schemas.getDepartment(deptKey);
    if (!dept) return 0;
    var total = 0;
    for (var i = 0; i < dept.pages.length; i++) {
      total += getCount(dept.pages[i]);
    }
    return total;
  }

  function getTotalCount() {
    var schemas = global.GRADE_SCHEMAS;
    if (!schemas) return 0;
    var total = 0;
    for (var i = 0; i < schemas.pageOrder.length; i++) {
      total += getCount(schemas.pageOrder[i]);
    }
    return total;
  }

  var api = {
    STORAGE_PREFIX: STORAGE_PREFIX,
    isCloudEnabled: isCloudEnabled,
    getAll: getAll,
    saveLocal: saveLocal,
    add: add,
    update: update,
    remove: remove,
    clear: clear,
    syncFromCloud: syncFromCloud,
    syncAllFromCloud: syncAllFromCloud,
    getCount: getCount,
    getDeptCount: getDeptCount,
    getTotalCount: getTotalCount,
    normalizeRecord: normalizeRecord
  };

  global.GradeStore = api;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
})(typeof window !== 'undefined' ? window : globalThis);
