/**
 * 學生成績登記系統 — 主入口網站與部門入口頁共用控制器
 * 自動更新各分校/考試類別筆數、綁定單頁/部門/全系統 Excel (.xlsx) 下載與雲端狀態提示。
 */
(function (global) {
  'use strict';

  function refreshCounts() {
    var store = global.GradeStore;
    var schemas = global.GRADE_SCHEMAS;
    if (!store || !schemas) return;

    var pageNodes = document.querySelectorAll('[data-count-for]');
    for (var i = 0; i < pageNodes.length; i++) {
      var pk = pageNodes[i].getAttribute('data-count-for');
      pageNodes[i].textContent = store.getCount(pk) + ' 筆';
    }

    var deptNodes = document.querySelectorAll('[data-dept-count]');
    for (var j = 0; j < deptNodes.length; j++) {
      var dk = deptNodes[j].getAttribute('data-dept-count');
      deptNodes[j].textContent = store.getDeptCount(dk) + ' 筆';
    }

    var totalNodes = document.querySelectorAll('[data-total-count], #totalRecordCount');
    var total = store.getTotalCount();
    for (var k = 0; k < totalNodes.length; k++) {
      totalNodes[k].textContent = total + ' 筆';
    }
  }

  function updateSyncBadge() {
    var store = global.GradeStore;
    if (!store) return;
    var badge = document.getElementById('syncStatus');

    function setBadge(text, cls) {
      if (!badge) return;
      badge.textContent = text;
      badge.className = 'sync-badge ' + cls;
    }

    if (store.isCloudEnabled()) {
      setBadge('雲端同步中…', 'sync-pending');
      store.syncAllFromCloud().then(function (res) {
        if (res && res.ok) {
          refreshCounts();
          setBadge('雲端已同步', 'sync-cloud');
        } else {
          setBadge('雲端異常（顯示本機快取）', 'sync-error');
        }
      });
    } else {
      setBadge('本機模式（資料存於此瀏覽器）', 'sync-local');
    }
  }

  function bindExports(deptKey) {
    var store = global.GradeStore;
    var exporter = global.XlsxExport;
    if (!store || !exporter) return;

    var singleBtns = document.querySelectorAll('[data-export-key]');
    for (var i = 0; i < singleBtns.length; i++) {
      (function (btn) {
        btn.addEventListener('click', function () {
          var pk = btn.getAttribute('data-export-key');
          if (!pk) return;
          exporter.downloadPage(pk, store.getAll(pk));
        });
      })(singleBtns[i]);
    }

    var deptBtn = document.getElementById('btnExportDept');
    if (deptBtn && deptKey && deptKey !== 'portal') {
      deptBtn.addEventListener('click', function () {
        exporter.downloadDepartment(deptKey);
      });
    }

    var deptMultiBtns = document.querySelectorAll('[data-export-dept]');
    for (var j = 0; j < deptMultiBtns.length; j++) {
      (function (btn) {
        btn.addEventListener('click', function () {
          var dk = btn.getAttribute('data-export-dept');
          if (dk) exporter.downloadDepartment(dk);
        });
      })(deptMultiBtns[j]);
    }

    var allBtn = document.getElementById('btnExportAll');
    if (allBtn) {
      allBtn.addEventListener('click', function () {
        exporter.downloadAll();
      });
    }
  }

  function init(deptKey) {
    refreshCounts();
    bindExports(deptKey || 'portal');
    updateSyncBadge();

    global.addEventListener('storage', refreshCounts);
    global.addEventListener('pageshow', refreshCounts);
  }

  var api = {
    init: init,
    refreshCounts: refreshCounts
  };

  global.DeptPage = api;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
})(typeof window !== 'undefined' ? window : globalThis);
