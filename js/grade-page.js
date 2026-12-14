/**
 * 學生成績登記系統 — 7 個成績登記子頁共用控制器
 * 綁定固定 DOM ID，提供快速鍵盤 Enter 跳格送出、即時篩選搜尋、編輯/刪除/清除、
 * 防 XSS 純 textContent 渲染、本機/雲端雙模同步與即時 .xlsx 匯出。
 */
(function (global) {
  'use strict';

  function formatDisplayTime(iso) {
    if (!iso) return '—';
    try {
      var d = new Date(iso);
      if (isNaN(d.getTime())) return String(iso);
      var m = String(d.getMonth() + 1).padStart(2, '0');
      var day = String(d.getDate()).padStart(2, '0');
      var hh = String(d.getHours()).padStart(2, '0');
      var mm = String(d.getMinutes()).padStart(2, '0');
      return d.getFullYear() + '-' + m + '-' + day + ' ' + hh + ':' + mm;
    } catch (e) {
      return String(iso);
    }
  }

  function init(pageKey) {
    var schemas = global.GRADE_SCHEMAS;
    var store = global.GradeStore;
    var exporter = global.XlsxExport;

    if (!schemas || !store) {
      return;
    }
    var schema = schemas.getPage(pageKey);
    if (!schema) {
      return;
    }

    var form = document.getElementById('gradeForm');
    var editingIdEl = document.getElementById('editingId');
    var examPeriodEl = document.getElementById('field_examPeriod');
    var schoolEl = document.getElementById('field_school');
    var gradeEl = document.getElementById('field_grade');
    var studentNameEl = document.getElementById('field_studentName');
    var classRankEl = document.getElementById('field_classRank');
    var schoolRankEl = document.getElementById('field_schoolRank');
    var otherRankEl = document.getElementById('field_otherRank');
    var btnSubmit = document.getElementById('btnSubmit');
    var btnCancelEdit = document.getElementById('btnCancelEdit');
    var btnResetForm = document.getElementById('btnResetForm');
    var formMessage = document.getElementById('formMessage');
    var syncStatus = document.getElementById('syncStatus');

    var filterExamPeriod = document.getElementById('filterExamPeriod');
    var searchInput = document.getElementById('searchInput');
    var recordCount = document.getElementById('recordCount');
    var btnExportXlsx = document.getElementById('btnExportXlsx');
    var btnClearAll = document.getElementById('btnClearAll');
    var recordsBody = document.getElementById('recordsBody');

    var allRecords = store.getAll(pageKey);
    var messageTimer = null;
    var defaultSubmitText = btnSubmit ? btnSubmit.textContent.trim() : '送出登記';

    /* ---- Status / Message helpers ---- */
    function showMessage(text, type) {
      if (!formMessage) return;
      if (messageTimer) {
        clearTimeout(messageTimer);
        messageTimer = null;
      }
      formMessage.textContent = text;
      formMessage.className = 'form-message ' + (type ? ('form-message-' + type) : 'form-message-info');
      messageTimer = setTimeout(function () {
        formMessage.classList.add('hidden');
      }, 4000);
    }

    function setSyncBadge(text, stateClass) {
      if (!syncStatus) return;
      syncStatus.textContent = text;
      syncStatus.className = 'sync-badge ' + (stateClass || 'sync-local');
    }

    /* ---- Ordered form inputs for Enter-key fast entry ---- */
    function getOrderedInputs() {
      var list = [];
      [examPeriodEl, schoolEl, gradeEl, studentNameEl].forEach(function (el) {
        if (el) list.push(el);
      });
      schema.fields.forEach(function (f) {
        var el = document.getElementById('field_' + f.key);
        if (el) list.push(el);
      });
      [classRankEl, schoolRankEl, otherRankEl].forEach(function (el) {
        if (el) list.push(el);
      });
      return list;
    }

    function readFormPayload() {
      var scores = {};
      schema.fields.forEach(function (f) {
        var el = document.getElementById('field_' + f.key);
        scores[f.key] = el ? el.value.trim() : '';
      });
      return {
        examPeriod: examPeriodEl ? examPeriodEl.value.trim() : '',
        school: schoolEl ? schoolEl.value.trim() : '',
        grade: gradeEl ? gradeEl.value.trim() : '',
        studentName: studentNameEl ? studentNameEl.value.trim() : '',
        scores: scores,
        classRank: classRankEl ? classRankEl.value.trim() : '',
        schoolRank: schoolRankEl ? schoolRankEl.value.trim() : '',
        otherRank: otherRankEl ? otherRankEl.value.trim() : ''
      };
    }

    function clearFormFields(keepExamPeriod) {
      if (!keepExamPeriod && examPeriodEl) examPeriodEl.value = '';
      if (schoolEl) schoolEl.value = '';
      if (gradeEl) gradeEl.value = '';
      if (studentNameEl) studentNameEl.value = '';
      schema.fields.forEach(function (f) {
        var el = document.getElementById('field_' + f.key);
        if (el) el.value = '';
      });
      if (classRankEl) classRankEl.value = '';
      if (schoolRankEl) schoolRankEl.value = '';
      if (otherRankEl) otherRankEl.value = '';
    }

    function exitEditMode(keepExamPeriod) {
      if (editingIdEl) editingIdEl.value = '';
      if (btnSubmit) btnSubmit.textContent = defaultSubmitText;
      if (btnCancelEdit) btnCancelEdit.classList.add('hidden');
      if (form) form.classList.remove('is-editing');
      clearFormFields(keepExamPeriod);
    }

    function enterEditMode(rec) {
      if (!rec) return;
      if (editingIdEl) editingIdEl.value = rec.id;
      if (examPeriodEl) examPeriodEl.value = rec.examPeriod || '';
      if (schoolEl) schoolEl.value = rec.school || '';
      if (gradeEl) gradeEl.value = rec.grade || '';
      if (studentNameEl) studentNameEl.value = rec.studentName || '';
      var scores = rec.scores || {};
      schema.fields.forEach(function (f) {
        var el = document.getElementById('field_' + f.key);
        if (el) el.value = scores[f.key] || '';
      });
      if (classRankEl) classRankEl.value = rec.classRank || '';
      if (schoolRankEl) schoolRankEl.value = rec.schoolRank || '';
      if (otherRankEl) otherRankEl.value = rec.otherRank || '';
      if (btnSubmit) btnSubmit.textContent = '儲存修改';
      if (btnCancelEdit) btnCancelEdit.classList.remove('hidden');
      if (form) {
        form.classList.add('is-editing');
        if (typeof form.scrollIntoView === 'function') {
          form.scrollIntoView({ behavior: 'smooth', block: 'start' });
        }
      }
      if (studentNameEl) {
        studentNameEl.focus();
        studentNameEl.select();
      }
      showMessage('正在編輯「' + rec.studentName + '」的成績，修改完成請按「儲存修改」。', 'info');
    }

    /* ---- Filtering & Table Rendering (strictly textContent, zero innerHTML XSS) ---- */
    function updateExamPeriodOptions() {
      if (!filterExamPeriod) return;
      var current = filterExamPeriod.value;
      var seen = {};
      var periods = [];
      allRecords.forEach(function (r) {
        var p = String(r.examPeriod || '').trim();
        if (p && !seen[p]) {
          seen[p] = true;
          periods.push(p);
        }
      });

      while (filterExamPeriod.firstChild) {
        filterExamPeriod.removeChild(filterExamPeriod.firstChild);
      }
      var optAll = document.createElement('option');
      optAll.value = '';
      optAll.textContent = '全部考試期別';
      filterExamPeriod.appendChild(optAll);

      periods.forEach(function (p) {
        var opt = document.createElement('option');
        opt.value = p;
        opt.textContent = p;
        filterExamPeriod.appendChild(opt);
      });

      filterExamPeriod.value = seen[current] ? current : '';
    }

    function getFilteredRecords() {
      var selectedPeriod = filterExamPeriod ? filterExamPeriod.value : '';
      var q = searchInput ? searchInput.value.trim().toLowerCase() : '';

      return allRecords.filter(function (rec) {
        if (selectedPeriod && String(rec.examPeriod || '').trim() !== selectedPeriod) {
          return false;
        }
        if (!q) return true;
        var haystack = [
          rec.examPeriod || '',
          rec.school || '',
          rec.grade || '',
          rec.studentName || ''
        ];
        var scores = rec.scores || {};
        schema.fields.forEach(function (f) {
          haystack.push(scores[f.key] || '');
        });
        haystack.push(rec.classRank || '', rec.schoolRank || '', rec.otherRank || '');
        return haystack.join(' ').toLowerCase().indexOf(q) !== -1;
      });
    }

    function createCell(text, className) {
      var td = document.createElement('td');
      if (className) td.className = className;
      td.textContent = text;
      return td;
    }

    function renderTable() {
      if (!recordsBody) return;
      var filtered = getFilteredRecords();
      var totalCols = 5 + schema.fields.length + 7;

      if (recordCount) {
        if (filtered.length !== allRecords.length) {
          recordCount.textContent = '顯示 ' + filtered.length + ' / 共 ' + allRecords.length + ' 筆';
        } else {
          recordCount.textContent = '共 ' + allRecords.length + ' 筆';
        }
      }

      while (recordsBody.firstChild) {
        recordsBody.removeChild(recordsBody.firstChild);
      }

      if (filtered.length === 0) {
        var emptyTr = document.createElement('tr');
        emptyTr.className = 'empty-row';
        var emptyTd = document.createElement('td');
        emptyTd.colSpan = totalCols;
        emptyTd.textContent = allRecords.length === 0
          ? '尚無成績紀錄，請於上方表單輸入後送出。'
          : '找不到符合篩選條件的成績紀錄。';
        emptyTr.appendChild(emptyTd);
        recordsBody.appendChild(emptyTr);
        return;
      }

      var frag = document.createDocumentFragment();
      filtered.forEach(function (rec, idx) {
        var tr = document.createElement('tr');
        tr.dataset.recordId = rec.id;

        tr.appendChild(createCell(String(idx + 1), 'col-seq num-cell'));
        tr.appendChild(createCell(rec.examPeriod || '—', 'col-period'));
        tr.appendChild(createCell(rec.school || '', 'col-school'));
        tr.appendChild(createCell(rec.grade || '', 'col-grade'));
        tr.appendChild(createCell(rec.studentName || '', 'col-name'));

        var scores = rec.scores || {};
        schema.fields.forEach(function (f) {
          var val = scores[f.key] || '';
          var isNum = schemas.isNumericScore(val);
          tr.appendChild(createCell(val !== '' ? val : '—', isNum ? 'col-score num-cell' : 'col-score text-score'));
        });

        var stats = schemas.calcStats(rec, schema.fields);
        tr.appendChild(createCell(stats.totalText, 'col-total num-cell'));
        tr.appendChild(createCell(stats.averageText, 'col-avg num-cell'));
        tr.appendChild(createCell(rec.classRank ? rec.classRank : '—', 'col-rank num-cell'));
        tr.appendChild(createCell(rec.schoolRank ? rec.schoolRank : '—', 'col-rank num-cell'));
        var otherRankVal = rec.otherRank || '';
        var otherRankIsNum = schemas.isNumericScore(otherRankVal);
        tr.appendChild(createCell(otherRankVal !== '' ? otherRankVal : '—', otherRankIsNum ? 'col-rank num-cell' : 'col-rank text-score'));
        tr.appendChild(createCell(formatDisplayTime(rec.createdAt), 'col-time'));

        var actionTd = document.createElement('td');
        actionTd.className = 'actions-cell';

        var editBtn = document.createElement('button');
        editBtn.type = 'button';
        editBtn.className = 'btn btn-outline btn-xs';
        editBtn.textContent = '編輯';
        editBtn.addEventListener('click', function () {
          enterEditMode(rec);
        });

        var delBtn = document.createElement('button');
        delBtn.type = 'button';
        delBtn.className = 'btn btn-danger btn-xs';
        delBtn.textContent = '刪除';
        delBtn.addEventListener('click', function () {
          openPasswordModal({
            title: '確認刪除單筆紀錄',
            description: '即將刪除「' + (rec.studentName || '此筆') + '」的成績紀錄，此動作無法復原。',
            confirmLabel: '確認刪除',
            onConfirm: function (enteredPassword) {
              var res = store.remove(pageKey, rec.id, enteredPassword);
              allRecords = res.records;
              if (editingIdEl && editingIdEl.value === rec.id) {
                exitEditMode(true);
              }
              updateExamPeriodOptions();
              renderTable();
              showMessage('已刪除「' + (rec.studentName || '') + '」的成績紀錄。', 'success');
              handleCloudResult(res.cloudPromise);
            }
          });
        });

        actionTd.appendChild(editBtn);
        actionTd.appendChild(delBtn);
        tr.appendChild(actionTd);

        frag.appendChild(tr);
      });

      recordsBody.appendChild(frag);
    }

    function handleCloudResult(promise) {
      if (!store.isCloudEnabled() || !promise) return;
      setSyncBadge('雲端同步中…', 'sync-pending');
      promise.then(function (res) {
        if (res && res.ok) {
          if (Array.isArray(res.records)) {
            allRecords = res.records;
            updateExamPeriodOptions();
            renderTable();
          }
          setSyncBadge('雲端已同步', 'sync-cloud');
        } else {
          setSyncBadge('雲端異常（已存本機）', 'sync-error');
        }
      });
    }

    /* ---- Form Submission ---- */
    function handleSubmit(e) {
      if (e && typeof e.preventDefault === 'function') e.preventDefault();
      var payload = readFormPayload();

      if (!payload.school) {
        showMessage('請輸入「01.就讀學校」。', 'error');
        if (schoolEl) schoolEl.focus();
        return;
      }
      if (!payload.grade) {
        showMessage('請輸入「02.就讀年級」。', 'error');
        if (gradeEl) gradeEl.focus();
        return;
      }
      if (!payload.studentName) {
        showMessage('請輸入「03.學生姓名」。', 'error');
        if (studentNameEl) studentNameEl.focus();
        return;
      }

      var editingId = editingIdEl ? editingIdEl.value.trim() : '';
      var res;
      if (editingId) {
        res = store.update(pageKey, editingId, payload);
        if (!res.ok) {
          showMessage(res.message || '修改失敗', 'error');
          return;
        }
        allRecords = res.records;
        exitEditMode(true);
        showMessage('已更新「' + payload.studentName + '」的成績紀錄。', 'success');
      } else {
        res = store.add(pageKey, payload);
        allRecords = res.records;
        clearFormFields(true);
        showMessage('已登記「' + payload.studentName + '」的成績（本頁共 ' + allRecords.length + ' 筆）。', 'success');
      }

      updateExamPeriodOptions();
      renderTable();
      if (schoolEl) schoolEl.focus();
      handleCloudResult(res.cloudPromise);
    }

    if (form) {
      form.addEventListener('submit', handleSubmit);

      // Keyboard Enter fast-tabbing + Ctrl+Enter immediate submit
      form.addEventListener('keydown', function (e) {
        if (e.isComposing || e.keyCode === 229) return;
        if (e.key !== 'Enter') return;

        var target = e.target;
        if (!target || target.tagName !== 'INPUT') return;
        if (target.type === 'submit' || target.type === 'button') return;

        if (e.ctrlKey || e.metaKey) {
          e.preventDefault();
          handleSubmit(e);
          return;
        }

        e.preventDefault();
        var inputs = getOrderedInputs();
        var idx = inputs.indexOf(target);
        if (idx >= 0 && idx < inputs.length - 1) {
          var nextEl = inputs[idx + 1];
          nextEl.focus();
          if (typeof nextEl.select === 'function') nextEl.select();
        } else {
          handleSubmit(e);
        }
      });
    }

    if (btnCancelEdit) {
      btnCancelEdit.addEventListener('click', function () {
        exitEditMode(true);
        showMessage('已取消編輯。', 'info');
        if (schoolEl) schoolEl.focus();
      });
    }

    if (btnResetForm) {
      btnResetForm.addEventListener('click', function () {
        exitEditMode(false);
        showMessage('已清空表單欄位。', 'info');
        if (schoolEl) schoolEl.focus();
      });
    }

    if (filterExamPeriod) {
      filterExamPeriod.addEventListener('change', renderTable);
    }
    if (searchInput) {
      searchInput.addEventListener('input', renderTable);
    }

    if (btnExportXlsx) {
      btnExportXlsx.addEventListener('click', function () {
        if (!exporter) {
          showMessage('匯出模組未載入。', 'error');
          return;
        }
        var selectedPeriod = filterExamPeriod ? filterExamPeriod.value : '';
        var hasFilter = Boolean(selectedPeriod || (searchInput && searchInput.value.trim()));
        var targetRecords = hasFilter ? getFilteredRecords() : allRecords;
        exporter.downloadPage(pageKey, targetRecords, { examPeriod: selectedPeriod });
        showMessage('已下載 Excel (.xlsx)，共 ' + targetRecords.length + ' 筆資料。', 'success');
      });
    }

    /* ---- Shared Password Confirmation Modal (strictly DOM API + textContent) ---- */
    var pwdModal = null;
    var pwdModalTitle = null;
    var pwdModalDesc = null;
    var pwdModalInput = null;
    var pwdModalError = null;
    var pwdModalConfirmBtn = null;
    var pendingModalConfirm = null;
    var lastFocusedBeforeModal = null;

    function getExpectedPassword() {
      var cfg = global.GRADE_CONFIG;
      if (cfg && cfg.clearAllPassword !== undefined && cfg.clearAllPassword !== null && String(cfg.clearAllPassword) !== '') {
        return String(cfg.clearAllPassword);
      }
      return '0910182016';
    }

    function closePasswordModal() {
      if (!pwdModal) return;
      pwdModal.classList.add('hidden');
      if (pwdModalInput) pwdModalInput.value = '';
      if (pwdModalError) {
        pwdModalError.textContent = '';
        pwdModalError.classList.add('hidden');
      }
      pendingModalConfirm = null;
      if (lastFocusedBeforeModal && typeof lastFocusedBeforeModal.focus === 'function') {
        lastFocusedBeforeModal.focus();
      }
      lastFocusedBeforeModal = null;
    }

    function submitPasswordModal() {
      if (!pwdModalInput) return;
      var entered = pwdModalInput.value.trim();
      var expected = getExpectedPassword();
      if (entered !== expected) {
        if (pwdModalError) {
          pwdModalError.textContent = '密碼錯誤，請重新輸入。';
          pwdModalError.classList.remove('hidden');
        }
        pwdModalInput.value = '';
        pwdModalInput.focus();
        return;
      }

      var onConfirm = pendingModalConfirm;
      closePasswordModal();
      if (typeof onConfirm === 'function') {
        onConfirm(entered);
      }
    }

    function ensurePasswordModal() {
      if (pwdModal) return;

      var backdrop = document.createElement('div');
      backdrop.className = 'modal-backdrop hidden';
      backdrop.setAttribute('role', 'dialog');
      backdrop.setAttribute('aria-modal', 'true');
      backdrop.setAttribute('aria-labelledby', 'pwdModalTitle');

      var dialog = document.createElement('div');
      dialog.className = 'modal-dialog';

      var title = document.createElement('h3');
      title.id = 'pwdModalTitle';
      title.className = 'modal-title';
      title.textContent = '密碼確認';

      var desc = document.createElement('p');
      desc.className = 'modal-desc';

      var fieldWrap = document.createElement('div');
      fieldWrap.className = 'form-group modal-field';

      var label = document.createElement('label');
      label.setAttribute('for', 'actionPasswordInput');
      label.textContent = '請輸入管理密碼以繼續';

      var input = document.createElement('input');
      input.type = 'password';
      input.id = 'actionPasswordInput';
      input.autocomplete = 'off';
      input.placeholder = '請輸入管理密碼';

      var err = document.createElement('div');
      err.className = 'modal-error hidden';
      err.setAttribute('role', 'alert');

      fieldWrap.appendChild(label);
      fieldWrap.appendChild(input);
      fieldWrap.appendChild(err);

      var actions = document.createElement('div');
      actions.className = 'modal-actions';

      var cancelBtn = document.createElement('button');
      cancelBtn.type = 'button';
      cancelBtn.className = 'btn btn-outline';
      cancelBtn.textContent = '取消';

      var confirmBtn = document.createElement('button');
      confirmBtn.type = 'button';
      confirmBtn.className = 'btn btn-danger-solid';
      confirmBtn.textContent = '確認';

      actions.appendChild(cancelBtn);
      actions.appendChild(confirmBtn);

      dialog.appendChild(title);
      dialog.appendChild(desc);
      dialog.appendChild(fieldWrap);
      dialog.appendChild(actions);
      backdrop.appendChild(dialog);
      document.body.appendChild(backdrop);

      cancelBtn.addEventListener('click', closePasswordModal);
      confirmBtn.addEventListener('click', submitPasswordModal);

      backdrop.addEventListener('click', function (ev) {
        if (ev.target === backdrop) closePasswordModal();
      });

      document.addEventListener('keydown', function (ev) {
        if (ev.key === 'Escape' && pwdModal && !pwdModal.classList.contains('hidden')) {
          ev.preventDefault();
          closePasswordModal();
        }
      });

      input.addEventListener('keydown', function (ev) {
        if (ev.isComposing || ev.keyCode === 229) return;
        if (ev.key === 'Enter') {
          ev.preventDefault();
          submitPasswordModal();
        }
      });

      pwdModal = backdrop;
      pwdModalTitle = title;
      pwdModalDesc = desc;
      pwdModalInput = input;
      pwdModalError = err;
      pwdModalConfirmBtn = confirmBtn;
    }

    function openPasswordModal(opts) {
      ensurePasswordModal();
      lastFocusedBeforeModal = document.activeElement;
      pendingModalConfirm = opts && opts.onConfirm;
      if (pwdModalTitle) pwdModalTitle.textContent = (opts && opts.title) || '密碼確認';
      if (pwdModalDesc) pwdModalDesc.textContent = (opts && opts.description) || '';
      if (pwdModalConfirmBtn) pwdModalConfirmBtn.textContent = (opts && opts.confirmLabel) || '確認';
      if (pwdModalError) {
        pwdModalError.textContent = '';
        pwdModalError.classList.add('hidden');
      }
      if (pwdModalInput) pwdModalInput.value = '';
      pwdModal.classList.remove('hidden');
      if (pwdModalInput) pwdModalInput.focus();
    }

    if (btnClearAll) {
      btnClearAll.addEventListener('click', function () {
        if (allRecords.length === 0) {
          showMessage('目前沒有可清除的資料。', 'info');
          return;
        }
        openPasswordModal({
          title: '確認清除本頁全部紀錄',
          description: '即將清除「' + schema.title + '」全部 ' + allRecords.length + ' 筆成績紀錄，此動作無法復原，建議先下載 Excel 備份。',
          confirmLabel: '確認清除全部',
          onConfirm: function (enteredPassword) {
            var res = store.clear(pageKey, enteredPassword);
            allRecords = res.records;
            exitEditMode(true);
            updateExamPeriodOptions();
            renderTable();
            showMessage('已清除本頁全部成績紀錄。', 'success');
            handleCloudResult(res.cloudPromise);
          }
        });
      });
    }

    /* ---- Initial render & Cloud Sync ---- */
    updateExamPeriodOptions();
    renderTable();

    if (store.isCloudEnabled()) {
      setSyncBadge('雲端同步中…', 'sync-pending');
      var pullCloud = function () {
        if (editingIdEl && editingIdEl.value.trim()) return;
        store.syncFromCloud(pageKey).then(function (res) {
          if (res && res.ok) {
            allRecords = res.records;
            updateExamPeriodOptions();
            renderTable();
            setSyncBadge('雲端已同步', 'sync-cloud');
          } else {
            setSyncBadge('雲端連線異常（本機快取）', 'sync-error');
          }
        });
      };
      pullCloud();
      var pollMs = (global.GRADE_CONFIG && Number(global.GRADE_CONFIG.pollIntervalMs)) || 8000;
      if (pollMs >= 3000) {
        global.setInterval(pullCloud, pollMs);
      }
    } else {
      setSyncBadge('本機模式', 'sync-local');
    }

    // Cross-tab localStorage sync
    global.addEventListener('storage', function (ev) {
      if (!ev || ev.key === store.STORAGE_PREFIX + pageKey) {
        allRecords = store.getAll(pageKey);
        updateExamPeriodOptions();
        renderTable();
      }
    });
  }

  var api = { init: init };
  global.GradePage = api;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
})(typeof window !== 'undefined' ? window : globalThis);
