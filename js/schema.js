/**
 * 學生成績登記系統 — 全站資料結構唯一真實來源 (Single Source of Truth)
 * 定義 3 大部門與 7 個子頁面之欄位順序、標籤、檔名、工作表名與統計工具。
 */
(function (global) {
  'use strict';

  var ELEMENTARY_FIELDS = [
    { key: 'chinese', label: '國語成績', shortLabel: '國語' },
    { key: 'english', label: '英文成績', shortLabel: '英文' },
    { key: 'math', label: '數學成績', shortLabel: '數學' },
    { key: 'science', label: '自然成績', shortLabel: '自然' },
    { key: 'social', label: '社會成績', shortLabel: '社會' },
    { key: 'other', label: '其他成績', shortLabel: '其他' }
  ];

  var JUNIOR_FIELDS = [
    { key: 'chinese', label: '國文成績', shortLabel: '國文' },
    { key: 'english', label: '英文成績', shortLabel: '英文' },
    { key: 'math', label: '數學成績', shortLabel: '數學' },
    { key: 'biology', label: '生物成績', shortLabel: '生物' },
    { key: 'physChem', label: '理化成績', shortLabel: '理化' },
    { key: 'earthSci', label: '地科成績', shortLabel: '地科' },
    { key: 'history', label: '歷史成績', shortLabel: '歷史' },
    { key: 'geography', label: '地理成績', shortLabel: '地理' },
    { key: 'civics', label: '公民成績', shortLabel: '公民' },
    { key: 'other', label: '其他成績', shortLabel: '其他' }
  ];

  var SENIOR_MONTHLY_FIELDS = [
    { key: 'chinese', label: '國文成績', shortLabel: '國文' },
    { key: 'english', label: '英文成績', shortLabel: '英文' },
    { key: 'math', label: '數學成績', shortLabel: '數學' },
    { key: 'biology', label: '生物成績', shortLabel: '生物' },
    { key: 'physics', label: '物理成績', shortLabel: '物理' },
    { key: 'chemistry', label: '化學成績', shortLabel: '化學' },
    { key: 'earthSci', label: '地科成績', shortLabel: '地科' },
    { key: 'history', label: '歷史成績', shortLabel: '歷史' },
    { key: 'geography', label: '地理成績', shortLabel: '地理' },
    { key: 'civics', label: '公民成績', shortLabel: '公民' }
  ];

  var SENIOR_MOCK_FIELDS = [
    { key: 'chinese', label: '國文成績', shortLabel: '國文' },
    { key: 'english', label: '英文成績', shortLabel: '英文' },
    { key: 'math', label: '數學成績', shortLabel: '數學' },
    { key: 'science', label: '自然成績', shortLabel: '自然' },
    { key: 'social', label: '社會成績', shortLabel: '社會' },
    { key: 'other', label: '其他成績', shortLabel: '其他' }
  ];

  var ELEMENTARY_GRADES = [
    '國小一年級', '國小二年級', '國小三年級',
    '國小四年級', '國小五年級', '國小六年級'
  ];
  var JUNIOR_GRADES = ['國一', '國二', '國三'];
  var SENIOR_GRADES = ['高一', '高二', '高三'];

  var pages = {
    elem_huiwen: {
      key: 'elem_huiwen',
      deptKey: 'elementary',
      deptName: '國小部',
      subName: '惠文校',
      title: '國小部－惠文校成績登記',
      sheetName: '國小部-惠文校',
      fileName: '國小部_惠文校_成績紀錄',
      href: 'elementary-huiwen.html',
      gradeSuggestions: ELEMENTARY_GRADES,
      fields: ELEMENTARY_FIELDS
    },
    elem_xitun: {
      key: 'elem_xitun',
      deptKey: 'elementary',
      deptName: '國小部',
      subName: '西屯校',
      title: '國小部－西屯校成績登記',
      sheetName: '國小部-西屯校',
      fileName: '國小部_西屯校_成績紀錄',
      href: 'elementary-xitun.html',
      gradeSuggestions: ELEMENTARY_GRADES,
      fields: ELEMENTARY_FIELDS
    },
    junior_huiwen: {
      key: 'junior_huiwen',
      deptKey: 'junior',
      deptName: '國中部',
      subName: '惠文校',
      title: '國中部－惠文校成績登記',
      sheetName: '國中部-惠文校',
      fileName: '國中部_惠文校_成績紀錄',
      href: 'junior-huiwen.html',
      gradeSuggestions: JUNIOR_GRADES,
      fields: JUNIOR_FIELDS
    },
    junior_daye: {
      key: 'junior_daye',
      deptKey: 'junior',
      deptName: '國中部',
      subName: '大業校',
      title: '國中部－大業校成績登記',
      sheetName: '國中部-大業校',
      fileName: '國中部_大業校_成績紀錄',
      href: 'junior-daye.html',
      gradeSuggestions: JUNIOR_GRADES,
      fields: JUNIOR_FIELDS
    },
    junior_xitun: {
      key: 'junior_xitun',
      deptKey: 'junior',
      deptName: '國中部',
      subName: '西屯校',
      title: '國中部－西屯校成績登記',
      sheetName: '國中部-西屯校',
      fileName: '國中部_西屯校_成績紀錄',
      href: 'junior-xitun.html',
      gradeSuggestions: JUNIOR_GRADES,
      fields: JUNIOR_FIELDS
    },
    senior_monthly: {
      key: 'senior_monthly',
      deptKey: 'senior',
      deptName: '高中部',
      subName: '月考成績',
      title: '高中部－月考成績登記',
      sheetName: '高中部-月考',
      fileName: '高中部_月考成績紀錄',
      href: 'senior-monthly.html',
      gradeSuggestions: SENIOR_GRADES,
      fields: SENIOR_MONTHLY_FIELDS
    },
    senior_mock: {
      key: 'senior_mock',
      deptKey: 'senior',
      deptName: '高中部',
      subName: '模考成績',
      title: '高中部－模考成績登記',
      sheetName: '高中部-模考',
      fileName: '高中部_模考成績紀錄',
      href: 'senior-mock.html',
      gradeSuggestions: SENIOR_GRADES,
      fields: SENIOR_MOCK_FIELDS
    }
  };

  var departments = {
    elementary: {
      key: 'elementary',
      name: '國小部',
      href: 'elementary.html',
      fileName: '國小部_成績彙整',
      pages: ['elem_huiwen', 'elem_xitun']
    },
    junior: {
      key: 'junior',
      name: '國中部',
      href: 'junior.html',
      fileName: '國中部_成績彙整',
      pages: ['junior_huiwen', 'junior_daye', 'junior_xitun']
    },
    senior: {
      key: 'senior',
      name: '高中部',
      href: 'senior.html',
      fileName: '高中部_成績彙整',
      pages: ['senior_monthly', 'senior_mock']
    }
  };

  var pageOrder = [
    'elem_huiwen',
    'elem_xitun',
    'junior_huiwen',
    'junior_daye',
    'junior_xitun',
    'senior_monthly',
    'senior_mock'
  ];

  var NUMERIC_RE = /^-?\d+(\.\d+)?$/;

  function isNumericScore(val) {
    if (val === null || val === undefined) return false;
    var s = String(val).trim();
    if (!s) return false;
    return NUMERIC_RE.test(s);
  }

  function parseNumericScore(val) {
    if (!isNumericScore(val)) return null;
    var n = Number(String(val).trim());
    return isFinite(n) ? n : null;
  }

  function round2(n) {
    return Math.round(n * 100) / 100;
  }

  function calcStats(record, fields) {
    var scores = (record && record.scores) ? record.scores : {};
    var sum = 0;
    var count = 0;
    for (var i = 0; i < fields.length; i++) {
      var k = fields[i].key;
      var raw = scores.hasOwnProperty(k) ? scores[k] : (record ? record[k] : '');
      var num = parseNumericScore(raw);
      if (num !== null) {
        sum += num;
        count += 1;
      }
    }
    if (count === 0) {
      return { count: 0, total: null, average: null, totalText: '—', averageText: '—' };
    }
    var total = round2(sum);
    var average = round2(sum / count);
    return {
      count: count,
      total: total,
      average: average,
      totalText: String(total),
      averageText: average.toFixed(2).replace(/\.00$/, '').replace(/(\.\d)0$/, '$1')
    };
  }

  function getPage(pageKey) {
    return pages[pageKey] || null;
  }

  function getDepartment(deptKey) {
    return departments[deptKey] || null;
  }

  function getDeptPages(deptKey) {
    var dept = departments[deptKey];
    if (!dept) return [];
    return dept.pages.map(function (k) { return pages[k]; }).filter(Boolean);
  }

  function getAllPages() {
    return pageOrder.map(function (k) { return pages[k]; });
  }

  var api = {
    departments: departments,
    pages: pages,
    pageOrder: pageOrder,
    NUMERIC_RE: NUMERIC_RE,
    isNumericScore: isNumericScore,
    parseNumericScore: parseNumericScore,
    calcStats: calcStats,
    getPage: getPage,
    getDepartment: getDepartment,
    getDeptPages: getDeptPages,
    getAllPages: getAllPages
  };

  global.GRADE_SCHEMAS = api;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
})(typeof window !== 'undefined' ? window : globalThis);
