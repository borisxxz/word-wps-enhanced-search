(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.EnhancedSearchBridge = factory();
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  // WPS and the offline preview keep separate sets of settings in localStorage.
  // Compare each edited list with the one originally loaded by this pane.
  function updateLocalStorage(prefix, params) {
    function read(key) {
      var raw = localStorage.getItem(prefix + key);
      return raw === null ? null : JSON.parse(raw);
    }

    var items = params.items || {};
    var writes = {};
    ['savedPatterns', 'batchProfiles'].forEach(function (key) {
      if (Array.isArray(items[key])) writes[key] = items[key];
    });
    var lists = Object.keys(writes);
    for (var i = 0; i < lists.length; i++) {
      var key = lists[i];
      var latest = read(key);
      if (params.expected && JSON.stringify(latest) !== params.expected[key]) {
        return { ok: false, conflict: key, value: latest };
      }
    }
    if (items.uiPrefs) {
      var prefs = read('uiPrefs') || {};
      if (typeof prefs !== 'object' || Array.isArray(prefs)) throw new Error('Invalid preferences');
      Object.keys(items.uiPrefs).forEach(function (name) { prefs[name] = items.uiPrefs[name]; });
      writes.uiPrefs = prefs;
    }
    if (items.searchHistory && items.searchHistory.length) {
      var query = items.searchHistory[0];
      var old = read('searchHistory') || [];
      if (!Array.isArray(old)) throw new Error('Invalid history');
      writes.searchHistory = [query].concat(old.filter(function (q) { return q !== query; })).slice(0, 20);
    }
    Object.keys(writes).forEach(function (name) {
      localStorage.setItem(prefix + name, JSON.stringify(writes[name]));
    });
    return { ok: true };
  }

  function createBridge() {
    var pending = Object.create(null);
    var nextId = 1;
    var eventListeners = Object.create(null);

    function emit(event, payload) {
      var list = eventListeners[event] || [];
      for (var i = 0; i < list.length; i++) {
        try { list[i](payload); } catch (e) { /* noop */ }
      }
    }

    function detectHostType() {
      if (typeof window !== 'undefined' && window.chrome && window.chrome.webview) {
        return 'win-com';
      }
      if (typeof window !== 'undefined' && window.WpsSearchHost) {
        return 'wps-js';
      }
      return 'mock';
    }

    var hostType = detectHostType();

    if (hostType === 'win-com') {
      window.chrome.webview.addEventListener('message', function (ev) {
        var msg = ev.data;
        if (typeof msg === 'string') {
          try { msg = JSON.parse(msg); } catch (e) { return; }
        }
        if (!msg) return;
        if (msg.event) {
          emit(msg.event, msg.payload);
          return;
        }
        if (msg.id && pending[msg.id]) {
          var cb = pending[msg.id];
          delete pending[msg.id];
          if (msg.error) cb.reject(new Error(msg.error));
          else cb.resolve(msg.result);
        }
      });
    }

    // Mock document store for offline preview / browser testing
    var mockDoc = [
      {
        id: 'body:1', storyType: 'body', locationLabel: '正文 P1', page: 1, styleName: '标题 1',
        text: '第一条 合同金额与付款条款（示例文档）',
        runs: [{ start: 0, end: 18, bold: true, italic: false, underline: false, color: '#1D4ED8', highlight: 'none', fontName: '微软雅黑', fontSize: 16 }]
      },
      {
        id: 'body:2', storyType: 'body', locationLabel: '正文 P2', page: 1, styleName: '正文',
        text: '甲方应于2026年12月28日前向乙方支付项目款项 ¥120,000.00，联系人电话 13800138000，邮箱 legal@example.com。',
        runs: [
          { start: 0, end: 22, bold: false, italic: false, underline: false, color: '#000000', highlight: 'none', fontName: '宋体', fontSize: 11 },
          { start: 22, end: 33, bold: true, italic: false, underline: false, color: '#DC2626', highlight: 'none', fontName: '宋体', fontSize: 11 },
          { start: 33, end: 73, bold: false, italic: false, underline: false, color: '#000000', highlight: 'none', fontName: '宋体', fontSize: 11 }
        ]
      },
      {
        id: 'table:1:1:1', storyType: 'table', locationLabel: '表1 R1C1', page: 1, styleName: '正文',
        text: '若一方違約，應當承擔相應的違約賠償責任（詳見附件）。',
        runs: [{ start: 0, end: 26, bold: false, italic: false, underline: false, color: '#000000', highlight: 'none', fontName: '宋体', fontSize: 10.5 }]
      }
    ];

    var mockHighlightCount = 0;
    function invokeMock(method, params) {
      return new Promise(function (resolve) {
        if (method === 'doc.extractSegments') {
          resolve({ segments: JSON.parse(JSON.stringify(mockDoc)) });
        } else if (method === 'doc.selectMatch') {
          resolve({ ok: true });
        } else if (method === 'doc.highlightMatches') {
          mockHighlightCount = params && params.matches ? params.matches.length : 0;
          resolve({ count: mockHighlightCount });
        } else if (method === 'doc.clearTempHighlights') {
          resolve({ count: mockHighlightCount, remainingHighlights: 0 });
          mockHighlightCount = 0;
        } else if (method === 'doc.replaceMatches') {
          var reps = (params && params.replacements) || [];
          if (reps.length) mockHighlightCount = 0;
          for (var i = 0; i < reps.length; i++) {
            var r = reps[i];
            for (var j = 0; j < mockDoc.length; j++) {
              if (mockDoc[j].id === r.segmentId) {
                mockDoc[j].text = mockDoc[j].text.slice(0, r.start) + r.newText + mockDoc[j].text.slice(r.end);
              }
            }
          }
          resolve({ count: reps.length });
        } else if (method === 'doc.annotateMatches') {
          var count = params && params.matches ? params.matches.length : 0;
          if (count && params.action && params.action.type === 'highlight') mockHighlightCount = 0;
          resolve({ count: count, skipped: 0, remainingHighlights: mockHighlightCount });
        } else if (method === 'storage.setBatch') {
          resolve(updateLocalStorage('es_', params));
        } else if (method === 'storage.get') {
          try {
            var v = localStorage.getItem('es_' + params.key);
            resolve({ value: v ? JSON.parse(v) : null });
          } catch (e) { resolve({ value: null }); }
        } else if (method === 'storage.set') {
          try {
            localStorage.setItem('es_' + params.key, JSON.stringify(params.value));
          } catch (e) { /* noop */ }
          resolve({ ok: true });
        } else if (method === 'export.saveText') {
          resolve({ ok: true, mode: 'browser' });
        } else {
          resolve({ ok: true });
        }
      });
    }

    function call(method, params) {
      if (hostType === 'win-com') {
        return new Promise(function (resolve, reject) {
          var id = 'req_' + (nextId++);
          pending[id] = { resolve: resolve, reject: reject };
          window.chrome.webview.postMessage(JSON.stringify({ id: id, method: method, params: params || {} }));
        });
      }
      if (hostType === 'wps-js') {
        return Promise.resolve().then(function () {
          return window.WpsSearchHost.invoke(method, params || {});
        });
      }
      return invokeMock(method, params || {});
    }

    return {
      hostType: hostType,
      call: call,
      on: function (event, fn) {
        if (!eventListeners[event]) eventListeners[event] = [];
        eventListeners[event].push(fn);
      }
    };
  }

  return { createBridge: createBridge, updateLocalStorage: updateLocalStorage };
});
