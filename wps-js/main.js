(function () {
  'use strict';

  var TASKPANE_KEY = 'enhanced_search_taskpane_id';

  function getBaseUrl() {
    var href = window.location.href;
    return href.slice(0, href.lastIndexOf('/') + 1);
  }

  function getWpsApp() {
    return window.wps || window.Application || null;
  }

  function preferredWidth(api) {
    // The Linux ribbon runs in a hidden 1 x 1 page. WPS reports application
    // width in points but takes the task pane width in device pixels.
    try {
      var word = typeof api.WpsApplication === 'function' ? api.WpsApplication() : api;
      var dpi = Number(word.PointsToPixels(72));
      var windowDip = Number(word.Width) * 96 / 72;
      if (dpi >= 96 && dpi <= 384 && isFinite(windowDip) && windowDip >= 300) {
        var desired = Math.max(460, Math.min(540, windowDip * 0.30));
        // Leave space for the document even when the WPS window is not maximized.
        var fit = Math.max(300, Math.min(desired, windowDip * 0.42));
        return Math.round(fit * dpi / 96);
      }
    } catch (e) { /* Older hosts can lack the point conversion API. */ }
    try {
      var sw = (window.screen && window.screen.availWidth) || 1440;
      return Math.max(460, Math.min(540, Math.round(sw * 0.30)));
    } catch (e) { return 490; }
  }

  // Only the pane created for this ribbon should receive its commands. Multiple
  // WPS instances can share a browser storage area, even for local file URLs.
  var currentPane = null;
  var lastSent = 0;

  function dispatchAction(app, key, action) {
    lastSent = Math.max(Date.now(), lastSent + 1);
    var payload = JSON.stringify({ action: action, ts: lastSent });
    // Write the fallback before notifying the task pane via the storage event.
    try { app.PluginStorage.setItem(key, payload); } catch (e) { }
    try { localStorage.setItem(key, payload); } catch (e) { }
  }

  function showPane(action, toggle) {
    var app = getWpsApp();
    if (!app) return;
    if (!currentPane) {
      try {
        var saved = app.PluginStorage.getItem(TASKPANE_KEY);
        if (saved) {
          // Older ribbons stored just the task pane ID.
          try { currentPane = JSON.parse(saved); } catch (e) { }
          if (!currentPane || currentPane.id == null || !/^es_pending_action_[a-z0-9]+$/.test(currentPane.key)) {
            currentPane = { id: saved, key: 'es_pending_action' };
          }
        }
      } catch (e) { }
    }
    var tp = null;
    if (currentPane) {
      try { tp = app.GetTaskPane(currentPane.id); } catch (e) { }
    }
    if (tp && toggle && tp.Visible) {
      tp.Visible = false;
      return;
    }
    var width;
    if (!tp) {
      var key = 'es_pending_action_' + Date.now().toString(36) + Math.random().toString(36).slice(2);
      tp = app.CreateTaskPane(getBaseUrl() + 'taskpane.html#' + key, '增强搜索');
      if (!tp) return;
      currentPane = { id: tp.ID, key: key };
      try { app.PluginStorage.setItem(TASKPANE_KEY, JSON.stringify(currentPane)); } catch (e) { }
      width = preferredWidth(app);
      try { tp.Width = width; } catch (e) { }
    }
    dispatchAction(app, currentPane.key, action);
    tp.Visible = true;
    // Some hosts honor the initial width only after the pane is visible.
    if (width) { try { tp.Width = width; } catch (e) { } }
  }

  window.OnAddinLoad = function (ribbonUI) {
    window._esRibbonUI = ribbonUI;
    return true;
  };

  window.OnToggleSearchPane = function () {
    showPane('focusSearch', true);
  };

  window.OnOpenBatchClean = function () {
    showPane('openBatch', false);
  };

  window.OnClearHighlights = function () {
    showPane('clearHighlights', false);
  };

  window.OnOpenRegexRef = function () {
    showPane('openRegexRef', false);
  };
})();
