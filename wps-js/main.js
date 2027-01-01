(function () {
  'use strict';

  var TASKPANE_KEY = 'enhanced_search_taskpane_id';

  function getBaseUrl() {
    var href = window.location.href;
    return href.slice(0, href.lastIndexOf('/') + 1);
  }

  function getWpsApp() {
    if (typeof window.wps !== 'undefined') return window.wps;
    if (typeof window.Application !== 'undefined') return window.Application;
    return null;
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

  function dispatchAction(actionName) {
    var payload = JSON.stringify({ action: actionName, ts: Date.now() });
    try { localStorage.setItem('es_pending_action', payload); } catch (e) { }
    try {
      var app = getWpsApp();
      if (app && app.PluginStorage) app.PluginStorage.setItem('es_pending_action', payload);
    } catch (e) { }
  }

  function ensureTaskPane(toggle) {
    var app = getWpsApp();
    if (!app) return null;
    var tsId = null;
    try { tsId = app.PluginStorage.getItem(TASKPANE_KEY); } catch (e) { }
    var tp = null;
    if (tsId) {
      try { tp = app.GetTaskPane(tsId); } catch (e) { tp = null; }
    }
    if (!tp) {
      tp = app.CreateTaskPane(getBaseUrl() + 'taskpane.html', '增强搜索');
      var w = preferredWidth(app);
      try { tp.Width = w; } catch (e) { }
      try { app.PluginStorage.setItem(TASKPANE_KEY, tp.ID); } catch (e) { }
      tp.Visible = true;
      // Set width again after Visible=true so WPS honors initial comfortable width
      try { tp.Width = w; } catch (e) { }
    } else {
      tp.Visible = toggle ? !tp.Visible : true;
    }
    return tp;
  }

  window.OnAddinLoad = function (ribbonUI) {
    window._esRibbonUI = ribbonUI;
    return true;
  };

  window.OnToggleSearchPane = function () {
    var tp = ensureTaskPane(true);
    if (tp && tp.Visible) dispatchAction('focusSearch');
  };

  window.OnOpenBatchClean = function () {
    dispatchAction('openBatch');
    ensureTaskPane(false);
  };

  window.OnClearHighlights = function () {
    dispatchAction('clearHighlights');
    ensureTaskPane(false);
  };

  window.OnOpenRegexRef = function () {
    dispatchAction('openRegexRef');
    ensureTaskPane(false);
  };
})();
