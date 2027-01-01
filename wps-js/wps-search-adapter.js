(function (root) {
  'use strict';

  var segmentMap = Object.create(null);
  var scanId = 0;
  var tempHighlights = [];
  var scannedDocKey = null;
  var explicitUndoDepth = 0;
  var batchDocKey = null;
  var batchUndo = null;
  var batchLabel = '';

  function getApp() {
    if (root.wps && typeof root.wps.WpsApplication === 'function') return root.wps.WpsApplication();
    if (root.Application) return root.Application;
    throw new Error('WPS Application JSAPI is unavailable.');
  }

  function getActiveDoc() {
    var app = getApp();
    var doc = null;
    try { doc = app.ActiveDocument; } catch (e) { doc = null; }
    if (!doc) throw new Error('请先打开一个文档 / No active document open.');
    return { app: app, doc: doc };
  }

  function documentIdentity(doc) {
    var id = doc.DocID;
    return id == null || String(id) === '' || String(id) === '0' ? doc : String(id);
  }

  function getDocKey(doc) {
    var full = '';
    try { full = String(doc.FullName || ''); } catch (e) { }
    if (!full) {
      try { full = String(doc.Name || ''); } catch (e) { }
    }
    var identity = doc;
    try { identity = documentIdentity(doc); } catch (e) { }
    // A document closed and reopened under the same name has different live ranges.
    return { name: full, identity: identity };
  }

  function sameDocKey(key, current) {
    return key.name === current.name && key.identity === current.identity;
  }

  function ensureSameDoc(doc) {
    if (scannedDocKey && !sameDocKey(scannedDocKey, getDocKey(doc))) {
      throw new Error('当前活动文档已切换，请重新执行搜索后再修改文档 / Active document changed; please re-run search first.');
    }
  }

  function openDocumentIds(app, active) {
    try {
      var docs = app.Documents, n = Number(docs.Count), ids = [];
      if (!isFinite(n) || n < 1 || n % 1) return null;
      for (var i = 1; i <= n; i++) {
        var id = documentIdentity(docs.Item(i));
        // A missing DocID forces a fallback to the document object. Those two
        // kinds of identity cannot rule out the same open document.
        if (typeof id !== typeof active.identity || ids.indexOf(id) >= 0) return null;
        ids.push(id);
      }
      if (Number(docs.Count) === n && ids.indexOf(active.identity) >= 0) return ids;
    } catch (e) { }
    return null;
  }

  function discardClosedHighlights(app, active) {
    // An unavailable range alone is not proof that its owner has closed.
    var open;
    tempHighlights = tempHighlights.filter(function (snap) {
      if (snap.docKey.identity === active.identity || typeof snap.docKey.identity !== typeof active.identity) return true;
      try { if (snap.range.Start != null) return true; } catch (e) { }
      if (open === undefined) open = openDocumentIds(app, active);
      return !open || open.indexOf(snap.docKey.identity) >= 0;
    });
  }

  function readHighlight(range, allowMixed) {
    try {
      var value = range.HighlightColorIndex;
      if (value != null && value !== '' && isFinite(Number(value)) && (allowMixed || Number(value) !== 9999999)) return Number(value);
    } catch (e) { }
    return null;
  }

  // Writing inside a locked content control can cancel *every* edit in the
  // current WPS undo record. Check both containing and intersecting controls.
  function hasControls(doc) {
    try {
      var controls = doc.ContentControls;
      return !!controls && Number(controls.Count) > 0;
    } catch (e) { return true; }
  }

  function isLocked(range) {
    try {
      var parent = range.ParentContentControl;
      var depth = 0;
      while (parent) {
        if (++depth > 64 || parent.LockContents) return true;
        parent = parent.ParentContentControl;
      }
      var controls = range.ContentControls;
      for (var i = controls.Count; i > 0; i--) {
        if (controls.Item(i).LockContents) return true;
      }
      return false;
    } catch (e) { return true; }
  }

  // A user can recolor part of a hit while it is highlighted. Split only
  // mixed ranges, and collect every writable span before touching this hit.
  function temporaryParts(range, applied, parts) {
    var start = range.Start, end = range.End;
    if (start == null || end == null || end < start) return false;
    if (end === start) return true;
    var color = readHighlight(range, true);
    if (color == null) return false;
    if (color === applied) parts.push(range);
    if (color !== 9999999) return true;
    var mid = Math.floor((start + end) / 2);
    if (!(mid > start && mid < end)) return false;
    function collect(a, b) {
      var sub = range.Duplicate;
      sub.SetRange(a, b);
      return sub.Start === a && sub.End === b && temporaryParts(sub, applied, parts);
    }
    return collect(start, mid) && collect(mid, end);
  }

  function clearHighlights(app, doc, docKey) {
    discardClosedHighlights(app, docKey);
    // Save As invalidates search results, but the original live ranges still belong
    // to this document. A different JSAPI wrapper must also confirm the new path.
    var owned = tempHighlights.filter(function (snap) {
      if (sameDocKey(snap.docKey, docKey)) return true;
      if (snap.docKey.identity !== docKey.identity) return false;
      return snap.owner === doc || sameDocKey(getDocKey(snap.owner), docKey);
    });
    if (!owned.length) return { count: 0, remainingHighlights: tempHighlights.length };
    ensureWritableDoc(app, doc);
    var checkLocks = hasControls(doc);
    var plans = [];
    withDocBatch(app, doc, '清除临时搜索高亮', function () {
      owned.forEach(function (snap) {
        var parts = [];
        try {
          if (!temporaryParts(snap.range, snap.applied, parts)) return;
          plans.push({ snap: snap, parts: parts });
          parts.forEach(function (part) {
            if (snap.applied !== snap.orig && !(checkLocks && isLocked(part))) part.HighlightColorIndex = snap.orig;
          });
        } catch (e) { }
      });
    });
    // EndCustomRecord can roll back neighboring writes. Verify all restored
    // portions together, counting one hit even if it was split into many spans.
    var confirmed = plans.filter(function (plan) {
      return plan.parts.every(function (part) { return readHighlight(part) === plan.snap.orig; });
    });
    var count = 0;
    confirmed.forEach(function (plan) {
      if (plan.parts.length) count++;
      plan.snap.range = null;
    });
    tempHighlights = tempHighlights.filter(function (snap) { return snap.range != null; });
    if (confirmed.length !== owned.length) {
      var error = new Error('高亮未完全恢复，请重试清除 / Some highlights remain. Retry Clear.');
      error.name = 'HighlightRestoreError';
      throw error;
    }
    return { count: count, remainingHighlights: tempHighlights.length };
  }

  function permanentHighlights(app, doc, matches, color) {
    var index = nameToHlIndex(color);
    var targets = [];
    var checkLocks = hasControls(doc);
    matches.forEach(function (m) {
      var sub = resolveSubRange(m.segmentId, m.start, m.length, m.matchText || m.oldText);
      if (sub && !(checkLocks && isLocked(sub))) targets.push(sub);
    });

    // A stale request must not clear anything. Finish the restore separately:
    // a rejected annotation can roll back its whole undo group in WPS.
    var hadTemp = tempHighlights.length > 0;
    if (targets.length) {
      ensureSameDoc(app.ActiveDocument);
      if (hadTemp) clearHighlights(app, doc, scannedDocKey);
      ensureSameDoc(app.ActiveDocument);
      withDocBatch(app, doc, '增强搜索批量标注', function () {
        targets.forEach(function (target) {
          try { target.HighlightColorIndex = index; } catch (e) { }
        });
      });
    }
    var count = targets.filter(function (target) { return readHighlight(target) === index; }).length;
    var result = { count: count, skipped: matches.length - count };
    if (hadTemp) result.remainingHighlights = tempHighlights.length;
    return result;
  }

  function checkWritable(app, doc) {
    try {
      if (app.ActiveProtectedViewWindow) {
        return { ok: false, reason: '当前文档处于受保护视图（只读），请先启用编辑 / Document is in Protected View.' };
      }
    } catch (e) { }
    try {
      if (doc.Final) {
        return { ok: false, reason: '当前文档已标记为最终状态（只读），请先取消保护 / Document is marked as Final.' };
      }
    } catch (e) { }
    try {
      var pt = Number(doc.ProtectionType);
      // wdNoProtection = -1, wdAllowOnlyReading = 3, etc.
      if (!isNaN(pt) && pt !== -1) {
        return { ok: false, reason: '当前文档已启用编辑保护，无法写入修改 / Document is protected against editing.' };
      }
    } catch (e) { }
    try {
      if (doc.ReadOnly) {
        return { ok: false, reason: '当前文档为只读状态，请另存为可写副本后再操作 / Document is Read-Only.' };
      }
    } catch (e) { }
    return { ok: true };
  }

  function ensureWritableDoc(app, doc) {
    var res = checkWritable(app, doc);
    if (!res.ok) throw new Error(res.reason);
  }

  function withDocBatch(app, doc, undoLabel, fn, joinBatch) {
    var prevUpdating = true;
    var changedUpdating = false;
    var prevTrack = false;
    var changedTrack = false;
    var startedUndo = false;
    var undoRec = null;
    var grouped = joinBatch && explicitUndoDepth > 0;

    try {
      try {
        prevUpdating = !!app.ScreenUpdating;
        if (prevUpdating) {
          app.ScreenUpdating = false;
          changedUpdating = true;
        }
      } catch (e) { }

      try {
        prevTrack = !!doc.TrackRevisions;
        if (prevTrack) {
          doc.TrackRevisions = false;
          changedTrack = true;
        }
      } catch (e) { }

      if (undoLabel && !batchUndo) {
        try {
          undoRec = app.UndoRecord;
          if (undoRec && typeof undoRec.StartCustomRecord === 'function') {
            undoRec.StartCustomRecord(grouped ? batchLabel : undoLabel);
            if (grouped) batchUndo = undoRec;
            else startedUndo = true;
          }
        } catch (e) { startedUndo = false; }
      }

      return fn();
    } finally {
      if (startedUndo) { try { undoRec.EndCustomRecord(); } catch (e) { } }
      if (changedTrack) {
        try { doc.TrackRevisions = prevTrack; } catch (e) { }
      }
      if (changedUpdating) {
        try { app.ScreenUpdating = prevUpdating; } catch (e) { }
        // Linux WPS can leave the old color on screen after Esc. A read-only
        // layout query flushes it without moving, reversing or focusing the selection.
        if (!batchUndo) {
          try {
            var view = app.ActiveWindow;
            if (view && typeof view.GetPoint === 'function') view.GetPoint(app.Selection.Range);
          } catch (e) { /* Some hosts have no visible text selection. */ }
        }
      }
    }
  }

  function cleanText(raw) {
    return String(raw || '').replace(/[\r\n\x07]+$/, '');
  }

  function safePage(rng) {
    try { return Number(rng.Information(1)) || 1; } catch (e) { return 1; }
  }

  function safeStyle(rng) {
    try { return String(rng.Style.NameLocal || ''); } catch (e) { return ''; }
  }

  function wordColorToHex(bgr) {
    if (bgr === null || bgr === undefined || bgr < 0 || bgr === 9999999) return 'AUTO';
    var r = bgr & 0xFF;
    var g = (bgr >> 8) & 0xFF;
    var b = (bgr >> 16) & 0xFF;
    function h(n) { return (n < 16 ? '0' : '') + n.toString(16).toUpperCase(); }
    return '#' + h(r) + h(g) + h(b);
  }

  function hexToWordColor(hex) {
    var s = String(hex || '').replace(/^#/, '').trim();
    if (s.length === 3) {
      s = s[0] + s[0] + s[1] + s[1] + s[2] + s[2];
    }
    if (s.length !== 6) return 0;
    var r = parseInt(s.slice(0, 2), 16);
    var g = parseInt(s.slice(2, 4), 16);
    var b = parseInt(s.slice(4, 6), 16);
    if (isNaN(r) || isNaN(g) || isNaN(b)) return 0;
    return (b << 16) | (g << 8) | r;
  }

  function hlIndexToName(idx) {
    var m = { 0: 'none', 7: 'yellow', 4: 'green', 3: 'turquoise', 5: 'pink', 6: 'red', 2: 'blue', 16: 'gray' };
    return m[idx] || (idx > 0 && idx !== 9999999 ? 'highlighted' : 'none');
  }

  function nameToHlIndex(name) {
    var m = { none: 0, yellow: 7, green: 4, turquoise: 3, pink: 5, red: 6, blue: 2, gray: 16 };
    var k = String(name || 'yellow').toLowerCase();
    return Object.prototype.hasOwnProperty.call(m, k) ? m[k] : 7;
  }

  function readRunMeta(rng, start, end) {
    var bold = false, italic = false, underline = false, color = 'AUTO', hl = 'none', fn = '', sz = 0;
    try { var b = Number(rng.Font.Bold); bold = b !== 0 && b !== 9999999; } catch (e) { }
    try { var it = Number(rng.Font.Italic); italic = it !== 0 && it !== 9999999; } catch (e) { }
    try { var ul = Number(rng.Font.Underline); underline = ul !== 0 && ul !== 9999999; } catch (e) { }
    try { color = wordColorToHex(Number(rng.Font.Color)); } catch (e) { }
    try { hl = hlIndexToName(Number(rng.HighlightColorIndex)); } catch (e) { }
    try { fn = String(rng.Font.Name || ''); } catch (e) { }
    try { var fsz = Number(rng.Font.Size); if (fsz > 0 && fsz < 10000) sz = fsz; } catch (e) { }
    return { start: start, end: end, bold: bold, italic: italic, underline: underline, color: color, highlight: hl, fontName: fn, fontSize: sz };
  }

  function isRangeMixed(rng, checkFontName) {
    try {
      if (Number(rng.Font.Bold) === 9999999 || Number(rng.Font.Italic) === 9999999 ||
          Number(rng.Font.Underline) === 9999999 || Number(rng.Font.Color) === 9999999 ||
          Number(rng.HighlightColorIndex) === 9999999 || Number(rng.Font.Size) > 999999) {
        return true;
      }
      if (checkFontName) {
        var fn = String(rng.Font.Name || '');
        if (!fn) return true;
      }
      return false;
    } catch (e) { return false; }
  }

  function extractRuns(rng, len, checkFontName) {
    if (len <= 0) return [];
    if (!isRangeMixed(rng, checkFontName)) return [readRunMeta(rng, 0, len)];
    var runs = [];
    try {
      var baseStart = Number(rng.Start);
      var words = rng.Words;
      var wc = Number(words.Count);
      for (var i = 1; i <= wc; i++) {
        var wr = words.Item(i);
        var ws = Math.max(0, Number(wr.Start) - baseStart);
        var we = Math.min(len, Number(wr.End) - baseStart);
        if (we <= ws) continue;
        if (isRangeMixed(wr, checkFontName) && wr.Characters) {
          var cc = Number(wr.Characters.Count);
          for (var ci = 1; ci <= cc; ci++) {
            var cr = wr.Characters.Item(ci);
            var cs = Math.max(0, Number(cr.Start) - baseStart);
            var ce = Math.min(len, Number(cr.End) - baseStart);
            if (ce > cs) runs.push(readRunMeta(cr, cs, ce));
          }
        } else {
          runs.push(readRunMeta(wr, ws, we));
        }
      }
    } catch (e) {
      runs.push(readRunMeta(rng, 0, len));
    }
    return runs;
  }

  function addSeg(list, id, storyType, label, rng, incRuns, deferPages, checkFontName) {
    var raw = '';
    try { raw = String(rng.Text || ''); } catch (e) { return; }
    var text = cleanText(raw);
    if (!text) return;
    // A batch preview or a failed search can replace the range map while old results remain visible.
    id += '@' + scanId;
    segmentMap[id] = rng.Duplicate;
    list.push({
      id: id,
      storyType: storyType,
      locationLabel: label,
      page: deferPages ? 0 : safePage(rng),
      styleName: safeStyle(rng),
      text: text,
      runs: incRuns ? extractRuns(rng, text.length, checkFontName) : []
    });
  }

  function scanShapeRecursive(shp, prefix, list, incRuns, deferPages, checkFontName) {
    try {
      if (shp.GroupItems && Number(shp.GroupItems.Count) > 0) {
        var gc = Number(shp.GroupItems.Count);
        for (var gi = 1; gi <= gc; gi++) {
          try {
            scanShapeRecursive(shp.GroupItems.Item(gi), prefix + 'g' + gi + '_', list, incRuns, deferPages, checkFontName);
          } catch (e) { }
        }
        return;
      }
    } catch (e) { }
    try {
      if (shp.TextFrame && shp.TextFrame.HasText) {
        var tr = shp.TextFrame.TextRange;
        var pc = Number(tr.Paragraphs.Count);
        for (var tp = 1; tp <= pc; tp++) {
          addSeg(list, 'tb:' + prefix + ':' + tp, 'textbox', '文本框 #' + prefix, tr.Paragraphs.Item(tp).Range, incRuns, deferPages, checkFontName);
        }
      }
    } catch (e) { }
  }

  function resolveSubRange(segId, start, length, expectedOldText) {
    var base = segmentMap[segId];
    if (!base) return null;
    var rawBase, bs, be;
    try {
      rawBase = String(base.Text || '');
      bs = Number(base.Start);
      be = Number(base.End);
    } catch (e) { return null; }
    var baseText = cleanText(rawBase);
    var cleanLen = baseText.length;
    if (start < 0 || length <= 0 || start % 1 !== 0 || length % 1 !== 0 || start + length > cleanLen) return null;
    var verify = typeof expectedOldText === 'string' && expectedOldText.length > 0;
    // Check the requested visible offset before compensating for hidden story characters.
    if (verify && baseText.slice(start, start + length) !== expectedOldText) return null;

    var storyCleanEnd = be - (rawBase.length - cleanLen);
    var s = bs + start;
    var sub;
    try { sub = base.Duplicate; } catch (e) { return null; }
    var delta = storyCleanEnd - bs - cleanLen;
    if (delta === 0 || !verify) {
      if (s + length > storyCleanEnd) return null;
      try {
        sub.SetRange(s, s + length);
        return !verify || sub.Text === expectedOldText ? sub : null;
      } catch (err) { return null; }
    }

    // A duplicate word can match at a different story offset. Require its visible prefix too.
    if (storyCleanEnd - bs > 20000) return null;
    var prefix;
    try { prefix = base.Duplicate; } catch (e) { return null; }
    var before = baseText.slice(0, start);
    var hi = Math.min(storyCleanEnd - length, s + Math.max(0, delta) + 16);
    for (var probe = Math.max(bs, s - 8); probe <= hi; probe++) {
      try {
        sub.SetRange(probe, probe + length);
        if (sub.Text !== expectedOldText) continue;
        prefix.SetRange(bs, probe);
        if (String(prefix.Text || '') === before) return sub;
      } catch (err) { }
    }
    return null;
  }

  function triggerBrowserDownload(filename, content) {
    try {
      var blob = new Blob([content], { type: 'text/plain;charset=utf-8' });
      var url = URL.createObjectURL(blob);
      var a = document.createElement('a');
      a.href = url;
      a.download = filename || 'export.txt';
      a.style.display = 'none';
      document.body.appendChild(a);
      a.click();
      setTimeout(function () {
        try { document.body.removeChild(a); } catch (e) { }
        try { URL.revokeObjectURL(url); } catch (e) { }
      }, 500);
      return true;
    } catch (e) {
      return false;
    }
  }

  function invoke(method, params) {
    params = params || {};
    if (method === 'storage.get') {
      try {
        var v = localStorage.getItem('es_wps_' + params.key);
        return { value: v ? JSON.parse(v) : null };
      } catch (e) { return { value: null }; }
    }
    if (method === 'storage.set') {
      try { localStorage.setItem('es_wps_' + params.key, JSON.stringify(params.value)); } catch (e) { }
      return { ok: true };
    }
    if (method === 'storage.setBatch') {
      if (params.expected && root.EnhancedSearchBridge) {
        return root.EnhancedSearchBridge.updateLocalStorage('es_wps_', params);
      }
      var entries = params.items || params.entries || {};
      try {
        Object.keys(entries).forEach(function (k) {
          localStorage.setItem('es_wps_' + k, JSON.stringify(entries[k]));
        });
      } catch (e) { }
      return { ok: true };
    }
    if (method === 'export.saveText') {
      var fn = params.defaultName || params.filename || 'search-results.txt';
      var ok = triggerBrowserDownload(fn, String(params.text !== undefined ? params.text : (params.content || '')));
      return { ok: ok, filename: fn, path: fn };
    }

    // A user may close the document before the last rule. Always release the batch guard.
    if (method === 'doc.endUndoGroup') {
      if (explicitUndoDepth > 0 && --explicitUndoDepth === 0) {
        batchDocKey = null;
        batchLabel = '';
        try { if (batchUndo) batchUndo.EndCustomRecord(); } catch (e) { }
        batchUndo = null;
      }
      return { ok: true };
    }

    var ctx = getActiveDoc();
    var app = ctx.app;
    var doc = ctx.doc;
    if (batchDocKey && !sameDocKey(batchDocKey, getDocKey(doc))) {
      throw new Error('当前活动文档已切换，已停止批量操作 / Active document changed; batch stopped.');
    }

    if (method === 'doc.checkWritable') {
      return checkWritable(app, doc);
    }

    if (method === 'doc.beginUndoGroup') {
      if (explicitUndoDepth++ === 0) {
        // Guard the active document now, but open the text undo record only
        // after the first replacement has safely cleared temporary colors.
        batchDocKey = getDocKey(doc);
        batchLabel = String(params.label || params.name || '增强搜索批量操作');
      }
      return { ok: true };
    }

    if (method === 'doc.getSelectionText') {
      var txt = '';
      try {
        var sel = app.Selection;
        if (sel && Number(sel.End) > Number(sel.Start)) {
          txt = cleanText(sel.Text);
          if (txt.length > 500) txt = txt.slice(0, 500);
        }
      } catch (e) { txt = ''; }
      return { text: txt };
    }

    if (method === 'doc.extractSegments') {
      scanId++;
      segmentMap = Object.create(null);
      scannedDocKey = getDocKey(doc);
      discardClosedHighlights(app, scannedDocKey);
      var list = [];
      var incRuns = !!params.includeRuns;
      var deferPages = !!params.deferPages;
      var checkFontName = !!params.checkFontName;

      if (params.selectionOnly) {
        var sel = app.Selection;
        var selS = Number(sel.Start), selE = Number(sel.End);
        var selParas = sel.Paragraphs;
        for (var sp = 1; sp <= selParas.Count; sp++) {
          var spr = selParas.Item(sp).Range;
          if (selE > selS) {
            var ps = Math.max(Number(spr.Start), selS);
            var pe = Math.min(Number(spr.End), selE);
            if (pe <= ps) continue;
            var cl = spr.Duplicate;
            cl.SetRange(ps, pe);
            spr = cl;
          }
          addSeg(list, 'sel:' + sp, 'selection', '选区 P' + sp, spr, incRuns, deferPages, checkFontName);
        }
        return { segments: list };
      }

      if (params.body !== false) {
        var pc = doc.Paragraphs.Count;
        var bIdx = 0;
        for (var i = 1; i <= pc; i++) {
          var pr = doc.Paragraphs.Item(i).Range;
          var inTbl = false;
          try { inTbl = !!pr.Information(12); } catch (e) { }
          if (inTbl && params.tables !== false) continue;
          bIdx++;
          addSeg(list, 'body:' + i, 'body', '正文 P' + bIdx, pr, incRuns, deferPages, checkFontName);
        }
      }

      if (params.tables !== false) {
        var tCnt = 0;
        try { tCnt = doc.Tables.Count; } catch (e) { }
        for (var t = 1; t <= tCnt; t++) {
          try {
            var tbl = doc.Tables.Item(t);
            var cells = tbl.Range.Cells;
            for (var ci = 1; ci <= cells.Count; ci++) {
              var cell;
              try { cell = cells.Item(ci); } catch (e) { continue; }
              var r = 0, c = 0;
              try { r = cell.RowIndex; c = cell.ColumnIndex; } catch (e) { }
              for (var cp = 1; cp <= cell.Range.Paragraphs.Count; cp++) {
                addSeg(list, 'tbl:' + t + ':' + ci + ':' + r + ':' + c + ':' + cp, 'table', '表' + t + ' R' + r + 'C' + c, cell.Range.Paragraphs.Item(cp).Range, incRuns, deferPages, checkFontName);
              }
            }
          } catch (e) { }
        }
      }

      if (params.headersFooters !== false) {
        try {
          for (var s = 1; s <= doc.Sections.Count; s++) {
            var sec = doc.Sections.Item(s);
            for (var hi = 1; hi <= 3; hi++) {
              try {
                var hdr = sec.Headers.Item(hi);
                if (hdr.Exists && (s === 1 || !hdr.LinkToPrevious)) {
                  for (var hp = 1; hp <= hdr.Range.Paragraphs.Count; hp++)
                    addSeg(list, 'hdr:' + s + ':' + hi + ':' + hp, 'header', '页眉 S' + s, hdr.Range.Paragraphs.Item(hp).Range, incRuns, deferPages, checkFontName);
                }
              } catch (e) { }
              try {
                var ftr = sec.Footers.Item(hi);
                if (ftr.Exists && (s === 1 || !ftr.LinkToPrevious)) {
                  for (var fp = 1; fp <= ftr.Range.Paragraphs.Count; fp++)
                    addSeg(list, 'ftr:' + s + ':' + hi + ':' + fp, 'footer', '页脚 S' + s, ftr.Range.Paragraphs.Item(fp).Range, incRuns, deferPages, checkFontName);
                }
              } catch (e) { }
            }
          }
        } catch (e) { }
      }

      if (params.textBoxes !== false) {
        try {
          for (var sh = 1; sh <= doc.Shapes.Count; sh++) {
            scanShapeRecursive(doc.Shapes.Item(sh), String(sh), list, incRuns, deferPages, checkFontName);
          }
        } catch (e) { }
      }

      if (params.footnotes !== false) {
        try {
          for (var f = 1; f <= doc.Footnotes.Count; f++) {
            var fn = doc.Footnotes.Item(f);
            for (var fnp = 1; fnp <= fn.Range.Paragraphs.Count; fnp++)
              addSeg(list, 'fn:' + f + ':' + fnp, 'footnote', '脚注 #' + f, fn.Range.Paragraphs.Item(fnp).Range, incRuns, deferPages, checkFontName);
          }
        } catch (e) { }
        try {
          for (var en = 1; en <= doc.Endnotes.Count; en++) {
            var eno = doc.Endnotes.Item(en);
            for (var enp = 1; enp <= eno.Range.Paragraphs.Count; enp++)
              addSeg(list, 'en:' + en + ':' + enp, 'endnote', '尾注 #' + en, eno.Range.Paragraphs.Item(enp).Range, incRuns, deferPages, checkFontName);
          }
        } catch (e) { }
      }

      return { segments: list };
    }

    if (method === 'doc.resolveMatchPages') {
      ensureSameDoc(doc);
      var segIds = params.segmentIds || [];
      var pages = Object.create(null);
      for (var pi = 0; pi < segIds.length; pi++) {
        var sid = segIds[pi];
        if (Object.prototype.hasOwnProperty.call(pages, sid)) continue;
        var base = segmentMap[sid];
        if (base) pages[sid] = safePage(base);
      }
      return { pages: pages };
    }

    if (method === 'doc.selectMatch') {
      ensureSameDoc(doc);
      var sub = resolveSubRange(params.segmentId, params.start, params.length, params.expectedText || params.oldText);
      if (!sub) return { ok: false };
      try {
        var st = Number(sub.StoryType);
        if (st >= 6 && st <= 11) {
          // Header/Footer stories require SeekView in Print Layout
          try {
            app.ActiveWindow.ActivePane.View.SeekView = (st === 6 || st === 7 || st === 10) ? 9 : 10;
          } catch (eSeek) { }
        } else {
          try {
            if (Number(app.ActiveWindow.ActivePane.View.SeekView) !== 0) {
              app.ActiveWindow.ActivePane.View.SeekView = 0;
            }
          } catch (eSeek2) { }
        }
        sub.Select();
        app.ActiveWindow.ScrollIntoView(sub, true);
      } catch (e) { return { ok: false }; }
      return { ok: true };
    }

    if (method === 'doc.highlightMatches') {
      ensureSameDoc(doc);
      ensureWritableDoc(app, doc);
      // A failed new highlight must not roll back a previous clear.
      if (tempHighlights.length) clearHighlights(app, doc, scannedDocKey);
      ensureSameDoc(app.ActiveDocument);
      var checkHighlightLocks = hasControls(doc);
      var hlIdx = nameToHlIndex(params.color);
      var first = tempHighlights.length;
      withDocBatch(app, doc, '增强搜索高亮命中', function () {
        (params.matches || []).forEach(function (m) {
          var sub = resolveSubRange(m.segmentId, m.start, m.length, m.matchText || m.oldText);
          if (!sub || (checkHighlightLocks && isLocked(sub))) return;
          // Mixed or unreadable formatting cannot be safely restored with a single color.
          var orig = readHighlight(sub);
          if (orig == null) return;
          tempHighlights.push({ range: sub, orig: orig, applied: hlIdx, docKey: scannedDocKey, owner: doc });
          try { sub.HighlightColorIndex = hlIdx; } catch (e) { }
        });
      });
      var cnt = 0;
      tempHighlights = tempHighlights.filter(function (snap, index) {
        if (index < first) return true;
        var actual = readHighlight(snap.range);
        if (actual === hlIdx) cnt++;
        return actual == null || actual === hlIdx;
      });
      return { count: cnt, remainingHighlights: tempHighlights.length };
    }

    if (method === 'doc.clearTempHighlights') {
      return clearHighlights(app, doc, getDocKey(doc));
    }

    if (method === 'doc.replaceMatches') {
      ensureSameDoc(doc);
      ensureWritableDoc(app, doc);
      var reps = params.replacements || [];
      if (reps.length && tempHighlights.length) clearHighlights(app, doc, scannedDocKey);
      ensureSameDoc(app.ActiveDocument);
      var checkReplaceLocks = hasControls(doc);
      return withDocBatch(app, doc, '增强搜索替换', function () {
        var rCnt = 0;
        var skipped = 0;
        for (var ri = 0; ri < reps.length; ri++) {
          var rep = reps[ri];
          var subR = resolveSubRange(rep.segmentId, rep.start, rep.end - rep.start, rep.oldText);
          if (!subR || (checkReplaceLocks && isLocked(subR))) { skipped++; continue; }
          subR.Text = String(rep.newText === undefined || rep.newText === null ? '' : rep.newText);
          rCnt++;
        }
        var result = { count: rCnt, skipped: skipped };
        if (tempHighlights.length) result.remainingHighlights = tempHighlights.length;
        return result;
      }, true);
    }

    if (method === 'doc.annotateMatches') {
      ensureSameDoc(doc);
      ensureWritableDoc(app, doc);
      var action = params.action || {};
      if (action.type === 'highlight') return permanentHighlights(app, doc, params.matches || [], action.color);
      var checkAnnotationLocks = hasControls(doc);
      return withDocBatch(app, doc, '增强搜索批量标注', function () {
        var aCnt = 0;
        var skipped = 0;
        (params.matches || []).forEach(function (m) {
          var subA = resolveSubRange(m.segmentId, m.start, m.length, m.matchText || m.oldText);
          if (!subA || (checkAnnotationLocks && isLocked(subA))) { skipped++; return; }
          try {
            if (action.type === 'bold') subA.Font.Bold = 1;
            else if (action.type === 'color') subA.Font.Color = hexToWordColor(action.color);
            else if (action.type === 'comment') {
              // WPS crashes if adding a comment outside MainTextStory (StoryType === 1)
              if (Number(subA.StoryType) !== 1) { skipped++; return; }
              doc.Comments.Add(subA, action.comment || 'Reviewed');
            }
            aCnt++;
          } catch (e) { skipped++; }
        });
        return { count: aCnt, skipped: skipped };
      });
    }

    return { ok: true };
  }

  root.WpsSearchHost = { invoke: invoke };
})(typeof globalThis !== 'undefined' ? globalThis : window);
