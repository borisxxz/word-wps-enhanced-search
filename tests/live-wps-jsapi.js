// Optional developer-console test for an isolated WPS JSAPI task pane. Never bundled by build.ps1.
// Open a single disposable document, load the task pane and call runWpsRangeSmoke().
function runWpsRangeSmoke() {
  'use strict';
  const app = window.wps.WpsApplication();
  const engine = window.EnhancedSearchEngine;
  const sample = '😀甲方+甲方。';
  const owned = [];
  const passed = [];
  const check = (ok, message) => { if (!ok) throw new Error(message); };
  const id = doc => {
    const value = doc.DocID;
    check(value != null && String(value) !== '' && String(value) !== '0', 'Expected a live WPS DocID');
    return String(value);
  };
  check(app.Documents.Count === 1 && window.WpsSearchHost && engine, 'Use an isolated WPS task pane with one document');
  const originalId = id(app.ActiveDocument);
  let currentId;
  function activate(doc) {
    doc.Activate();
    currentId = id(doc);
    check(id(app.ActiveDocument) === currentId, 'Activation failed');
  }
  function add() {
    const doc = app.Documents.Add();
    const key = id(doc);
    check(key !== originalId && !owned.some(item => item.key === key) &&
      app.Documents.Count === owned.length + 2 && !doc.Path && doc.Content.Text === '\r', 'Expected a new, blank document');
    owned.push({ doc, key });
    activate(doc);
    doc.Content.Text = sample;
    return doc;
  }
  function rpc(method, params = {}) {
    check(currentId === id(app.ActiveDocument) && owned.some(item => item.key === currentId),
      'A window other than the expected fixture is active');
    return window.WpsSearchHost.invoke('doc.' + method, params);
  }
  function scan(scope = {}) {
    const { segments } = rpc('extractSegments', {
      tables: false, headersFooters: false, textBoxes: false, footnotes: false, ...scope
    });
    return engine.runSearch(segments, { mode: 'regex', query: '甲方' }).matches;
  }
  function replace(matches, text, count, skipped = 0) {
    const result = rpc('replaceMatches', { replacements: engine.buildReplacePlan(matches, text) });
    check(result.count === count && result.skipped === skipped, 'Unexpected replacement counts ' + JSON.stringify(result));
  }
  function rejected(callback) {
    try { callback(); } catch (e) {
      if (/Active document changed/.test(e.message)) return;
      throw e;
    }
    throw new Error('Expected the switched document to be rejected');
  }
  const select = m => rpc('selectMatch', { ...m, expectedText: m.matchText }).ok;
  function at(m, target) {
    check(select(m), 'Failed to locate ' + m.segmentId);
    const sel = app.Selection;
    check(sel.StoryType === target.StoryType && sel.Start === target.Start && sel.End === target.End &&
      sel.Text === m.matchText, 'Wrong selection for ' + m.segmentId);
  }
  function stale(m) {
    const prev = app.Selection.Range.Duplicate;
    check(!select(m) && app.Selection.StoryType === prev.StoryType && app.Selection.Start === prev.Start &&
      app.Selection.End === prev.End, 'A stale match moved the selection');
    replace([m], '乙方', 0, 1);
  }
  const mark = matches => rpc('highlightMatches', { matches, color: 'yellow' }).count;
  const clear = () => rpc('clearTempHighlights').count;
  function colors(matches, valid, other) {
    valid.forEach(r => { r.HighlightColorIndex = 4; });
    other.forEach(r => { r.HighlightColorIndex = 3; });
    const unchanged = () => other.every(r => r.HighlightColorIndex === 3);
    check(mark(matches) === valid.length && valid.every(r => r.HighlightColorIndex === 7) && unchanged(), 'Highlight escaped the scope');
    check(clear() === valid.length && valid.every(r => r.HighlightColorIndex === 4) && unchanged(), 'Wrong color after clear');
  }
  try {
    const a = add();
    const b = add();
    const before = b.Content.Text;
    const saved = b.Saved;
    activate(a);
    rpc('beginUndoGroup', { label: 'Enhanced Search smoke' });
    try {
      replace([scan()[0]], '乙方', 1);
      activate(b);
      rejected(() => scan());
    } finally { rpc('endUndoGroup'); }
    check(a.Content.Text === '😀乙方+甲方。\r' && b.Content.Text === before && b.Saved === saved && scan().length === 2,
      'Batch switch changed the second document or left the guard active');
    passed.push('batch switch');

    activate(a);
    a.Content.Text = sample;
    let hits = scan();
    check(hits.length === 2, 'Expected two words after emoji');
    at(hits[1], a.Range(5, 7));
    a.Range(5, 7).Text = '丙方';
    stale(hits[1]);
    check(a.Content.Text === '😀甲方+丙方。\r', 'A stale result edited the first word');
    passed.push('stale second occurrence');

    a.Range(5, 7).Text = '甲方';
    a.Range(2, 3).HighlightColorIndex = 4;
    a.Range(3, 4).HighlightColorIndex = 3;
    hits = scan();
    check(!mark([hits[0]]) && a.Range(2, 3).HighlightColorIndex === 4 && a.Range(3, 4).HighlightColorIndex === 3, 'Mixed color overwritten');
    a.Range(2, 4).HighlightColorIndex = 4;
    b.Range(2, 4).HighlightColorIndex = 3;
    check(mark([hits[0]]) === 1 && a.Range(2, 4).HighlightColorIndex === 7, 'Failed to highlight A');
    activate(b);
    rejected(() => replace([hits[1]], '乙方', 0, 1));
    const newer = scan();
    replace([hits[1]], '乙方', 0, 1);
    check(mark([newer[0]]) === 1 && b.Range(2, 4).HighlightColorIndex === 7, 'Failed to highlight B');
    check(clear() === 1 && clear() === 0 && b.Range(2, 4).HighlightColorIndex === 3 && a.Range(2, 4).HighlightColorIndex === 7,
      'Clearing B affected A');
    activate(a);
    check(clear() === 1 && a.Range(2, 4).HighlightColorIndex === 4 && b.Content.Text === before, 'Failed to restore A');
    passed.push('mixed colors and document switch');

    const inside = sample + '\r' + sample;
    a.Content.Text = '甲方外' + inside + '外甲方';
    a.Range(3, 3 + inside.length).Select();
    hits = scan({ selectionOnly: true });
    check(hits.length === 4, 'Selection should contain four matches');
    const ranges = [5, 8, 14, 17].map(start => a.Range(start, start + 2));
    hits.forEach((m, i) => at(m, ranges[i]));
    ranges[1].Text = '丙方';
    stale(hits[1]);
    colors(hits, [ranges[0], ranges[2], ranges[3]], [a.Range(0, 2), a.Range(8, 10), a.Range(21, 23)]);
    replace(hits, '委托方', 3, 1);
    check(a.Content.Text === '甲方外😀委托方+丙方。\r😀委托方+委托方。外甲方\r', 'Replacement left the selected range');
    passed.push('clipped two-paragraph selection');

    const body = sample + '\r偶页\r奇页';
    a.Content.Text = body;
    for (const page of [2, 3]) a.Paragraphs.Item(page).Range.ParagraphFormat.PageBreakBefore = -1;
    const section = a.Sections.Item(1);
    section.PageSetup.DifferentFirstPageHeaderFooter = -1;
    section.PageSetup.OddAndEvenPagesHeaderFooter = -1;
    const stories = [];
    for (const i of [1, 2, 3]) {
      for (const kind of ['Headers', 'Footers']) {
        const part = section[kind].Item(i);
        const label = kind[0] + i;
        part.Range.Text = label + sample;
        stories.push({ part, label, prefix: (kind === 'Headers' ? 'hdr' : 'ftr') + ':1:' + i + ':1@' });
      }
    }
    a.Repaginate();
    hits = scan({ body: false, headersFooters: true });
    check(a.ComputeStatistics(2) >= 3 && hits.length === 12 &&
      stories.map(s => s.part.Range.StoryType).sort((x, y) => x - y).join() === '6,7,8,9,10,11', 'Missing header/footer stories');
    for (const { part, label, prefix } of stories) {
      const pair = hits.filter(m => m.segmentId.startsWith(prefix));
      check(pair.length === 2, 'Missing matches for ' + label);
      const target = offset => {
        const r = part.Range;
        r.SetRange(r.Start + offset, r.Start + offset + 2);
        return r;
      };
      at(pair[1], target(7));
      target(7).Text = '丙方';
      stale(pair[1]);
      colors(pair, [target(4)], [target(7), a.Range(2, 4)]);
      replace([pair[0]], '乙方', 1);
    }
    check(stories.every(s => s.part.Range.Text === s.label + '😀乙方+丙方。\r'), 'Unexpected story edits');
    at(scan()[0], a.Range(2, 4));
    check(a.Content.Text === body + '\r', 'Header/footer action changed body text');
    passed.push('six headers and footers');
  } finally {
    // Only close the two fixture documents, and only if they still have their original identities.
    const errors = [];
    for (const { doc, key } of owned.reverse()) {
      try {
        check(id(doc) === key && !doc.Path, 'Fixture changed identity');
        doc.Close(0);
      } catch (e) { errors.push(e.message); }
    }
    check(!errors.length, 'Fixture cleanup: ' + errors.join(', '));
  }
  check(app.Documents.Count === 1 && id(app.ActiveDocument) === originalId, 'Original window was not restored');
  return passed;
}
