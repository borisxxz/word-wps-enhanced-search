'use strict';
const { describe, it } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

const ScTc = require('../core/src/engine/sc-tc.js');
const Macros = require('../core/src/engine/macros.js');
const Bool = require('../core/src/engine/boolean.js');
const Fuzzy = require('../core/src/engine/fuzzy.js');
const Replacer = require('../core/src/engine/replacer.js');
const Engine = require('../core/src/engine/search-engine.js');
const installSyntheticWps = require('./synthetic-wps.cjs');

describe('Offline pane preferences', () => {
  function fixture() {
    const values = new Map();
    const localStorage = {
      getItem: key => values.get(key) ?? null,
      setItem: (key, value) => values.set(key, value)
    };
    const context = { localStorage };
    vm.runInNewContext(fs.readFileSync(require.resolve('../core/src/bridge/host-bridge.js'), 'utf8'), context);
    const bridge = context.EnhancedSearchBridge.createBridge();
    const save = (items, expected = {}) => bridge.call('storage.setBatch', { items, expected });
    return { values, save };
  }

  it('merges only changed fields and keeps other windows’ searches', async () => {
    const { values, save } = fixture();
    values.set('es_searchHistory', '["old","repeat"]');
    values.set('es_uiPrefs', '{"lang":"en-US","unknown":3}');
    await save({ uiPrefs: { hlColor: 'red' }, searchHistory: ['repeat'] });
    assert.deepEqual(JSON.parse(values.get('es_uiPrefs')), { lang: 'en-US', unknown: 3, hlColor: 'red' });
    assert.deepEqual(JSON.parse(values.get('es_searchHistory')), ['repeat', 'old']);
    assert.equal(values.has('es_wps_searchHistory'), false);
  });

  it('leaves both the changed list and preferences untouched on a conflict', async () => {
    const { values, save } = fixture();
    values.set('es_savedPatterns', '[{"query":"first"}]');
    const result = await save({ savedPatterns: [], uiPrefs: { lang: 'zh-CN' } }, { savedPatterns: 'null' });
    assert.equal(result.conflict, 'savedPatterns');
    assert.equal(result.value[0].query, 'first');
    assert.equal(values.get('es_savedPatterns'), '[{"query":"first"}]');
    assert.equal(values.has('es_uiPrefs'), false);
  });

  it('does not replace a corrupt settings record with defaults', async () => {
    const { values, save } = fixture();
    values.set('es_uiPrefs', '{broken');
    await assert.rejects(save({ uiPrefs: { mode: 'regex' } }));
    assert.equal(values.get('es_uiPrefs'), '{broken');
  });
});

const SAMPLE_SEGMENTS = [
  {
    id: 'body:1',
    storyType: 'body',
    locationLabel: '正文 P1',
    page: 1,
    styleName: '标题 1',
    text: '第十二条 合同价款为 ¥120,000.00，签署日期 2026年12月28日。',
    runs: [
      { start: 0, end: 10, bold: true, italic: false, underline: false, color: '#000000', highlight: 'none', fontName: '微软雅黑', fontSize: 16 },
      { start: 10, end: 21, bold: true, italic: false, underline: false, color: '#DC2626', highlight: 'yellow', fontName: '微软雅黑', fontSize: 16 },
      { start: 21, end: 38, bold: false, italic: false, underline: false, color: '#000000', highlight: 'none', fontName: '宋体', fontSize: 11 }
    ]
  },
  {
    id: 'table:1:1:1',
    storyType: 'table',
    locationLabel: '表1 R1C1',
    page: 1,
    styleName: '正文',
    text: '甲方應於到期前履行合約，若違約需承擔相應賠償責任，聯繫郵箱 test@demo.com，電話 13912345678。',
    runs: [
      { start: 0, end: 57, bold: false, italic: false, underline: false, color: '#000000', highlight: 'none', fontName: '宋体', fontSize: 10.5 }
    ]
  },
  {
    id: 'body:2',
    storyType: 'body',
    locationLabel: '正文 P2',
    page: 2,
    styleName: '正文',
    text: 'Hello   WORLD (draft copy) ＡＢＣ１２３ — see “Machine Lerning” notes.',
    runs: [
      { start: 0, end: 64, bold: false, italic: true, underline: false, color: '#2563EB', highlight: 'none', fontName: 'Calibri', fontSize: 12 }
    ]
  }
];

describe('WPS task pane sizing', () => {
  function ribbon(word, screenWidth = 1) {
    const storage = new Map();
    const widths = [];
    const pane = {
      ID: 'pane', Visible: false,
      set Width(px) { widths.push(px); }
    };
    const wps = {
      WpsApplication: () => word,
      PluginStorage: { getItem: key => storage.get(key), setItem: (key, value) => storage.set(key, value) },
      CreateTaskPane: () => pane,
      GetTaskPane: id => id === pane.ID ? pane : null
    };
    const window = { wps, screen: { availWidth: screenWidth }, location: { href: 'file:///plugin/index.html' } };
    vm.runInNewContext(fs.readFileSync(require.resolve('../wps-js/main.js'), 'utf8'), { window });
    window.OnToggleSearchPane();
    assert.equal(pane.Visible, true);
    return { window, pane, widths };
  }

  it('uses the WPS window and host DPI when the hidden ribbon reports a 1-pixel screen', () => {
    // Measurements from a 2400 px Linux WPS window, including fractional scale factors.
    for (const [dpi, points, pixels] of [
      [96, 1797, 540], [120, 1437, 675], [144, 1197, 718], [168, 1026, 805], [192, 897, 920]
    ]) {
      const { widths } = ribbon({ Width: points, PointsToPixels: n => n * dpi / 72 });
      assert.deepEqual(widths, [pixels, pixels]);
    }
  });

  it('limits the initial width in small and very wide document windows', () => {
    assert.deepEqual(ribbon({ Width: 597, PointsToPixels: () => 144 }).widths, [501, 501]);
    assert.deepEqual(ribbon({ Width: 2400, PointsToPixels: () => 192 }).widths, [1080, 1080]);
  });

  it('falls back to the screen for missing or unusable host measurements', () => {
    for (const word of [null, {}, { Width: 900, PointsToPixels() { throw Error('not available'); } },
      { Width: 900, PointsToPixels: () => 0 }, { Width: 900, PointsToPixels: () => Infinity },
      { Width: Infinity, PointsToPixels: () => 144 }]) {
      assert.deepEqual(ribbon(word, 1600).widths, [480, 480]);
    }
  });

  it('keeps a user-resized pane when toggling it or opening another tab', () => {
    const { window, pane, widths } = ribbon({ Width: 897, PointsToPixels: () => 192 });
    pane.Width = 700;
    window.OnToggleSearchPane();
    assert.equal(pane.Visible, false);
    window.OnOpenBatchClean();
    window.OnOpenRegexRef();
    assert.equal(pane.Visible, true);
    assert.deepEqual(widths.slice(2), [700]);
  });
});

describe('Plugin 1: Enhanced Search Engine', () => {
  it('expands regex macros while preserving escaped backslashes', () => {
    const exp = Macros.expandMacros('\\money and \\\\money');
    assert.ok(exp.includes('人民币'));
    assert.ok(exp.endsWith('\\\\money'));

    const resMoney = Engine.runSearch(SAMPLE_SEGMENTS, { mode: 'regex', query: '\\money' });
    assert.equal(resMoney.matches.length, 1);
    assert.equal(resMoney.matches[0].matchText, '¥120,000.00');

    const resDate = Engine.runSearch(SAMPLE_SEGMENTS, { mode: 'regex', query: '\\date' });
    assert.equal(resDate.matches[0].matchText, '2026年12月28日');

    const resPhone = Engine.runSearch(SAMPLE_SEGMENTS, { mode: 'regex', query: '\\phone' });
    assert.equal(resPhone.matches[0].matchText, '13912345678');

    const resEmail = Engine.runSearch(SAMPLE_SEGMENTS, { mode: 'regex', query: '\\email' });
    assert.equal(resEmail.matches[0].matchText, 'test@demo.com');

    const resClause = Engine.runSearch(SAMPLE_SEGMENTS, { mode: 'regex', query: '\\clause' });
    assert.equal(resClause.matches[0].matchText, '第十二条');
  });

  it('supports PCRE \\K reset match start', () => {
    const res = Engine.runSearch(SAMPLE_SEGMENTS, { mode: 'regex', query: '签署日期 \\K\\date' });
    assert.equal(res.matches.length, 1);
    assert.equal(res.matches[0].matchText, '2026年12月28日');
  });

  it('parses and evaluates Boolean + NEAR proximity + SC/TC equivalence', () => {
    const resNear = Engine.runSearch(SAMPLE_SEGMENTS, {
      mode: 'boolean',
      query: '(甲方 OR 乙方) AND (违约 NEAR/10 赔偿) NOT 草案',
      scTcEquiv: true
    });
    assert.ok(resNear.matches.length >= 2);
    assert.equal(resNear.matches[0].segmentId, 'table:1:1:1');

    const resExcluded = Engine.runSearch(SAMPLE_SEGMENTS, {
      mode: 'boolean',
      query: 'Hello AND NOT draft',
      ignoreCase: true
    });
    assert.equal(resExcluded.matches.length, 0);
  });

  it('handles loose full/half-width, SC/TC, punctuation-insensitive and Levenshtein fuzzy search', () => {
    const resWidth = Engine.runSearch(SAMPLE_SEGMENTS, {
      mode: 'fuzzy',
      query: 'abc123',
      ignoreCase: true,
      ignoreFullHalf: true
    });
    assert.equal(resWidth.matches.length, 1);
    assert.equal(resWidth.matches[0].matchText, 'ＡＢＣ１２３');

    const resFuzzy = Engine.runSearch(SAMPLE_SEGMENTS, {
      mode: 'fuzzy',
      query: 'Machine Learning',
      ignoreCase: true,
      fuzzyDistance: 1
    });
    assert.equal(resFuzzy.matches.length, 1);
    assert.equal(resFuzzy.matches[0].matchText, 'Machine Lerning');
  });

  it('filters matches by format conditions (bold, red color, style, font size)', () => {
    const resRedBold = Engine.runSearch(SAMPLE_SEGMENTS, {
      mode: 'regex',
      query: '\\money',
      formatFilter: { bold: true, color: '#DC2626', styleName: '标题' }
    });
    assert.equal(resRedBold.matches.length, 1);

    const resWrongColor = Engine.runSearch(SAMPLE_SEGMENTS, {
      mode: 'regex',
      query: '\\money',
      formatFilter: { bold: true, color: '#2563EB' }
    });
    assert.equal(resWrongColor.matches.length, 0);

    const resFormatOnly = Engine.runSearch(SAMPLE_SEGMENTS, {
      mode: 'formatOnly',
      query: '',
      formatFilter: { italic: true, fontName: 'Calibri' }
    });
    assert.equal(resFormatOnly.matches.length, 1);
    assert.equal(resFormatOnly.matches[0].segmentId, 'body:2');
  });

  it('builds replacement plans with capture groups, $U/$L, $i, $h, $y2z, $c2n sorted back-to-front', () => {
    const resClause = Engine.runSearch(SAMPLE_SEGMENTS, { mode: 'regex', query: '第([一二三四五六七八九十]+)条' });
    const plan = Engine.buildReplacePlan(resClause.matches, '第$c2n(1)条 [#$i]');
    assert.equal(plan[0].newText, '第12条 [#1]');

    const resWords = Engine.runSearch(SAMPLE_SEGMENTS, { mode: 'regex', query: '(Hello)|(WORLD)' });
    const plan2 = Engine.buildReplacePlan(resWords.matches, '$L0-$i(10,5)');
    assert.equal(plan2.length, 2);
    // Back-to-front ordering in same segment
    assert.ok(plan2[0].start > plan2[1].start);
    assert.equal(plan2[1].newText, 'hello-10');
    assert.equal(plan2[0].newText, 'world-15');

    assert.equal(ScTc.enToCnPunc('(a,b)'), '（a，b）');
    assert.equal(ScTc.toHalfWidth('ＡＢ１２'), 'AB12');
  });

  it('parses and previews batch multi-rule cleaning', () => {
    const rules = Replacer.parseBatchRulesText('# comment\n[ ]{2,} =>  \n\\(([^()]+)\\) => （$1）');
    assert.equal(rules.length, 2);
    assert.equal(rules[0].replace, ' ');
    const preview = Engine.previewBatchRules(SAMPLE_SEGMENTS, rules);
    assert.equal(preview.summary[0].count, 1);
    assert.equal(preview.summary[1].count, 1);
    assert.equal(preview.summary[1].samples.length, 1);
    assert.equal(preview.summary[1].samples[0].matchText, '(draft copy)');
    assert.equal(preview.summary[1].samples[0].newText, '（draft copy）');
    assert.equal(preview.summary[1].samples[0].locationLabel, '正文 P2');
    assert.ok(preview.segments[2].text.includes('Hello WORLD （draft copy）'));
  });

  it('handles \\K with prefix capturing groups, fuzzy punc/wildcards, and WPS adapter parity', () => {
    const resKGroup = Engine.runSearch(SAMPLE_SEGMENTS, { mode: 'regex', query: '(签署|签订)日期 \\K(\\d{4})年' });
    assert.equal(resKGroup.matches.length, 1);
    assert.equal(resKGroup.matches[0].matchText, '2026年');

    const resPunc = Engine.runSearch(SAMPLE_SEGMENTS, { mode: 'fuzzy', query: 'draftcopy', ignoreCase: true, ignorePuncSpace: true });
    assert.equal(resPunc.matches.length, 1);
    assert.equal(resPunc.matches[0].matchText, 'draft copy');

    const resWild = Engine.runSearch(SAMPLE_SEGMENTS, { mode: 'fuzzy', query: 'Hello*WORLD', ignoreCase: false });
    assert.equal(resWild.matches.length, 1);

    const resNearTooFar = Engine.runSearch(SAMPLE_SEGMENTS, { mode: 'boolean', query: '甲方 NEAR/2 賠償', scTcEquiv: true });
    assert.equal(resNearTooFar.matches.length, 0);

    // WPS search adapter parity: Endnotes scan & 'none' highlight -> 0 (not 7)
    let lastHlSet = -1;
    const mkRange = (text, start, end, hl = 0) => {
      const obj = {
        Text: text, Start: start, End: end, HighlightColorIndex: hl,
        Font: { Bold: 0, Italic: 0, Underline: 0, Color: 0, Name: '宋体', Size: 11 },
        Style: { NameLocal: '正文' }, Information: () => 1,
        SetRange(s, e) { this.Start = s; this.End = e; },
        get Duplicate() { return mkRange(this.Text, this.Start, this.End, this.HighlightColorIndex); }
      };
      return new Proxy(obj, { set(t, k, v) { if (k === 'HighlightColorIndex') lastHlSet = v; t[k] = v; return true; } });
    };
    const endnoteRng = mkRange('Endnote hit\r', 0, 12, 7);
    global.Application = {
      ActiveDocument: {
        Paragraphs: { Count: 0 }, Tables: { Count: 0 }, Sections: { Count: 0 }, Shapes: { Count: 0 },
        Footnotes: { Count: 0 },
        Endnotes: { Count: 1, Item: () => ({ Range: { Paragraphs: { Count: 1, Item: () => ({ Range: endnoteRng }) } } }) }
      }
    };
    require('../wps-js/wps-search-adapter.js');
    const ext = global.WpsSearchHost.invoke('doc.extractSegments', { body: false, tables: false, headersFooters: false, textBoxes: false, footnotes: true });
    assert.equal(ext.segments.length, 1);
    global.WpsSearchHost.invoke('doc.annotateMatches', {
      matches: [{ segmentId: ext.segments[0].id, start: 0, length: 7 }],
      action: { type: 'highlight', color: 'none' }
    });
    assert.equal(lastHlSet, 0);
    delete global.Application;
  });

  it('WPS skips stale search hits and only restores successfully highlighted ranges', (t) => {
    let text = 'cat cat\r';
    const writes = [];
    let blocked = false;
    let originalColor = 3;
    function range(start = 0, end = text.length) {
      return {
        Start: start, End: end,
        get Text() { return text.slice(this.Start, this.End); },
        get Duplicate() { return range(this.Start, this.End); },
        SetRange(s, e) { this.Start = s; this.End = e; },
        get HighlightColorIndex() { return originalColor; },
        set HighlightColorIndex(value) {
          if (blocked) throw new Error('locked range');
          writes.push([this.Start, value]);
          originalColor = value;
        }
      };
    }
    global.Application = { ActiveDocument: {
      Name: 'synthetic.docx', Paragraphs: { Count: 1, Item: () => ({ Range: range() }) }
    } };
    t.after(() => { delete global.Application; });
    require('../wps-js/wps-search-adapter.js');
    const invoke = global.WpsSearchHost.invoke;
    const { segments } = invoke('doc.extractSegments', {
      tables: false, headersFooters: false, textBoxes: false, footnotes: false
    });
    const { matches } = Engine.runSearch(segments, { mode: 'regex', query: 'cat' });
    assert.equal(matches.length, 2);
    text = 'dog cat\r';
    assert.equal(invoke('doc.highlightMatches', { matches, color: 'yellow' }).count, 1);
    assert.equal(invoke('doc.clearTempHighlights', {}).count, 1);
    assert.deepEqual(writes, [[4, 7], [4, 3]]);
    const action = { type: 'highlight', color: 'none' };
    assert.deepEqual(invoke('doc.annotateMatches', { matches, action }), { count: 1, skipped: 1 });
    assert.deepEqual(writes.pop(), [4, 0]);
    blocked = true;
    assert.equal(invoke('doc.highlightMatches', { matches, color: 'yellow' }).count, 0);
    blocked = false;
    assert.equal(invoke('doc.clearTempHighlights', {}).count, 0);
    for (originalColor of [9999999, undefined]) {
      assert.equal(invoke('doc.highlightMatches', { matches, color: 'yellow' }).count, 0);
      assert.equal(invoke('doc.clearTempHighlights', {}).count, 0);
    }
    const legacy = [{ segmentId: matches[0].segmentId, start: 0, length: 3, oldText: 'cat' }];
    assert.deepEqual(invoke('doc.annotateMatches', { matches: legacy, action }), { count: 0, skipped: 1 });
    assert.deepEqual(writes, [[4, 7], [4, 3]]);
  });

  function syntheticWps(t, extraStoryLength = 0) {
    const fixture = installSyntheticWps(extraStoryLength);
    // Each synthetic application owns a separate set of live document ranges.
    const modulePath = require.resolve('../wps-js/wps-search-adapter.js');
    delete require.cache[modulePath];
    t.after(() => {
      delete require.cache[modulePath];
      delete global.Application;
      delete global.WpsSearchHost;
    });
    require(modulePath);
    const invoke = global.WpsSearchHost.invoke;
    const scan = (scope = {}) => Engine.runSearch(invoke('doc.extractSegments', scope).segments,
      { mode: 'regex', query: '甲方' }).matches;
    const select = m => invoke('doc.selectMatch', { ...m, expectedText: m.matchText });
    const replace = m => invoke('doc.replaceMatches', { replacements: Engine.buildReplacePlan([m], '乙方') });
    return { ...fixture, scan, select, replace, invoke };
  }

  it('WPS clips both selection edges and skips only the edited duplicate across two paragraphs', t => {
    const { first, app, scan, select, replace, invoke } = syntheticWps(t);
    first.text = '甲方外😀甲方+甲方。\r😀甲方+甲方。外甲方\r';
    const split = first.text.indexOf('\r') + 1;
    app.Selection = {
      Start: 3, End: first.text.length - 4,
      Paragraphs: { Count: 2, Item: i => ({ Range: i === 1 ? first.Range(0, split) : first.Range(split) }) }
    };
    const hits = scan({ selectionOnly: true });
    assert.deepEqual(hits.map(m => m.start), [2, 5, 2, 5]);
    for (const hit of hits) assert.equal(select(hit).ok, true);
    assert.deepEqual(first.selected, [5, 8, 14, 17]);
    first.text = first.text.replace('+甲方', '+丙方');
    assert.equal(select(hits[1]).ok, false);
    assert.equal(replace(hits[1]).skipped, 1);
    assert.deepEqual(first.writes, []);
    const colors = () => [0, 5, 8, 14, 17, 21].map(pos => first.Range(pos, pos + 2).HighlightColorIndex);
    assert.equal(invoke('doc.highlightMatches', { matches: hits }).count, 3);
    assert.deepEqual(colors(), [3, 7, 3, 7, 7, 3]);
    assert.equal(invoke('doc.clearTempHighlights').count, 3);
    assert.deepEqual(colors(), [3, 3, 3, 3, 3, 3]);
    const replacements = Engine.buildReplacePlan(hits, '乙方');
    assert.deepEqual(invoke('doc.replaceMatches', { replacements }), { count: 3, skipped: 1 });
    assert.equal(first.text, '甲方外😀乙方+丙方。\r😀乙方+乙方。外甲方\r');
  });

  it('WPS stops a batch instead of scanning and replacing text in a newly active document', t => {
    const { first, second, app, scan, replace, invoke } = syntheticWps(t);
    invoke('doc.beginUndoGroup', {});
    try {
      assert.equal(replace(scan()[0]).count, 1);
      app.ActiveDocument = second;
      assert.throws(() => replace(scan()[0]), /Active document changed/);
      assert.deepEqual(second.writes, []);
    } finally {
      invoke('doc.endUndoGroup', {});
    }
    assert.equal(replace(scan()[0]).count, 1);
    assert.equal(first.text, second.text);
    invoke('doc.beginUndoGroup', {});
    app.ActiveDocument = null;
    invoke('doc.endUndoGroup', {});
    app.ActiveDocument = first;
    assert.equal(scan().length, 1);
  });

  it('WPS skips a hit that becomes unreadable without changing the other occurrence', t => {
    const { first, scan, select, replace } = syntheticWps(t);
    const hit = scan()[1];
    first.blockedStart = hit.start;
    assert.deepEqual(select(hit), { ok: false });
    assert.deepEqual(replace(hit), { count: 0, skipped: 1 });
    assert.deepEqual(first.writes, []);
  });

  it('WPS keeps first, odd and even header/footer hits in their nonzero story ranges', t => {
    const { first, app, makeDocument, scan, select, replace, invoke } = syntheticWps(t);
    const section = {};
    first.Sections = { Count: 1, Item: () => section };
    const parts = [];
    for (const [kind, types, prefix, seek] of [
      ['Headers', [7, 10, 6], 'hdr', 9], ['Footers', [9, 11, 8], 'ftr', 10]
    ]) {
      const entries = types.map((storyType, index) => {
        const origin = 19 + parts.length * 11;
        const part = makeDocument(kind + index, origin);
        part.storyType = storyType;
        parts.push({ part, origin, seek, id: `${prefix}:1:${index + 1}:1@` });
        return { Exists: true, Range: part };
      });
      section[kind] = { Item: i => entries[i - 1] };
    }
    const hits = scan({ body: false, headersFooters: true });
    assert.equal(hits.length, 12);
    for (const { part, origin, seek, id } of parts) {
      const [valid, stale] = hits.filter(m => m.segmentId.startsWith(id));
      assert.equal(select(stale).ok, true);
      assert.equal(app.ActiveWindow.ActivePane.View.SeekView, seek, id);
      assert.deepEqual(part.selected, [origin + 5]);
      part.text = '😀甲方+丙方。\r';
      assert.equal(select(stale).ok, false);
      assert.equal(replace(stale).skipped, 1);
      assert.deepEqual(part.writes, []);
      assert.equal(invoke('doc.highlightMatches', { matches: [valid, stale] }).count, 1);
      assert.equal(part.Range(origin + 2, origin + 4).HighlightColorIndex, 7);
      assert.equal(part.Range(origin + 5, origin + 7).HighlightColorIndex, 3);
      assert.equal(first.Range(2, 4).HighlightColorIndex, 3);
      assert.equal(invoke('doc.clearTempHighlights').count, 1);
      assert.equal(part.Range(origin + 2, origin + 4).HighlightColorIndex, 3);
      assert.equal(replace(valid).count, 1);
      assert.equal(part.text, '😀乙方+丙方。\r');
    }
    assert.equal(select(scan({ headersFooters: false })[0]).ok, true);
    assert.equal(app.ActiveWindow.ActivePane.View.SeekView, 0);
    assert.deepEqual(first.writes, []);
  });

  it('WPS restores temporary highlights only in their active document, even after another scan', t => {
    const { first, second, app, scan, invoke } = syntheticWps(t);
    const highlight = () => invoke('doc.highlightMatches', { matches: [scan()[0]], color: 'yellow' });
    assert.equal(highlight().count, 1);
    app.ActiveDocument = second;
    assert.deepEqual(invoke('doc.clearTempHighlights', {}), { count: 0, remainingHighlights: 1 });
    assert.equal(highlight().count, 1);
    assert.equal(first.Range(2, 4).HighlightColorIndex, 7);
    assert.deepEqual(invoke('doc.clearTempHighlights', {}), { count: 1, remainingHighlights: 1 });
    assert.equal(second.Range(2, 4).HighlightColorIndex, 3);
    app.ActiveDocument = first;
    assert.deepEqual(invoke('doc.clearTempHighlights', {}), { count: 1, remainingHighlights: 0 });
    assert.equal(first.Range(2, 4).HighlightColorIndex, 3);
    assert.equal(highlight().count, 1);
    first.closed = true;
    app.ActiveDocument = second;
    scan();
    first.closed = false;
    app.ActiveDocument = first;
    assert.equal(invoke('doc.clearTempHighlights', {}).count, 0);
    assert.equal(first.Range(2, 4).HighlightColorIndex, 7);
  });

  it('WPS keeps original colors across Save As but rejects stale hits and batch scans', t => {
    const { first, second, app, scan, invoke, select, replace } = syntheticWps(t);
    const clear = () => invoke('doc.clearTempHighlights');
    const mark = (color = 'yellow') => invoke('doc.highlightMatches', { matches: scan(), color });
    const colors = doc => [2, 5].map(i => doc.Range(i, i + 2).HighlightColorIndex);
    for (const useId of [false, true]) {
      first.DocID = useId ? 101 : 0;
      second.DocID = useId ? 102 : 0;
      first.FullName = '';
      first.Range(5, 7).HighlightColorIndex = 4;
      second.FullName = '/test/另存 #1 %20.docx';
      const hits = scan();
      assert.equal(invoke('doc.highlightMatches', { matches: hits }).count, 2);
      invoke('doc.beginUndoGroup', {});
      try {
        first.FullName = second.FullName;
        assert.throws(() => scan(), /Active document changed/);
      } finally {
        invoke('doc.endUndoGroup', {});
      }
      assert.throws(() => select(hits[0]), /Active document changed/);
      assert.throws(() => replace(hits[1]), /Active document changed/);
      app.ActiveDocument = second;
      assert.deepEqual(clear(), { count: 0, remainingHighlights: 2 });
      assert.deepEqual(colors(second), [3, 3]);
      // Linux WPS returns a new wrapper for the same document on each access.
      app.ActiveDocument = useId ? new Proxy(first, {}) : first;
      assert.deepEqual(colors(first), [7, 7]);
      assert.deepEqual(clear(), { count: 2, remainingHighlights: 0 });
      assert.deepEqual(colors(first), [3, 4]);
      assert.equal(mark().count, 2);
      first.FullName = '/test/another.docx';
      assert.deepEqual(mark('red'), { count: 2, remainingHighlights: 2 });
      assert.deepEqual(colors(first), [6, 6]);
      assert.deepEqual(clear(), { count: 2, remainingHighlights: 0 });
      assert.deepEqual(colors(first), [3, 4]);
    }
  });

  it('WPS reports partial clears and retries only outstanding highlights after a host error', t => {
    const { first, second, app, scan, invoke, replace } = syntheticWps(t);
    first.Name = second.Name;
    first.DocID = 101;
    second.DocID = 102;
    app.ScreenUpdating = first.TrackRevisions = true;
    first.Range(5, 7).HighlightColorIndex = 4;
    const clear = () => invoke('doc.clearTempHighlights');
    assert.equal(invoke('doc.highlightMatches', { matches: scan(), color: 'yellow' }).count, 2);
    first.busyRead = 2;
    app.ActiveDocument = second;
    const item = app.Documents.Item;
    app.Documents.Item = () => { throw new Error('Document list unavailable'); };
    scan();
    app.Documents.Item = item;
    first.DocID = 0; // The inactive document temporarily stops reporting its ID.
    assert.deepEqual(clear(), { count: 0, remainingHighlights: 2 });
    first.DocID = 101;
    assert.deepEqual(clear(), { count: 0, remainingHighlights: 2 });
    app.ActiveDocument = first;
    assert.throws(clear, /高亮|highlight/i);
    assert.equal(app.ScreenUpdating, true);
    assert.equal(first.TrackRevisions, true);
    delete first.busyRead;
    assert.equal(first.Range(2, 4).HighlightColorIndex, 7);
    assert.equal(first.Range(5, 7).HighlightColorIndex, 4);
    first.Range(5, 7).HighlightColorIndex = 6;
    const matches = scan();
    first.busyWrite = 2;
    assert.throws(() => invoke('doc.highlightMatches', { matches }), /高亮|highlight/i);
    assert.throws(() => replace(matches[0]), /高亮|highlight/i);
    delete first.busyWrite;
    first.ignoredWrite = 2;
    assert.throws(clear, /高亮|highlight/i);
    delete first.ignoredWrite;
    assert.deepEqual(clear(), { count: 1, remainingHighlights: 0 });
    assert.deepEqual(clear(), { count: 0, remainingHighlights: 0 });
    assert.equal(first.Range(2, 4).HighlightColorIndex, 3);
    assert.equal(first.Range(5, 7).HighlightColorIndex, 6);
    assert.equal(second.Range(2, 4).HighlightColorIndex, 3);
    assert.deepEqual(first.writes, []);
    assert.equal(app.ScreenUpdating, true);
    assert.equal(first.TrackRevisions, true);
  });

  it('WPS keeps pending colors in two documents through paired read and write failures', t => {
    const { invoke, scan } = syntheticWps(t);
    const faults = [null, 'busyRead', 'busyWrite', 'ignoredWrite'];
    const clear = () => invoke('doc.clearTempHighlights');
    const mark = () => invoke('doc.highlightMatches', { matches: scan(), color: 'yellow' });
    const ranges = doc => [doc.Range(2, 4), doc.Range(5, 7)];
    const colors = doc => ranges(doc).map(r => r.HighlightColorIndex);
    const paint = (doc, values) => ranges(doc).forEach((r, i) => { r.HighlightColorIndex = values[i]; });
    let cases = 0;
    for (const op of ['clear', 'highlight', 'permanent', 'replace', 'batch'])
    for (const left of faults) for (const right of faults) {
      // The fixture has one start offset per failure type.
      if (left === right) continue;
      for (const rollback of [false, true]) for (const useId of [false, true])
      for (const original of [[0, 3], [4, 0], [3, 4], [4, 3]]) {
        const { first: a, second: b, app } = installSyntheticWps();
        a.Name = b.Name;
        a.DocID = useId ? 43 : 0;
        b.DocID = useId ? 44 : 0;
        app.ScreenUpdating = a.TrackRevisions = b.TrackRevisions = true;
        paint(a, original);
        paint(b, [8, 9]);
        assert.equal(mark().count, 2);
        const arm = () => { if (left) a[left] = 2; if (right) a[right] = 5; };
        const reset = () => { if (left) delete a[left]; if (right) delete a[right]; };
        arm();
        app.ActiveDocument = b;
        const item = app.Documents.Item;
        app.Documents.Item = () => { throw new Error('Host busy'); };
        assert.equal(mark().remainingHighlights, 4);
        app.Documents.Item = item;
        app.ActiveDocument = a;
        const matches = scan();
        let ended = 0;
        app.UndoRecord = {
          StartCustomRecord() {},
          EndCustomRecord() {
            ended++;
            if (rollback) { reset(); paint(a, [7, 7]); arm(); }
          }
        };
        if (op === 'batch') invoke('doc.beginUndoGroup');
        try {
          assert.throws(() => {
            if (op === 'clear') clear();
            else if (op === 'highlight') mark();
            else if (op === 'permanent') invoke('doc.annotateMatches', { matches, action: { type: 'highlight', color: 'red' } });
            else invoke('doc.replaceMatches', { replacements: Engine.buildReplacePlan(matches, '乙方') });
          }, { name: 'HighlightRestoreError' });
        } finally { if (op === 'batch') invoke('doc.endUndoGroup'); }
        assert.equal(ended, 1);
        delete app.UndoRecord;
        reset();
        const pending = [left, right].map(f => !!f || rollback);
        assert.deepEqual(colors(a), original.map((c, i) => pending[i] ? 7 : c));
        assert.deepEqual(colors(b), [7, 7]);
        ranges(a).forEach((r, i) => { if (!pending[i]) r.HighlightColorIndex = 6; });
        assert.deepEqual(clear(), { count: pending.filter(Boolean).length, remainingHighlights: 2 });
        assert.equal(clear().count, 0);
        app.ActiveDocument = b;
        assert.deepEqual(clear(), { count: 2, remainingHighlights: 0 });
        assert.deepEqual(colors(a), original.map((c, i) => pending[i] ? c : 6));
        assert.deepEqual(colors(b), [8, 9]);
        assert.ok(!a.writes.length && !b.writes.length && a.TrackRevisions && b.TrackRevisions && app.ScreenUpdating);
        cases++;
      }
    }
    assert.equal(cases, 960);
  });

  it('WPS retries writes rolled back when the host closes a failed undo record', t => {
    const { first, app, scan, invoke, replace } = syntheticWps(t);
    const matches = scan();
    const a = first.Range(2, 4), b = first.Range(5, 7);
    b.HighlightColorIndex = 4;
    let ends = 0;
    app.UndoRecord = {
      StartCustomRecord() {},
      EndCustomRecord() {
        ends++;
        if (first.busyWrite === 2) b.HighlightColorIndex = 7;
      }
    };
    for (const op of ['clear', 'highlight', 'replace', 'batch']) {
      const highlight = () => invoke('doc.highlightMatches', { matches, color: 'yellow' });
      const clear = () => invoke('doc.clearTempHighlights');
      assert.equal(highlight().count, 2);
      first.busyWrite = 2;
      const before = ends;
      if (op === 'batch') invoke('doc.beginUndoGroup');
      try {
        assert.throws(op === 'clear' ? clear : op === 'highlight' ? highlight : () => replace(matches[0]), /高亮|highlight/i);
      } finally {
        if (op === 'batch') invoke('doc.endUndoGroup');
      }
      assert.equal(ends, before + 1);
      assert.equal(a.HighlightColorIndex, 7);
      assert.equal(b.HighlightColorIndex, 7);
      delete first.busyWrite;
      assert.deepEqual(clear(), { count: 2, remainingHighlights: 0 });
      assert.equal(a.HighlightColorIndex, 3);
      assert.equal(b.HighlightColorIndex, 4);
      assert.deepEqual(first.writes, []);
    }
  });

  it('WPS clears only temporary portions of a hit after manual edits and retries safely', t => {
    const { first: doc, app, scan, invoke } = syntheticWps(t);
    const mark = () => invoke('doc.highlightMatches', { matches: scan() });
    const clear = () => invoke('doc.clearTempHighlights');
    const colors = () => [2, 3, 5, 6].map(i => doc.Range(i, i + 1).HighlightColorIndex);
    doc.Range(5, 7).HighlightColorIndex = 4;
    assert.equal(mark().count, 2);
    doc.Range(2, 4).HighlightColorIndex = 6;
    doc.Range(5, 6).HighlightColorIndex = 2;
    assert.deepEqual(clear(), { count: 1, remainingHighlights: 0 });
    assert.deepEqual(colors(), [6, 6, 2, 4]);
    assert.equal(clear().count, 0);

    for (const fault of ['busyRead', 'ignoredWrite', 'locked', 'rollback']) {
      doc.Range(2, 4).HighlightColorIndex = 3;
      doc.Range(5, 7).HighlightColorIndex = 4;
      assert.equal(mark().count, 2);
      doc.Range(2, 3).HighlightColorIndex = 6;
      doc.Range(6, 7).HighlightColorIndex = 0;
      if (fault === 'rollback') app.UndoRecord = {
        StartCustomRecord() {},
        EndCustomRecord() { doc.Range(3, 4).HighlightColorIndex = 7; }
      };
      else doc[fault] = 3;
      assert.throws(clear, { name: 'HighlightRestoreError' });
      delete doc[fault];
      delete app.UndoRecord;
      assert.deepEqual(colors(), [6, 7, 4, 0]);
      doc.Range(2, 3).HighlightColorIndex = 5;
      assert.deepEqual(clear(), { count: 1, remainingHighlights: 0 });
      assert.deepEqual(colors(), [5, 3, 4, 0]);
    }
    assert.deepEqual(doc.writes, []);
  });

  it('WPS restores separated temporary spans in a mixed hit once and keeps the new colors', t => {
    const { first: doc, invoke, scan } = syntheticWps(t);
    const hits = scan();
    const match = { ...hits[0], length: 5, end: 7, matchText: '甲方+甲方' };
    const colors = () => [2, 3, 4, 5, 6].map(i => doc.Range(i, i + 1).HighlightColorIndex);
    assert.equal(invoke('doc.highlightMatches', { matches: [match], color: 'blue' }).count, 1);
    doc.Range(3, 4).HighlightColorIndex = 6;
    doc.Range(5, 6).HighlightColorIndex = 0;
    assert.deepEqual(colors(), [2, 6, 2, 0, 2]);
    assert.deepEqual(invoke('doc.clearTempHighlights'), { count: 1, remainingHighlights: 0 });
    assert.deepEqual(colors(), [3, 6, 3, 0, 3]);
  });

  it('WPS skips rolled-back or ignored highlights and preserves later manual colors', t => {
    const { first, app, scan, invoke } = syntheticWps(t);
    const matches = scan();
    const a = first.Range(2, 4), b = first.Range(5, 7);
    b.HighlightColorIndex = 4;
    app.UndoRecord = {
      StartCustomRecord() {},
      EndCustomRecord() {
        if (first.busyWrite === 2) b.HighlightColorIndex = 4;
      }
    };
    const highlight = () => invoke('doc.highlightMatches', { matches });
    const clear = () => invoke('doc.clearTempHighlights');
    first.busyWrite = 2;
    assert.deepEqual(highlight(), { count: 0, remainingHighlights: 0 });
    delete first.busyWrite;
    b.HighlightColorIndex = 6;
    assert.deepEqual(clear(), { count: 0, remainingHighlights: 0 });
    assert.equal(b.HighlightColorIndex, 6);
    first.ignoredWrite = 5;
    assert.deepEqual(highlight(), { count: 1, remainingHighlights: 1 });
    delete first.ignoredWrite;
    b.HighlightColorIndex = 5;
    assert.deepEqual(clear(), { count: 1, remainingHighlights: 0 });
    assert.equal(a.HighlightColorIndex, 3);
    assert.equal(b.HighlightColorIndex, 5);
  });

  it('WPS excludes locked hits before grouped edits and separates clearing from the replacement undo', t => {
    const { first, app, scan, invoke } = syntheticWps(t);
    const matches = scan();
    const color = i => first.Range(i, i + 2).HighlightColorIndex;
    const clear = () => invoke('doc.clearTempHighlights');
    first.locked = 2;
    assert.deepEqual(invoke('doc.highlightMatches', { matches }), { count: 1, remainingHighlights: 1 });
    assert.deepEqual([color(2), color(5)], [3, 7]);
    const records = [];
    app.UndoRecord = {
      StartCustomRecord(label) { records.push([label, color(5)]); },
      EndCustomRecord() { records.at(-1).push(color(5)); }
    };
    invoke('doc.beginUndoGroup', { label: 'two rules' });
    try {
      const replacements = Engine.buildReplacePlan(matches, '乙方');
      assert.deepEqual(invoke('doc.replaceMatches', { replacements }), { count: 1, skipped: 1 });
      assert.deepEqual(invoke('doc.replaceMatches', { replacements: Engine.buildReplacePlan(scan(), '丙方') }),
        { count: 0, skipped: 1 });
    } finally { invoke('doc.endUndoGroup'); }
    assert.deepEqual(records, [['清除临时搜索高亮', 7, 3], ['two rules', 3, 3]]);
    assert.equal(first.text, '😀甲方+乙方。\r');
    assert.deepEqual(first.writes, [5]);
    assert.deepEqual(clear(), { count: 0, remainingHighlights: 0 });
    const locked = scan();
    for (const type of ['highlight', 'comment', 'bold', 'color']) {
      assert.deepEqual(invoke('doc.annotateMatches', { matches: locked, action: { type, color: 'red' } }),
        { count: 0, skipped: 1 });
    }
    first.locked = 3; // The match also crosses this one-character control.
    assert.equal(invoke('doc.highlightMatches', { matches: locked }).count, 0);
    delete first.locked;
    assert.equal(invoke('doc.highlightMatches', { matches: locked }).count, 1);
    records.length = 0;
    assert.equal(invoke('doc.replaceMatches', { replacements: Engine.buildReplacePlan(locked, '丙方') }).count, 1);
    assert.deepEqual(records.map(r => r[0]), ['清除临时搜索高亮', '增强搜索替换']);
    assert.equal(first.text, '😀丙方+乙方。\r');
  });

  it('WPS requests layout after restoring screen updates without moving the selection', t => {
    const { first, app, scan, invoke } = syntheticWps(t);
    const range = first.Range(5, 7);
    app.Selection = Object.freeze({ Range: range });
    app.ScreenUpdating = true;
    const reads = [];
    app.ActiveWindow.GetPoint = current => {
      reads.push([current === range, current.HighlightColorIndex, app.ScreenUpdating]);
      throw new Error('Window hidden');
    };
    const matches = scan();
    invoke('doc.highlightMatches', { matches, color: 'yellow' });
    assert.equal(invoke('doc.clearTempHighlights').count, 2);
    assert.deepEqual(reads, [[true, 7, true], [true, 3, true]]);
    assert.deepEqual(first.selected, []);
    app.ScreenUpdating = false;
    invoke('doc.highlightMatches', { matches });
    invoke('doc.clearTempHighlights');
    assert.equal(reads.length, 2);
    assert.equal(app.ScreenUpdating, false);
  });

  it('WPS permanent highlights survive Clear and leave temporary colors in other documents alone', t => {
    const { first, second, app, scan, invoke } = syntheticWps(t);
    first.Name = second.Name;
    first.DocID = 101;
    second.DocID = 102;
    const colors = d => [d.Range(2, 4).HighlightColorIndex, d.Range(5, 7).HighlightColorIndex];
    const clear = () => invoke('doc.clearTempHighlights');
    const mark = () => invoke('doc.highlightMatches', { matches: scan(), color: 'yellow' });
    const annotate = matches => invoke('doc.annotateMatches', { matches, action: { type: 'highlight', color: 'red' } });
    app.ActiveDocument = second;
    mark();
    app.ActiveDocument = first;
    first.Range(5, 7).HighlightColorIndex = 4;
    mark();
    const stale = scan();
    const hits = scan();
    assert.equal(annotate(stale).skipped, 2);
    assert.deepEqual(colors(first), [7, 7], 'A stale operation should keep the temporary colors');
    first.busyWrite = 2;
    assert.throws(() => annotate(hits), e => e.name === 'HighlightRestoreError');
    assert.deepEqual(colors(first), [7, 4], 'Do not apply the new color if a restore failed');
    delete first.busyWrite;
    const result = annotate([hits[0]]);
    assert.equal(result.count, 1);
    assert.equal(result.skipped, 0);
    assert.equal(result.remainingHighlights, 2);
    assert.deepEqual(clear(), { count: 0, remainingHighlights: 2 });
    assert.deepEqual(colors(first), [6, 4]);
    assert.deepEqual(colors(second), [7, 7]);
    app.ActiveDocument = second;
    assert.deepEqual(clear(), { count: 2, remainingHighlights: 0 });
    assert.deepEqual(colors(second), [3, 3]);
    assert.deepEqual(colors(first), [6, 4]);
  });

  it('WPS reports permanent colors after a rejected write or an undo rollback', t => {
    const { first, app, scan, invoke } = syntheticWps(t);
    app.ScreenUpdating = first.TrackRevisions = true;
    const a = first.Range(2, 4), b = first.Range(5, 7);
    const annotate = () => invoke('doc.annotateMatches', {
      matches: scan(), action: { type: 'highlight', color: 'red' }
    });
    first.ignoredWrite = 2;
    assert.deepEqual(annotate(), { count: 1, skipped: 1 });
    assert.equal(a.HighlightColorIndex, 3);
    assert.equal(b.HighlightColorIndex, 6);
    b.HighlightColorIndex = 4;
    app.UndoRecord = { StartCustomRecord() {}, EndCustomRecord() { b.HighlightColorIndex = 4; } };
    assert.deepEqual(annotate(), { count: 0, skipped: 2 });
    assert.equal(a.HighlightColorIndex, 3);
    assert.equal(b.HighlightColorIndex, 4);
    delete app.UndoRecord;
    delete first.ignoredWrite;
    invoke('doc.highlightMatches', { matches: scan(), color: 'red' });
    first.busyWrite = 2;
    assert.throws(annotate, e => e.name === 'HighlightRestoreError');
    delete first.busyWrite;
    const result = annotate();
    assert.equal(result.count, 2);
    assert.equal(result.skipped, 0);
    assert.equal(invoke('doc.clearTempHighlights').count, 0);
    assert.equal(a.HighlightColorIndex, 6);
    assert.equal(b.HighlightColorIndex, 6);
    assert.equal(app.ScreenUpdating, true);
    assert.equal(first.TrackRevisions, true);
  });

  it('WPS leaves a mixed-color duplicate intact when highlighting the other match', t => {
    const { first, scan, invoke } = syntheticWps(t);
    first.Range(2, 3).HighlightColorIndex = 4;
    const colors = () => [2, 3, 5, 6].map(i => first.Range(i, i + 1).HighlightColorIndex);
    assert.equal(invoke('doc.highlightMatches', { matches: scan(), color: 'yellow' }).count, 1);
    assert.deepEqual(colors(), [4, 3, 7, 7]);
    assert.equal(invoke('doc.clearTempHighlights').count, 1);
    assert.deepEqual(colors(), [4, 3, 3, 3]);
  });

  it('WPS replacement restores only its document and preserves Esc for the other document', t => {
    const { first, second, app, scan, invoke, replace } = syntheticWps(t);
    const highlight = () => invoke('doc.highlightMatches', { matches: [scan()[0]], color: 'yellow' });
    assert.equal(highlight().remainingHighlights, 1);
    app.ActiveDocument = second;
    assert.equal(highlight().remainingHighlights, 2);
    assert.deepEqual(replace(scan()[0]), { count: 1, skipped: 0, remainingHighlights: 1 });
    assert.equal(first.Range(2, 4).HighlightColorIndex, 7);
    assert.equal(second.Range(2, 4).HighlightColorIndex, 3);
    app.ActiveDocument = first;
    assert.deepEqual(invoke('doc.clearTempHighlights', {}), { count: 1, remainingHighlights: 0 });
    assert.equal(first.Range(2, 4).HighlightColorIndex, 3);
  });

  it('WPS rejects a different document with the same name and no usable DocID', t => {
    const { first, second, app, scan, select, replace, invoke } = syntheticWps(t);
    first.DocID = second.DocID = 0;
    second.Name = first.Name;
    first.FullName = second.FullName = '/test/range.docx';
    const hit = scan()[0];
    invoke('doc.beginUndoGroup', {});
    try {
      app.ActiveDocument = second;
      assert.throws(() => scan(), /Active document changed/);
    } finally {
      invoke('doc.endUndoGroup', {});
    }
    assert.throws(() => select(hit), /Active document changed/);
    assert.throws(() => replace(hit), /Active document changed/);
    assert.deepEqual(second.writes, []);
  });

  it('WPS resolves a valid duplicate by its visible prefix when hidden codes shift both hits', t => {
    const { first, scan, select, replace } = syntheticWps(t, 3);
    const hit = scan()[1];
    assert.deepEqual(select(hit), { ok: true });
    assert.deepEqual(first.selected, [8]);
    assert.deepEqual(replace(hit), { count: 1, skipped: 0 });
    assert.equal(first.text, '😀甲方+乙方。\r');
  });

  it('WPS cannot reuse a previous scan after switching documents and previewing a batch', t => {
    const { first, second, app, scan, select, replace } = syntheticWps(t);
    const old = scan()[1];
    app.ActiveDocument = second;
    assert.throws(() => replace(old), /Active document changed/);
    const current = scan()[1];
    assert.deepEqual(select(old), { ok: false });
    assert.deepEqual(replace(old), { count: 0, skipped: 1 });
    assert.deepEqual(second.selected, []);
    assert.deepEqual(second.writes, []);
    assert.deepEqual(select(current), { ok: true });
    assert.deepEqual(replace(current), { count: 1, skipped: 0 });
    assert.deepEqual(second.selected, [5]);
    assert.equal(second.text, '😀甲方+乙方。\r');
    assert.equal(first.text, '😀甲方+甲方。\r');
  });

  it('WPS does not redirect stale matches to identical text near hidden field codes', t => {
    const { first, scan, select, replace } = syntheticWps(t, 4);
    const [valid, stale] = scan();
    first.text = '😀甲方+丙方。\r';
    assert.deepEqual(select(stale), { ok: false });
    assert.deepEqual(replace(stale), { count: 0, skipped: 1 });
    assert.deepEqual(first.selected, []);
    assert.deepEqual(first.writes, []);
    assert.deepEqual(replace(valid), { count: 1, skipped: 0 });
    assert.equal(first.text, '😀乙方+丙方。\r');
  });

  it('exports deduplicated TXT and CSV cleanly (with formula-injection guard)', () => {
    const res = Engine.runSearch(SAMPLE_SEGMENTS, { mode: 'regex', query: '\\d+' });
    const csv = Engine.exportMatches(res.matches, 'csv', { dedupe: true });
    assert.ok(csv.startsWith('Location,Page,Match,Context'));
    assert.ok(csv.includes('13912345678'));
    const csvFormula = Engine.exportMatches([{ locationLabel: 'P1', page: 1, matchText: '=SUM(A1)', before: '', after: '' }], 'csv', {});
    assert.ok(csvFormula.includes("\"'=SUM(A1)\""));
  });

  it('matches Rust core parity (sc-tc 實現/為什麼, \\money ¥10000, [^\\zh], \\K group index, $c2n 亿, boolean overlap & self-NEAR)', () => {
    const segs = [
      { id: 'p1', storyType: 'body', locationLabel: 'P1', page: 1, styleName: '', text: '金额 ¥10000，實現目標，為什麼最後在這裡恢復聯繫，barfoobar，only one foo', runs: [] }
    ];
    assert.equal(Engine.runSearch(segs, { mode: 'regex', query: '\\money' }).matches[0].matchText, '¥10000');
    assert.ok(Engine.runSearch(segs, { mode: 'regex', query: '[^\\zh]+' }).matches.some(m => m.matchText.includes('¥10000')));
    assert.equal(Engine.runSearch(segs, { mode: 'fuzzy', query: '实现目标', scTcEquiv: true, fuzzyDistance: 0 }).matches.length, 1);
    assert.equal(Engine.runSearch(segs, { mode: 'fuzzy', query: '为什么最后在这里恢复联系', scTcEquiv: true, fuzzyDistance: 0 }).matches.length, 1);
    const kRes = Engine.runSearch(segs, { mode: 'regex', query: '(bar)(foo)\\K(bar)' });
    assert.equal(kRes.matches.length, 1);
    assert.deepEqual(kRes.matches[0].groups, ['bar', 'foo', 'bar']);
    assert.equal(Engine.runSearch(segs, { mode: 'boolean', query: 'foo NEAR/5 foo' }).matches.length, 0);
    assert.equal(Engine.runSearch(SAMPLE_SEGMENTS, { mode: 'boolean', query: '(甲方 NEAR/15 违约) AND 违约', scTcEquiv: true }).matches.length, 1);
    const rPlan = Engine.buildReplacePlan([{ segmentId: 'p1', start: 0, end: 5, matchText: '一万零十二 一亿零五万 壹佰贰拾', groups: [] }], '$c2n(0)');
    assert.equal(rPlan[0].newText, '10012 100050000 120');
    assert.equal(Engine.validateQuery({ mode: 'regex', query: '[unclosed' }).valid, false);
  });
});
