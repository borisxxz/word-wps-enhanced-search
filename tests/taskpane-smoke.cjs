// Optional offline task-pane smoke. Use an isolated Microsoft Edge instance and the bundled mock document.
const { chromium } = require(process.env.PW_LIB || 'playwright');
const { pathToFileURL } = require('node:url');
const path = require('node:path');
const assert = require('node:assert/strict');
const installSyntheticWps = require('./synthetic-wps.cjs');
const paneUrl = pathToFileURL(path.resolve(__dirname, '../core/ui/index.html')).href;
const packagedWps = process.argv.includes('--packaged-wps');
const wpsUrl = packagedWps
  ? pathToFileURL(path.resolve(__dirname, '../dist/wps-js/EnhancedSearch_1.0.0/taskpane.html')).href
  : paneUrl;

async function checkSearchViewport(page, lang, width, height) {
  const size = `${lang} ${width}x${height}`;
  const results = page.locator('#resultsList');
  assert.equal(await results.locator('.empty-box').count(), 1);
  assert.equal(await results.evaluate(el => el.scrollHeight <= el.clientHeight + 1), true,
    `${size} empty results message needs scrolling`);
  for (const [key, id] of [['f', 'txtQuery'], ['h', 'txtReplace']]) {
    // Exercise the event delivered to the pane for Command on macOS. OS-level
    // interception can only be checked in a real macOS WPS session.
    await page.focus(key === 'f' ? '#txtReplace' : '#txtQuery');
    await page.keyboard.press('Meta+' + key);
    assert.equal(await page.evaluate(() => document.activeElement.id), id, size + ' Meta+' + key);
    // Scrolling with the mouse does not blur the focused input.
    await page.focus('#' + id);
    await page.locator('.search-controls-scroll').evaluate((el, key) => {
      el.scrollTop = key === 'f' ? el.scrollHeight : 0;
    }, key);
    await page.keyboard.press('Control+' + key);
    const bounds = await page.locator('#' + id).evaluate(el => {
      const box = el.getBoundingClientRect();
      const scroller = el.closest('.search-controls-scroll');
      const view = scroller.getBoundingClientRect();
      const label = el.labels[0].getBoundingClientRect();
      return { focus: document.activeElement.id, label: label.top, top: view.top, field: box.bottom,
        bottom: view.bottom, scrollTop: scroller.scrollTop };
    });
    assert.ok(bounds.focus === id && bounds.label >= bounds.top && bounds.field <= bounds.bottom,
      `${size} Ctrl+${key} should reveal the whole field ${JSON.stringify(bounds)}`);
  }
  // Deliver Ctrl+H in the same task as the edit, before the delayed validator can run.
  await page.evaluate(() => {
    const query = document.getElementById('txtQuery');
    query.focus();
    query.value = '[';
    query.dispatchEvent(new Event('input', { bubbles: true }));
    query.dispatchEvent(new KeyboardEvent('keydown', { key: 'h', ctrlKey: true, bubbles: true, cancelable: true }));
  });
  await page.waitForSelector('#queryHint.err');
  assert.ok(await page.locator('#txtReplace').evaluate(el => {
    const view = el.closest('.search-controls-scroll').getBoundingClientRect();
    return document.activeElement === el && el.labels[0].getBoundingClientRect().top >= view.top &&
      el.getBoundingClientRect().bottom <= view.bottom;
  }), size + ' validation hint pushed Replace out of view');
  await page.fill('#txtQuery', '');
  await page.waitForSelector('#queryHint', { state: 'hidden' });
}

// Linux WPS can commit Pinyin as key 229 + input without releasing Enter to the
// page. The first repeat then arrives as an ordinary Enter, even on the keypad.
async function checkWpsImeRelease(page, original) {
  const outcome = await page.evaluate(async source => {
    const doc = Application.ActiveDocument;
    doc.text = source;
    doc.writes.length = doc.selected.length = 0;
    const query = document.getElementById('txtQuery');
    const replace = document.getElementById('txtReplace');
    const button = document.getElementById('btnReplaceOne');
    const enter = (el, stamp, { up, ...extra } = {}) => {
      const e = new KeyboardEvent(up ? 'keyup' : 'keydown', {
        bubbles: true, cancelable: true, key: 'Enter', code: 'Enter', ...extra
      });
      Object.defineProperty(e, 'timeStamp', { value: stamp });
      return el.dispatchEvent(e);
    };
    const commit = (el, value) => {
      el.focus();
      el.dispatchEvent(new KeyboardEvent('keydown', { key: 'Unidentified', keyCode: 229, bubbles: true }));
      el.value = value;
      el.dispatchEvent(new InputEvent('input', { inputType: 'insertText', data: value, bubbles: true }));
    };
    const release = (el, key) => el.dispatchEvent(new KeyboardEvent('keyup', { key, bubbles: true }));
    const tick = () => new Promise(resolve => setTimeout(resolve, 0));
    commit(query, '甲方');
    enter(query, 100);
    enter(query, 140, { up: true });
    await tick();
    const beforeSearch = doc.selected.slice();
    commit(query, '甲方');
    release(query, ' ');
    enter(query, 141);
    enter(query, 155, { up: true });
    await tick();
    const afterSearch = doc.selected.slice();
    commit(replace, 'bingfang');
    release(replace, 'Control');
    enter(replace, 805, { code: 'NumpadEnter' });
    enter(replace, 845, { code: 'NumpadEnter', repeat: true });
    enter(replace, 885, { code: 'NumpadEnter', up: true });
    // X11 can also deliver a trailing down with the exact release timestamp.
    enter(replace, 885, { code: 'NumpadEnter' });
    await tick();
    const beforeEdit = [doc.text, doc.writes.slice(), document.getElementById('statusText').textContent];
    enter(replace, 886);
    await tick();
    release(replace, 'Control');
    enter(replace, 915); // The modifier transition reset repeat, but Enter is still down.
    enter(replace, 926, { repeat: true });
    enter(replace, 966, { up: true });
    enter(replace, 966);
    await tick();
    const afterEdit = [doc.text, doc.writes.slice(), doc.selected.slice()];
    button.focus();
    enter(button, 1010, { repeat: true });
    enter(query, 1050, { up: true }); // Focus may change between down and up.
    const duplicateClick = enter(button, 1050);
    const freshClick = enter(button, 1051);
    enter(button, 1060, { up: true });
    commit(replace, '丙方');
    release(replace, '2');
    enter(replace, 1080);
    enter(replace, 1100, { up: true });
    await tick();
    return { beforeSearch, afterSearch, beforeEdit, afterEdit, duplicateClick, freshClick, text: doc.text };
  }, original);
  assert.deepEqual(outcome.beforeSearch, [], 'Unreleased IME Enter must not search');
  assert.deepEqual(outcome.afterSearch, [2]);
  assert.equal(outcome.beforeEdit[0], original, 'Confirming Pinyin must not replace a match');
  assert.deepEqual(outcome.beforeEdit[1], []);
  assert.match(outcome.beforeEdit[2], /松开回车|Release Enter/);
  assert.deepEqual(outcome.afterEdit, [original.replace('甲方', 'bingfang'), [2], [2, 11]]);
  assert.equal(outcome.duplicateClick, false);
  assert.equal(outcome.freshClick, true);
  assert.equal(outcome.text, original.replace('甲方', 'bingfang').replace('甲方', '丙方'));
}

async function checkWpsSearchFocus(page) {
  const keys = page.keyboard;
  // Real browser keydowns also exercise the default click on a focused button.
  const snapshot = () => page.evaluate(() => {
    const doc = Application.ActiveDocument;
    return [doc.text, doc.selected.slice(), doc.writes.slice(),
      ...[2, 5].map(i => doc.Range(i, i + 2).HighlightColorIndex)];
  });
  const replace = page.locator('#txtReplace');
  await replace.fill('');
  const second = '.result-item:nth-child(2)';
  const dialogs = [];
  const dismiss = async dialog => {
    dialogs.push(dialog.type());
    await dialog.dismiss();
  };
  page.on('dialog', dismiss);
  for (const target of ['#btnReplaceOne', '#btnReplaceAll', '#btnHighlight', '#btnSearch', '#btnNextMatch', second]) {
    await replace.focus();
    // WPS can consume the release after confirming a candidate. The next down
    // can have repeat=false and reach a different control.
    await replace.evaluate(el => el.dispatchEvent(new KeyboardEvent('keydown', {
      key: 'Unidentified', keyCode: 229, bubbles: true
    })));
    await page.focus(target);
    const before = await snapshot();
    await keys.press('Enter');
    assert.deepEqual(await snapshot(), before, 'Unreleased candidate moved to ' + target);
    assert.deepEqual(dialogs, [], 'Unreleased candidate opened a dialog on ' + target);
  }
  page.off('dialog', dismiss);
  await keys.press('Enter');
  assert.equal((await snapshot())[1].at(-1), 5, 'Fresh Enter must open the second result');
  await page.focus('#txtQuery');
  await keys.down('Enter');
  const searched = await snapshot();
  await page.focus('#btnHighlight');
  await keys.down('Enter');
  await keys.up('Enter');
  assert.deepEqual(await snapshot(), searched, 'A repeated Enter painted both hits after a focus change');
  await keys.down('Enter');
  const painted = await snapshot();
  assert.deepEqual(painted.slice(-2), [7, 7]);
  await page.focus('#btnClearHighlight');
  await keys.down('Enter');
  await keys.up('Enter');
  assert.deepEqual(await snapshot(), painted, 'A repeated Enter cleared highlights after a focus change');
  await keys.press('Enter');
  assert.deepEqual((await snapshot()).slice(-2), [4, 3]);
}

async function testWpsEnter(browser) {
  const page = await browser.newPage({ viewport: { width: 460, height: 691 }, offline: true });
  const errors = [];
  page.on('pageerror', e => errors.push(e.message));
  page.setDefaultTimeout(5000);
  try {
    await page.addInitScript(installSyntheticWps);
    if (!packagedWps) await page.addInitScript({ path: path.resolve(__dirname, '../wps-js/wps-search-adapter.js') });
    await page.goto(wpsUrl);
    const keys = page.keyboard;
    const rows = page.locator('.result-item');
    const current = () => page.evaluate(() => Application.ActiveDocument.text);
    const original = await current();
    await page.evaluate(() => { Application.ActiveDocument.Range(2, 4).HighlightColorIndex = 4; });
    const session = await page.context().newCDPSession(page);
    const compose = text => session.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length });
    // Send the candidate-confirmation key without inserting a newline into the textarea.
    const candidate = { key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 };
    await page.focus('#txtQuery');
    await compose('jiafang');
    await compose('甲方'); // The pre-edit candidate already matches, but must not trigger selection.
    await session.send('Input.dispatchKeyEvent', { ...candidate, type: 'rawKeyDown' });
    await session.send('Input.dispatchKeyEvent', { ...candidate, type: 'keyUp' });
    assert.deepEqual(await page.evaluate(() => Application.ActiveDocument.selected), []);
    await keys.insertText('甲方');
    assert.equal(await page.inputValue('#txtQuery'), '甲方');
    await keys.press('Enter');
    assert.equal(await rows.count(), 2);
    assert.deepEqual(await page.evaluate(() => Application.ActiveDocument.selected), [2]);

    await page.click('#btnHighlight');
    const colors = () => page.evaluate(() => [2, 5].map(i => Application.ActiveDocument.Range(i, i + 2).HighlightColorIndex));
    assert.deepEqual(await colors(), [7, 7]);
    await page.focus('#txtReplace');
    await compose('yifang');
    await keys.press('Escape');
    assert.deepEqual(await colors(), [7, 7]);
    await compose('yifang');
    await keys.press('Enter');
    assert.equal(await current(), original, 'Enter in an active composition must not edit the document');
    await keys.insertText('乙方');
    assert.equal(await page.inputValue('#txtReplace'), '乙方');
    await keys.press('Escape');
    assert.deepEqual(await colors(), [4, 3]);
    await page.evaluate(() => {
      const input = document.getElementById('txtReplace');
      // A legacy IME or the host itself may already have consumed the key.
      const event = new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true });
      event.preventDefault();
      input.dispatchEvent(event);
      input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', keyCode: 229, bubbles: true }));
    });
    assert.deepEqual(await page.evaluate(() => Application.ActiveDocument.writes), []);
    await checkWpsSearchFocus(page);

    for (const target of ['#txtReplace', '#btnReplaceOne']) {
      for (const text of ['乙方', '新甲方', '']) {
        await page.evaluate(source => { Application.ActiveDocument.text = source; }, original);
        await page.fill('#txtReplace', text);
        await page.press('#txtQuery', 'Enter');
        assert.equal(await rows.count(), 2);
        await page.focus(target);
        await keys.down('Enter');
        assert.equal(await current(), original.replace('甲方', text));
        await keys.down('Enter'); // A second keydown before keyup is an auto-repeat.
        await keys.up('Enter');
        assert.equal(await current(), original.replace('甲方', text), target + ' must not replace again while held');
        assert.equal(await rows.count(), 1);
        await keys.press('Enter');
        assert.equal(await current(), original.replaceAll('甲方', text), target + ' must accept the next press');
        assert.equal(await rows.count(), 0);
      }
    }
    await checkWpsImeRelease(page, original);
    assert.deepEqual(errors, []);
    console.log('PASS WPS JS IME, Esc and single replace/delete per Enter press', packagedWps ? 'packaged' : 'source');
  } finally { await page.close(); }
}

async function testWpsRibbon(browser) {
  const context = await browser.newContext({ viewport: { width: 460, height: 720 }, offline: true });
  const errors = [];
  context.on('page', page => page.on('pageerror', e => errors.push(e.message)));
  const root = packagedWps ? '../dist/wps-js/EnhancedSearch_1.0.0' : '../wps-js';
  const entry = pathToFileURL(path.resolve(__dirname, root, 'index.html')).href;
  const active = page => page.getAttribute('.tab-btn.active', 'data-tab');
  async function createPair(name) {
    const ribbon = await context.newPage(), pane = await context.newPage();
    for (const page of [ribbon, pane]) {
      page.setDefaultTimeout(5000);
      await page.addInitScript(name => {
        // Each WPS instance has its own PluginStorage. Its file pages share localStorage.
        const prefix = 'wps-' + name + ':';
        const storage = {
          getItem: k => localStorage.getItem(prefix + k),
          setItem: (k, v) => localStorage.setItem(prefix + k, v),
          removeItem: k => localStorage.removeItem(prefix + k)
        };
        window.wps = {
          WpsApplication: () => window.Application,
          PluginStorage: storage,
          CreateTaskPane(url) { return this.pane = { ID: name, url }; },
          GetTaskPane(id) { return id === name ? this.pane : null; }
        };
        window.clears = 0;
        document.addEventListener('click', e => {
          if (e.target.id === 'btnClearHighlight') window.clears++;
        }, true);
      }, name);
    }
    await pane.addInitScript(installSyntheticWps);
    if (!packagedWps) await pane.addInitScript({ path: path.resolve(__dirname, '../wps-js/wps-search-adapter.js') });
    await ribbon.goto(entry);
    const target = await ribbon.evaluate(() => { OnOpenBatchClean(); return wps.pane.url; });
    await pane.goto(wpsUrl + new URL(target).hash);
    assert.equal(await active(pane), 'batch');
    return { ribbon, pane };
  }
  try {
    const a = await createPair('first');
    await a.pane.click('#tab-search');
    await a.pane.reload();
    assert.equal(await active(a.pane), 'search', 'Reload replayed a consumed batch command');
    const b = await createPair('second');
    assert.equal(await active(a.pane), 'search', 'Another pane stole the batch command');
    await a.ribbon.evaluate(() => OnClearHighlights());
    await a.pane.waitForFunction(() => window.clears === 1);
    await a.pane.evaluate(() => document.dispatchEvent(new Event('visibilitychange')));
    assert.equal(await a.pane.evaluate(() => window.clears), 1);
    assert.equal(await b.pane.evaluate(() => window.clears), 0);
    await a.pane.reload();
    assert.equal(await a.pane.evaluate(() => window.clears), 0, 'Clear ran again after reload');
    await b.ribbon.evaluate(() => OnOpenRegexRef());
    await b.pane.waitForSelector('#tab-regexref.active');
    assert.equal(await active(a.pane), 'search');
    // The second copy can become readable again only after the page reloads.
    await b.pane.evaluate(() => {
      wps.PluginStorage.getItem = () => { throw Error('Host temporarily unavailable'); };
    });
    await b.ribbon.evaluate(() => OnOpenBatchClean());
    await b.pane.waitForSelector('#tab-batch.active');
    await b.pane.click('#tab-search');
    await b.pane.reload();
    assert.equal(await active(b.pane), 'search', 'An inaccessible duplicate replayed after recovery');
    await a.pane.setViewportSize({ width: 240, height: 464 });
    await a.pane.evaluate(() => { document.hasFocus = () => false; });
    for (const label of ['点击输入', 'Click to type']) {
      await a.ribbon.evaluate(() => { OnToggleSearchPane(); OnToggleSearchPane(); });
      const hint = a.pane.locator('#queryFocusHint');
      await hint.waitFor({ state: 'visible' });
      assert.equal(await hint.textContent(), label);
      assert.ok(await hint.evaluate(el => {
        const box = el.getBoundingClientRect(), form = el.closest('.search-controls-scroll');
        const view = form.getBoundingClientRect();
        return box.top >= view.top && box.bottom <= view.bottom && form.scrollWidth <= form.clientWidth + 1 &&
          box.right < document.getElementById('btnJumpRegexRef').getBoundingClientRect().left;
      }), 'Focus hint must fit beside the query label');
      // WPS activates its web view before dispatching the click. Hiding the
      // hint on activation must not move its hit area away from the pointer.
      const point = await hint.boundingBox();
      await a.pane.evaluate(() => window.dispatchEvent(new Event('focus')));
      assert.equal(await hint.isVisible(), false);
      await a.pane.mouse.click(point.x + point.width / 2, point.y + point.height / 2);
      assert.equal(await a.pane.evaluate(() => document.activeElement.id), 'txtQuery', 'Hint click lost focus');
      await a.pane.click('#btnLangToggle');
    }
    await a.pane.evaluate(() => { delete document.hasFocus; });
    // A malformed copy, a missing removeItem and read failures must not block
    // the usable channel. Browsers fire storage events for deletions as well.
    await a.pane.evaluate(() => {
      const key = location.hash.slice(1);
      const plugin = wps.PluginStorage;
      const send = (action, delta) => JSON.stringify({ action, ts: Date.now() + delta });
      const notify = value => window.dispatchEvent(new StorageEvent('storage', { key, newValue: value }));
      plugin.setItem(key, send('clearHighlights', 1));
      localStorage.setItem(key, send('openRegexRef', 2));
      notify(null);
      if (window.clears || !plugin.getItem(key)) throw Error('A deletion consumed a pending command');
      notify(localStorage.getItem(key));
      if (window.clears || plugin.getItem(key) || localStorage.getItem(key) || !document.querySelector('#tab-regexref.active')) {
        throw Error('A stale clear displaced the newer command');
      }
      localStorage.setItem(key, '{invalid');
      plugin.setItem(key, send('openBatch', 3));
      delete plugin.removeItem;
      document.dispatchEvent(new Event('visibilitychange'));
      if (!document.querySelector('#tab-batch.active') || plugin.getItem(key)) throw Error('PluginStorage fallback');
      Application.PluginStorage = plugin;
      delete window.wps;
      const storage = Storage.prototype.getItem;
      Storage.prototype.getItem = function (k) {
        if (k === key) throw Error('local storage disabled');
        return storage.call(this, k);
      };
      try {
        plugin.setItem(key, send('clearHighlights', 4));
        window.dispatchEvent(new Event('focus'));
        window.dispatchEvent(new Event('focus'));
        if (window.clears !== 1 || plugin.getItem(key)) throw Error('Missing Application.PluginStorage fallback');
      } finally { Storage.prototype.getItem = storage; }
      plugin.getItem = () => { throw Error('PluginStorage disabled'); };
      localStorage.setItem(key, send('focusSearch', 5));
      notify(localStorage.getItem(key));
    });
    await a.pane.waitForSelector('#txtQuery:focus');
    assert.equal(await active(a.pane), 'search');
    assert.deepEqual(errors, []);
    console.log('PASS WPS JS ribbon commands, reload, independent panes and storage fallback', packagedWps ? 'packaged' : 'source');
  } finally { await context.close(); }
}

async function testWpsPreferences(browser) {
  const context = await browser.newContext({ viewport: { width: 460, height: 720 }, offline: true });
  const errors = [];
  context.on('page', page => page.on('pageerror', e => errors.push(e.message)));
  try {
    await context.addInitScript(installSyntheticWps);
    if (!packagedWps) await context.addInitScript({ path: path.resolve(__dirname, '../wps-js/wps-search-adapter.js') });
    const a = await context.newPage(), b = await context.newPage();
    await a.goto(wpsUrl);
    const get = key => a.evaluate(key => JSON.parse(localStorage.getItem('es_wps_' + key)), key);
    const seed = {
      uiPrefs: { lang: 'en-US', mode: 'fuzzy', fuzzyDist: '1', tables: false, hlColor: 'pink', annoHlColor: 'red', extra: 'keep' },
      savedPatterns: [{ mode: 'regex', query: 'before', replace: '' }],
      batchProfiles: [{ name: 'Fixture', rulesText: 'a => b' }],
      searchHistory: ['prior']
    };
    await a.evaluate(data => {
      for (const [key, value] of Object.entries(data)) localStorage.setItem('es_wps_' + key, JSON.stringify(value));
    }, seed);
    await a.reload();
    await b.goto(wpsUrl);
    for (const page of [a, b]) {
      assert.equal(await page.getAttribute('html', 'lang'), 'en-US');
      assert.equal(await page.getAttribute('#modePills .active', 'data-mode'), 'fuzzy');
      assert.equal(await page.inputValue('#selFuzzyDist'), '1');
      assert.equal(await page.inputValue('#selHlColor'), 'pink');
      assert.equal(await page.inputValue('#selAnnoHlColor'), 'red');
      assert.equal(await page.isChecked('#scopeTables'), false);
    }
    for (const [key, value] of Object.entries(seed)) assert.deepEqual(await get(key), value);
    await a.fill('#txtQuery', 'first');
    await a.click('#btnSavePreset');
    await a.click('#btnLangToggle');
    await b.selectOption('#selHlColor', 'turquoise');
    assert.equal((await get('savedPatterns'))[0].query, 'first');
    const prefs = await get('uiPrefs');
    assert.equal(prefs.lang, 'zh-CN');
    assert.equal(prefs.extra, 'keep');
    assert.equal(prefs.hlColor, 'turquoise');
    assert.equal(prefs.annoHlColor, 'turquoise');
    await b.fill('#txtQuery', 'second');
    await b.click('#btnSavePreset');
    assert.match(await b.textContent('#statusText'), /Another window/);
    assert.equal(await b.locator('#savedList .chip').first().textContent(), 'first');
    await b.click('#btnSavePreset');
    assert.deepEqual((await get('savedPatterns')).map(p => p.query), ['second', 'first', 'before']);
    for (const page of [a, b]) await page.click('#tab-batch');
    await a.fill('#txtProfileName', 'one');
    await a.fill('#txtBatchRules', 'a => 1');
    await a.click('#btnSaveProfile');
    await b.fill('#txtProfileName', 'two');
    await b.fill('#txtBatchRules', 'b => 2');
    await b.click('#btnSaveProfile');
    assert.match(await b.textContent('#statusText'), /Another window/);
    assert.equal(await b.inputValue('#txtProfileName'), 'two');
    assert.equal(await b.inputValue('#txtBatchRules'), 'b => 2');
    await b.click('#btnSaveProfile');
    await b.reload();
    assert.deepEqual((await get('batchProfiles')).map(p => p.name), ['Fixture', 'one', 'two']);
    assert.deepEqual(await get('searchHistory'), ['prior']);
    assert.equal(await b.locator('#savedList .chip').count(), 3);
    assert.equal(await b.inputValue('#selHlColor'), 'turquoise');
    assert.equal(await b.getAttribute('html', 'lang'), 'zh-CN');
    await b.evaluate(() => localStorage.setItem('es_wps_uiPrefs', '{invalid'));
    await b.click('#btnLangToggle');
    assert.match(await b.textContent('#statusText'), /Could not save/);
    assert.equal(await a.evaluate(() => localStorage.getItem('es_wps_uiPrefs')), '{invalid');
    assert.deepEqual(errors, []);
    console.log('PASS WPS JS startup, two shared panes, conflict recovery, reopen and invalid preferences', packagedWps ? 'packaged' : 'source');
  } finally { await context.close(); }
}

async function testWpsSwitch(browser, colorScheme) {
  const page = await browser.newPage({ viewport: { width: 360, height: 720 }, colorScheme, offline: true });
  const errors = [];
  page.on('pageerror', e => errors.push(e.message));
  const colors = () => page.evaluate(() => [1, 2].map(i => Application.Documents.Item(i).Range(2, 4).HighlightColorIndex));
  const writes = () => page.evaluate(() => [1, 2].map(i => Application.Documents.Item(i).writes));
  const activate = i => page.evaluate(index => { Application.ActiveDocument = Application.Documents.Item(index); }, i);
  try {
    await page.addInitScript(installSyntheticWps);
    if (!packagedWps) await page.addInitScript({ path: path.resolve(__dirname, '../wps-js/wps-search-adapter.js') });
    await page.goto(wpsUrl);
    assert.equal(await page.evaluate(() => typeof window.WpsSearchHost?.invoke), 'function');
    await page.evaluate(() => {
      const a = Application.Documents.Item(1), b = Application.Documents.Item(2);
      a.Name = b.Name = 'range.docx';
      a.DocID = b.DocID = 0;
      a.Range(2, 4).HighlightColorIndex = 4;
    });
    await page.fill('#txtQuery', '甲方');
    await page.press('#txtQuery', 'Enter');
    await page.locator('.result-item').first().press('End');
    await page.keyboard.press('Enter');
    assert.deepEqual(await page.evaluate(() => Application.ActiveDocument.selected), [2, 5]);
    await page.evaluate(() => { Application.ActiveDocument.text = '😀甲方+丙方。\r'; });
    await page.fill('#txtReplace', '乙方');
    await page.press('#txtReplace', 'Enter');
    assert.match(await page.textContent('#statusText'), /跳过替换/);
    assert.deepEqual(await writes(), [[], []]);

    await page.fill('#txtQuery', '甲方(?=[+])');
    await page.click('#btnSearch');
    await page.click('#btnHighlight');
    assert.deepEqual(await colors(), [7, 3]);
    await activate(2);
    await page.click('#btnHighlight');
    assert.match(await page.textContent('#statusText'), /活动文档已切换/);
    await page.click('#btnSearch');
    await page.click('#btnHighlight');
    assert.deepEqual(await colors(), [7, 7]);
    await page.click('#tab-batch');
    await page.press('#txtBatchRules', 'Escape');
    assert.deepEqual(await colors(), [7, 7], 'Esc outside search must not edit the document');
    await page.click('#tab-search');
    const help = page.locator('button[data-help="mode"]');
    await help.click();
    assert.equal(await page.evaluate(() => document.activeElement.id), 'btnCloseHelp');
    await page.keyboard.press('Tab');
    assert.equal(await page.evaluate(() => document.activeElement.id), 'helpBody');
    await page.keyboard.press('Escape');
    assert.equal(await page.isVisible('#helpModal'), false);
    assert.equal(await help.evaluate(el => el === document.activeElement), true);
    assert.deepEqual(await colors(), [7, 7], 'Closing help must preserve the highlights');
    await page.press('#txtQuery', 'Shift+Escape');
    assert.deepEqual(await colors(), [7, 7], 'Modified Esc is not the clear shortcut');
    await page.locator('#txtQuery').evaluate(query => {
      for (const options of [{ isComposing: true }, { repeat: true }, { cancelable: true }]) {
        const event = new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, ...options });
        if (options.cancelable) event.preventDefault();
        query.dispatchEvent(event);
      }
    });
    assert.deepEqual(await colors(), [7, 7], 'IME, repeated or already handled Esc must not clear highlights');
    await page.evaluate(() => { Application.ActiveDocument.busyWrite = 2; });
    await page.locator('.result-item').first().press('Escape');
    assert.deepEqual(await colors(), [7, 7], 'A failed restore must preserve both highlights');
    assert.match(await page.textContent('#statusText'), /高亮.*重试|retry.*clear/i);
    assert.equal(await page.locator('#statusText').getAttribute('class'), 'status-err');
    await page.click('#btnLangToggle');
    assert.match(await page.textContent('#statusText'), /retry clear/i);
    await page.click('#btnLangToggle');
    assert.match(await page.textContent('#statusText'), /高亮.*重试/);
    await page.evaluate(() => { delete Application.ActiveDocument.busyWrite; });
    await page.locator('.result-item').first().press('Escape');
    assert.deepEqual(await colors(), [7, 3]);
    assert.match(await page.textContent('#statusText'), /已恢复原始高亮/);
    assert.equal(await page.evaluate(() => document.activeElement.matches('.result-item')), true);
    await page.click('#btnSearch');
    const searchStatus = await page.textContent('#statusText');
    await page.press('#txtQuery', 'Escape');
    assert.equal(await page.textContent('#statusText'), searchStatus, 'No highlights in B, keep the current status');
    await page.click('#btnClearHighlight');
    assert.match(await page.textContent('#statusText'), /当前文档没有临时高亮/);
    await page.click('#btnHighlight');
    assert.deepEqual(await colors(), [7, 7]);
    await page.press('#selHlColor', 'Alt+ArrowDown');
    await page.keyboard.press('Escape');
    assert.deepEqual(await colors(), [7, 7], 'Esc must dismiss an open color menu before clearing highlights');
    await page.keyboard.press('Escape');
    assert.deepEqual(await colors(), [7, 3]);
    await page.click('#btnHighlight');
    await page.click('#btnClearHighlight');
    assert.deepEqual(await colors(), [7, 3]);
    await activate(1);
    await page.press('#txtQuery', 'Escape');
    assert.deepEqual(await colors(), [4, 3]);
    assert.equal(await page.evaluate(() => document.activeElement.id), 'txtQuery');

    await page.click('#tab-batch');
    await page.fill('#txtBatchRules', '甲方 => 乙方\n甲方 => 丁方');
    page.once('dialog', dialog => dialog.dismiss());
    await page.click('#btnRunBatch');
    assert.deepEqual(await writes(), [[], []]);
    await page.evaluate(() => {
      const invoke = WpsSearchHost.invoke;
      WpsSearchHost.invoke = (method, params) => {
        const result = invoke(method, params);
        if (method === 'doc.replaceMatches') Application.ActiveDocument = Application.Documents.Item(2);
        return result;
      };
    });
    page.once('dialog', dialog => dialog.accept());
    await page.click('#btnRunBatch');
    assert.match(await page.textContent('#statusText'), /已停止批量操作/);
    assert.deepEqual(await writes(), [[2], []]);
    assert.equal(await page.evaluate(() => Application.Documents.Item(1).text), '😀乙方+丙方。\r');
    await page.click('#tab-search');
    await page.click('#btnSearch');
    assert.equal(await page.locator('.result-item').count(), 1, 'Search must work after the aborted batch');
    assert.deepEqual(errors, []);
    console.log('PASS WPS JS stale hit, Esc, cancel and batch switch', colorScheme, packagedWps ? 'packaged' : 'source');
  } finally { await page.close(); }
}

async function testConfirmations(browser) {
  const page = await browser.newPage({ viewport: { width: 400, height: 720 }, offline: true });
  const errors = [];
  page.on('pageerror', e => errors.push(e.message));
  const reply = value => page.evaluate(v => {
    window.confirm = v === 'missing' ? undefined : () => {
      if (v === 'throw') throw new Error('Dialog not supported');
      return v;
    };
  }, value);
  const profiles = () => page.locator('#selBatchProfile option').count();
  const text = () => page.evaluate(() => Application.ActiveDocument.text);
  try {
    // Only the WPS JSAPI host uses the numeric confirmation contract.
    await page.goto(paneUrl);
    await page.click('#tab-batch');
    await page.fill('#txtProfileName', 'Disposable');
    await page.fill('#txtBatchRules', 'abc => XYZ');
    await page.click('#btnSaveProfile');
    const before = await profiles();
    assert.ok(before > 1);
    await page.selectOption('#selBatchProfile', String(before - 1));
    for (const value of [1, '1', 'missing', 'throw', false]) {
      await reply(value);
      await page.click('#btnDelProfile');
      assert.equal(await profiles(), before, 'Unexpected profile deletion: ' + value);
    }
    await reply(true);
    await page.click('#btnDelProfile');
    assert.equal(await profiles(), before - 1);

    await page.addInitScript(installSyntheticWps);
    if (!packagedWps) await page.addInitScript({ path: path.resolve(__dirname, '../wps-js/wps-search-adapter.js') });
    await page.goto(wpsUrl);
    await page.evaluate(() => { Application.ActiveDocument.locked = 2; });
    await page.fill('#txtQuery', '甲方');
    await page.fill('#txtReplace', '乙方');
    await page.click('#btnSearch');
    await page.click('#btnHighlight');
    const original = await text();
    for (const value of [false, 0, 2, -1, '0', '1', 'true', null, {}, 'missing', 'throw']) {
      await reply(value);
      await page.click('#btnReplaceAll');
      assert.equal(await text(), original, 'Unexpected replace: ' + value);
      assert.equal(await page.evaluate(() => Application.ActiveDocument.Range(5, 7).HighlightColorIndex), 7);
    }
    await reply(1);
    await page.click('#btnReplaceAll');
    assert.equal(await text(), '😀甲方+乙方。\r');
    assert.equal(await page.textContent('#statusText'), '已替换 1 处，跳过 1 处。请重新搜索。');
    await page.click('#btnLangToggle');
    assert.equal(await page.textContent('#statusText'), 'Replaced 1, skipped 1. Search again.');
    await page.click('#tab-batch');
    await page.fill('#txtBatchRules', '乙方 => 丙方');
    await reply(0);
    await page.click('#btnRunBatch');
    assert.equal(await text(), '😀甲方+乙方。\r');
    await reply(1);
    await page.click('#btnRunBatch');
    assert.equal(await text(), '😀甲方+丙方。\r');
    assert.deepEqual(errors, []);
    console.log('PASS boolean and WPS numeric confirmations, cancellation and unavailable dialogs', packagedWps ? 'packaged' : 'source');
  } finally { await page.close(); }
}

async function testWpsAnnotations(browser, colorScheme) {
  const page = await browser.newPage({ viewport: { width: 300, height: 464 }, colorScheme, offline: true });
  const errors = [];
  page.on('pageerror', e => errors.push(e.message));
  const colors = () => page.evaluate(() => [2, 5].map(i => Application.ActiveDocument.Range(i, i + 2).HighlightColorIndex));
  const annotate = async color => {
    await page.click('#tab-extract');
    await page.selectOption('#selAnnoHlColor', color);
    await page.click('#btnAnnoHl');
  };
  async function checkFormRows(language) {
    for (const width of [240, 300, 460, 540]) {
      await page.setViewportSize({ width, height: 464 });
      const failures = await page.evaluate(() => {
        const el = id => document.getElementById(id);
        const fold = el('foldFormat');
        const wasOpen = fold.open;
        const issues = [];
        for (const [tab, field, action] of [
          ['search', 'fmtFont', 'btnResetFmt'],
          ['batch', 'txtProfileName', 'btnSaveProfile'],
          ['extract', 'txtCommentBody', 'btnAnnoComment']
        ]) {
          el('tab-' + tab).click();
          if (tab === 'search') fold.open = true;
          const button = el(action), input = el(field), pane = el('pane-' + tab);
          const caption = document.createRange();
          caption.selectNodeContents(button);
          if (caption.getClientRects().length !== 1 || button.scrollWidth > button.clientWidth + 1 ||
              button.getBoundingClientRect().right > innerWidth + 1 || pane.scrollWidth > innerWidth + 1 ||
              input.clientWidth < 72 || input.getBoundingClientRect().right > button.getBoundingClientRect().left) {
            issues.push({ action, width: button.clientWidth, input: input.clientWidth, lines: caption.getClientRects().length });
          }
        }
        fold.open = wasOpen;
        return issues;
      });
      assert.deepEqual(failures, [], language + ' single-line actions and usable inputs at ' + width + 'px');
    }
    await page.setViewportSize({ width: 300, height: 464 });
  }
  const fits = () => page.evaluate(() => ['btnAnnoHl', 'statusText'].every(id => {
    const el = document.getElementById(id);
    const rect = el.getBoundingClientRect();
    return rect.left >= 0 && rect.right <= innerWidth && el.scrollWidth <= el.clientWidth + 1 &&
      el.scrollHeight <= el.clientHeight + 1;
  }));
  try {
    await page.addInitScript(installSyntheticWps);
    if (!packagedWps) await page.addInitScript({ path: path.resolve(__dirname, '../wps-js/wps-search-adapter.js') });
    await page.goto(wpsUrl);
    await page.fill('#txtQuery', '甲方');
    await page.click('#btnSearch');
    await page.click('#btnHighlight');
    assert.deepEqual(await colors(), [7, 7]);
    await page.evaluate(() => { Application.ActiveDocument.busyWrite = 2; });
    await annotate('red');
    assert.match(await page.textContent('#statusText'), /高亮.*重试/);
    assert.deepEqual(await colors(), [7, 3], 'A failed restore must stop permanent color writes');
    await page.evaluate(() => { delete Application.ActiveDocument.busyWrite; });
    await page.click('#tab-search');
    await page.press('#txtQuery', 'Escape');
    assert.deepEqual(await colors(), [3, 3]);
    await page.click('#btnHighlight');
    await annotate('red');
    assert.equal(await page.textContent('#btnAnnoHl'), '永久高亮');
    assert.equal(await page.textContent('#statusText'), '已标注 2 处');
    assert.deepEqual(await colors(), [6, 6]);
    await page.click('#tab-search');
    await page.press('#txtQuery', 'Escape');
    assert.equal(await page.textContent('#statusText'), '已标注 2 处');
    await page.click('#btnClearHighlight');
    assert.match(await page.textContent('#statusText'), /当前文档没有临时高亮/);
    assert.deepEqual(await colors(), [6, 6], 'Clear must keep the permanent color');
    await page.evaluate(() => { Application.ActiveDocument.ignoredWrite = 2; });
    await annotate('blue');
    assert.deepEqual(await colors(), [6, 2]);
    assert.equal(await page.textContent('#statusText'), '已标注 1 处，跳过 1 处');
    assert.equal(await page.locator('#statusText').getAttribute('class'), 'status-err');
    assert.ok(await fits(), 'Chinese annotation, narrow pane');
    await checkFormRows('Chinese');
    await page.click('#btnLangToggle');
    assert.equal(await page.textContent('#btnAnnoHl'), 'Permanent highlight');
    assert.equal(await page.textContent('#statusText'), 'Annotated 1, skipped 1');
    assert.ok(await fits(), 'English annotation, narrow pane');
    await checkFormRows('English');
    await page.click('button[data-help="annotate"]');
    assert.match(await page.textContent('#helpBody'), /retry Clear on the Search tab/);
    await page.keyboard.press('Escape');
    await page.click('#btnLangToggle');
    assert.equal(await page.textContent('#statusText'), '已标注 1 处，跳过 1 处');
    await page.evaluate(() => {
      delete Application.ActiveDocument.ignoredWrite;
      Application.ActiveDocument.locked = 2;
    });
    await page.click('#tab-search');
    await page.click('#btnHighlight');
    assert.deepEqual(await colors(), [6, 7]);
    await page.click('#tab-batch');
    await page.fill('#txtBatchRules', '甲方 => 乙方\n乙方 => 丁方\n甲方 => 丙方');
    page.once('dialog', dialog => dialog.accept());
    await page.click('#btnRunBatch');
    assert.equal(await page.evaluate(() => Application.ActiveDocument.text), '😀甲方+丁方。\r');
    assert.deepEqual(await colors(), [6, 2]);
    assert.equal(await page.textContent('#statusText'), '已替换 2 处，跳过 2 处');
    assert.equal(await page.locator('#statusText').getAttribute('class'), 'status-err');
    assert.match(await page.textContent('#batchSummary'), /#3 已替换 0 处，跳过 1 处/);
    await page.click('#btnLangToggle');
    assert.equal(await page.textContent('#statusText'), 'Replaced 2, skipped 2');
    assert.equal(await page.textContent('#batchSummary'),
      '#1 Replaced 1, skipped 1 · 甲方\n#2 Replaced 1 · 乙方\n#3 Replaced 0, skipped 1 · 甲方');
    await page.click('#btnPreviewBatch');
    await page.click('#btnLangToggle');
    assert.doesNotMatch(await page.textContent('#batchSummary'), /跳过|skipped/i);
    assert.deepEqual(errors, []);
    console.log('PASS WPS JS permanent colors, retries, locked batch and bilingual counts', colorScheme, packagedWps ? 'packaged' : 'source');
  } finally { await page.close(); }
}

(async () => {
  const browser = await chromium.launch({channel:'msedge', headless:true});
  try {
    await testWpsEnter(browser);
    await testWpsRibbon(browser);
    for (const [width,height,colorScheme,deviceScaleFactor] of [
      [334,464,'dark',1.5], [460,596,'light',2], [320,550,'light',1], [400,760,'dark',1], [630,820,'light',1]
    ]) {
      const page = await browser.newPage({ viewport: {width,height}, deviceScaleFactor, colorScheme, reducedMotion:'reduce', offline:true });
      const errors=[];
      page.on('pageerror', e => errors.push(e.message));
      page.setDefaultTimeout(20000);
      await page.goto(paneUrl);
      await page.waitForSelector('[aria-selected=true]');
      for (const lang of ['zh-CN','en-US']) {
        assert.equal(await page.locator('html').getAttribute('lang'),lang);
        await checkSearchViewport(page, lang, width, height);
        assert.match(await page.textContent('#batchSummary'),lang === 'zh-CN' ? /预演/ : /Dry-Run Count/);
        assert.equal(await page.evaluate(() => {
          const chip = document.querySelector('#regexCatChips [aria-pressed="true"]');
          const mode = document.querySelector('.mode-pill.active');
          return getComputedStyle(chip).color === getComputedStyle(mode).color &&
            getComputedStyle(chip).backgroundColor === getComputedStyle(mode).backgroundColor;
        }), true, 'Selected syntax category uses the themed foreground and background');
        for (const [key,name] of [['End','regexref'],['Home','search'],['ArrowLeft','regexref'],['ArrowRight','search'],['ArrowRight','batch'],['ArrowRight','extract'],['Home','search']]) {
          await page.locator('[aria-selected=true]').press(key);
          assert.equal(await page.locator('[role=tab]:focus').getAttribute('data-tab'),name);
          assert.equal(await page.locator('[role=tabpanel]:visible').getAttribute('id'),'pane-'+name);
          assert.equal(await page.locator('[role=tabpanel]:visible').evaluate(el => el.scrollWidth <= el.clientWidth + 1),true,`${lang} ${width} ${name} overflow`);
        }
        for (const mode of ['boolean','fuzzy','formatOnly','regex']) {
          await page.click(`[data-mode=${mode}]`);
          assert.equal(await page.locator('[aria-pressed=true][data-mode]').getAttribute('data-mode'),mode);
          assert.equal(await page.locator('#txtQuery').isDisabled(),mode==='formatOnly');
        }
        assert.equal(await page.locator('#btnSavePreset').evaluate(el=>el.scrollWidth <= el.clientWidth + 1 && el.offsetHeight < 40),true);
        await page.fill('#txtQuery','[合约同]');
        const actions=page.locator('.search-actions');
        const initial=await actions.boundingBox();
        await page.locator('.search-controls-scroll').evaluate(el => {el.scrollTop=el.scrollHeight;});
        assert.deepEqual(await actions.boundingBox(), initial);
        await page.click('#btnSearch');
        const matches = page.locator('.result-item');
        assert.equal(await matches.first().evaluate(el => el.offsetHeight <= el.parentElement.clientHeight), true,
          `${lang} ${width}x${height} first sample result should fit`);
        await matches.first().press('ArrowDown');
        assert.equal(await page.locator('.result-item:focus').getAttribute('data-idx'),'1');
        assert.equal(await page.locator('.result-item[tabindex="0"]').count(),1);
        assert.equal(await page.locator('.result-item[aria-current="true"]').getAttribute('data-idx'),'0');
        await page.keyboard.press('Enter');
        assert.equal(await page.locator('.result-item[aria-current="true"]').getAttribute('data-idx'),'1');
        await page.keyboard.press('Home');
        await page.keyboard.press('Enter');
        await page.waitForSelector('.result-item.selected');
        await page.click('#btnHighlight');
        await page.press('#txtQuery','Escape');
        assert.match(await page.textContent('#statusText'), /已恢复原始高亮|Temporary highlights cleared/);
        await page.click('#btnClearHighlight');
        assert.match(await page.textContent('#statusText'), /当前文档没有临时高亮|No temporary highlights/);
        await page.keyboard.press('Control+h');
        assert.equal(await page.evaluate(()=>document.activeElement.id),'txtReplace');
        if(process.env.SEARCH_SCREENSHOTS) await page.screenshot({path:path.join(process.env.SEARCH_SCREENSHOTS,`search-${width}-${lang}.png`)});
        await page.fill('#txtQuery','changed-query');
        await page.locator('#txtReplace').press('Enter');
        assert.equal(await matches.count(),0);
        assert.equal(await page.locator('#btnReplaceAll').isDisabled(),true);
        await page.fill('#txtQuery','[合约同]');
        await page.click('#btnSearch');
        await page.waitForSelector('.result-item.selected');
        await page.fill('#txtQuery','[');
        await page.click('#btnSearch');
        assert.equal(await matches.count(),0);
        assert.equal(await page.locator('#btnReplaceOne').isDisabled(),true);
        if (lang === 'zh-CN') {
          await page.click('#tab-batch');
          const rules = () => page.locator('#txtBatchRules').evaluate(el => el.value.split('\n').filter(line => !line.startsWith('#')));
          const original = await rules();
          await page.click('#btnLangToggle');
          assert.deepEqual(await rules(), original, 'Translating the example must preserve its replacement expressions');
          await page.click('#btnLangToggle');
          await page.fill('#txtProfileName', 'Draft');
          await page.fill('#txtBatchRules', '合 => 乙');
          await page.click('#btnLangToggle');
          assert.equal(await page.inputValue('#txtProfileName'), 'Draft');
          assert.equal(await page.inputValue('#txtBatchRules'), '合 => 乙');
          await page.click('#tab-search');
        }
      }
      await page.click('#tab-batch');
      await page.click('#btnPreviewBatch');
      await page.waitForSelector('#batchSummary .batch-preview-item');
      const preview = await page.textContent('#batchSummary');
      await page.click('#btnLangToggle');
      assert.equal(await page.textContent('#batchSummary'), preview, 'Language switch must keep a completed preview');
      await page.selectOption('#selBatchProfile', '0');
      const editedRules = '# 合并连续空格\n合 => 乙';
      await page.fill('#txtBatchRules', editedRules);
      await page.click('#btnSaveProfile');
      await page.click('#btnLangToggle');
      assert.equal(await page.inputValue('#txtBatchRules'), editedRules, 'A built-in comment does not make a saved profile a default');
      assert.deepEqual(errors,[]);
      console.log('PASS', width, height, colorScheme, 'DPR', deviceScaleFactor);
      await page.close();
    }
    await testWpsPreferences(browser);
    await testConfirmations(browser);
    for (const theme of ['light', 'dark']) {
      await testWpsSwitch(browser, theme);
      await testWpsAnnotations(browser, theme);
    }
  } finally { await browser.close(); }
})().catch(e=>{console.error(e); process.exitCode=1;});
