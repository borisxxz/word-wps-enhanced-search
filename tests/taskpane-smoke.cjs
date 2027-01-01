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
    assert.equal(await page.locator('#' + id).evaluate(el => {
      const box = el.getBoundingClientRect();
      const view = el.closest('.search-controls-scroll').getBoundingClientRect();
      const label = el.labels[0].getBoundingClientRect();
      return document.activeElement === el && label.top >= view.top && box.bottom <= view.bottom;
    }), true, `${size} Ctrl+${key} should reveal the whole field`);
  }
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
    await page.locator('.result-item').first().press('Escape');
    assert.deepEqual(await colors(), [7, 3]);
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

(async () => {
  const browser = await chromium.launch({channel:'msedge', headless:true});
  try {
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
    for (const theme of ['light', 'dark']) await testWpsSwitch(browser, theme);
  } finally { await browser.close(); }
})().catch(e=>{console.error(e); process.exitCode=1;});
