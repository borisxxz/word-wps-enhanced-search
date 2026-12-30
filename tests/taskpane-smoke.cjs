// Optional offline task-pane smoke. Use an isolated Microsoft Edge instance and the bundled mock document.
const { chromium } = require(process.env.PW_LIB || 'playwright');
const { pathToFileURL } = require('node:url');
const path = require('node:path');
const assert = require('node:assert/strict');
(async () => {
  const browser = await chromium.launch({channel:'msedge', headless:true});
  try {
    for (const [width,height,colorScheme] of [[320,550,'light'], [400,760,'dark'], [630,820,'light']]) {
      const page = await browser.newPage({ viewport: {width,height}, colorScheme, reducedMotion:'reduce', offline:true });
      const errors=[];
      page.on('pageerror', e => errors.push(e.message));
      page.setDefaultTimeout(20000);
      await page.goto(pathToFileURL(path.resolve(__dirname,'../core/ui/index.html')).href);
      await page.waitForSelector('[aria-selected=true]');
      for (const lang of ['zh-CN','en-US']) {
        assert.equal(await page.locator('html').getAttribute('lang'),lang);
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
        await matches.first().press('ArrowDown');
        assert.equal(await page.locator('.result-item:focus').getAttribute('data-idx'),'1');
        assert.equal(await page.locator('.result-item[tabindex="0"]').count(),1);
        await page.keyboard.press('Home');
        await page.keyboard.press('Enter');
        await page.waitForSelector('.result-item.selected');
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
        if(lang==='zh-CN') await page.click('#btnLangToggle');
      }
      assert.deepEqual(errors,[]);
      console.log('PASS', width, height, colorScheme);
      await page.close();
    }
  } finally { await browser.close(); }
})().catch(e=>{console.error(e); process.exitCode=1;});
