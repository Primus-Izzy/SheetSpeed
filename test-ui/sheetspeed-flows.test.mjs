// Browser test of SheetSpeed's main flows, driven step by step (the generic ui.test.mjs clicks
// the tabs first, which hides the audit buttons): run the audit, quick scan and formula analysis,
// generate the report, apply the automatic fixes and read the tips. google.script.run is wired to
// the real server code running in tools/gas-mock.
//
// Requires Playwright with Chromium: npx playwright install chromium
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';
import { loadPlaywright } from '../tools/ui-harness.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const pw = loadPlaywright();

function bridgeScript(serverFunctions) {
  return `(() => {
    const names = ${JSON.stringify(serverFunctions)};
    window.__pending = 0;
    const runner = (success, failure) => {
      const r = { withSuccessHandler: fn => runner(fn, failure), withFailureHandler: fn => runner(success, fn), withUserObject: () => r };
      for (const name of names) {
        r[name] = (...args) => {
          window.__pending++;
          window.__gasCall(name, JSON.stringify(args)).then(raw => {
            const res = JSON.parse(raw);
            setTimeout(() => {
              window.__pending--;
              if (res.ok) { if (success) success(res.value); }
              else if (failure) failure(new Error(res.error));
              else console.error('google.script.run.' + name + ' failed without a failure handler: ' + res.error);
            }, 0);
          });
        };
      }
      return r;
    };
    window.google = { script: { run: runner(null, null), host: { close: () => {}, setHeight() {}, setWidth() {} } } };
  })();`;
}

async function openUi(browser, rt, ui) {
  const page = await browser.newPage({ viewport: { width: 300, height: 1200 } });
  const errors = [];
  page.on('pageerror', error => errors.push(`${error.name}: ${error.message}`));
  page.on('console', message => message.type() === 'error' && !/Failed to load resource|net::ERR_/.test(message.text()) && errors.push(message.text()));
  page.on('dialog', dialog => dialog.accept());
  await page.route('**/*', route => (/^(data:|about:blank)/.test(route.request().url()) ? route.continue() : route.abort()));
  await page.exposeBinding('__gasCall', async (_source, name, json) => {
    try {
      const value = rt.callFromClient(name, ...JSON.parse(json));
      for (const problem of rt.state.clientProblems.splice(0)) errors.push(`unsendable return value from ${problem.fn}()`);
      return JSON.stringify({ ok: true, value: value === undefined ? null : value });
    } catch (error) {
      return JSON.stringify({ ok: false, error: String(error.message) });
    }
  });
  const html = ui.html.replace(/<head[^>]*>/i, head => `${head}<script>${bridgeScript(rt.functionNames().filter(n => !n.endsWith('_')))}</script>`);
  await page.setContent(html, { waitUntil: 'load' });
  await settle(page);
  return { page, errors };
}

async function settle(page) {
  await page.waitForTimeout(60);
  for (let i = 0; i < 100 && (await page.evaluate(() => window.__pending).catch(() => 0)); i++) await page.waitForTimeout(30);
  await page.waitForTimeout(80);
}

test('audit, scan, analyze, report and fix a spreadsheet from the sidebar', { skip: !pw && 'playwright is not installed', timeout: 180000 }, async t => {
  const browser = await pw.chromium.launch();
  const badName = 'Bad <img src=x onerror=alert(1)>';
  const rt = createAddonRuntime(SRC, {
    spreadsheet: {
      name: 'Slow file',
      sheets: {
        Data: Array.from({ length: 21 }, (_, i) => [`=NOW()+${i}`, i]),
        [badName]: [['=A1+1']],
      },
    },
  });
  rt.eval(`SpreadsheetApp.getActive().getSheetByName('Data').insertRowsAfter(1000, 19000)`);
  rt.open('FULL');
  try {
    rt.call('openSidebar');
    const { page, errors } = await openUi(browser, rt, rt.lastUi());
    const alerts = () => page.locator('#alerts').innerText();

    await t.test('Run Complete Audit shows the score, the counts and escaped issues', async () => {
      await page.click('#btn-audit');
      await settle(page);
      assert.match(await alerts(), /Audit completed: 3 issue\(s\), score 75\/100/);
      assert.equal(await page.locator('#score-value').innerText(), '75');
      assert.deepEqual(await page.locator('.stat-value').allInnerTexts(), ['1', '2', '0']);
      await page.click('.tab[data-tab="issues"]');
      const issues = await page.locator('#issues-list').innerText();
      assert.match(issues, /refer to their own cell/);
      assert.ok(issues.includes(badName), 'the sheet name is shown as text');
      assert.equal(await page.locator('#issues-list img').count(), 0, 'no markup from the sheet name');
      assert.match(issues, /21 volatile function calls \(NOW ×21\)/);
      assert.match(issues, /19,979 empty rows below the data/);
      assert.equal(await page.locator('#btn-audit').isEnabled(), true);
    });

    await t.test('Quick Scan shows real sizes', async () => {
      await page.click('.tab[data-tab="audit"]');
      await page.click('#btn-quick');
      await settle(page);
      const card = await page.locator('#quick-results').innerText();
      assert.match(card, /Quick Scan[\s\S]*Cells used\s+546,000 of 10,000,000 \(5\.5%\)/);
      assert.match(card, /Largest sheets\s+Data: 520,000 cells/);
      assert.match(card, /many unused cells/);
      assert.match(card, /Active sheet: [^\n]+\n[\s\S]*Data range\s+[\d,]+ rows × [\d,]+ columns[\s\S]*Formulas\s+21 \(volatile calls 21[\s\S]*Issues on this sheet\s+0 critical, 2 warning, 0 info/);
    });

    await t.test('Analyze Formulas Only shows the formula results and updates the Issues tab', async () => {
      await page.click('#btn-formulas');
      await settle(page);
      const card = await page.locator('#quick-results').innerText();
      assert.match(card, /Formula Analysis[\s\S]*Formulas\s+22[\s\S]*Volatile function calls\s+21[\s\S]*referring to their own cell\s+1/);
      await page.click('.tab[data-tab="issues"]');
      assert.match(await page.locator('#issues-intro').innerText(), /Formula issues found by the last formula analysis/);
      assert.equal(await page.locator('#issues-list .issue-item').count(), 2);
      await page.click('.tab[data-tab="audit"]');
    });

    await t.test('Generate Report writes the report sheet', async () => {
      await page.click('#btn-report');
      await settle(page);
      assert.match(await alerts(), /Performance report written to the "SheetSpeed Report" sheet \(score 75\/100, 3 issues\)/);
      assert.ok(rt.sheetNames().includes('SheetSpeed Report'));
    });

    await t.test('the Fixes tab trims the empty rows and columns of the chosen sheet', async () => {
      await page.click('#btn-audit');
      await settle(page);
      await page.click('.tab[data-tab="recommendations"]');
      assert.equal(await page.locator('#auto-optimize-section').isVisible(), true);
      assert.equal(await page.inputValue('#opt-sheet'), 'Data', 'the sheet with the most unused cells comes first');
      assert.equal(await page.locator('#opt-trim-rows-label').innerText(), 'Delete 19,979 empty rows below the data');
      assert.equal(await page.locator('#opt-trim-cols-label').innerText(), 'Delete 24 empty columns right of the data');
      assert.match(await page.locator('#recommendations-list').innerText(), /Delete Unused Rows and Columns[\s\S]*Automatic fix available above/);
      await page.click('#btn-optimize');
      await settle(page);
      await settle(page);
      assert.match(await alerts(), /Optimized "Data"\.\nDeleted 19,979 empty rows\nDeleted 24 empty columns/);
      assert.equal(rt.eval(`SpreadsheetApp.getActive().getSheetByName('Data').getMaxRows()`), 21);
      assert.equal(rt.eval(`SpreadsheetApp.getActive().getSheetByName('Data').getMaxColumns()`), 2);
      assert.equal(await page.locator('#score-value').innerText(), '80', 'the audit runs again after the fix');
    });

    await t.test('the Tips tab lists the tips', async () => {
      await page.click('.tab[data-tab="tips"]');
      await settle(page);
      assert.ok((await page.locator('.tip-item').count()) >= 8);
      assert.match(await page.locator('#tips-list').innerText(), /Batch operations in Apps Script/);
      assert.deepEqual(errors, []);
    });
    await page.close();
  } finally {
    await browser.close();
  }
});
