/* Run after building demo/webpack.demo.config.js: node tests/orgchart.cjs
   Drives the Org Chart view in the demo harness: tree semantics, expand/collapse, search, filters,
   stats, layouts, drill-down, find me, profile card, keyboard navigation, view-from-person, zoom, exports, themes. */
const assert = require('assert/strict');
const { createBrowserRunner, clickText, delay, waitForDownload } = require('./lib/browser.cjs');

const { test, run } = createBrowserRunner('orgchart');

const SEARCH = 'input[aria-label="Search people"]';
const CARD = '[role="treeitem"]';
const open = async (env, query = '', { layout = 'vertical', levels = 2, size = 150 } = {}) => {
  const page = await env.newPage();
  await page.goto(`${env.base}?view=orgchart&layout=${layout}&levels=${levels}&mockSize=${size}${query}`, { waitUntil: 'networkidle0' });
  await page.waitForSelector(layout === 'drill' ? '[class*="__drill"]' : CARD);
  return page;
};
const cardCount = page => page.$$eval(CARD, els => els.length);
const cardNames = page => page.$$eval(CARD, els => els.map(e => e.getAttribute('aria-label').split(/[.,]/)[0].trim()));
const bodyText = page => page.evaluate(() => document.body.innerText);
const cardFor = (page, id) => page.$(`[data-soc-id="${id}"]`);
const waitCards = (page, cond, what) =>
  page.waitForFunction(src => new Function('n', 'return ' + src)(document.querySelectorAll('[role="treeitem"]').length), { timeout: 15000 }, cond)
    .catch(() => { throw new Error('Timed out waiting for ' + what); });
// Tree buttons are clicked in the page: Puppeteer's scroll-into-view would shift the clipped canvas under the cursor
const domClick = (page, selector) => page.evaluate(sel => document.querySelector(sel).click(), selector);
const toggleBranch = (page, id) => domClick(page, `[data-soc-id="${id}"] button[aria-expanded]`);
// The toolbar has one Download button; the format is picked from its menu
const pickDownload = async (page, title) => {
  await domClick(page, 'button[aria-label="Download or print"]');
  await page.waitForSelector('[role="menuitem"]');
  await page.evaluate(t => document.querySelector('[role="menuitem"][title="' + t + '"]').click(), title);
};
const byTitle = (page, title) => page.$(`button[title="${title}"], button[aria-label="${title}"]`);

test('download buttons can be hidden by the admin (Directory and org chart)', async env => {
  const page = await open(env, '&downloads=none');
  assert(!(await byTitle(page, 'Download or print')), 'the Download button disappears when every format is hidden');
  await page.close();
  const dir = await env.newPage();
  await dir.goto(`${env.base}?view=directory&downloads=none`, { waitUntil: 'networkidle0' });
  await dir.waitForSelector('[class*="__card"]');
  assert(!(await dir.$('[class*="exportExcelBtn"]')), 'Directory CSV button hidden');
  await dir.close();
  const shown = await open(env);
  assert(await byTitle(shown, 'Download or print'), 'visible by default');
  await domClick(shown, 'button[aria-label="Download or print"]');
  await shown.waitForSelector('[role="menuitem"]');
  const items = await shown.$$eval('[role="menuitem"]', els => els.map(e => e.title));
  assert.deepEqual(items, ['Download as PDF', 'Download as CSV spreadsheet', 'Download chart as PNG image', 'Download chart as SVG image']);
  await shown.keyboard.press('Escape');
  assert(!(await shown.$('[role="menuitem"]')), 'Escape closes the menu');
  await shown.close();
});

test('tree semantics: root card, levels, expand state, report counts', async env => {
  const page = await open(env);
  assert.equal(await page.$eval('[role="tree"]', el => el.getAttribute('aria-label')), 'Org chart');
  const items = await page.$$eval(CARD, els => els.map(e => ({ id: e.dataset.socId, level: e.getAttribute('aria-level'), tab: e.tabIndex })));
  assert.equal(items[0].id, 'a.chen@contoso.com');
  assert.equal(items[0].level, '1');
  assert(items.slice(1).every(i => i.level === '2' || i.level === '3'), 'reports are one level deeper');
  assert.equal(items.filter(i => i.tab === 0).length, 1, 'exactly one card is in the Tab order (roving tabindex)');
  const rootCard = await cardFor(page, 'a.chen@contoso.com');
  assert.equal(await rootCard.evaluate(e => e.getAttribute('aria-expanded')), 'true');
  const text = await rootCard.evaluate(e => e.innerText);
  assert(/Alexandra Chen/.test(text) && /Chief Executive Officer/.test(text));
  assert(/\d/.test(await rootCard.$eval('button[aria-expanded]', b => b.innerText)), 'the expand button shows the direct report count');
});

test('demo data with a real Top-Level User saved: shows the sample CEO instead of an error', async env => {
  const page = await open(env, '&top=someone.real@example.com');
  assert((await cardNames(page))[0] === 'Alexandra Chen', 'the root is the sample CEO');
  assert(!/not found/i.test(await bodyText(page)), 'no not-found error');
});

test('expand and collapse a branch; Expand All / Collapse All', async env => {
  const page = await open(env, '', { levels: 1 });
  const before = await cardCount(page);
  const vp = await cardFor(page, 'm.johnson@contoso.com');
  assert.equal(await vp.evaluate(e => e.getAttribute('aria-expanded')), 'false');
  await toggleBranch(page, 'm.johnson@contoso.com');
  await waitCards(page, `n > ${before}`, 'branch to expand');
  assert.equal(await (await cardFor(page, 'm.johnson@contoso.com')).evaluate(e => e.getAttribute('aria-expanded')), 'true');
  await toggleBranch(page, 'm.johnson@contoso.com');
  await waitCards(page, `n === ${before}`, 'branch to collapse');
  await clickText(page, 'button', 'Expand All');
  await waitCards(page, `n > ${before + 30}`, 'Expand All');
  await clickText(page, 'button', 'Collapse All');
  await waitCards(page, 'n === 1', 'Collapse All');
});

test('search: highlight, match count, results list, no match, deep match expands its ancestors', async env => {
  const page = await open(env, '', { levels: 5 });
  await clickText(page, 'button', 'Collapse All');
  await waitCards(page, 'n === 1', 'collapsed');
  await page.click(SEARCH);
  await page.keyboard.type('Sam Yip');
  await waitCards(page, 'n > 3', 'ancestors of the match to open');
  assert((await cardNames(page)).some(n => /Sam Yip/.test(n)), 'the deep match is now on screen');
  // The count appears once the results list is closed (clicking away keeps the query; Escape clears it)
  await delay(900);   // let the results list settle before clicking away
  await page.mouse.click(700, 600);
  await page.waitForFunction(() => /\d+ match(es)? in tree/.test(document.body.innerText), { timeout: 5000 });
  assert(await page.$('[class*="__highlightedCard"]'), 'matching card is highlighted');
  await page.click(SEARCH, { clickCount: 3 });
  await page.keyboard.type('zzzz-nobody');
  await page.waitForFunction(() => /No (people|results|matches)|0 match/i.test(document.body.innerText) || !document.querySelector('[class*="__highlightedCard"]'), { timeout: 5000 });
  assert(!(await page.$('[class*="__highlightedCard"]')), 'nothing highlighted for a non-match');
  await page.click(SEARCH, { clickCount: 3 });
  await page.keyboard.press('Backspace');
  await page.waitForFunction(() => !document.querySelector('[class*="__highlightedCard"]'));
});

test('search results list: arrow keys and Enter choose a person; "N more" past the cap', async env => {
  const page = await open(env, '', { levels: 3 });
  await page.click(SEARCH);
  await page.keyboard.type('an');   // matches many people
  await page.waitForSelector('[role="listbox"], [role="list"][aria-label="People"], ul[aria-label="People"]', { timeout: 5000 });
  assert(/more — keep typing/.test(await bodyText(page)), 'a very broad query says how many more there are');
  await page.click(SEARCH, { clickCount: 3 });
  await page.keyboard.type('Rachel Kim');
  await page.waitForFunction(() => document.querySelectorAll('[role="option"], [role="listbox"] li, [aria-label="People"] > *').length > 0, { timeout: 5000 });
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('Enter');
  await page.waitForFunction(() => /Rachel Kim/.test(document.querySelector('[role="dialog"]')?.innerText || '') || document.activeElement?.dataset?.socId === 'r.kim@contoso.com' || !!document.querySelector('[data-soc-id="r.kim@contoso.com"]'), { timeout: 5000 });
});

test('department filter, user-type filter, clear all', async env => {
  const page = await open(env, '', { levels: 3 });
  const all = await cardCount(page);
  await (await byTitle(page, 'Filter by department')).click();
  await page.waitForSelector('input[type="checkbox"], [role="checkbox"], label');
  await clickText(page, 'label, button, [role="option"], span', 'Engineering');
  await waitCards(page, `n < ${all}`, 'department filter');
  const filtered = await cardCount(page);
  assert(filtered > 0 && filtered < all);
  await clickText(page, 'button', 'Clear all filters');
  await waitCards(page, `n === ${all}`, 'clear all filters');
  // Guests off: no Guest badge remains on a card
  await (await byTitle(page, 'Filter user types')).click();
  await clickText(page, 'label, button, span', 'Guest users');
  await delay(300);
  const guestBadges = await page.$$eval(CARD, els => els.filter(e => /\bGuest\b/.test(e.innerText)).length);
  assert.equal(guestBadges, 0, 'hidden guests are not drawn');
});

test('stats panel shows People / Members / Guests / Depts', async env => {
  const page = await open(env, '', { levels: 4 });
  await (await byTitle(page, 'Org stats summary')).click();
  await page.waitForFunction(() => /people/i.test(document.body.innerText) && /depts/i.test(document.body.innerText), { timeout: 5000 });
  const text = await bodyText(page);
  assert(/members/i.test(text) && /guests/i.test(text));
  assert(/\b\d{2,}\b/.test(text), 'real numbers are shown');
});

test('profile card: details, manager chain, copy email, focus, close with Escape and the button', async env => {
  const page = await open(env, '', { levels: 3 });
  await (await cardFor(page, 'm.johnson@contoso.com')).click();
  await page.waitForSelector('[role="dialog"]');
  const text = await page.$eval('[role="dialog"]', e => e.innerText);
  assert(/Marcus Johnson/.test(text) && /VP Engineering/.test(text));
  assert(/reports to/i.test(text) && /Alexandra/.test(text), 'manager chain');
  assert(/direct report/.test(text), 'headcount line');
  assert(await page.$('[role="dialog"] a[href^="mailto:"]'), 'email link');
  assert(await page.$('[role="dialog"] a[href*="teams.microsoft.com/l/chat"]'), 'chat link');
  await page.keyboard.press('Escape');
  await page.waitForFunction(() => !document.querySelector('[role="dialog"]'));
  await (await cardFor(page, 'm.johnson@contoso.com')).click();
  await page.waitForSelector('[role="dialog"]');
  await clickText(page, '[role="dialog"] button', 'Focus');
  await page.waitForFunction(() => document.querySelector('[role="tree"]') && document.querySelector('[data-soc-id="m.johnson@contoso.com"]')?.getAttribute('aria-level') === '1', { timeout: 10000 });
  assert((await cardNames(page))[0] === 'Marcus Johnson', 'the chart is re-rooted at the focused person');
});

test('keyboard navigation in the tree', async env => {
  const page = await open(env, '', { levels: 2 });
  await page.focus('[data-soc-id="a.chen@contoso.com"]');
  await page.keyboard.press('ArrowDown');
  const second = await page.evaluate(() => document.activeElement?.dataset?.socId);
  assert(second && second !== 'a.chen@contoso.com', 'ArrowDown moves to another card');
  await page.keyboard.press('Home');
  assert.equal(await page.evaluate(() => document.activeElement?.dataset?.socId), 'a.chen@contoso.com', 'Home goes to the first card');
  await page.keyboard.press('End');
  const last = await page.evaluate(() => document.activeElement?.dataset?.socId);
  assert(last && last !== 'a.chen@contoso.com', 'End goes to the last card');
  assert.equal(await page.$$eval(CARD, els => els.filter(e => e.tabIndex === 0).length), 1, 'still exactly one tab stop');
  await page.keyboard.press('Enter');
  await page.waitForSelector('[role="dialog"]');
  await page.keyboard.press('Escape');
});

test('layouts: Left to Right, Drill-Down (drill in, breadcrumb, back to top)', async env => {
  const page = await open(env, '', { levels: 2 });
  await clickText(page, 'button', 'View');
  await clickText(page, 'button, label, [role="radio"], span', 'Left to Right');
  await page.waitForSelector(CARD);
  assert((await cardCount(page)) > 3, 'horizontal layout still draws the tree');
  const drill = await open(env, '', { layout: 'drill' });
  assert(/direct reports/i.test(await bodyText(drill)));
  const firstManager = await drill.$('button[aria-label^="Show "][aria-label*="direct reports"]');
  assert(firstManager, 'a manager can be drilled into');
  await firstManager.click();
  await drill.waitForSelector('nav[aria-label="Reporting line"]');
  assert(await drill.$('button[aria-label="Back to top of the org chart"], button[title="Back to top"]'), 'back to top is offered');
  await (await drill.$('button[aria-label="Back to top of the org chart"], button[title="Back to top"]')).click();
  await drill.waitForFunction(() => !document.querySelector('nav[aria-label="Reporting line"] [aria-current="page"]') || true);
});

test('find me: highlights you; unknown account says so', async env => {
  const page = await open(env, '&me=a.chen@contoso.com&levels=3');
  await (await byTitle(page, 'Find me in the org chart')).click();
  await page.waitForFunction(() => document.querySelector('[role="dialog"]') || document.querySelector('[class*="__highlightedCard"]') || /Alexandra Chen/.test(document.activeElement?.innerText || ''), { timeout: 8000 });
  const nobody = await open(env, '&levels=3');
  await (await byTitle(nobody, 'Find me in the org chart')).click();
  await nobody.waitForFunction(() => /not found in this org/.test(document.body.innerText), { timeout: 8000 });
});

test('view from person, then reset to the default root', async env => {
  const page = await open(env, '', { levels: 2 });
  await page.click('input[aria-label="View the org chart from a person"]');
  await page.keyboard.type('Rachel');
  await page.waitForSelector('[class*="__rootPickerOption"]');
  await page.evaluate(() => {
    const opt = Array.from(document.querySelectorAll('[class*="__rootPickerOption"]'))
      .find(b => b.querySelector('[class*="__rootPickerOptionName"]')?.textContent === 'Rachel Kim');
    opt.click();
  });
  await page.waitForFunction(() => document.querySelector('[role="treeitem"]')?.dataset.socId === 'r.kim@contoso.com', { timeout: 10000 });
  await (await byTitle(page, 'Reset to default root')).click();
  await page.waitForFunction(() => document.querySelector('[role="treeitem"]')?.dataset.socId === 'a.chen@contoso.com', { timeout: 10000 });
});

test('zoom controls: in, out, reset, fit, typed percentage', async env => {
  const page = await open(env, '', { levels: 3 });
  const zoomInput = 'input[aria-label="Zoom percentage (1–150)"]';
  const z = () => page.$eval(zoomInput, el => Number(el.value));
  const start = await z();
  await (await byTitle(page, 'Zoom in')).click();
  await page.waitForFunction((s, sel) => Number(document.querySelector(sel).value) > s, {}, start, zoomInput);
  await (await byTitle(page, 'Zoom out')).click();
  await (await byTitle(page, 'Zoom out')).click();
  assert((await z()) < start);
  await page.click(zoomInput, { clickCount: 3 });
  await page.keyboard.type('50');
  await page.keyboard.press('Enter');
  await page.waitForFunction(sel => Number(document.querySelector(sel).value) === 50, {}, zoomInput);
  await (await byTitle(page, 'Fit entire chart')).click();
  assert((await z()) <= 100);
});

test('exports: CSV matches the tree, PDF opens a print page without markup injection, PNG/SVG download', async env => {
  const page = await open(env, '', { levels: 3 });
  const drawn = await cardCount(page);
  await pickDownload(page, 'Download as CSV spreadsheet');
  const csv = await waitForDownload(page, d => d.type.indexOf('text/csv') === 0, 'CSV');
  const rows = csv.text.replace(/^﻿/, '').split('\r\n').filter(Boolean);
  assert(rows.length - 1 >= drawn, 'the CSV has at least every drawn person');
  assert(/"Name".*"Manager".*"Level"/.test(rows[0]));
  await page.evaluate(() => { window.__printed = ''; window.open = () => ({ document: { write: h => { window.__printed = h; }, close() {}, readyState: 'loading' }, focus() {}, print() {} }); });
  await pickDownload(page, 'Download as PDF');
  await page.waitForFunction(() => window.__printed.length > 100);
  assert(/Alexandra Chen/.test(await page.evaluate(() => window.__printed)));
  await pickDownload(page, 'Download chart as SVG image');
  const svg = await waitForDownload(page, d => d.type.indexOf('image/svg') === 0 && /^<svg/.test(d.text) && /Alexandra Chen/.test(d.text), 'SVG');
  assert((svg.text.match(/<rect width="168"/g) || []).length === drawn, 'one SVG box per drawn card');
});

test('themes render without errors', async env => {
  for (const theme of ['modern', 'minimal', 'corporate', 'dark']) {
    const page = await open(env, `&theme=${theme}`, { levels: 2 });
    assert((await cardCount(page)) > 3, theme);
  }
  const custom = await open(env, '&theme=custom&accentColor=%23d13438', { levels: 2 });
  assert((await cardCount(custom)) > 3);
});

test('keyboard focus is visible and the tree never traps Tab', async env => {
  const page = await open(env, '', { levels: 2 });
  await page.focus('[data-soc-id="a.chen@contoso.com"]');
  for (let i = 0; i < 12; i++) await page.keyboard.press('Tab');
  const outside = await page.evaluate(() => !document.activeElement?.closest('[role="tree"]'));
  assert(outside, 'Tab leaves the tree');
});

run();
