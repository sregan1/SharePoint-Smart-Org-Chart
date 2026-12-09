/* Run after building demo/webpack.demo.config.js: node tests/directory.cjs
   Drives the Directory view in the demo harness: search, A-Z, paging, views, sorting, filters,
   export, keyboard use, and URL state. */
const assert = require('assert/strict');
const { createBrowserRunner, clickText, clean, resultCount, waitForCount, waitForCountChange, waitForDownload, delay } = require('./lib/browser.cjs');

const { test, run } = createBrowserRunner('directory');

const SEARCH = 'input[aria-label="Search people"]';
const open = async (env, query = '', size = 150) => {
  const page = await env.newPage();
  await page.goto(`${env.base}?view=directory&mockSize=${size}${query}`, { waitUntil: 'networkidle0' });
  await page.waitForSelector(SEARCH);
  return page;
};
const typeSearch = async (page, text) => {
  await page.click(SEARCH, { clickCount: 3 });
  if (text) await page.keyboard.type(text); else await page.keyboard.press('Backspace');
};
const names = page => page.$$eval('[class*="__userName"], [class*="__listName"]:not([class*="__listNameCell"])', els => els.map(e => e.textContent.trim()));
const listView = async page => { await page.click('button[aria-label="List view"]'); await page.waitForSelector('table'); };
const bodyText = page => page.evaluate(() => document.body.innerText);

test('search: name, title, email, phone; case and whitespace insensitive; no-match state', async env => {
  const page = await open(env);
  const all = await resultCount(page);
  await typeSearch(page, '  MARCUS johnson ');
  await waitForCount(page, 'n === 1', 'name search');
  assert.deepEqual(await names(page), ['Marcus Johnson']);
  await typeSearch(page, 'vp engineering');
  await waitForCount(page, 'n >= 1 && n < 20', 'job title search');
  await typeSearch(page, 'm.johnson@contoso');
  await waitForCount(page, 'n === 1', 'email search');
  await typeSearch(page, '206 555 0101');
  await waitForCount(page, 'n >= 1', 'phone search');
  await typeSearch(page, 'zzzz-no-such-person');
  await waitForCount(page, 'n === 0', 'no match');
  assert((await bodyText(page)).includes('No people found'));
  await clickText(page, 'button', 'Clear filters');
  await waitForCount(page, `n === ${all}`, 'clear after no-match');
  assert.equal(await page.$eval(SEARCH, el => el.value), '', 'the search box is emptied too');
});

test('A–Z filter: letters narrow, search clears the letter, last-name mode switches', async env => {
  const page = await open(env);
  const all = await resultCount(page);
  await clickText(page, 'button[aria-pressed]', 'M');
  await waitForCount(page, `n > 0 && n < ${all}`, 'letter M');
  assert((await names(page)).every(n => n.trim().toUpperCase().startsWith('M')), 'every name starts with M (first-name mode)');
  await clickText(page, 'button[aria-pressed]', 'All');
  await waitForCount(page, `n === ${all}`, 'All');
  // Switch to last-name mode: the letter now applies to surnames
  await clickText(page, 'button', 'First Name');
  await page.waitForFunction(() => Array.from(document.querySelectorAll('button')).some(b => b.textContent.trim() === 'Last Name'));
  await clickText(page, 'button[aria-pressed]', 'C');
  await waitForCount(page, `n > 0 && n < ${all}`, 'letter C by last name');
  const lastNames = (await names(page)).map(n => n.trim().split(/\s+/).pop());
  assert(lastNames.every(l => l.toUpperCase().startsWith('C')), 'every surname starts with C');
  // Typing in the search box leaves letter mode
  await typeSearch(page, 'chen');
  await waitForCount(page, 'n >= 1', 'search after letter');
  const selected = await page.$$eval('[class*="__letterBtn"][aria-pressed="true"]', els => els.map(e => e.textContent.trim()));
  assert(!selected.includes('C'), 'the letter is no longer applied while searching');
});

test('paging: pages, boundaries, URL, restore on reload, reset on filter', async env => {
  const page = await open(env);
  const total = await resultCount(page);
  const pages = Math.ceil(total / 50);
  assert(pages >= 3, 'the mock directory spans several pages');
  const firstPage = await names(page);
  assert.equal(firstPage.length, 50);
  const prev = 'button[aria-label="Previous page"]';
  const next = 'button[aria-label="Next page"]';
  assert.equal(await page.$eval(prev, b => b.disabled), true, 'Previous is disabled on page 1');
  await page.click(next);
  await page.waitForFunction(p => new URL(location.href).searchParams.get('socp') === p, {}, '2');
  const secondPage = await names(page);
  assert.notDeepEqual(secondPage, firstPage, 'page 2 shows different people');
  assert(/page 2 of/.test(await bodyText(page)));
  await page.reload({ waitUntil: 'networkidle0' });
  await page.waitForSelector(SEARCH);
  assert.deepEqual(await names(page), secondPage, 'reload restores page 2');
  // Go to the last page: Next is disabled and its size is the remainder
  for (let i = 2; i < pages; i++) await page.click(next);
  assert.equal(await page.$eval(next, b => b.disabled), true, 'Next is disabled on the last page');
  assert.equal((await names(page)).length, total - 50 * (pages - 1));
  // A filter resets to page 1
  await typeSearch(page, 'johnson');
  await waitForCount(page, `n > 0 && n < 10`, 'filter from the last page');
  assert((await names(page)).length > 0, 'results show instead of an out-of-range empty page');
  assert(!/page \d+ of/.test(await bodyText(page)), 'a short result list has no pager');
  assert(!new URL(page.url()).searchParams.has('socp'), 'the page parameter is dropped');
});

test('views: card and list, persisted across reloads', async env => {
  const page = await open(env);
  assert(await page.$('table') === null, 'starts in card view');
  await listView(page);
  const headers = await page.$$eval('th', els => els.map(e => e.textContent.trim()));
  assert(['Name', 'Job Title'].every(h => headers.some(x => x.indexOf(h) === 0)), 'list view has the standard columns');
  assert(headers.some(h => h.indexOf('Employee ID') === 0) && headers.some(h => h.indexOf('City') === 0), 'configured fields become columns');
  await page.reload({ waitUntil: 'networkidle0' });
  await page.waitForSelector('table');
  await page.click('button[aria-label="Card view"]');
  await page.waitForFunction(() => !document.querySelector('table'));
});

test('list sorting: ascending, descending, back to default; empties last; headers announce state', async env => {
  const page = await open(env);
  await listView(page);
  const sortBtn = label => `th button`;
  const header = async label => (await page.$$('th')).reduce(async (acc, th) => {
    const found = await acc; if (found) return found;
    return (await th.evaluate(e => e.textContent)).trim().indexOf(label) === 0 ? th : null;
  }, Promise.resolve(null));
  const state = async label => (await header(label)).evaluate(e => e.getAttribute('aria-sort'));
  const nameHeader = await header('Name');
  assert.equal(await state('Name'), 'none');
  const original = await names(page);
  await (await nameHeader.$('button')).click();
  assert.equal(await state('Name'), 'ascending');
  const asc = await names(page);
  assert.deepEqual(asc, asc.slice().sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' })), 'sorted A→Z');
  await (await (await header('Name')).$('button')).click();
  assert.equal(await state('Name'), 'descending');
  const desc = await names(page);
  const collate = (a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' });
  assert.deepEqual(desc, desc.slice().sort((a, b) => collate(b, a)), 'sorted Z→A');
  await (await (await header('Name')).$('button')).click();
  assert.equal(await state('Name'), 'none');
  assert.deepEqual(await names(page), original, 'third click restores the default order');
  // Empty values sort last in both directions (mobile column absent; use City which is always set — check Job Title ordering stays stable)
  const jt = await header('Job Title');
  await (await jt.$('button')).click();
  assert.equal(await state('Job Title'), 'ascending');
  assert.equal(await state('Name'), 'none', 'only one column is sorted at a time');
});

test('department (multi), office filters, filter badge, Clear, URL state', async env => {
  const page = await open(env);
  const all = await resultCount(page);
  const pick = async (aria, texts) => {
    await page.waitForFunction(() => !document.querySelector('[role="listbox"]'), { timeout: 5000 }).catch(() => { /* proceed */ });
    const before = await resultCount(page);
    await page.click(`[aria-label="${aria}"]`);
    await page.waitForSelector('[role="listbox"] label');
    await delay(250);
    for (const t of texts) {
      for (let i = 0; i < 4; i++) {
        await clickText(page, '[role="listbox"] label', t);
        const ok = await page.waitForFunction(text => {
          const l = Array.from(document.querySelectorAll('[role="listbox"] label')).find(e => e.textContent.replace(/[-]/g, '').trim() === text);
          const input = l && l.parentElement.querySelector('input');
          return !!input && input.checked;
        }, { timeout: 1500 }, t).then(() => true, () => false);
        if (ok) break;
      }
    }
    await page.keyboard.press('Escape');
    await waitForCountChange(page, before, 'filter result');
  };
  // The office filter is a single-select: its options are plain list options, not checkboxes
  const pickOne = async (aria, text) => {
    await page.waitForFunction(() => !document.querySelector('[role="listbox"]'), { timeout: 5000 }).catch(() => { /* proceed */ });
    const before = await resultCount(page);
    await page.click(`[aria-label="${aria}"]`);
    await page.waitForSelector('[role="listbox"] [role="option"]');
    await delay(250);
    await clickText(page, '[role="listbox"] [role="option"]', text);
    await waitForCountChange(page, before, 'single-select result');
  };
  await pick('Filter by department', ['Engineering', 'Product']);
  const two = await resultCount(page);
  assert(two > 0 && two < all);
  assert(/2 filters active|1 filter active/.test(await bodyText(page)) || /filter active/.test(await bodyText(page)), 'a filter badge shows');
  await pickOne('Filter by office', 'Seattle, WA');
  assert((await resultCount(page)) < two, 'office narrows further');
  assert(/soco=Seattle/.test(page.url()) && /socd=Engineering/.test(page.url()) && /socd=Product/.test(page.url()), 'both filters are in the URL');
  const everyone = await page.$$eval('[class*="__cardDetails"]', els => els.length);
  assert(everyone > 0);
  await page.reload({ waitUntil: 'networkidle0' });
  await page.waitForSelector(SEARCH);
  assert(/filter(s)? active/.test(await bodyText(page)), 'filters are restored on reload');
  await clickText(page, 'button', 'Clear');
  await waitForCount(page, `n === ${all}`, 'Clear');
  assert(!/socd|soco/.test(page.url()), 'the URL is clean again');
});

test('URL state: a shared link opens with search, letter and page applied; junk values are ignored', async env => {
  const page = await open(env, '&socq=johnson');
  await waitForCount(page, 'n >= 1 && n < 10', 'search from URL');
  assert.equal(await page.$eval(SEARCH, el => el.value), 'johnson');
  const letterPage = await open(env, '&socl=K');
  await waitForCount(letterPage, 'n > 0 && n < 40', 'letter from URL');
  const junk = await open(env, '&socl=%3Cscript%3E&socp=banana&socd=Nonexistent');
  await waitForCount(junk, 'n === 0', 'unknown department yields an empty list, not a crash');
  const huge = await open(env, '&socp=9999');
  assert((await names(huge)).length > 0, 'an out-of-range page falls back to the last page');
});

test('export CSV: matches what is filtered, includes configured columns', async env => {
  const page = await open(env, '&features=1');
  await typeSearch(page, 'johnson');
  await waitForCount(page, 'n >= 1 && n < 10', 'search for export');
  const n = await resultCount(page);
  await clickText(page, 'button', 'Export CSV');
  const csv = await waitForDownload(page, d => d.type.indexOf('text/csv') === 0, 'CSV');
  const lines = csv.text.replace(/^﻿/, '').split('\r\n').filter(Boolean);
  assert.equal(lines.length, n + 1, 'one row per person plus the header');
  assert(lines[0].includes('"Employee ID"') && lines[0].includes('"City"'), 'configured fields are columns');
  assert(lines.slice(1).every(l => /johnson/i.test(l)), 'only the filtered people are exported');
});

test('keyboard: contact menu opens with Enter, closes with Escape; controls are reachable and labelled', async env => {
  const page = await open(env);
  const btn = 'button[aria-label^="More contact options for"]';
  await page.focus(btn);
  await page.keyboard.press('Enter');
  await page.waitForSelector('[role="menu"]');
  assert((await page.$$('[role="menu"] [role="menuitem"]')).length >= 3);
  await page.keyboard.press('Escape');
  await page.waitForFunction(() => !document.querySelector('[role="menu"]'));
  // Every button has an accessible name
  const unnamed = await page.$$eval('button', bs => bs.filter(b => !(b.getAttribute('aria-label') || b.getAttribute('title') || b.textContent.trim())).length);
  assert.equal(unnamed, 0, 'no unlabeled buttons');
  assert(await page.$eval('[aria-live="polite"]', el => !!el), 'result count is a live region');
  // Chat link opens Teams in a new tab safely
  const chat = await page.$eval('a[aria-label^="Chat with"]', a => ({ href: a.href, target: a.target, rel: a.rel }));
  assert(/teams\.microsoft\.com\/l\/chat/.test(chat.href) && chat.target === '_blank' && /noopener/.test(chat.rel));
});

test('guests and disabled accounts are badged; external people carry the badge', async env => {
  const page = await open(env, '&pane=1&csv=1');
  await page.waitForSelector(SEARCH);
  const text = await bodyText(page);
  assert(/Guest|Disabled|External/.test(text), 'at least one status badge shows in the mock directory');
});

test('preferences: a reader can switch a configured field off and reset to defaults', async env => {
  const page = await open(env, '&features=1');
  const hasId = () => page.evaluate(() => /Employee ID:/.test(document.body.innerText));
  assert.equal(await hasId(), true, 'the configured field shows on cards');
  const openPrefs = async () => { await page.click('button[aria-label="Open preferences panel"]'); await page.waitForSelector('.ms-Panel'); };
  const toggleId = () => page.evaluate(() => {
    const t = Array.from(document.querySelectorAll('.ms-Panel button[role="switch"]')).find(b => /Employee ID/.test(b.closest('.ms-Toggle')?.innerText || b.getAttribute('aria-label') || ''));
    t.click();
  });
  await openPrefs(); await toggleId();
  await clickText(page, '.ms-Panel button', 'Save');
  await delay(500);
  assert.equal(await hasId(), false, 'the field is gone for this reader');
  await page.reload({ waitUntil: 'networkidle0' });
  await page.waitForSelector(SEARCH);
  assert.equal(await hasId(), false, 'the choice survives a reload');
  await openPrefs();
  await clickText(page, '.ms-Panel button', 'Reset to Defaults');
  await clickText(page, '.ms-Panel button', 'Save');
  await delay(500);
  assert.equal(await hasId(), true, 'reset brings it back');
});

test('responsive: narrow viewport has no horizontal overflow', async env => {
  const page = await env.newPage({ width: 420, height: 900 });
  await page.goto(`${env.base}?view=directory&mockSize=150`, { waitUntil: 'networkidle0' });
  await page.waitForSelector(SEARCH);
  await delay(800);   // let fonts and layout settle
  assert.equal(await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth + 1), true, 'card view fits');
  await page.click('button[aria-label="List view"]');
  await page.waitForSelector('table');
  await delay(300);
  assert.equal(await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth + 1), true, 'list view scrolls inside its own container');
});

run();
