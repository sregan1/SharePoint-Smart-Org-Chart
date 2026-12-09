/* Run after building demo/webpack.demo.config.js: node tests/features.cjs
   Drives the demo harness (mock data) through the Directory filters, URL state,
   contact actions, and the chart image export, minimap and card fields. */
const assert = require('assert/strict');
const fs = require('fs');
const path = require('path');
const http = require('http');
const puppeteer = require('puppeteer-core');

const root = path.resolve(__dirname, '../demo/dist');
const delay = ms => new Promise(resolve => setTimeout(resolve, ms));

// Counts shown by the Directory ("42 people" / "1 person"). Fluent adds other live regions, so match the text.
const readCount = () => {
  const regions = document.querySelectorAll('[aria-live="polite"]');
  for (let i = 0; i < regions.length; i++) {
    const m = /^\s*(\d+)\s+(people|person)/.exec(regions[i].innerText);
    if (m) return parseInt(m[1], 10);
  }
  return NaN;
};
const resultCount = page => page.evaluate(readCount);
const waitForCount = (page, cond, what) =>
  page.waitForFunction((read, src) => new Function('n', 'return ' + src)(new Function('return (' + read + ')()')()),
    { timeout: 10000 }, readCount.toString(), cond)
    .catch(() => { throw new Error('Timed out waiting for ' + what); });

async function clickText(page, selector, text) {
  const index = await page.$$eval(selector, (els, t) => els.findIndex(e => (e.textContent || '').replace(/[-]/g, '').trim() === t), text);   // Fluent prefixes icon glyphs
  assert(index >= 0, `"${text}" (${selector}) not found`);
  await (await page.$$(selector))[index].click();
}

// Picks options in a Fluent multi-select dropdown, found by its aria-label
async function pickMulti(page, ariaLabel, optionTexts) {
  const before = await resultCount(page);
  // A previous dropdown may still be animating closed; opening on top of it loses options
  await page.waitForFunction(() => !document.querySelector('[role="listbox"]'), { timeout: 5000 }).catch(() => { /* proceed */ });
  await page.click(`[aria-label="${ariaLabel}"]`);
  await page.waitForSelector('[role="listbox"] label');
  await delay(250);   // let the callout finish animating in
  for (const t of optionTexts) {
    // A click that lands while the callout is still animating in can be lost, so confirm it took
    for (let attempt = 0; attempt < 4; attempt++) {
      await clickText(page, '[role="listbox"] label', t);
      const checked = await page.waitForFunction(text => {
        const l = Array.from(document.querySelectorAll('[role="listbox"] label'))
          .find(e => (e.textContent || '').replace(/[-]/g, '').trim() === text);
        const input = l && l.parentElement && l.parentElement.querySelector('input');
        return !!input && input.checked;
      }, { timeout: 1500 }, t).then(() => true, () => false);
      if (checked) break;
      assert(attempt < 3, `could not select "${t}" in "${ariaLabel}"`);
    }
  }
  await page.keyboard.press('Escape');
  await waitForCount(page, `n !== ${before}`, `the list to change after picking ${optionTexts.join(', ')}`);
}

(async () => {
  const server = http.createServer((req, res) => {
    const file = path.join(root, decodeURIComponent(req.url.split('?')[0] === '/' ? '/index.html' : req.url.split('?')[0]));
    if (!file.startsWith(root + path.sep) || !fs.existsSync(file)) { res.writeHead(404).end(); return; }
    res.setHeader('Content-Type', file.endsWith('.js') ? 'application/javascript' : file.endsWith('.html') ? 'text/html' : 'application/octet-stream');
    fs.createReadStream(file).pipe(res);
  });
  await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
  const browser = await puppeteer.launch({ headless: true,
    executablePath: process.env.CHROME_PATH || 'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe' });
  const errors = [];
  try {
    const page = await browser.newPage();
    page.on('pageerror', e => errors.push(e.message));
    await page.setViewport({ width: 1400, height: 950 });
    // Capture every download (they're blobs behind an <a download>) instead of saving files
    await page.evaluateOnNewDocument(() => {
      window.__downloads = [];
      const create = URL.createObjectURL.bind(URL);
      URL.createObjectURL = blob => {
        if (blob instanceof Blob) {
          blob.text().then(text => window.__downloads.push({ type: blob.type, size: blob.size, text: blob.type.startsWith('image/png') ? '' : text }));
        }
        return create(blob);
      };
    });
    const downloads = () => page.evaluate(() => window.__downloads);
    const waitForDownload = async (n, what) => {
      await page.waitForFunction(k => window.__downloads.length >= k, { timeout: 15000 }, n)
        .catch(() => { throw new Error('No download for ' + what); });
      return (await downloads())[n - 1];
    };
    const base = 'http://127.0.0.1:' + server.address().port + '/?features=1&mockSize=150&me=m.johnson@contoso.com';

    // ── Directory: multi-select department filter ──
    await page.goto(`${base}&view=directory`, { waitUntil: 'networkidle0' });
    await page.waitForSelector('[aria-label="Filter by department"]');
    const all = await resultCount(page);
    assert(all > 20, 'directory lists everyone');
    await pickMulti(page, 'Filter by department', ['Engineering']);
    const eng = await resultCount(page);
    assert(eng > 0 && eng < all, 'one department narrows the list (' + eng + ' of ' + all + ', ' + page.url() + ')');
    await pickMulti(page, 'Filter by department', ['Sales']);
    const engSales = await resultCount(page);
    assert(engSales > eng, 'a second department widens the multi-select');
    assert(/socd=Engineering/.test(page.url()) && /socd=Sales/.test(page.url()), 'departments are in the URL');
    console.log('PASS directory: multi-select department filter');

    // ── Directory: field filter (City) ──
    await clickText(page, 'button', 'Clear');
    await waitForCount(page, `n === ${all}`, 'department filter to clear');
    await page.waitForSelector('[aria-label="Filter by City"]');
    await pickMulti(page, 'Filter by City', ['Seattle, WA'.split(',')[0]]);
    const narrowed = await resultCount(page);
    assert(narrowed > 0 && narrowed < all, 'City filter narrows the result');
    console.log('PASS directory: configured-field filter');

    // ── URL state: written, then restored on reload ──
    const url = page.url();
    assert(/socf_demo-city=Seattle/.test(url), 'field filter is in the URL');
    await page.reload({ waitUntil: 'networkidle0' });
    await page.waitForSelector('[aria-label="Filter by department"]');
    assert.equal(await resultCount(page), narrowed, 'reload restores the same filtered list');
    await clickText(page, 'button', 'Clear');
    await waitForCount(page, `n === ${all}`, 'filters to clear');
    assert(!/soc[a-z]=/.test(page.url().replace(/socp=\d+/, '')) || !/socd|socf_/.test(page.url()), 'URL parameters are cleared');
    console.log('PASS directory: URL state written, restored on reload, cleared');


    // ── Contact actions ──
    await page.click('button[aria-label^="More contact options for"]');
    await page.waitForSelector('[role="menu"]');
    const items = await page.$$eval('[role="menu"] [role="menuitem"]', els => els.map(e => ({ t: e.innerText.replace(/[-]/g, '').trim(), href: e.getAttribute('href') })));
    const call = items.find(i => i.t === 'Call in Teams');
    const meet = items.find(i => i.t === 'Schedule a Teams meeting');
    const profile = items.find(i => i.t === 'Open Microsoft 365 profile');
    assert(call && /^https:\/\/teams\.microsoft\.com\/l\/call\/0\/0\?users=/.test(call.href), 'Teams call link');
    assert(meet && /^https:\/\/teams\.microsoft\.com\/l\/meeting\/new\?attendees=/.test(meet.href), 'Teams meeting link');
    assert(profile && /\/_layouts\/15\/me\.aspx\?p=/.test(profile.href), 'profile link');
    await clickText(page, '[role="menu"] [role="menuitem"]', 'Download contact (vCard)');
    const vcard = await waitForDownload(1, 'vCard');
    assert(/^BEGIN:VCARD\r\nVERSION:3\.0/.test(vcard.text) && /END:VCARD/.test(vcard.text) && /FN:/.test(vcard.text), 'vCard content');
    console.log('PASS directory: contact menu links and vCard download');

    // ── Org chart: card fields, image export, minimap ──
    await page.goto(`${base}&view=orgchart&layout=vertical&levels=5&mockSize=500`, { waitUntil: 'networkidle0' });
    await page.waitForSelector('[data-soc-id]');
    const cardText = await page.$eval('[data-soc-id]', el => el.innerText);
    assert(/EMP|\d{4,}/.test(cardText), 'Employee ID shows as an extra line on chart cards');
    console.log('PASS chart: configured field shown on cards');

    const before = (await downloads()).length;
    await page.evaluate(() => document.querySelector('button[aria-label="Download or print"]').click());
    await page.waitForSelector('[role="menuitem"]');
    await page.evaluate(() => document.querySelector('[role="menuitem"][title="Download chart as SVG image"]').click());
    const svg = await waitForDownload(before + 1, 'SVG');
    assert(svg.type.startsWith('image/svg+xml') && /^<svg /.test(svg.text) && svg.text.includes('Alexandra Chen'), 'SVG export content');
    await page.evaluate(() => document.querySelector('button[aria-label="Download or print"]').click());
    await page.waitForSelector('[role="menuitem"]');
    await page.evaluate(() => document.querySelector('[role="menuitem"][title="Download chart as PNG image"]').click());
    // The export first makes an intermediate SVG blob to load into an <img>; the PNG is the image/png one
    await page.waitForFunction(() => window.__downloads.some(d => d.type === 'image/png'), { timeout: 15000 })
      .catch(() => { throw new Error('No download for PNG'); });
    const png = (await downloads()).filter(d => d.type === 'image/png')[0];
    assert(png.type === 'image/png' && png.size > 2000, 'PNG export is a real image');
    console.log('PASS chart: SVG and PNG export');

    const mini = await page.$('canvas[title^="Chart overview map"]');
    assert(mini, 'minimap element exists');
    const shown = await mini.evaluate(el => getComputedStyle(el).display !== 'none');
    assert(shown, 'minimap shows for a chart larger than the view');
    const cam = () => page.$eval('[class*="__canvasContent"]', el => { const m = new DOMMatrix(getComputedStyle(el).transform); return [m.e, m.f]; });
    const c0 = await cam();
    const box = await mini.boundingBox();
    await page.mouse.click(box.x + box.width * 0.85, box.y + box.height * 0.85);
    await delay(300);
    const c1 = await cam();
    assert(Math.abs(c1[0] - c0[0]) > 5 || Math.abs(c1[1] - c0[1]) > 5, 'clicking the minimap moves the view');
    console.log('PASS chart: minimap appears and moves the view');

    // Small chart: everything fits, so the minimap hides
    await page.goto(`${base}&view=orgchart&layout=vertical&levels=0&mockSize=150&zoom=0.2`, { waitUntil: 'networkidle0' });
    await page.waitForSelector('[data-soc-id]');
    await delay(400);
    const hidden = await page.$eval('canvas[title^="Chart overview map"]', el => getComputedStyle(el).display === 'none');
    assert(hidden, 'minimap hides when the chart fits');
    console.log('PASS chart: minimap hides when the chart fits');

    assert.deepEqual(errors, [], 'no runtime errors');
  } finally {
    await browser.close();
    server.close();
  }
})().catch(err => { console.error('FAIL', err.stack || err.message); process.exit(1); });
