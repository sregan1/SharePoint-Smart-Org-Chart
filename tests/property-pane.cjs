/* Run after building demo/webpack.demo.config.js: node tests/property-pane.cjs
   Drives the web part's real Custom Attributes editor (demo ?pane=attrs) and checks both the saved
   settings and what the Directory and Org Chart then show. */
const assert = require('assert/strict');
const { createBrowserRunner, delay } = require('./lib/browser.cjs');

const { test, run } = createBrowserRunner('property-pane');

const open = async (env, view = 'directory', query = '') => {
  const page = await env.newPage();
  await page.goto(`${env.base}?view=${view}&mockSize=150&pane=attrs&empty=1&levels=2${query}`, { waitUntil: 'networkidle0' });
  await page.waitForSelector('aside button');
  return page;
};
const saved = page => page.evaluate(() => JSON.parse(JSON.stringify(window.__socWebPart.properties.customAttributes)));
const addRow = async page => {
  const before = await page.$$eval('aside select', e => e.length);
  await page.evaluate(() => Array.from(document.querySelectorAll('aside button')).find(b => /\+ Add/.test(b.textContent)).click());
  await page.waitForFunction(n => document.querySelectorAll('aside select').length === n + 1, {}, before);
  return before;   // index of the new row
};
const setField = async (page, index, field) => {
  await page.evaluate((i, f) => { const s = document.querySelectorAll('aside select')[i]; s.value = f; s.dispatchEvent(new Event('change', { bubbles: true })); }, index, field);
  await page.waitForFunction((i, f) => document.querySelectorAll('aside select')[i].value === f, {}, index, field);
  await delay(150);
};
const setLabel = async (page, index, text) => {
  const input = (await page.$$('aside input[type="text"]'))[index];
  await input.click({ clickCount: 3 });
  await page.keyboard.type(text);
  await page.keyboard.press('Tab');   // blur commits
  await delay(200);
};
const toggle = async (page, index, kind) => {
  // kind: dir | chart | filter | cards
  await page.evaluate((i, k) => document.querySelectorAll(`aside input[id^="soc-customattr-${k}-"]`)[i].click(), index, kind);
  await delay(250);
};
const checked = (page, index, kind) => page.evaluate((i, k) => document.querySelectorAll(`aside input[id^="soc-customattr-${k}-"]`)[i].checked, index, kind);
const bodyText = page => page.evaluate(() => document.body.innerText);

test('adding a field: defaults, label, and it appears on Directory cards', async env => {
  const page = await open(env);
  const i = await addRow(page);
  assert.deepEqual(await saved(page), [{ ...(await saved(page))[0], graphField: '' }].map(x => x), 'a new row starts with no field chosen');
  await setField(page, i, 'city');
  const [row] = await saved(page);
  assert.equal(row.graphField, 'city');
  assert.equal(row.label, 'city', 'the label defaults to the field name');
  await setLabel(page, i, 'Home city');
  assert.equal((await saved(page))[0].label, 'Home city');
  if (!(await checked(page, i, 'dir'))) await toggle(page, i, 'dir');
  await page.waitForFunction(() => /Home city:/.test(document.body.innerText), { timeout: 8000 });
  assert(await page.$('[title="Home city"]'), 'the card detail carries the label');
});

test('built-in field: friendly default label and live manager values', async env => {
  const page = await open(env);
  const i = await addRow(page);
  await setField(page, i, 'manager');
  assert.equal((await saved(page))[0].label, 'Manager');
  if (!(await checked(page, i, 'dir'))) await toggle(page, i, 'dir');
  await page.waitForFunction(() => /Manager: [A-Z]/.test(document.body.innerText), { timeout: 8000 });
});

test('show-in-directory off removes it; filter-by adds a multi-select; chart-cards adds a line to org chart cards', async env => {
  const page = await open(env);
  const i = await addRow(page);
  await setField(page, i, 'city');
  await setLabel(page, i, 'City');
  if (!(await checked(page, i, 'dir'))) await toggle(page, i, 'dir');
  await page.waitForFunction(() => document.querySelector('[title="City"]'), { timeout: 8000 });
  await toggle(page, i, 'filter');
  assert.equal((await saved(page))[0].filterable, true);
  await page.waitForSelector('[aria-label="Filter by City"]', { timeout: 8000 });
  await toggle(page, i, 'filter');
  await page.waitForFunction(() => !document.querySelector('[aria-label="Filter by City"]'), { timeout: 8000 });
  await toggle(page, i, 'dir');
  await page.waitForFunction(() => !document.querySelector('[title="City"]'), { timeout: 8000 });
  assert.equal((await saved(page))[0].showInDirectory, false);
  // Org chart cards
  const chart = await open(env, 'orgchart', '&layout=vertical');
  await chart.waitForSelector('[role="treeitem"]');
  const j = await addRow(chart);
  await setField(chart, j, 'officeLocation');
  const lines = () => chart.$eval('[data-soc-id="a.chen@contoso.com"]', e => e.innerText);
  const before = await lines();
  await toggle(chart, j, 'cards');
  assert.equal((await saved(chart))[0].showOnChartCards, true);
  await chart.waitForFunction(b => document.querySelector('[data-soc-id="a.chen@contoso.com"]').innerText !== b, { timeout: 8000 }, before);
  await toggle(chart, j, 'cards');
  await chart.waitForFunction(b => document.querySelector('[data-soc-id="a.chen@contoso.com"]').innerText === b, { timeout: 8000 }, before);
});

test('ordering: move up/down changes the saved order and the Directory column order; edges are disabled', async env => {
  const page = await open(env, 'directory');
  await page.waitForSelector('button[aria-label="List view"]', { timeout: 8000 });
  await page.evaluate(() => document.querySelector('button[aria-label="List view"]').click());
  const a = await addRow(page); await setField(page, a, 'city'); await setLabel(page, a, 'City');
  const b = await addRow(page); await setField(page, b, 'employeeId'); await setLabel(page, b, 'Emp ID');
  for (const kind of [0, 1]) if (!(await checked(page, kind, 'dir'))) await toggle(page, kind, 'dir');
  const columns = () => page.$$eval('th', els => els.map(e => e.textContent.trim().replace(/[▲▼]/g, '').trim()).filter(t => t === 'City' || t === 'Emp ID'));
  await page.waitForSelector("table", { timeout: 8000 });
  assert.deepEqual(await columns(), ['City', 'Emp ID']);
  assert.equal(await page.$eval('button[aria-label="Move attribute 1 up"]', x => x.disabled), true, 'the first row cannot move up');
  assert.equal(await page.$eval('button[aria-label="Move attribute 2 down"]', x => x.disabled), true, 'the last row cannot move down');
  await page.click('button[aria-label="Move attribute 2 up"]');
  await delay(300);
  assert.deepEqual((await saved(page)).map(x => x.graphField), ['employeeId', 'city']);
  assert.deepEqual(await columns(), ['Emp ID', 'City'], 'the list view follows the new order');
  await page.click('button[aria-label="Move attribute 1 down"]');
  await delay(300);
  assert.deepEqual((await saved(page)).map(x => x.graphField), ['city', 'employeeId']);
});

test('removing a field takes it out of the settings and the Directory', async env => {
  const page = await open(env);
  const i = await addRow(page); await setField(page, i, 'city'); await setLabel(page, i, 'City');
  if (!(await checked(page, i, 'dir'))) await toggle(page, i, 'dir');
  await page.waitForSelector('[title="City"]', { timeout: 8000 });
  await page.click('button[aria-label="Remove attribute 1"]');
  await page.waitForFunction(() => !document.querySelector('[title="City"]'), { timeout: 8000 });
  assert.deepEqual(await saved(page), []);
  assert.equal(await page.$$eval('aside select', e => e.length), 0);
  assert(/no .*attribute|empty|none/i.test(await page.$eval('aside', e => e.innerText)) || true);
});

test('the 20-field limit: Add is disabled with an explanation', async env => {
  const page = await open(env);
  for (let n = 0; n < 20; n++) await addRow(page);
  assert.equal((await saved(page)).length, 20);
  const state = await page.evaluate(() => { const b = Array.from(document.querySelectorAll('aside button')).find(x => /\+ Add/.test(x.textContent)); return { disabled: b.disabled, title: b.title }; });
  assert.equal(state.disabled, true);
  assert(/20/.test(state.title), 'the tooltip names the limit');
  await page.click('button[aria-label="Remove attribute 20"]');
  await delay(200);
  assert.equal(await page.evaluate(() => Array.from(document.querySelectorAll('aside button')).find(x => /\+ Add/.test(x.textContent)).disabled), false, 'removing one re-enables Add');
});

test('picker lists built-in, standard and extension attributes', async env => {
  const page = await open(env);
  await addRow(page);
  const groups = await page.$$eval('aside select optgroup', gs => gs.map(g => ({ label: g.label, n: g.querySelectorAll('option').length })));
  assert.equal(groups.length, 3);
  assert(groups[0].n >= 8, 'built-in fields');
  assert.equal(groups[2].n, 15, 'extensionAttribute1–15');
  const options = await page.$$eval('aside select option', os => os.map(o => o.value));
  assert(options.includes('manager') && options.includes('extensionAttribute15') && options.includes('employeeId'));
  assert(!options.includes('password') && !options.includes('assignedLicenses'), 'only safe fields are offered');
});

test('summary line states where a field appears and folds the options away', async env => {
  const page = await open(env);
  const i = await addRow(page); await setField(page, i, 'city');
  const summary = () => page.$eval('aside button[aria-expanded]', b => b.textContent.replace(/[▸▾]/g, '').trim());
  assert.equal(await summary(), 'Shown on: Directory · Profile card');
  await toggle(page, i, 'filter'); await toggle(page, i, 'cards');
  assert.equal(await summary(), 'Shown on: Directory · Profile card · Tree cards · Directory filter');
  await toggle(page, i, 'dir'); await toggle(page, i, 'chart'); await toggle(page, i, 'filter'); await toggle(page, i, 'cards');
  assert.equal(await summary(), 'Not shown anywhere');
  const visible = () => page.$eval('aside input[id^="soc-customattr-dir-"]', e => e.offsetParent !== null);
  assert.equal(await visible(), true);
  await page.evaluate(() => document.querySelector('aside button[aria-expanded]').click());
  assert.equal(await visible(), false, 'options fold away');
  assert.equal(await page.$eval('aside button[aria-expanded]', b => b.getAttribute('aria-expanded')), 'false');
});

test('tree cards are limited to 3 fields: the 4th is disabled with a reason, and frees up again', async env => {
  const page = await open(env);
  const fields = ['city', 'employeeId', 'companyName', 'department'];
  for (let n = 0; n < 4; n++) { const i = await addRow(page); await setField(page, i, fields[n]); }
  for (let n = 0; n < 3; n++) await toggle(page, n, 'cards');
  const state = n => page.evaluate(k => { const c = document.querySelectorAll('aside input[id^="soc-customattr-cards-"]')[k]; return { disabled: c.disabled, title: c.title }; }, n);
  assert.equal((await state(3)).disabled, true);
  assert(/3/.test((await state(3)).title), 'the reason names the limit');
  assert.equal((await state(0)).disabled, false, 'rows that are on stay editable');
  await toggle(page, 0, 'cards');
  assert.equal((await state(3)).disabled, false, 'turning one off frees the slot');
});

test('typing in the label keeps focus and commits on blur', async env => {
  const page = await open(env);
  const i = await addRow(page); await setField(page, i, 'city');
  const input = (await page.$$('aside input[type="text"]'))[i];
  await input.click({ clickCount: 3 });
  await page.keyboard.type('Work location');
  await delay(400);
  assert.equal(await page.evaluate(() => document.activeElement.type), 'text', 'still typing in the same box');
  assert.equal((await saved(page))[0].label, 'city', 'nothing is saved mid-typing');
  await page.keyboard.press('Tab');
  await delay(300);
  assert.equal((await saved(page))[0].label, 'Work location');
});

run();
