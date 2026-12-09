/* Run with: node tests/webpart.cjs   (no build needed)
   Loads the real web part class with stand-ins for the SPFx modules and checks the lifecycle-safety rules
   (SPFx raises onThemeChanged and can call render before onInit), saved-property defaults and limits,
   and the property pane validators. */
const assert = require('assert/strict');
const Module = require('module');
const { loadSrc, createRunner } = require('./lib/load-ts.cjs');

const { test, run } = createRunner('webpart');

/* ── Stand-ins for what SPFx provides ── */
const rendered = [];
const stubModule = (names, impl) => { stubs.push([names, impl]); };
const stubs = [];
class BaseClientSideWebPart {
  // Like SPFx: these only work once the framework has initialized the instance
  get properties() { if (!this._ready) throw new Error('this.properties read before initialization'); return this._props; }
  set properties(v) { this._props = v; }
  get displayMode() { if (!this._ready) throw new Error('this.displayMode read before initialization'); return 1; }
  get context() { if (!this._ready) throw new Error('this.context read before initialization'); return this._ctx; }
  set context(v) { this._ctx = v; }
  get domElement() { return {}; }
  async onInit() { return undefined; }
  initialize(props, ctx) { this._props = props; this._ctx = ctx; this._ready = true; }
}
const generic = new Proxy({ BaseClientSideWebPart, Version: { parse: v => v } }, { get: (t, k) => (k in t ? t[k] : (() => ({}))) });
const originalLoad = Module._load;
Module._load = function (request, parent, isMain) {
  if (/^@microsoft\/sp-(core-library|webpart-base|property-pane|component-base|lodash-subset|loader)/.test(request)) return generic;
  if (request === 'react-dom') return { render: (el) => { rendered.push(el); }, unmountComponentAtNode: () => true };
  if (/\.s?css$/.test(request)) return {};
  return originalLoad.call(this, request, parent, isMain);
};

const WebPart = loadSrc('webparts/smartOrgChart/SmartOrgChartWebPart').default;
const makePart = () => new WebPart();
const ctx = { instanceId: 'test', pageContext: { user: { email: 'me@contoso.com' }, web: { absoluteUrl: 'https://contoso.sharepoint.com/sites/a' } },
  propertyPane: { refresh() { /* noop */ } }, sdks: {} };

/* ── Lifecycle safety ── */

test('onThemeChanged before onInit: stores the theme, never reads properties or renders', () => {
  const part = makePart();
  const before = rendered.length;
  assert.doesNotThrow(() => part.onThemeChanged({ isInverted: true }));
  assert.equal(rendered.length, before, 'no render before init');
});

test('render before onInit is a harmless no-op', () => {
  const part = makePart();
  const before = rendered.length;
  assert.doesNotThrow(() => part.render());
  assert.equal(rendered.length, before);
});

test('onPropertyPaneConfigurationStart before init does not throw', () => {
  const part = makePart();
  if (typeof part.onPropertyPaneConfigurationStart === 'function') assert.doesNotThrow(() => part.onPropertyPaneConfigurationStart());
});

test('onDispose is safe before init and when called twice', () => {
  const part = makePart();
  assert.doesNotThrow(() => { part.onDispose(); part.onDispose(); });
});

test('after onInit: a theme change repaints, and the stored first theme is used', async () => {
  const part = makePart();
  part.onThemeChanged({ isInverted: true });          // arrives before init
  part.initialize({}, ctx);
  await part.onInit();
  const before = rendered.length;
  part.render();
  assert.equal(rendered.length, before + 1);
  assert.equal(rendered[rendered.length - 1].props.hostIsInverted, true, 'the early theme change reaches the UI');
  part.onThemeChanged({ isInverted: false });
  assert.equal(rendered.length, before + 2, 'theme change after init repaints');
  assert.equal(rendered[rendered.length - 1].props.hostIsInverted, false);
});

/* ── Saved-property defaults and limits ── */

test('defaults: a brand-new part gets sensible values; an older saved part is not changed under it', async () => {
  const fresh = makePart();
  fresh.initialize({}, ctx);
  await fresh.onInit();
  const p = fresh.properties;
  assert.equal(p.hideGuestUsers, true);
  assert.equal(p.dataSource, 'auto');
  assert.equal(p.theme, 'modern');
  assert.equal(p.defaultLayout, 'vertical');
  assert.deepEqual(p.customAttributes, []);
  assert.equal(p.showExternalBadge, true);
  assert.equal(p.onlyLicensedUsers, false, 'the license filter is off unless the manifest turned it on');

  const saved = makePart();
  saved.initialize({ hideGuestUsers: false, theme: 'dark', pageSize: 25, onlyLicensedUsers: true, dataSource: 'search' }, ctx);
  await saved.onInit();
  assert.equal(saved.properties.hideGuestUsers, false, 'explicit values are kept');
  assert.equal(saved.properties.theme, 'dark');
  assert.equal(saved.properties.onlyLicensedUsers, true);
  assert.equal(saved.properties.dataSource, 'search');
});

test('custom attributes: a saved list beyond the cap is trimmed; a non-array becomes empty', async () => {
  const many = Array.from({ length: 35 }, (_v, i) => ({ id: 'a' + i, graphField: 'city', label: 'C' + i, showInDirectory: true, showInOrgChart: false }));
  const a = makePart(); a.initialize({ customAttributes: many }, ctx); await a.onInit();
  assert.equal(a.properties.customAttributes.length, 20);
  const b = makePart(); b.initialize({ customAttributes: 'oops' }, ctx); await b.onInit();
  assert.deepEqual(b.properties.customAttributes, []);
});

test('render passes the saved settings through to the UI', async () => {
  const part = makePart();
  part.initialize({ companyName: 'Acme', pageSize: 25, theme: 'corporate', onlyLicensedUsers: true,
    customAttributes: [{ id: '1', graphField: 'city', label: 'City', showInDirectory: true, showInOrgChart: false, filterable: true }] }, ctx);
  await part.onInit();
  part.render();
  const props = rendered[rendered.length - 1].props;
  assert.equal(props.companyName, 'Acme');
  assert.equal(props.pageSize, 25);
  assert.equal(props.theme, 'corporate');
  assert.equal(props.customAttributes[0].filterable, true);
  assert.equal(props.useDemoData, false);
});

test('turning on demo data fills in the demo CEO — but never overwrites a real top-level user', async () => {
  const a = makePart(); a.initialize({ topLevelUser: '' }, ctx); await a.onInit();
  a.onPropertyPaneFieldChanged('useDemoData', false, true);
  assert.equal(a.properties.topLevelUser, 'a.chen@contoso.com');
  const b = makePart(); b.initialize({ topLevelUser: 'boss@acme.com' }, ctx); await b.onInit();
  b.onPropertyPaneFieldChanged('useDemoData', false, true);
  assert.equal(b.properties.topLevelUser, 'boss@acme.com');
});

/* ── Property pane validators ── */

test('logo URL validator', () => {
  const part = makePart();
  ['', '   ', 'https://contoso.sharepoint.com/sites/hr/SiteAssets/logo.png', 'http://x.com/a.png', '/sites/hr/SiteAssets/logo.png', 'SiteAssets/logo.png']
    .forEach(v => assert.equal(part._validateLogoUrl(v), '', `accepts "${v}"`));
  ['javascript:alert(1)', 'data:image/png;base64,AAAA', 'ftp://x.com/a.png', 'has space.png', 'file:///c:/x.png', 'JAVASCRIPT:alert(1)']
    .forEach(v => assert.notEqual(part._validateLogoUrl(v), '', `rejects "${v}"`));
});

test('dotted-line attribute validator', () => {
  const part = makePart();
  ['', 'extensionAttribute1', 'extensionAttribute15', 'EXTENSIONATTRIBUTE7'].forEach(v => assert.equal(part._validateDottedLineAttribute(v), '', v));
  ['extensionAttribute0', 'extensionAttribute16', 'city', 'extensionAttribute1;drop', 'manager'].forEach(v => assert.notEqual(part._validateDottedLineAttribute(v), '', v));
});

test('property pane configuration builds for a fresh and a populated part', async () => {
  for (const props of [{}, { dataSource: 'graph', useDemoData: true, customAttributes: [{ id: 'x', graphField: 'city', label: 'City', showInDirectory: true, showInOrgChart: true }] }]) {
    const part = makePart();
    part.initialize(props, ctx);
    await part.onInit();
    const cfg = part.getPropertyPaneConfiguration();
    assert(cfg && Array.isArray(cfg.pages) && cfg.pages.length >= 1, 'has pages');
    const groups = cfg.pages.reduce((n, pg) => n + (pg.groups || []).length, 0);
    assert(groups >= 3, 'has several groups');
  }
});

run();
