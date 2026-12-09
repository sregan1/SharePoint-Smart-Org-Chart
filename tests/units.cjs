/* Run with: node tests/units.cjs   (no build needed — the TypeScript sources are loaded directly)
   Logic tests for the data layer and the helpers the UI is built on: retry/backoff, Graph loading
   (paging, filters, errors, caching key, refresh race, presence), the org hierarchy, card fields,
   contact actions, exports (CSV, PDF, SVG), and the tree/search helpers. */
const assert = require('assert/strict');
const { loadSrc, createRunner } = require('./lib/load-ts.cjs');

const { test, run } = createRunner('units');

const req = loadSrc('services/requestUtils');
const { GraphService } = loadSrc('services/GraphService');
const { MockGraphService } = loadSrc('services/MockGraphService');
const cardFields = loadSrc('webparts/smartOrgChart/components/cardFields');
const contact = loadSrc('webparts/smartOrgChart/components/contactActions');
const tree = loadSrc('webparts/smartOrgChart/components/OrgChart/orgTreeUtils');
const image = loadSrc('services/ImageExportService');
const pdf = loadSrc('services/PdfExportService');
const { formatString } = loadSrc('webparts/smartOrgChart/components/localeUtils');
const { getInitials } = loadSrc('webparts/smartOrgChart/components/personUtils');

/* ── Helpers ── */

const user = (id, extra = {}) => ({
  id, displayName: id.split('@')[0], mail: id, userPrincipalName: id, jobTitle: '', department: '',
  officeLocation: '', mobilePhone: '', businessPhones: [], accountEnabled: true, userType: 'Member', ...extra,
});
const node = (u, kids = [], extra = {}) => ({
  user: u, directReports: kids, isExpanded: true, childrenLoaded: true, level: 0, totalReportCount: 0, ...extra,
});

// A scripted Microsoft Graph client: routes are matched by URL substring, in order
function fakeGraph(routes) {
  const calls = [];
  const client = {
    calls,
    api(url) {
      const builder = {
        version() { return builder; },
        async get() { calls.push({ method: 'GET', url }); return route('GET', url); },
        async post(body) { calls.push({ method: 'POST', url, body }); return route('POST', url, body); },
      };
      return builder;
    },
  };
  const route = (method, url, body) => {
    const r = routes.find(x => url.indexOf(x.match) >= 0 && (!x.method || x.method === method));
    if (!r) throw Object.assign(new Error('no route for ' + url), { status: 404 });
    return typeof r.reply === 'function' ? r.reply(url, body, calls) : r.reply;
  };
  return client;
}
const dirUser = (n, extra = {}) => ({
  id: 'obj-' + n, displayName: 'Person ' + n, mail: `p${n}@contoso.com`, userPrincipalName: `p${n}@contoso.com`,
  jobTitle: 'Role ' + n, department: n % 2 ? 'Sales' : 'Engineering', officeLocation: 'Seattle',
  mobilePhone: '', businessPhones: [], accountEnabled: true, userType: 'Member', assignedLicenses: [{ skuId: 'x' }], ...extra,
});
const svc = (graph, opts = {}, viewer = 'me@contoso.com', source = 'graph') =>
  new GraphService(null, 'https://contoso.sharepoint.com/sites/hr', graph, source, opts, '', [], viewer);

// Capture what the export functions download
function captureDownloads() {
  const grabbed = [];
  global.URL.createObjectURL = blob => { grabbed.push(blob); return 'blob:test'; };
  global.URL.revokeObjectURL = () => { /* noop */ };
  global.document = {
    createElement: () => ({ click() { /* noop */ }, set href(_v) { /* noop */ }, set download(v) { this._name = v; } }),
    body: { appendChild() { /* noop */ }, removeChild() { /* noop */ } },
  };
  return grabbed;
}

/* ── requestUtils ── */

test('Retry-After: seconds, HTTP date, junk', () => {
  assert.equal(req.parseRetryAfter('3'), 3000);
  assert.equal(req.parseRetryAfter('0'), 0);
  assert.equal(req.parseRetryAfter(''), undefined);
  assert.equal(req.parseRetryAfter('soon'), undefined);
  const inFive = new Date(Date.now() + 5000).toUTCString();
  const ms = req.parseRetryAfter(inFive);
  assert(ms > 3000 && ms <= 5000, 'HTTP date converts to a delay');
  assert.equal(req.parseRetryAfter(new Date(Date.now() - 60000).toUTCString()), 0, 'a date in the past is zero');
});

test('error status and Retry-After extraction (ours, Graph SDK, headers)', () => {
  assert.equal(req.getErrorStatus({ status: 429 }), 429);
  assert.equal(req.getErrorStatus({ statusCode: 503 }), 503);
  assert.equal(req.getErrorStatus(null), undefined);
  assert.equal(req.getErrorStatus('x'), undefined);
  assert.equal(req.getRetryAfterMs({ retryAfterMs: 1200 }), 1200);
  assert.equal(req.getRetryAfterMs({ headers: { 'retry-after': '2' } }), 2000);
  assert.equal(req.getRetryAfterMs({ headers: { get: n => (n === 'Retry-After' ? '4' : null) } }), 4000);
  const e = req.createHttpError('slow down', 429, '7');
  assert.equal(e.status, 429);
  assert.equal(e.retryAfterMs, 7000);
});

test('which statuses are retried', () => {
  [undefined, -1, 0, 408, 429, 500, 502, 503, 504].forEach(s => assert.equal(req.isRetryableStatus(s), true, String(s)));
  [400, 401, 403, 404, 410].forEach(s => assert.equal(req.isRetryableStatus(s), false, String(s)));
});

test('withRetry: recovers from 429s, gives up on 404 and after max attempts', async () => {
  let calls = 0;
  const ok = await req.withRetry(async () => { if (++calls < 3) throw req.createHttpError('t', 429, '0'); return 'done'; }, 4, 1);
  assert.equal(ok, 'done');
  assert.equal(calls, 3);

  calls = 0;
  await assert.rejects(req.withRetry(async () => { calls++; throw req.createHttpError('nope', 404); }, 4, 1), /nope/);
  assert.equal(calls, 1, 'a 404 is not retried');

  calls = 0;
  await assert.rejects(req.withRetry(async () => { calls++; throw req.createHttpError('down', 503, '0'); }, 3, 1), /down/);
  assert.equal(calls, 3, 'stops at maxAttempts');
});

/* ── Graph loading ── */

test('Graph load: follows paging, drops unusable rows, de-duplicates, resolves managers', async () => {
  const page1 = { value: [
    dirUser(1), dirUser(2, { manager: { userPrincipalName: 'p1@contoso.com' } }),
    dirUser(2, { displayName: 'Duplicate of 2' }),                  // same UPN
    { id: 'x', userPrincipalName: '', mail: '' , displayName: 'No address' },       // no id
    dirUser(9, { displayName: '' }),                                // no name
  ], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/users?$skiptoken=abc' };
  const page2 = { value: [dirUser(3, { manager: { mail: 'P1@contoso.com' } })] };
  const graph = fakeGraph([
    { match: 'skiptoken=abc', reply: page2 },
    { match: '/users?', reply: page1 },
  ]);
  const s = svc(graph);
  const users = await s.getAllUsers();
  assert.deepEqual(users.map(u => u.id).sort(), ['p1@contoso.com', 'p2@contoso.com', 'p3@contoso.com']);
  assert.equal(users.find(u => u.id === 'p2@contoso.com').displayName, 'Person 2', 'first row wins over the duplicate');
  assert.equal(s.getManager('p2@contoso.com').id, 'p1@contoso.com');
  assert.equal(s.getManager('p3@contoso.com').id, 'p1@contoso.com', 'manager matched by mail, case-insensitively');
  assert.equal(s.getDirectReportCount('p1@contoso.com'), 2);
  assert.equal(s.isDataIncomplete(), false);
  assert(graph.calls.some(c => c.url.includes('$expand=manager')), 'managers come from $expand');
  assert(graph.calls[0].url.includes('assignedLicenses'), 'license data is requested');
});

test('Graph load: a failing page rejects (nothing half-loaded), and 429 on a page is retried', async () => {
  let hits = 0;
  const flaky = fakeGraph([{ match: '/users?', reply: () => {
    if (++hits === 1) throw req.createHttpError('throttled', 429, '0');
    return { value: [dirUser(1)] };
  } }]);
  const users = await svc(flaky).getAllUsers();
  assert.equal(users.length, 1);
  assert.equal(hits, 2, 'throttled once, then succeeded');

  const broken = fakeGraph([{ match: '/users?', reply: () => { throw req.createHttpError('forbidden', 403); } }]);
  await assert.rejects(svc(broken).getAllUsers(), /forbidden/);
});

test('user filters: licensed, guests, disabled, no title, no department, patterns, tenant domain', async () => {
  const rows = [
    dirUser(1, { jobTitle: 'CEO', manager: undefined }),
    dirUser(2, { assignedLicenses: [] }),                              // unlicensed (room / shared mailbox)
    dirUser(3, { userType: 'Guest' }),
    dirUser(4, { accountEnabled: false }),
    dirUser(5, { jobTitle: '' }),
    dirUser(6, { department: '' }),
    dirUser(7, { displayName: 'Conference Room A', mail: 'room-a@contoso.com', userPrincipalName: 'room-a@contoso.com' }),
    dirUser(8, { mail: 'p8@partner.com', userPrincipalName: 'p8@partner.com' }),
    dirUser(10, { assignedLicenses: undefined }),                      // license data not returned → unknown, kept
  ];
  const graph = fakeGraph([{ match: '/users?', reply: { value: rows } }]);
  const s = svc(graph);
  const ids = async opts => { s.updateFilterOptions(opts); return (await s.getAllUsers()).map(u => u.id.replace('@contoso.com', '')).sort(); };

  assert.equal((await ids({})).length, 9, 'no filters: everyone');
  const lic = await ids({ onlyLicensedUsers: true });
  assert(!lic.includes('p2') && lic.includes('p10'), 'unlicensed hidden; unknown license kept');
  assert(!(await ids({ hideGuestUsers: true })).includes('p3'));
  assert(!(await ids({ hideDisabledAccounts: true })).includes('p4'));
  assert(!(await ids({ hideNoJobTitle: true })).includes('p5'));
  assert(!(await ids({ hideNoDepartment: true })).includes('p6'));
  assert(!(await ids({ excludedPatterns: ['room'] })).includes('p7'));
  assert.deepEqual((await ids({ tenantDomain: 'partner.com' })), ['p8@partner.com']);
  assert.equal(graph.calls.length, 1, 'changing filters never re-downloads');
});

test('manager bridging: hiding a person moves their reports up to the next visible manager', async () => {
  const rows = [
    dirUser(1, { jobTitle: 'CEO' }),
    dirUser(2, { manager: { userPrincipalName: 'p1@contoso.com' }, userType: 'Guest' }),
    dirUser(3, { manager: { userPrincipalName: 'p2@contoso.com' } }),
  ];
  const s = svc(fakeGraph([{ match: '/users?', reply: { value: rows } }]));
  await s.getAllUsers();
  assert.equal(s.getManager('p3@contoso.com').id, 'p2@contoso.com');
  s.updateFilterOptions({ hideGuestUsers: true });
  await s.getAllUsers();
  assert.equal(s.getManager('p3@contoso.com').id, 'p1@contoso.com', 'bridged over the hidden guest');
  assert.deepEqual((await s.getDirectReports('p1@contoso.com')).map(u => u.id), ['p3@contoso.com']);
});

test('manager cycles are broken instead of looping forever', async () => {
  const rows = [
    dirUser(1, { manager: { userPrincipalName: 'p2@contoso.com' } }),
    dirUser(2, { manager: { userPrincipalName: 'p3@contoso.com' } }),
    dirUser(3, { manager: { userPrincipalName: 'p1@contoso.com' } }),
  ];
  const s = svc(fakeGraph([{ match: '/users?', reply: { value: rows } }]));
  const original = console.warn; console.warn = () => { /* expected */ };
  try {
    await s.getAllUsers();
    const t = await s.buildOrgTree('p1@contoso.com', 10);
    assert(tree.collectTreeIds(t).size <= 3);
    assert(s.getTotalReportCount('p1@contoso.com') <= 2, 'counting terminates');
  } finally { console.warn = original; }
});

test('cache key: separate per viewer, data source and configured fields', () => {
  const g = fakeGraph([]);
  const key = s => s._cacheKey();
  const base = key(svc(g));
  assert.notEqual(base, key(svc(g, {}, 'someone.else@contoso.com')), 'a different viewer gets a different key');
  assert.notEqual(base, key(svc(g, {}, 'me@contoso.com', 'search')), 'a different data source gets a different key');
  assert.equal(key(svc(g, {}, 'ME@contoso.com')), base, 'viewer is case-insensitive');
  const withFields = new GraphService(null, 'https://contoso.sharepoint.com/sites/hr', g, 'graph', {}, '', ['city'], 'me@contoso.com');
  assert.notEqual(base, key(withFields), 'configured attributes change the key');
  assert.notEqual(key(new GraphService(null, 'https://x/sites/a', g, 'auto', {}, '', [], 'v')),
    key(new GraphService(null, 'https://x/sites/a', undefined, 'auto', {}, '', [], 'v')), 'auto with and without Graph differ');
});

test('refresh: forces a new download and keeps lookups answering meanwhile', async () => {
  let version = 1;
  const graph = fakeGraph([{ match: '/users?', reply: () => ({ value: [
    dirUser(1), dirUser(2, { displayName: 'Person 2 v' + version, manager: { userPrincipalName: 'p1@contoso.com' } })] }) }]);
  const s = svc(graph);
  assert.equal((await s.getAllUsers()).find(u => u.id === 'p2@contoso.com').displayName, 'Person 2 v1');
  assert.equal(s.getDirectReportCount('p1@contoso.com'), 1);
  version = 2;
  await s.refresh();
  assert.equal(s.getDirectReportCount('p1@contoso.com'), 1, 'sync lookups still answer during the reload');
  assert.equal((await s.getAllUsers()).find(u => u.id === 'p2@contoso.com').displayName, 'Person 2 v2');
  assert.equal(graph.calls.length, 2);
});

test('refresh during an in-flight load discards the stale result', async () => {
  let version = 1;
  let release;
  const gate = new Promise(r => { release = r; });
  const graph = fakeGraph([{ match: '/users?', reply: async () => {
    const v = version;
    if (v === 1) await gate;                           // the first download stalls
    return { value: [dirUser(1, { displayName: 'Person v' + v })] };
  } }]);
  const s = svc(graph);
  const first = s.getAllUsers();
  version = 2;
  await s.refresh();                                   // bumps the generation while v1 is still downloading
  release();
  const users = await first;
  assert.equal(users[0].displayName, 'Person v2', 'the stale v1 download was thrown away');
});

test('stale data: a failed background refresh keeps serving the old data', async () => {
  let fail = false;
  const graph = fakeGraph([{ match: '/users?', reply: () => { if (fail) throw req.createHttpError('boom', 500, '0'); return { value: [dirUser(1)] }; } }]);
  const s = svc(graph);
  await s.getAllUsers();
  s._raw.fetchedAt = Date.now() - 5 * 60 * 60_000;     // older than the 4 hour lifetime
  fail = true;
  const warn = console.warn; console.warn = () => { /* expected */ };
  try { assert.equal((await s.getAllUsers()).length, 1, 'old data still returned'); } finally { console.warn = warn; }
});

test('presence: batches object-id lookups and maps availability; failures back off', async () => {
  const rows = [dirUser(1), dirUser(2)];
  const graph = fakeGraph([
    { match: '/users?', reply: { value: rows } },
    { match: 'getPresencesByUserId', reply: (_u, body) => ({ value: body.ids.map(id => ({ id, availability: 'Available' })) }) },
  ]);
  const s = svc(graph);
  await s.getAllUsers();
  const map = await s.getPresence(['p1@contoso.com', 'p2@contoso.com']);
  assert.equal(map.get('p1@contoso.com'), 'Available');
  assert.equal(map.size, 2);
  const before = graph.calls.length;
  await s.getPresence(['p1@contoso.com']);
  assert.equal(graph.calls.length, before, 'presence is cached for a minute');

  const denied = fakeGraph([
    { match: '/users?', reply: { value: rows } },
    { match: 'getPresencesByUserId', reply: () => { throw req.createHttpError('no permission', 403); } },
  ]);
  const s2 = svc(denied);
  await s2.getAllUsers();
  const warn = console.warn; console.warn = () => { /* expected */ };
  try {
    assert.equal((await s2.getPresence(['p1@contoso.com'])).size, 0, 'permission failure gives an empty map, not an error');
    const callsAfterFirst = denied.calls.length;
    await s2.getPresence(['p1@contoso.com']);
    assert.equal(denied.calls.length, callsAfterFirst, 'no hammering while backed off');
  } finally { console.warn = warn; }
});

/* ── Org hierarchy (mock data) ── */

test('mock org (500): hierarchy invariants', async () => {
  const s = new MockGraphService(500);
  const users = await s.getAllUsers();
  const ids = new Set(users.map(u => u.id));
  assert(users.length > 400);
  let roots = 0;
  for (const u of users) {
    const m = s.getManager(u.id);
    if (!m) { roots++; continue; }
    assert(ids.has(m.id), 'manager is in the directory');
    assert(s.getReportsOf(m.id).some(r => r.id === u.id), 'a manager lists each report');
  }
  assert(roots >= 1 && roots < users.length, 'there is at least one top of the org');
  // Total count of the CEO = everyone below them
  const ceo = await s.findUser('a.chen@contoso.com');
  assert(ceo, 'found the CEO');
  const below = (id) => s.getReportsOf(id).reduce((n, r) => n + 1 + below(r.id), 0);
  assert.equal(s.getTotalReportCount(ceo.id), below(ceo.id));
  for (const u of users.slice(0, 80)) assert.equal(s.getDirectReportCount(u.id), s.getReportsOf(u.id).length);
});

test('mock org: lookups, manager chain, tree building', async () => {
  const s = new MockGraphService(150);
  await s.getAllUsers();
  const byMail = await s.findUser('M.JOHNSON@contoso.com');
  assert.equal(byMail.displayName, 'Marcus Johnson', 'case-insensitive mail lookup');
  assert.equal((await s.findUser('marcus')).displayName, 'Marcus Johnson', 'display name prefix lookup');
  assert.equal(await s.findUser('nobody.here@nowhere.com'), null);
  assert.equal(await s.findUser(''), null);
  assert.equal(await s.findUser('   '), null);
  const chain = await s.getManagerChain('m.johnson@contoso.com', 5);
  assert.deepEqual(chain.map(u => u.id), ['a.chen@contoso.com'], 'chain runs top-down');
  const t = await s.buildOrgTree('a.chen@contoso.com', 2);
  assert.equal(t.user.id, 'a.chen@contoso.com');
  assert(t.directReports.length >= 8);
  assert(t.directReports.every(c => c.level === 1));
  const one = await s.buildOrgTree('a.chen@contoso.com', 1);
  assert(one.directReports.length >= 8 && one.directReports.every(c => c.directReports.length === 0 && !c.isExpanded),
    'one level: reports are loaded but collapsed');
  assert(one.directReports.some(c => c.childrenLoaded === false), 'managers below the loaded level are marked unloaded');
  await assert.rejects(s.buildOrgTree('ghost@nowhere.com', 1), /not found/i);
});

test('external people: placed under their manager; unknown manager is reported, not dropped', async () => {
  const s = new MockGraphService(150);
  s.updateExternalPeople([
    { id: 'e1', name: 'Pat Partner', jobTitle: 'Advisor', email: 'pat@partner.com', managerEmail: 'a.chen@contoso.com' },
    { id: 'e2', name: 'Lost Person', jobTitle: 'Contractor', email: '', managerEmail: 'ghost@nowhere.com' },
  ]);
  const users = await s.getAllUsers();
  const pat = users.find(u => u.displayName === 'Pat Partner');
  assert(pat && pat.isExternal, 'external person is in the directory and flagged');
  assert.equal(s.getManager(pat.id).id, 'a.chen@contoso.com');
  const lost = users.find(u => u.displayName === 'Lost Person');
  assert(lost, 'person with an unknown manager is still listed');
  assert.equal(s.getManager(lost.id), undefined);
  assert.equal(s.getExternalPeopleStatus().unresolved.length, 1);
  s.updateExternalPeople([]);
  assert(!(await s.getAllUsers()).some(u => u.isExternal), 'removing them removes them');
});

test('hiding guests on the mock org re-parents their reports (no orphans become roots)', async () => {
  const s = new MockGraphService(500);
  const all = await s.getAllUsers();
  const rootsBefore = all.filter(u => !s.getManager(u.id)).length;
  s.updateFilterOptions({ hideGuestUsers: true, hideDisabledAccounts: true });
  const some = await s.getAllUsers();
  assert(some.length <= all.length);
  assert.equal(some.filter(u => !s.getManager(u.id)).length, rootsBefore, 'same number of roots after filtering');
});

/* ── Card fields ── */

test('card field values: built-ins, custom attributes, hire date, empties', () => {
  const u = user('a@x.com', { mobilePhone: '+1 555', businessPhones: ['+1 666'], department: 'Sales', officeLocation: 'Seattle',
    customAttributes: { city: 'Oslo', employeeHireDate: '2021-03-15T00:00:00Z' } });
  const v = f => cardFields.getCardFieldValue(u, f, { managerName: 'Boss', directReportCount: 4 });
  assert.equal(v('manager'), 'Boss');
  assert.equal(v('mobilePhone'), '+1 555');
  assert.equal(v('businessPhone'), '+1 666');
  assert.equal(v('department'), 'Sales');
  assert.equal(v('officeLocation'), 'Seattle');
  assert.equal(v('mail'), 'a@x.com');
  assert.equal(v('userPrincipalName'), 'a@x.com');
  assert.equal(v('directReports'), '4');
  assert.equal(v('city'), 'Oslo');
  assert(/2021/.test(v('employeeHireDate')) && !/T00/.test(v('employeeHireDate')), 'hire date is formatted');
  assert.equal(cardFields.getCardFieldValue(u, 'directReports', { directReportCount: 0 }), '', 'zero reports shows nothing');
  assert.equal(cardFields.getCardFieldValue(u, 'manager', {}), '');
  assert.equal(cardFields.getCardFieldValue(u, 'unknownField', {}), '');
  const bad = { ...u, customAttributes: { employeeHireDate: 'not a date' } };
  assert.equal(cardFields.getCardFieldValue(bad, 'employeeHireDate', {}), 'not a date');
});

test('card field links and icons; surfaces pick the right fields', () => {
  assert.equal(cardFields.getCardFieldHref('mobilePhone', '+1 555'), 'tel:+1 555');
  assert.equal(cardFields.getCardFieldHref('mail', 'a@x.com'), 'mailto:a@x.com');
  assert.equal(cardFields.getCardFieldHref('department', 'Sales'), undefined);
  assert.equal(cardFields.getCardFieldIcon('manager'), 'Contact');
  assert.equal(cardFields.getCardFieldIcon('whatever'), 'Tag');
  const cfg = [
    { id: '1', graphField: 'city', label: 'City', showInDirectory: true, showInOrgChart: false },
    { id: '2', graphField: 'manager', label: 'Manager', showInDirectory: false, showInOrgChart: true, showOnChartCards: true },
    { id: '3', graphField: '', label: 'Blank field', showInDirectory: true, showInOrgChart: true },
    { id: '4', graphField: 'mail', label: '', showInDirectory: true, showInOrgChart: true },
  ];
  assert.deepEqual(cardFields.enabledCardFields(cfg, 'directory').map(c => c.id), ['1']);
  assert.deepEqual(cardFields.enabledCardFields(cfg, 'orgChart').map(c => c.id), ['2']);
  assert.deepEqual(cardFields.enabledCardFields(cfg, 'chartCards').map(c => c.id), ['2']);
  assert.deepEqual(cardFields.enabledCardFields(undefined, 'directory'), []);
});

/* ── Contact actions ── */

test('vCard: structure, escaping, single names, phones', () => {
  const v = contact.buildVCard(user('a@x.com', { displayName: 'Ada Lovelace-King', jobTitle: 'Chief; Engineer, Math', department: 'R&D',
    mobilePhone: '+1 555', businessPhones: ['+1 666', ''], officeLocation: 'Room 1, Floor 2' }));
  assert(v.startsWith('BEGIN:VCARD\r\nVERSION:3.0\r\n') && v.endsWith('END:VCARD\r\n'));
  assert(v.includes('N:Lovelace-King;Ada;;;') && v.includes('FN:Ada Lovelace-King'));
  assert(v.includes('TITLE:Chief\\; Engineer\\, Math'), 'semicolons and commas are escaped');
  assert(v.includes('ORG:R&D') && v.includes('EMAIL;TYPE=INTERNET:a@x.com'));
  assert(v.includes('TEL;TYPE=CELL:+1 555') && v.includes('TEL;TYPE=WORK:+1 666'));
  assert(!/TEL;TYPE=WORK:\r/.test(v), 'blank phone numbers are skipped');
  assert(v.includes('ADR;TYPE=WORK:;;Room 1\\, Floor 2'));
  const solo = contact.buildVCard(user('m@x.com', { displayName: 'Madonna' }));
  assert(solo.includes('N:;Madonna;;;') && solo.includes('FN:Madonna'));
  assert(!contact.buildVCard(user('n@x.com', { displayName: 'A\nB' })).includes('FN:A\nB'), 'newlines are escaped');
});

test('Teams links and profile link', () => {
  assert.equal(contact.teamsCallUrl('a+b@x.com'), 'https://teams.microsoft.com/l/call/0/0?users=a%2Bb%40x.com');
  assert.equal(contact.teamsMeetingUrl('a@x.com'), 'https://teams.microsoft.com/l/meeting/new?attendees=a%40x.com');
  global.window = { location: { origin: 'https://contoso.sharepoint.com' } };
  assert.equal(contact.profileUrl(user('a@x.com')), 'https://contoso.sharepoint.com/_layouts/15/me.aspx?p=a%40x.com&v=work');
  assert.equal(contact.profileUrl(user('', { userPrincipalName: '', mail: '' })), undefined);
  delete global.window;
});

/* ── Exports ── */

test('directory CSV: header, BOM, quoting, formula-injection guard, phone exemption, extra columns', async () => {
  const grabbed = captureDownloads();
  pdf.exportDirectoryToExcel([
    user('a@x.com', { displayName: '=HYPERLINK("evil")', jobTitle: 'He said "hi", ok', department: 'Sales', mobilePhone: '+1 (555) 010' }),
    user('b@x.com', { displayName: '@sum', jobTitle: '-1+1', department: '' }),
  ], { showEmail: true, showPhone: true, showDepartment: true, showOffice: false,
       extraColumns: [{ label: 'Cost Center', get: u => (u.id === 'a@x.com' ? 'CC-1' : '') }] });
  assert.equal(grabbed.length, 1);
  const bytes = new Uint8Array(await grabbed[0].arrayBuffer());
  assert.deepEqual(Array.from(bytes.slice(0, 3)), [0xEF, 0xBB, 0xBF], 'starts with a UTF-8 BOM for Excel');
  const lines = (await grabbed[0].text()).split('\r\n');   // text() drops the BOM
  assert.equal(lines.length, 3);
  assert(lines[0].includes('"Cost Center"') && !lines[0].includes('Office'), 'extra column added; office column omitted');
  assert(lines[1].startsWith(`"'=HYPERLINK(""evil"")"`), 'formulas are neutralized and quotes doubled');
  assert(lines[1].includes('"He said ""hi"", ok"'));
  assert(lines[1].includes('"+1 (555) 010"'), 'international phone numbers are not mangled');
  assert(lines[2].startsWith(`"'@sum"`) && lines[2].includes(`"'-1+1"`));
  // An empty list downloads nothing
  grabbed.length = 0;
  pdf.exportDirectoryToExcel([], { showEmail: true, showPhone: true, showDepartment: true, showOffice: true });
  assert.equal(grabbed.length, 0);
});

test('org chart CSV: every person once, with manager and level', async () => {
  const grabbed = captureDownloads();
  const t = node(user('ceo@x.com', { displayName: 'Chief' }), [
    node(user('v@x.com', { displayName: 'VP, East' }), [node(user('w@x.com', { displayName: 'Worker' }))]),
  ]);
  pdf.exportOrgChartToCsv(t);
  const rows = (await grabbed[0].text()).slice(1).split('\r\n');
  assert.equal(rows.length, 4);
  assert(rows[2].startsWith('"VP, East"') && rows[2].includes('"Chief","1"'));
  assert(rows[3].includes('"VP, East","2"'));
});

test('PDF print page escapes names (no markup injection)', () => {
  let html = '';
  global.window = { open: () => ({ document: { write: h => { html = h; }, close() { /* noop */ }, readyState: 'loading' }, focus() { /* noop */ }, print() { /* noop */ } }) };
  pdf.exportOrgChartToPdf(node(user('a@x.com', { displayName: '<img src=x onerror=alert(1)>', jobTitle: 'A&B' })), 'a <note>', 'en-US');
  delete global.window;
  assert(html.includes('&lt;img src=x onerror=alert(1)&gt;') && !html.includes('<img'));
  assert(html.includes('A&amp;B') && html.includes('a &lt;note&gt;'));
});

test('SVG export: boxes, escaping, collapsed branches hidden, size', () => {
  const kids = [node(user('k1@x.com', { displayName: 'Kid <1> & "co"' })), node(user('k2@x.com', { displayName: 'Kid 2' }))];
  const root = node(user('r@x.com', { displayName: 'Root', jobTitle: 'Boss', department: 'Exec' }), kids);
  const { svg, width, height } = image.buildChartSvg(root, '#ff0000');
  assert(/^<svg xmlns=/.test(svg) && svg.endsWith('</svg>'));
  assert((svg.match(/<rect width="168"/g) || []).length === 3, 'one box per person');
  assert(svg.includes('Kid &lt;1&gt; &amp; &quot;co&quot;') && !svg.includes('<1>'));
  assert(svg.includes('fill="#ff0000"') && svg.includes('Boss · Exec'));
  assert(width > 168 * 2 && height > 56);
  const collapsed = image.buildChartSvg({ ...root, isExpanded: false }, '#0f6cbd').svg;
  assert((collapsed.match(/<rect width="168"/g) || []).length === 1, 'collapsed children are not drawn');
  // A long reporting chain must not blow the stack
  let deep = node(user('d0@x.com'));
  for (let i = 1; i < 1500; i++) deep = node(user(`d${i}@x.com`), [deep]);
  assert.doesNotThrow(() => image.buildChartSvg(deep));
});

/* ── Tree and search helpers ── */

test('search matching: name, title, department, email, office, phones', () => {
  const u = user('a@x.com', { displayName: 'Ada Lovelace', jobTitle: 'Engineer', department: 'R&D', officeLocation: 'Seattle',
    mobilePhone: '+1 555 0101', businessPhones: ['+1 666 0202'] });
  ['ada', 'engineer', 'r&d', 'a@x.com', 'seattle', '555 0101', '666 0202'].forEach(q => assert(tree.matchUserQuery(u, q), q));
  assert(!tree.matchUserQuery(u, 'nothing'));
  assert(!tree.matchUserQuery(u, ''), 'an empty query matches nothing');
});

test('visibility filters, visible ids, export pruning and stats', () => {
  const m = user('m@x.com', { department: 'A' });
  const g = user('g@x.com', { userType: 'Guest', department: 'B' });
  const d = user('d@x.com', { accountEnabled: false, department: 'A' });
  const t = node(m, [node(g, [node(user('deep@x.com', { department: 'A' }))]), node(d)]);
  const all = { filterMembers: true, filterGuests: true, filterDisabled: true, filterDepartments: new Set() };
  assert.equal(tree.computeVisibleIds(t, tree.buildIsVisible(all)).size, 4);
  const noGuests = tree.buildIsVisible({ ...all, filterGuests: false });
  assert(!noGuests(g) && noGuests(m) && noGuests(d));
  assert(tree.computeVisibleIds(t, noGuests).has('g@x.com'), 'a hidden person stays when someone below them is visible');
  const onlyB = tree.buildIsVisible({ ...all, filterDepartments: new Set(['B']) });
  assert(onlyB(g) && !onlyB(m));
  const pruned = tree.filterTreeForExport(t, tree.buildIsVisible({ ...all, filterMembers: false, filterDisabled: false, filterGuests: true }));
  assert.equal(pruned.directReports.length, 1, 'the disabled branch is pruned');
  assert.equal(tree.filterTreeForExport(node(g), onlyB.bind(null)) !== null, true);
  assert.equal(tree.filterTreeForExport(node(m), onlyB), null, 'a lone hidden person yields nothing');
  const stats = tree.computeStats([m, g, d, user('z@x.com', { department: '' })]);
  assert.equal(stats.total, 4);
  assert.equal(stats.guests, 1);
});

test('tree edits and search expansion', () => {
  const leaf = node(user('l@x.com', { displayName: 'Leaf Match' }), [], { isExpanded: false, childrenLoaded: false });
  const mid = node(user('mid@x.com'), [leaf], { isExpanded: false });
  const root = node(user('r@x.com'), [mid]);
  const { node: opened, hasMatch } = tree.expandToMatches(root, 'leaf match');
  assert(hasMatch && opened.directReports[0].isExpanded, 'ancestors of a match are expanded');
  assert.equal(tree.countSearchMatches(opened, 'leaf match', tree.computeVisibleIds(opened, () => true)), 1);
  const collapsed = tree.collapseAll(opened);
  assert.equal(collapsed.directReports[0].isExpanded, false);
  const injected = tree.injectChildren(root, 'l@x.com', [node(user('new@x.com'))]);
  assert.equal(injected.directReports[0].directReports[0].directReports.length, 1);
  assert.equal(tree.getUnloadedFrontier(root).length, 1, 'the unloaded leaf is on the frontier');
  const dup = node(user('r@x.com'), [node(user('c@x.com')), node(user('c@x.com'))]);
  assert.equal(tree.dedupeTree(dup).directReports.length, 1, 'a person is never drawn twice');
  assert.equal(tree.dedupeUsers([user('a@x.com'), user('a@x.com'), user('b@x.com')]).length, 2);
  assert.equal(tree.dedupeUsers([user('a@x.com'), user('b@x.com')], 'a@x.com').length, 1, 'excludes the given id');
  const rendered = tree.getRenderedNodes(root, new Set(['r@x.com', 'mid@x.com', 'l@x.com']));
  assert.deepEqual(rendered.map(r => r.node.user.id), ['r@x.com', 'mid@x.com'], 'collapsed mid hides its child');
});

/* ── Small helpers ── */

test('formatString and initials', () => {
  assert.equal(formatString('Hi {name}, {count} left', { name: 'Ann', count: 3 }), 'Hi Ann, 3 left');
  assert.equal(formatString('{a}{a}', { a: 'x' }), 'xx');
  assert.equal(formatString('no tokens', { a: 'x' }), 'no tokens');
  assert.equal(getInitials('Ada Lovelace'), 'AL');
  assert.equal(getInitials('Madonna'), 'M');
  assert.equal(getInitials(''), '?', 'no name falls back to a question mark');
});

run();
