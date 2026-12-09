/* Run with: node tests/locales.cjs
   Checks the 30 locale files against en-us and against the code: same keys, same {placeholders},
   no blank strings, every string the code uses is defined, and American English in en-us. */
const assert = require('assert/strict');
const fs = require('fs');
const path = require('path');
const { createRunner } = require('./lib/load-ts.cjs');

const { test, run } = createRunner('locales');

const locDir = path.resolve(__dirname, '../src/webparts/smartOrgChart/loc');
const srcDir = path.resolve(__dirname, '../src');

function load(file) {
  let out;
  new Function('define', fs.readFileSync(path.join(locDir, file), 'utf8'))((_d, f) => { out = f(); });
  return out;
}
const files = fs.readdirSync(locDir).filter(f => f.endsWith('.js'));
const en = load('en-us.js');
const enKeys = Object.keys(en);
const placeholders = s => (String(s).match(/\{\w+\}/g) || []).sort().join(',');

test('there are 30 locales including en-us', () => {
  assert.equal(files.length, 30);
  assert(files.includes('en-us.js'));
});

test('every locale file parses and has exactly the en-us keys', () => {
  for (const f of files) {
    const loc = load(f);
    const keys = Object.keys(loc);
    assert.deepEqual(enKeys.filter(k => !(k in loc)), [], `${f}: missing keys`);
    assert.deepEqual(keys.filter(k => !(k in en)), [], `${f}: keys that en-us does not have`);
  }
});

test('every string is a non-empty string', () => {
  for (const f of files) {
    const loc = load(f);
    for (const k of enKeys) {
      assert.equal(typeof loc[k], 'string', `${f}: ${k} is not a string`);
      assert(loc[k].trim().length > 0, `${f}: ${k} is blank`);
    }
  }
});

test('{placeholders} match en-us in every locale', () => {
  for (const f of files) {
    const loc = load(f);
    for (const k of enKeys) assert.equal(placeholders(loc[k]), placeholders(en[k]), `${f}: ${k} placeholders differ`);
  }
});

test('no stray escape sequences or markup in values', () => {
  for (const f of files) {
    const loc = load(f);
    for (const k of enKeys) {
      assert(!/\\n|\\t/.test(loc[k]), `${f}: ${k} contains a literal \\n or \\t`);
      assert(!/<\/?[a-z][^>]*>/i.test(loc[k]), `${f}: ${k} contains markup`);
      // Some strings are deliberately joined onto others (e.g. " — page 2 of 5"): keep whatever en-us has
      const edge = s => [/^\s/.test(s), /\s$/.test(s)].join();
      assert.equal(edge(loc[k]), edge(en[k]), `${f}: ${k} has different leading/trailing spaces than en-us`);
    }
  }
});

test('mystrings.d.ts declares exactly the en-us keys', () => {
  const d = fs.readFileSync(path.join(locDir, 'mystrings.d.ts'), 'utf8');
  const declared = new Set((d.match(/^\s{2}([A-Za-z0-9_]+):\s*string;/gm) || []).map(l => l.trim().split(':')[0]));
  assert.deepEqual(enKeys.filter(k => !declared.has(k)), [], 'keys missing from mystrings.d.ts');
  assert.deepEqual(Array.from(declared).filter(k => !(k in en)), [], 'declared keys that en-us lacks');
});

test('every string the code uses is defined (and every string is used)', () => {
  const used = new Set();
  const walk = dir => {
    for (const e of fs.readdirSync(dir, { withFileTypes: true })) {
      const p = path.join(dir, e.name);
      if (e.isDirectory()) { if (e.name !== 'loc') walk(p); }
      else if (/\.(ts|tsx)$/.test(e.name) && !e.name.endsWith('.d.ts') && !e.name.endsWith('.module.scss.ts')) {
        for (const m of fs.readFileSync(p, 'utf8').matchAll(/\bstrings\.([A-Za-z0-9_]+)/g)) used.add(m[1]);
      }
    }
  };
  walk(srcDir);
  assert.deepEqual(Array.from(used).filter(k => !(k in en)).sort(), [], 'strings used in code but not defined');
  // Some strings are chosen dynamically (e.g. strings[`Key_${x}`]); only flag ones nothing could reach
  const unused = enKeys.filter(k => !used.has(k));
  const dynamicPrefixes = ['PropertyPane_FontSize_', 'Presence_', 'Settings_', 'Mock_', 'CardField_', 'Export_Column'];
  const reallyUnused = unused.filter(k => !dynamicPrefixes.some(p => k.startsWith(p)));
  assert(reallyUnused.length <= 15, `${reallyUnused.length} strings look unused: ${reallyUnused.slice(0, 15).join(', ')}`);
});

test('en-us uses American English', () => {
  const british = /\b(colour|behaviour|organisation|organise|centre|licence|authorise|recognise|customise|minimise|maximise|optimise|prioritise|unauthorised|realise|analyse|categorise|serialise|favourite|cancelled|travelling)\w*/i;
  for (const k of enKeys) assert(!british.test(en[k]), `en-us ${k}: "${en[k]}" looks British`);
});

test('translated locales are not just English copies (spot check of core UI strings)', () => {
  const core = ['Directory_SearchPlaceholder', 'Directory_ClearButton', 'Directory_ActionTeamsCall', 'Directory_ActionDownloadVCard', 'Chart_DownloadPngTitle'];
  for (const f of files.filter(x => x !== 'en-us.js')) {
    const loc = load(f);
    const same = core.filter(k => loc[k] === en[k]);
    assert(same.length <= 1, `${f}: still English for ${same.join(', ')}`);
  }
});

run();
