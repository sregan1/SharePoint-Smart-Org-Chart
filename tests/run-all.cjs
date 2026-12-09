/* Runs every suite against an already-built demo bundle (npm run test:build).
   Default: in parallel (each suite has its own server and browser). Pass --serial to run one at a time,
   which is slower but easier on a busy machine. Output is printed per suite once it finishes. */
const { spawn } = require('child_process');
const path = require('path');

const suites = ['units', 'locales', 'webpart', 'external-people-csv', 'external-people', 'tree-navigation', 'features', 'directory', 'orgchart', 'property-pane'];
const serial = process.argv.includes('--serial');

function run(name) {
  return new Promise(resolve => {
    const started = Date.now();
    const child = spawn(process.execPath, [path.join(__dirname, name + '.cjs')], { stdio: ['ignore', 'pipe', 'pipe'] });
    let out = '';
    child.stdout.on('data', d => { out += d; });
    child.stderr.on('data', d => { out += d; });
    child.on('close', code => resolve({ name, code, out, seconds: ((Date.now() - started) / 1000).toFixed(1) }));
  });
}

(async () => {
  const begin = Date.now();
  const results = [];
  const report = r => {
    console.log(`\n── ${r.name} (${r.seconds}s) ${r.code === 0 ? 'OK' : 'FAILED'} ──\n${r.out.trim()}`);
    results.push(r);
  };
  if (serial) for (const s of suites) report(await run(s));
  else await Promise.all(suites.map(s => run(s).then(report)));
  const failed = results.filter(r => r.code !== 0).map(r => r.name);
  console.log(`\n${failed.length ? 'FAILED: ' + failed.join(', ') : 'All ' + suites.length + ' suites passed'} in ${((Date.now() - begin) / 1000).toFixed(1)}s`);
  process.exit(failed.length ? 1 : 0);
})();
