// Runs the recorded OpenPGP.js compatibility checks, plus creating and
// upgrading keys, in a real headless Edge or Chrome. The Vitest suite runs in
// Node, whose crypto differs from the browsers that Outlook uses.
//
//   npm run test:browser        (set BROWSER_PATH if yours isn't found)
import { spawn } from 'node:child_process';
import { existsSync, mkdtempSync, readdirSync, readFileSync, rmSync, statSync } from 'node:fs';
import http from 'node:http';
import { tmpdir } from 'node:os';
import { extname, join, resolve, sep } from 'node:path';
import { fileURLToPath } from 'node:url';

const TIMEOUT_MS = 90_000;
const root = resolve(fileURLToPath(new URL('..', import.meta.url)));
const fixtureDir = 'tests/fixtures/openpgp-compat';
const fixtures = readdirSync(join(root, fixtureDir)).filter((name) => name.endsWith('.json'));

const browser = process.env.BROWSER_PATH ?? [
  'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe',
  'C:/Program Files/Google/Chrome/Application/chrome.exe',
  '/usr/bin/microsoft-edge',
  '/usr/bin/google-chrome',
  '/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge',
  '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
].find(existsSync);
if (!browser) throw new Error('No Edge or Chrome found; set BROWSER_PATH.');

/** Runs in the browser. */
async function runInPage(files) {
  const core = await import('/web/js/pgp/pgp-core.js');
  const { requiredOutcomes, runChecks } = await import('/tests/helpers/compat-checks.js');
  const legacy = await import('/tests/fixtures/legacy-dsa-elgamal-key.js');
  const failures = [];
  let count = 0;
  const compare = (id, actual, required) => {
    count += 1;
    // Outcomes are strings, booleans or flat objects built in a fixed order.
    if (JSON.stringify(actual) !== JSON.stringify(required)) failures.push({ id, actual, required });
  };

  for (const file of files) {
    const recorded = await (await fetch(file)).json();
    const required = requiredOutcomes(recorded);
    const actual = await runChecks(core, recorded);
    for (const id of new Set([...Object.keys(required), ...Object.keys(actual)])) {
      compare(`${recorded.openpgpVersion}: ${id}`, actual[id], required[id]);
    }
  }

  const useKey = async (publicKeyArmored, privateKeyArmored, passphrase) => {
    const publicKey = await core.readPublicKey(publicKeyArmored);
    const privateKey = await core.unlockPrivateKey(privateKeyArmored, passphrase);
    const armored = await core.encryptMessage('héllo', [publicKey], privateKey, { hideRecipients: true });
    const { data, signatureResult } = await core.decryptMessage(armored, privateKey, [publicKey]);
    return [data, signatureResult.valid];
  };
  for (const type of ['ecc', 'rsa4096']) {
    const made = await core.generateKeyPair('Test', 'test@example.com', 'throwaway', type);
    compare(`new ${type} key`, await useKey(made.publicKey, made.privateKey, 'throwaway'), ['héllo', true]);
  }
  const upgraded = await core.addModernSubkeys(legacy.LEGACY_PRIVATE_KEY, legacy.LEGACY_PASSPHRASE);
  compare(
    'newly upgraded DSA key',
    await useKey(upgraded.armoredPublic, upgraded.armoredPrivate, legacy.LEGACY_PASSPHRASE), ['héllo', true],
  );
  return { count, failures, userAgent: navigator.userAgent };
}

const started = Date.now();
const page = `<!DOCTYPE html><meta charset="utf-8"><script type="module">
const report = (result) => fetch('/result', { method: 'POST', body: JSON.stringify(result) });
(${runInPage})(${JSON.stringify(fixtures.map((name) => `/${fixtureDir}/${name}`))})
  .then(report, (error) => report({ error: String(error?.stack ?? error) }));
</script>`;

const types = { '.js': 'text/javascript', '.mjs': 'text/javascript', '.json': 'application/json' };
// A new profile each time: reusing one can leave headless Edge hanging.
const profile = mkdtempSync(join(tmpdir(), 'pgp-browser-check-'));
let finish;
const finished = new Promise((done) => { finish = done; });

const server = http.createServer((request, response) => {
  const { pathname } = new URL(request.url, 'http://localhost');
  if (pathname === '/') {
    response.setHeader('content-type', 'text/html');
    response.end(page);
  } else if (pathname === '/result' && request.method === 'POST') {
    let body = '';
    request.on('data', (chunk) => { body += chunk; });
    request.on('end', () => { response.end(); finish(JSON.parse(body)); });
  } else {
    const file = resolve(join(root, pathname));
    const allowed = ['web', 'tests'].some((dir) => file.startsWith(join(root, dir) + sep));
    if (!allowed || !types[extname(file)] || !existsSync(file) || !statSync(file).isFile()) {
      response.statusCode = 404;
      response.end();
      return;
    }
    response.setHeader('content-type', types[extname(file)]);
    response.end(readFileSync(file));
  }
});
await new Promise((ready) => { server.listen(0, '127.0.0.1', ready); });

/**
 * Asks the browser to quit. Killing the process isn't enough on Windows: Edge
 * can restart itself under another process, which would then keep running.
 */
async function closeBrowser() {
  const [port, path] = readFileSync(join(profile, 'DevToolsActivePort'), 'utf8').split('\n');
  const socket = new WebSocket(`ws://127.0.0.1:${port}${path}`);
  await new Promise((done, fail) => {
    socket.onopen = () => socket.send(JSON.stringify({ id: 1, method: 'Browser.close' }));
    socket.onclose = done;
    socket.onerror = () => fail(new Error('Could not reach the browser'));
  });
}

const child = spawn(browser, [
  '--headless=new', '--disable-gpu', '--no-first-run', '--no-default-browser-check',
  '--remote-debugging-port=0', // lets closeBrowser() work; the port is picked at random, local only
  // GitHub's runners don't have Edge's sandbox set up. Only our own page is opened.
  ...(process.env.CI ? ['--no-sandbox'] : []),
  `--user-data-dir=${profile}`, `http://127.0.0.1:${server.address().port}/`,
], { stdio: ['ignore', 'ignore', 'pipe'] });
let browserOutput = '';
child.stderr.on('data', (chunk) => { browserOutput += chunk; });
child.on('exit', (code, signal) => {
  // Exit code 0 is normal: Edge on Windows may hand over to another process.
  if (code !== 0) finish({ error: `${browser} stopped early (${signal ?? `exit code ${code}`})` });
});
let requests = 0;
server.on('request', () => { requests += 1; });
child.on('error', (error) => finish({ error: `Could not start ${browser}: ${error.message}` }));
const timer = setTimeout(() => finish({ error: `No result from ${browser} within ${TIMEOUT_MS / 1000}s` }), TIMEOUT_MS);

const result = await finished;
clearTimeout(timer);
const seconds = Math.round((Date.now() - started) / 1000);
server.close();
server.closeAllConnections();
await closeBrowser().catch(() => child.kill());
try {
  rmSync(profile, { recursive: true, force: true, maxRetries: 10, retryDelay: 200 });
} catch (error) {
  console.warn(`Could not remove ${profile}: ${error.message}`);
}

if (result.error) {
  console.error(`${result.error}\nThe page made ${requests} requests. Browser output:\n${browserOutput.slice(-4000)}`);
  process.exitCode = 1;
} else {
  for (const { id, actual, required } of result.failures) {
    console.error(`FAILED ${id}\n  got      ${JSON.stringify(actual)}\n  required ${JSON.stringify(required)}`);
  }
  console.log(`${result.count - result.failures.length} of ${result.count} checks passed in ${seconds}s in ${result.userAgent}`);
  if (result.failures.length > 0 || result.count === 0) process.exitCode = 1;
}
