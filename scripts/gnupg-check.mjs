// Checks that GnuPG, as an example of other PGP software, can open what the
// add-in writes: messages, Bcc-style messages with hidden recipients, and
// attachments, and that it accepts their signatures.
//
//   npm run test:gnupg        (set GPG_PATH if gpg isn't on the PATH)
//
// Each key gets its own temporary GnuPG home; your own keyring is never used.
import { spawn } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import * as core from '../web/js/pgp/pgp-core.js';
import { FILE, TEXT } from '../tests/helpers/compat-checks.js';
import { LEGACY_PASSPHRASE, LEGACY_PRIVATE_KEY } from '../tests/fixtures/legacy-dsa-elgamal-key.js';

const gpg = process.env.GPG_PATH ?? 'gpg';
const COMMAND_TIMEOUT_MS = 20_000;

function run(command, args, input = '') {
  return new Promise((done, fail) => {
    const child = spawn(command, args, { stdio: 'pipe', timeout: COMMAND_TIMEOUT_MS });
    const stdout = [];
    let stderr = '';
    child.stdout.on('data', (chunk) => stdout.push(chunk));
    child.stderr.on('data', (chunk) => { stderr += chunk; });
    child.stdin.on('error', () => {}); // gpg may stop reading early; its output says why
    child.on('error', (error) => fail(new Error(`Could not run ${command}: ${error.message}`)));
    child.on('close', () => done({ stdout: Buffer.concat(stdout), stderr }));
    child.stdin.end(input);
  });
}

const versionText = (await run(gpg, ['--version'])).stdout.toString();
const version = versionText.split(/\r?\n/)[0];
// Git for Windows' gpg needs /c/... paths; Gpg4win's needs C:\... ones.
const unixPaths = process.platform === 'win32' && /^Home: \//m.test(versionText);
const gpgPath = (path) => (unixPaths
  ? path.replaceAll('\\', '/').replace(/^([A-Za-z]):/, (_, drive) => `/${drive.toLowerCase()}`)
  : path);

// ── Keys ─────────────────────────────────────────────────────────────────────

const recorded = JSON.parse(readFileSync(
  new URL('../tests/fixtures/openpgp-compat/5.5.0.json', import.meta.url), 'utf8',
)).keys;
const keys = {};
for (const name of [
  'ecc', 'rsa4096', 'rsa2048', 'nist-p256', 'brainpool-p256', 'rsa2048-no-key-flags',
  'rsa1024-upgraded', 'dsa-elgamal-upgraded', 'dsa-elgamal',
]) keys[name] = recorded[name];
for (const type of ['ecc', 'rsa4096']) {
  const made = await core.generateKeyPair('Test', `new-${type}@example.com`, 'throwaway', type);
  keys[`new ${type}`] = { ...made, passphrase: 'throwaway' };
}
const upgraded = await core.addModernSubkeys(LEGACY_PRIVATE_KEY, LEGACY_PASSPHRASE);
keys['newly upgraded dsa-elgamal'] = {
  publicKey: upgraded.armoredPublic, privateKey: upgraded.armoredPrivate, passphrase: LEGACY_PASSPHRASE,
};

// ── Checks ───────────────────────────────────────────────────────────────────

const failures = [];
let count = 0;

async function checkKey(name, key) {
  const home = mkdtempSync(join(tmpdir(), 'pgp-gnupg-'));
  try {
    const passphraseFile = join(home, 'passphrase');
    writeFileSync(passphraseFile, key.passphrase, { mode: 0o600 });
    const options = [
      '--homedir', gpgPath(home), '--batch', '--no-tty', '--status-fd', '2', '--trust-model', 'always',
      '--pinentry-mode', 'loopback', '--passphrase-file', gpgPath(passphraseFile),
    ];
    const imported = await run(gpg, [...options, '--import'], key.privateKey);

    const open = async (what, armored, content, { signed, filename = '' }) => {
      count += 1;
      const { stdout, stderr } = await run(gpg, [...options, '--decrypt'], armored);
      const has = (status) => new RegExp(`^\\[GNUPG:\\] ${status}\\b`, 'm').test(stderr);
      const shownName = stderr.match(/^\[GNUPG:\] PLAINTEXT \S+ \S+ ?(.*?)\r?$/m)?.[1];
      // The exit code isn't used: with hidden recipients, GnuPG tries each of
      // its keys and reports the ones that don't fit, even if one does.
      const problems = [
        !has('DECRYPTION_OKAY') && 'not decrypted',
        !stdout.equals(Buffer.from(content)) && 'wrong content',
        shownName !== filename && `file name shown as ${JSON.stringify(shownName)}`,
        signed && !(has('GOODSIG') && has('VALIDSIG')) && 'signature not accepted',
        !signed && has('(GOODSIG|BADSIG|ERRSIG)') && 'unexpected signature',
      ].filter(Boolean);
      if (problems.length > 0) {
        failures.push(`${name}, ${what}: ${problems.join(', ')}\n${imported.stderr}${stderr}`);
      }
    };

    const publicKey = await core.readPublicKey(key.publicKey);
    const privateKey = await core.unlockPrivateKey(key.privateKey, key.passphrase);
    const recipients = [await core.readPublicKey(recorded['ecc-other'].publicKey), publicKey];
    const bytes = new Uint8Array(FILE.bytes);

    await open('message', await core.encryptMessage(TEXT, recipients), TEXT, { signed: false });
    await open('signed message', await core.encryptMessage(TEXT, recipients, privateKey), TEXT, { signed: true });
    await open(
      'signed message with hidden recipients',
      await core.encryptMessage(TEXT, recipients, privateKey, { hideRecipients: true }), TEXT, { signed: true },
    );
    await open(
      'signed attachment', await core.encryptAttachment(bytes, FILE.name, recipients, privateKey),
      bytes, { signed: true, filename: FILE.name },
    );
  } finally {
    // Stops the background agent GnuPG started for this home.
    const gpgconf = /[\\/]/.test(gpg) ? join(dirname(gpg), 'gpgconf') : 'gpgconf';
    await run(gpgconf, ['--homedir', gpgPath(home), '--kill', 'all']).catch((error) => console.warn(error.message));
    try {
      rmSync(home, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
    } catch (error) {
      console.warn(`Could not remove ${home}: ${error.message}`);
    }
  }
}

const queue = Object.entries(keys);
await Promise.all(Array.from({ length: 4 }, async () => {
  while (queue.length > 0) await checkKey(...queue.shift());
}));

for (const failure of failures) console.error(`FAILED ${failure}\n`);
console.log(`${count - failures.length} of ${count} checks passed with ${version}`);
if (failures.length > 0 || count === 0) process.exitCode = 1;
