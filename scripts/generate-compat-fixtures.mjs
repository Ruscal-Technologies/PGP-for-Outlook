// Records keys, messages, attachments and signatures written by the OpenPGP.js
// version currently in web/js/, plus what the add-in does with each, so that
// tests/openpgp-compat.test.js can hold every later version to the same
// results. Run it BEFORE upgrading: npm run compat:generate
//
//   --web <dir>   use another copy of web/ (e.g. from an older checkout)
//   --out <file>  write somewhere else
//
// All keys are created here and thrown away, or come from the public legacy
// test fixture. Never add a real key.
import { existsSync, writeFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { FILE, runChecks, TEXT } from '../tests/helpers/compat-checks.js';
import { LEGACY_PASSPHRASE, LEGACY_PRIVATE_KEY, LEGACY_PUBLIC_KEY } from '../tests/fixtures/legacy-dsa-elgamal-key.js';

const { values: args } = parseArgs({ options: { web: { type: 'string' }, out: { type: 'string' } } });
const root = fileURLToPath(new URL('..', import.meta.url));
const web = resolve(args.web ?? `${root}/web`);
const load = (path) => import(pathToFileURL(`${web}/${path}`));
const openpgp = await load('js/openpgp.min.mjs');
const core = await load('js/pgp/pgp-core.js');

const version = openpgp.config.versionString.match(/\d+\.\d+\.\d+/)[0];
const out = resolve(args.out ?? `${root}/tests/fixtures/openpgp-compat/${version}.json`);
if (existsSync(out)) throw new Error(`${out} already exists; recorded fixtures are never regenerated.`);

const PASSPHRASE = 'throwaway';
const { curve: curves, hash, compression } = openpgp.enums;

// Lets this script create material the library would refuse by default.
const permissive = { ...openpgp.config };
for (const [setting, value] of Object.entries({
  minRSABits: 0,
  rejectHashAlgorithms: new Set(),
  rejectMessageHashAlgorithms: new Set(),
  rejectPublicKeyAlgorithms: new Set(),
  rejectCurves: new Set(),
  allowMissingKeyFlags: true,
  nonDeterministicSignaturesViaNotation: false,
})) if (setting in permissive) permissive[setting] = value; // not every version has every setting

// ── Keys ─────────────────────────────────────────────────────────────────────

/** name → unlocked private key */
const unlocked = {};
const keys = {};

async function addKey(name, privateKey, passphrase = PASSPHRASE) {
  unlocked[name] = privateKey;
  const stored = passphrase ? await openpgp.encryptKey({ privateKey, passphrase, config: permissive }) : privateKey;
  keys[name] = { publicKey: privateKey.toPublic().armor(), privateKey: stored.armor(), passphrase };
}

const generate = async (name, options) => (await openpgp.generateKey({
  userIDs: [{ name: `Test ${name}`, email: `${name}@example.com` }], format: 'object', config: permissive, ...options,
})).privateKey;

const unlock = async (armoredKey, passphrase) => openpgp.decryptKey({
  privateKey: await openpgp.readPrivateKey({ armoredKey, config: permissive }), passphrase, config: permissive,
});

/** Rewrites a key's self-signatures the way old software made them. */
async function withOldSelfSignatures(privateKey, { hashAlgorithm, dropKeyFlags = false }) {
  const primary = privateKey.keyPacket;
  const resign = async (original, data) => {
    const sig = new openpgp.SignaturePacket();
    for (const field of ['signatureType', 'preferredSymmetricAlgorithms', 'isPrimaryUserID', 'features', 'keyFlags']) {
      sig[field] = original[field];
    }
    if (dropKeyFlags) sig.keyFlags = null;
    sig.publicKeyAlgorithm = primary.algorithm;
    sig.hashAlgorithm = hashAlgorithm;
    await sig.sign(primary, data, original.created, false, permissive);
    return sig;
  };
  for (const user of privateKey.users) {
    user.selfCertifications = [await resign(user.selfCertifications[0], { userID: user.userID, key: primary })];
  }
  for (const subkey of privateKey.subkeys) {
    subkey.bindingSignatures = [await resign(subkey.bindingSignatures[0], { key: primary, bind: subkey.keyPacket })];
  }
  return privateKey;
}

const ed25519 = { type: 'ecc', curve: curves.curve25519Legacy ?? 'curve25519' };
const rsa = (rsaBits) => ({ type: 'rsa', rsaBits });

// The two kinds the add-in itself creates, made by its own code.
for (const type of ['ecc', 'rsa4096']) {
  const made = await core.generateKeyPair('Ünï "Test" Käy', `${type}+tag@example.com`, PASSPHRASE, type);
  keys[type] = { ...made, passphrase: PASSPHRASE };
  unlocked[type] = await unlock(made.privateKey, PASSPHRASE);
}
await addKey('ecc-other', await generate('ecc-other', ed25519));
await addKey('ecc-no-passphrase', await generate('ecc-no-passphrase', ed25519), '');
await addKey('rsa2048', await generate('rsa2048', rsa(2048)));
await addKey('rsa1024', await generate('rsa1024', rsa(1024)));
for (const [name, curve] of Object.entries({
  'nist-p256': curves.nistP256 ?? curves.p256,
  'nist-p384': curves.nistP384 ?? curves.p384,
  'nist-p521': curves.nistP521 ?? curves.p521,
  secp256k1: curves.secp256k1,
  'brainpool-p256': curves.brainpoolP256r1,
  'brainpool-p384': curves.brainpoolP384r1,
  'brainpool-p512': curves.brainpoolP512r1,
})) await addKey(name, await generate(name, { type: 'ecc', curve }));
// The RFC 9580 key format, once the library supports it.
if (openpgp.enums.publicKey.x25519) await addKey('x25519', await generate('x25519', { type: 'curve25519' }));

keys['dsa-elgamal'] = { publicKey: LEGACY_PUBLIC_KEY, privateKey: LEGACY_PRIVATE_KEY, passphrase: LEGACY_PASSPHRASE };
unlocked['dsa-elgamal'] = await unlock(LEGACY_PRIVATE_KEY, LEGACY_PASSPHRASE);

// Weak keys after "Add Modern Subkeys", and one with only an encryption subkey.
for (const name of ['rsa1024', 'dsa-elgamal']) {
  const { privateKey, passphrase } = keys[name];
  const upgraded = await core.addModernSubkeys(privateKey, passphrase);
  keys[`${name}-upgraded`] = { publicKey: upgraded.armoredPublic, privateKey: upgraded.armoredPrivate, passphrase };
  unlocked[`${name}-upgraded`] = await unlock(upgraded.armoredPrivate, passphrase);
}
await addKey('rsa1024-ecc-encryption-subkey', await unlocked.rsa1024.addSubkey({ ...ed25519, config: permissive }));

await addKey('rsa2048-sha1', await withOldSelfSignatures(await generate('rsa2048-sha1', rsa(2048)), { hashAlgorithm: hash.sha1 }));
await addKey('dsa-elgamal-sha1', await withOldSelfSignatures(
  await unlock(LEGACY_PRIVATE_KEY, LEGACY_PASSPHRASE), { hashAlgorithm: hash.sha1 },
));
await addKey('rsa2048-no-key-flags', await withOldSelfSignatures(
  await generate('rsa2048-no-key-flags', rsa(2048)), { hashAlgorithm: hash.sha256, dropKeyFlags: true },
));

const WHEN_VALID = new Date('2020-01-01T12:00:00Z');
await addKey('expired', await generate('expired', {
  ...ed25519, date: new Date('2020-01-01T00:00:00Z'), keyExpirationTime: 24 * 60 * 60,
}));
await addKey('revoked', await generate('revoked', ed25519));
keys.revoked.publicKey = (await openpgp.revokeKey({
  key: unlocked.revoked, format: 'object', config: permissive,
})).publicKey.armor();

// ── Messages ─────────────────────────────────────────────────────────────────

const messages = {};
const attachments = {};
const cleartexts = {};
const dateFor = (name) => (name === 'expired' ? { date: WHEN_VALID } : {});

const encrypt = async (to, options = {}) => openpgp.encrypt({
  message: await openpgp.createMessage({ text: TEXT }),
  encryptionKeys: unlocked[to].toPublic(), config: permissive, ...dateFor(to), ...options,
});
const signCleartext = async (name) => openpgp.sign({
  message: await openpgp.createCleartextMessage({ text: `${TEXT}\n- dashed` }),
  signingKeys: unlocked[name], config: permissive, ...dateFor(name),
});
const replaceOnce = (text, from, to) => {
  if (text.split(from).length !== 2) throw new Error(`expected exactly one ${JSON.stringify(from)}`);
  return text.replace(from, to);
};

for (const name of Object.keys(keys)) {
  messages[`to ${name}`] = { to: name, verifyWith: [], armored: await encrypt(name) };
  messages[`signed by ${name}`] = {
    to: name, verifyWith: [name], armored: await encrypt(name, { signingKeys: unlocked[name] }),
  };
  attachments[`to ${name}`] = {
    to: name,
    armored: await encrypt(name, {
      message: await openpgp.createMessage({ binary: new Uint8Array(FILE.bytes), filename: FILE.name }),
    }),
  };
  cleartexts[`signed by ${name}`] = { verifyWith: name, armored: await signCleartext(name) };
}

const several = ['ecc', 'rsa2048', 'dsa-elgamal'];
const encryptionKeys = several.map((name) => unlocked[name].toPublic());
const toSeveral = await encrypt('ecc', { encryptionKeys });
const hidden = await encrypt('ecc', { encryptionKeys, wildcard: true });
for (const to of several) {
  messages[`to several, read by ${to}`] = { to, verifyWith: [], armored: toSeveral };
  messages[`to hidden recipients, read by ${to}`] = { to, verifyWith: [], armored: hidden };
}

const keySizes = {
  aes128: 16, aes192: 24, aes256: 32, tripledes: 24, cast5: 16, blowfish: 16, twofish: 32,
};
for (const [algorithm, size] of Object.entries(keySizes)) {
  const sessionKey = { data: crypto.getRandomValues(new Uint8Array(size)), algorithm };
  messages[`cipher ${algorithm}`] = { to: 'ecc', verifyWith: [], armored: await encrypt('ecc', { sessionKey }) };
}
for (const name of ['uncompressed', 'zip', 'zlib']) {
  // Compression is only used if the recipient's key advertises it, so build it in explicitly.
  const message = await openpgp.createMessage({ text: TEXT });
  const config = { ...permissive, preferredCompressionAlgorithm: compression[name] };
  messages[`compression ${name}`] = {
    to: 'ecc', verifyWith: [], armored: await encrypt('ecc', { message: message.compress(compression[name], config) }),
  };
}

// OpenPGP.js reads bzip2 but can't write it, so this is TEXT compressed by other software.
const BZIP2_TEXT = 'yFcDQlpoOTFBWSZTWfrFiZgAABLVrWAQQgQAgC4n3gAIBIAECAgQACAAMUaGgAAAGpMjQYIPaU02omQB1kcV2SUPL+vTRQSFKKt2YM3dfxdyRThQkPrFiZg=';
const bzip2Packet = new Uint8Array(Buffer.from(BZIP2_TEXT, 'base64'));
const bzip2Message = await openpgp.readMessage({ binaryMessage: bzip2Packet });
bzip2Message.packets[0].compressed = bzip2Packet.slice(3); // reading used it up; 3 = packet header + algorithm
messages['compression bzip2'] = {
  to: 'ecc', verifyWith: [], armored: await encrypt('ecc', { message: bzip2Message }),
};

// ── Failure cases ────────────────────────────────────────────────────────────

const good = messages['signed by ecc'].armored;
const lines = good.split('\n');
const changeLine = (index, change) => lines.map((l, i) => (i === index ? change(l) : l)).join('\n');
const middle = Math.floor(lines.length / 2);
messages['wrong passphrase'] = { to: 'ecc', verifyWith: [], armored: good, passphrase: 'wrong' };
messages['not a recipient'] = { to: 'ecc-other', verifyWith: [], armored: good };
messages['unknown signer'] = { to: 'ecc', verifyWith: [], armored: good };
messages['signed by someone else'] = { to: 'ecc', verifyWith: ['ecc-other'], armored: good };
messages['tampered'] = {
  to: 'ecc', verifyWith: ['ecc'],
  armored: changeLine(middle, (l) => l.slice(0, 9) + (l[9] === 'A' ? 'B' : 'A') + l.slice(10)),
};
messages['invalid character'] = { to: 'ecc', verifyWith: [], armored: changeLine(middle, (l) => `!${l.slice(1)}`) };
messages['truncated'] = { to: 'ecc', verifyWith: [], armored: good.slice(0, good.length / 2) };
messages['not a message'] = { to: 'ecc', verifyWith: [], armored: 'hello' };

const signed = cleartexts['signed by ecc'].armored;
cleartexts['tampered'] = { verifyWith: 'ecc', armored: replaceOnce(signed, 'second line', 'Second line') };
cleartexts['signed by someone else'] = { verifyWith: 'ecc-other', armored: signed };

const both = new Uint8Array([...unlocked.ecc.toPublic().write(), ...unlocked['ecc-other'].toPublic().write()]);
const keyReads = {
  'private key read as private': { as: 'private', armored: keys.ecc.privateKey, passphrase: PASSPHRASE },
  'public key read as public': { as: 'public', armored: keys.ecc.publicKey },
  'wrong passphrase': { as: 'private', armored: keys.ecc.privateKey, passphrase: 'wrong' },
  'public key read as private': { as: 'private', armored: keys.ecc.publicKey, passphrase: PASSPHRASE },
  'not a key': { as: 'public', armored: 'hello' },
  'several keys in one block': { as: 'public', armored: openpgp.armor(openpgp.enums.armor.publicKey, both) },
};

// ── Record ───────────────────────────────────────────────────────────────────

const fixtures = { keys, messages, attachments, cleartexts, keyReads };
const expected = await runChecks(core, fixtures);

// Guard against recording a broken setup as the standard to live up to.
for (const [id, outcome] of Object.entries({
  'key ecc: write and read a signed message': 'opens, signature valid',
  'key rsa4096: write and read a signed message': 'opens, signature valid',
  'message signed by ecc': 'opens, signature valid',
  'attachment to ecc': 'opens',
  'message cipher aes256': 'opens, unsigned',
  'message compression zlib': 'opens, unsigned',
  'message compression bzip2': 'opens, unsigned',
  'message to hidden recipients, read by rsa2048': 'opens, unsigned',
  'message signed by rsa2048-sha1': 'opens, signature valid',
  'cleartext signed by ecc': 'signature valid',
  'message tampered': 'refused',
  'message not a recipient': 'refused',
  'cleartext tampered': 'signature not valid',
})) {
  if (expected[id] !== outcome) throw new Error(`Not saved: "${id}" gave "${expected[id]}", expected "${outcome}"`);
}

writeFileSync(out, `${JSON.stringify({
  note: 'Generated by scripts/generate-compat-fixtures.mjs. Throwaway test keys only. Do not edit or regenerate.',
  openpgpVersion: version, ...fixtures, expected,
}, null, 1)}\n`);
console.log(`${Object.keys(expected).length} outcomes recorded from OpenPGP.js ${version} in ${out}`);
