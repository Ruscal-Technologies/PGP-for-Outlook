// What the add-in does with keys and messages written by an earlier version.
// Used by scripts/generate-compat-fixtures.mjs to record the outcomes, and by
// tests/openpgp-compat.test.js to compare against them, so that both always
// measure the same thing. Reaches OpenPGP.js only through pgp-core.js.
//
// Outcomes are deliberately coarse ("opens", "refused", ...). Error wording
// changes between library versions and is not part of what users rely on.

export const TEXT = 'Grüße, compat ✓\nsecond line';
export const FILE = { name: 'report.bin', bytes: [0, 1, 2, 253, 254, 255] };

// Deliberate differences from a recorded version. Add an entry only for a
// change users should get, with the reason; never edit the recorded files.
const ACCEPTED_CHANGES = {
  '5.5.0': {
    // v6 loads the first key of a file that holds several, instead of failing.
    'key input several keys in one block': 'loads',
    // v6 no longer drops quotes from the names shown for keys.
    'key ecc: details': (recorded) => ({ ...recorded, name: 'Ünï "Test" Käy' }),
    'key rsa4096: details': (recorded) => ({ ...recorded, name: 'Ünï "Test" Käy' }),
    // v6 supports the Brainpool curves, which RFC 9580 standardised.
    ...Object.fromEntries(['brainpool-p256', 'brainpool-p384', 'brainpool-p512'].flatMap((key) => [
      [`key ${key}: reported as weak`, false],
      [`key ${key}: write and read a message`, 'opens, unsigned'],
      [`key ${key}: write and read a signed message`, 'opens, signature valid'],
      [`key ${key}: write and read an attachment`, 'opens'],
      [`message signed by ${key}`, 'opens, signature valid'],
      [`cleartext signed by ${key}`, 'signature valid'],
    ])),
  },
};

/** The outcomes now required for a recorded fixture file: { [id]: outcome }. */
export function requiredOutcomes({ openpgpVersion, expected }) {
  const required = { ...expected };
  for (const [id, change] of Object.entries(ACCEPTED_CHANGES[openpgpVersion] ?? {})) {
    if (!(id in expected)) throw new Error(`Accepted change for unknown check "${id}"`);
    required[id] = typeof change === 'function' ? change(expected[id]) : change;
  }
  return required;
}

/** Any error counts as a refusal. */
const orRefused = async (action) => {
  try {
    return await action();
  } catch {
    return 'refused';
  }
};

const signature = (accepted) => (accepted ? 'signature valid' : 'signature not valid');

const readMessage = (core, armored, key, verifyWith) => orRefused(async () => {
  const privateKey = await core.unlockPrivateKey(key.privateKey, key.passphrase);
  const verificationKeys = await Promise.all(verifyWith.map((k) => core.readPublicKey(k.publicKey)));
  const { data, signatureResult } = await core.decryptMessage(armored, privateKey, verificationKeys);
  if (data !== TEXT) return 'wrong content';
  return `opens, ${signatureResult.valid === null ? 'unsigned' : signature(signatureResult.valid)}`;
});

const readAttachment = (core, armored, key) => orRefused(async () => {
  const privateKey = await core.unlockPrivateKey(key.privateKey, key.passphrase);
  const { data, filename } = await core.decryptAttachment(armored, privateKey);
  return filename === FILE.name && String([...data]) === String(FILE.bytes) ? 'opens' : 'wrong content';
});

const verifyCleartext = (core, armored, key) => orRefused(async () => {
  const result = await core.verifyCleartextMessage(armored, [await core.readPublicKey(key.publicKey)]);
  return signature(await result.signatures[0].verified.then(() => true, () => false));
});

/** @returns {Array<{id: string, run: (core) => Promise<unknown>}>} */
export function buildChecks({ keys, messages, attachments, cleartexts, keyReads }) {
  const checks = [];
  const add = (id, run) => checks.push({ id, run });

  for (const [name, key] of Object.entries(keys)) {
    const load = async (core) => ({
      publicKey: await core.readPublicKey(key.publicKey),
      privateKey: await core.unlockPrivateKey(key.privateKey, key.passphrase),
    });

    add(`key ${name}: details`, (core) => orRefused(async () => {
      const info = await core.getKeyInfo(key.publicKey);
      return {
        name: info.name, email: info.email, algorithm: info.algorithm, fingerprint: info.fingerprint,
        expires: info.expires ? info.expires.toISOString() : null,
      };
    }));
    add(`key ${name}: has modern subkeys`, (core) => orRefused(() => core.hasModernSubkeys(key.publicKey)));
    add(`key ${name}: reported as weak`, (core) => orRefused(
      async () => core.hasWeakEncryptionKey([await core.readPublicKey(key.publicKey)]),
    ));
    add(`key ${name}: unlock`, (core) => orRefused(async () => {
      await core.unlockPrivateKey(key.privateKey, key.passphrase);
      return 'unlocks';
    }));
    add(`key ${name}: write and read a message`, (core) => orRefused(async () => {
      const { publicKey } = await load(core);
      return readMessage(core, await core.encryptMessage(TEXT, [publicKey]), key, []);
    }));
    add(`key ${name}: write and read a signed message`, (core) => orRefused(async () => {
      const { publicKey, privateKey } = await load(core);
      return readMessage(core, await core.encryptMessage(TEXT, [publicKey], privateKey), key, [key]);
    }));
    add(`key ${name}: write and read an attachment`, (core) => orRefused(async () => {
      const { publicKey } = await load(core);
      const armored = await core.encryptAttachment(new Uint8Array(FILE.bytes), FILE.name, [publicKey]);
      return readAttachment(core, armored, key);
    }));
  }

  for (const [name, m] of Object.entries(messages)) {
    const key = { ...keys[m.to], ...(m.passphrase !== undefined && { passphrase: m.passphrase }) };
    add(`message ${name}`, (core) => readMessage(core, m.armored, key, m.verifyWith.map((k) => keys[k])));
  }
  for (const [name, a] of Object.entries(attachments)) {
    add(`attachment ${name}`, (core) => readAttachment(core, a.armored, keys[a.to]));
  }
  for (const [name, c] of Object.entries(cleartexts)) {
    add(`cleartext ${name}`, (core) => verifyCleartext(core, c.armored, keys[c.verifyWith]));
  }
  for (const [name, k] of Object.entries(keyReads)) {
    add(`key input ${name}`, (core) => orRefused(async () => {
      if (k.as === 'private') await core.unlockPrivateKey(k.armored, k.passphrase);
      else await core.readPublicKey(k.armored);
      return 'loads';
    }));
  }
  return checks;
}

/** Runs every check, returning { [id]: outcome }. */
export async function runChecks(core, fixtures) {
  const outcomes = {};
  for (const { id, run } of buildChecks(fixtures)) outcomes[id] = await run(core);
  return outcomes;
}
