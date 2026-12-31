import { beforeAll, describe, expect, it } from 'vitest';
import * as openpgp from '../web/js/openpgp.min.mjs';
import {
  addModernSubkeys, decryptAttachment, decryptMessage, encryptAttachment, encryptMessage, generateKeyPair,
  getKeyInfo, hasWeakEncryptionKey, isSigningKeyTooWeak, readPublicKey, unlockPrivateKey, verifyCleartextMessage,
} from '../web/js/pgp/pgp-core.js';
import { LEGACY_PASSPHRASE, LEGACY_PRIVATE_KEY, LEGACY_PUBLIC_KEY } from './fixtures/legacy-dsa-elgamal-key.js';

// Keys that OpenPGP.js v6 refuses by default but v5 accepted. Users already
// have them, so a library upgrade must not lock them out of their mail.

const PASSPHRASE = 'pw';

/** An RSA key whose self-signatures are rewritten the way old software made them. */
async function makeOldKey({ hashAlgorithm, dropKeyFlags }) {
  const { privateKey } = await openpgp.generateKey({
    type: 'rsa', rsaBits: 2048, userIDs: [{ name: 'Old', email: 'old@example.com' }], format: 'object',
  });
  const primary = privateKey.keyPacket;
  const config = {
    ...openpgp.config, rejectHashAlgorithms: new Set(), nonDeterministicSignaturesViaNotation: false,
  };
  const resign = async (original, data) => {
    const sig = new openpgp.SignaturePacket();
    for (const field of ['signatureType', 'preferredSymmetricAlgorithms', 'isPrimaryUserID', 'features', 'keyFlags']) {
      sig[field] = original[field];
    }
    if (dropKeyFlags) sig.keyFlags = null;
    sig.publicKeyAlgorithm = primary.algorithm;
    sig.hashAlgorithm = hashAlgorithm;
    await sig.sign(primary, data, original.created, false, config);
    return sig;
  };
  for (const user of privateKey.users) {
    user.selfCertifications = [await resign(user.selfCertifications[0], { userID: user.userID, key: primary })];
  }
  for (const subkey of privateKey.subkeys) {
    subkey.bindingSignatures = [await resign(subkey.bindingSignatures[0], { key: primary, bind: subkey.keyPacket })];
  }
  const locked = await openpgp.encryptKey({ privateKey, passphrase: PASSPHRASE, config });
  return { publicKey: privateKey.toPublic().armor(), privateKey: locked.armor() };
}

describe.each([
  ['without key flags', { hashAlgorithm: 8, dropKeyFlags: true }],
  ['with SHA-1 self-signatures', { hashAlgorithm: 2, dropKeyFlags: false }],
])('key %s', (_label, options) => {
  let publicKey;
  let privateKey;

  beforeAll(async () => {
    const old = await makeOldKey(options);
    publicKey = await readPublicKey(old.publicKey);
    privateKey = await unlockPrivateKey(old.privateKey, PASSPHRASE);
  }, 30000);

  it('still encrypts, decrypts, signs and verifies', async () => {
    const { data, signatureResult } = await decryptMessage(
      await encryptMessage('hi', [publicKey], privateKey), privateKey, [publicKey],
    );
    expect(data).toBe('hi');
    expect(signatureResult.valid).toBe(true);
  });

  it('still handles attachments', async () => {
    const armored = await encryptAttachment(new Uint8Array([1, 2]), 'a.bin', [publicKey]);
    expect(Array.from((await decryptAttachment(armored, privateKey)).data)).toEqual([1, 2]);
  });

  it('is not reported as having a weak algorithm', async () => {
    expect(await hasWeakEncryptionKey([publicKey])).toBe(false);
  });
});

describe('DSA key upgraded with "Add Modern Subkeys"', () => {
  let publicKey;
  let privateKey;

  beforeAll(async () => {
    const upgraded = await addModernSubkeys(LEGACY_PRIVATE_KEY, LEGACY_PASSPHRASE);
    publicKey = await readPublicKey(upgraded.armoredPublic);
    privateKey = await unlockPrivateKey(upgraded.armoredPrivate, LEGACY_PASSPHRASE);
  });

  const signCleartext = async (text) => openpgp.sign({
    message: await openpgp.createCleartextMessage({ text }),
    signingKeys: privateKey,
    config: { rejectPublicKeyAlgorithms: new Set() },
  });

  it('has its message signatures accepted', async () => {
    const armored = await encryptMessage('hi', [publicKey], privateKey);
    const { data, signatureResult } = await decryptMessage(armored, privateKey, [publicKey]);
    expect(data).toBe('hi');
    expect(signatureResult.valid).toBe(true);
  });

  it('has its cleartext signatures accepted, but not after tampering', async () => {
    const signed = await signCleartext('pay 100');
    const good = await verifyCleartextMessage(signed, [publicKey]);
    await expect(good.signatures[0].verified).resolves.toBe(true);

    const bad = await verifyCleartextMessage(signed.replace('pay 100', 'pay 900'), [publicKey]);
    await expect(bad.signatures[0].verified).rejects.toThrow();
  });

  it('is encrypted to with the modern subkey, and not reported as weak', async () => {
    const armored = await encryptMessage('hi', [publicKey]);
    const [usedId] = (await openpgp.readMessage({ armoredMessage: armored })).getEncryptionKeyIDs();
    expect(publicKey.getKeys(usedId)[0].getAlgorithmInfo().algorithm).toBe('ecdh');
    expect(await hasWeakEncryptionKey([publicKey])).toBe(false);
  });
});

describe('RSA-1024 key', () => {
  const make = async () => {
    const { privateKey } = await openpgp.generateKey({
      type: 'rsa', rsaBits: 1024, userIDs: [{ name: 'Old', email: 'old@example.com' }],
      passphrase: PASSPHRASE, format: 'armored', config: { minRSABits: 1024 },
    });
    return privateKey;
  };
  const load = async (armoredPrivate) => {
    const privateKey = await unlockPrivateKey(armoredPrivate, PASSPHRASE);
    return { privateKey, publicKey: privateKey.toPublic() };
  };
  const keyUsed = async (armoredMessage, publicKey) => {
    const [id] = (await openpgp.readMessage({ armoredMessage })).getEncryptionKeyIDs();
    return publicKey.getKeys(id)[0].getAlgorithmInfo().algorithm;
  };

  it('works through its modern subkeys once upgraded', async () => {
    const { privateKey, publicKey } = await load((await addModernSubkeys(await make(), PASSPHRASE)).armoredPrivate);
    expect(await hasWeakEncryptionKey([publicKey])).toBe(false);

    const armored = await encryptMessage('hi', [publicKey], privateKey);
    expect(await keyUsed(armored, publicKey)).toBe('ecdh');
    const { data, signatureResult } = await decryptMessage(armored, privateKey, [publicKey]);
    expect(data).toBe('hi');
    expect(signatureResult.valid).toBe(true);

    const attachment = await encryptAttachment(new Uint8Array([1, 2]), 'a.bin', [publicKey], privateKey);
    expect(Array.from((await decryptAttachment(attachment, privateKey)).data)).toEqual([1, 2]);
  });

  it('is still refused without modern subkeys, even alongside an upgraded one', async () => {
    const plain = await load(await make());
    const upgraded = await load((await addModernSubkeys(await make(), PASSPHRASE)).armoredPrivate);
    expect(await hasWeakEncryptionKey([plain.publicKey])).toBe(true);
    await expect(encryptMessage('hi', [plain.publicKey])).rejects.toThrow('too weak');
    await expect(encryptMessage('hi', [upgraded.publicKey, plain.publicKey])).rejects.toThrow('too weak');
    await expect(encryptMessage('hi', [upgraded.publicKey], plain.privateKey)).rejects.toThrow('too weak');
  });
});

it('a signature made by a DSA key itself is still not accepted', async () => {
  const publicKey = await readPublicKey(LEGACY_PUBLIC_KEY);
  const privateKey = await unlockPrivateKey(LEGACY_PRIVATE_KEY, LEGACY_PASSPHRASE);
  const armored = await encryptMessage('hi', [publicKey], privateKey);
  expect((await decryptMessage(armored, privateKey, [publicKey])).signatureResult.valid).toBe(false);
});

describe('isSigningKeyTooWeak', () => {
  const makeRsa = async (rsaBits) => (await openpgp.generateKey({
    type: 'rsa', rsaBits, userIDs: [{ email: 'rsa@example.com' }], passphrase: PASSPHRASE, config: { minRSABits: 1024 },
  }));

  it('is true for a DSA or RSA-1024 key, until modern subkeys are added', async () => {
    const rsa = await makeRsa(1024);
    for (const [publicKey, privateKey, passphrase] of [
      [LEGACY_PUBLIC_KEY, LEGACY_PRIVATE_KEY, LEGACY_PASSPHRASE], [rsa.publicKey, rsa.privateKey, PASSPHRASE],
    ]) {
      expect(await isSigningKeyTooWeak(publicKey)).toBe(true);
      const { armoredPublic } = await addModernSubkeys(privateKey, passphrase);
      expect(await isSigningKeyTooWeak(armoredPublic)).toBe(false);
    }
  }, 30000);

  it('is false for keys whose signatures are accepted', async () => {
    const sha1 = await makeOldKey({ hashAlgorithm: 2, dropKeyFlags: false });
    expect(await isSigningKeyTooWeak(sha1.publicKey)).toBe(false);
    expect(await isSigningKeyTooWeak((await makeRsa(2048)).publicKey)).toBe(false);
    expect(await isSigningKeyTooWeak((await generateKeyPair('A', 'a@example.com', 'pw')).publicKey)).toBe(false);
  }, 30000);

  it('is false when the key cannot be read, so other errors are reported as usual', async () => {
    expect(await isSigningKeyTooWeak('not a key')).toBe(false);
  });
});

it('ECC keys keep the algorithm name shown in Key Management', async () => {
  const { publicKey } = await generateKeyPair('A', 'a@example.com', 'pw');
  expect((await getKeyInfo(publicKey)).algorithm).toBe('eddsa');
});
