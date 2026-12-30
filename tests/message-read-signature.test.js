// @vitest-environment jsdom
//
// What the reading pane says about a signature. Not having the signer's key
// must never look like tampering, and never look like a valid signature.
import { readFileSync } from 'node:fs';
import { beforeEach, describe, expect, it, vi } from 'vitest';

vi.mock('../web/js/pgp/key-storage.js', () => ({
  hasKeyPair: vi.fn(() => true), getPrivateKey: vi.fn(() => 'PRIV'), getPublicKey: vi.fn(() => 'PUB'),
  getSignDefault: vi.fn(() => false), getKeyMetadata: vi.fn(() => ({})),
}));
vi.mock('../web/js/pgp/keyring.js', () => ({ getContactKeyObject: vi.fn() }));
vi.mock('../web/js/pgp/key-discovery.js', () => ({ discoverKey: vi.fn(async () => ({ key: null })), KeyStatus: {} }));
vi.mock('../web/js/pgp/session-cache.js', () => ({
  cacheSessionKey: vi.fn(), getSessionKey: vi.fn(() => ({})), clearSessionKey: vi.fn(),
  getSessionEmail: vi.fn(), getSessionShortId: vi.fn(), onSessionCleared: vi.fn(),
}));
vi.mock('../web/js/pgp/pgp-core.js', async (importOriginal) => ({
  ...(await importOriginal()), decryptMessage: vi.fn(), verifyCleartextMessage: vi.fn(),
}));

const PAGE = readFileSync('web/MessageRead.html', 'utf8');
const SIGNED = '-----BEGIN PGP SIGNED MESSAGE-----\nHash: SHA512\n\nhello\n-----BEGIN PGP SIGNATURE-----\n\nx\n-----END PGP SIGNATURE-----';
const text = (id) => document.getElementById(id).textContent;
const keyHolding = (...ids) => ({ getKeys: (id) => ids.filter((own) => own === id) });

let read;
let core;
let keyring;

beforeEach(async () => {
  vi.resetModules();
  document.body.innerHTML = new DOMParser().parseFromString(PAGE, 'text/html').body.innerHTML;
  global.Office = {
    onReady: () => {},
    context: { mailbox: { userProfile: {}, item: { from: { emailAddress: 'alice@example.com' } } } },
  };
  core = await import('../web/js/pgp/pgp-core.js');
  keyring = await import('../web/js/pgp/keyring.js');
  read = await import('../web/MessageRead.js');
});

describe('encrypted message', () => {
  const show = async (signatureResult, contactKey) => {
    keyring.getContactKeyObject.mockResolvedValue(contactKey);
    core.decryptMessage.mockResolvedValue({ data: 'hello', signatureResult });
    await read.handleDecryptBody('ARMOR');
    expect(text('decrypted-body')).toBe('hello');
    return { badge: text('signature-badge'), details: text('signature-details') };
  };

  it('says the signature could not be checked when we have no key for the sender', async () => {
    const { badge, details } = await show({ valid: false, signerKnown: false, signedByKeyId: 'ABCD' }, null);
    expect(badge).toMatch(/not verified/i);
    expect(badge).not.toMatch(/invalid|valid signature/i);
    expect(details).toMatch(/no public key found for alice@example\.com/i);
    expect(details).toContain('ABCD');
    expect(details).not.toMatch(/tamper|modified/i);
  });

  it('says so when it was signed with a different key than the one we have', async () => {
    const { badge, details } = await show({ valid: false, signerKnown: false, signedByKeyId: 'ABCD' }, keyHolding('OTHER'));
    expect(badge).toMatch(/not verified/i);
    expect(details).toMatch(/not the key you have for alice@example\.com/i);
    expect(details).toMatch(/someone else/i);
  });

  it('still reports a failed check by a known signer as invalid', async () => {
    const { badge, details } = await show({ valid: false, signerKnown: true, signedByKeyId: 'ABCD' }, keyHolding('ABCD'));
    expect(badge).toMatch(/invalid signature/i);
    expect(details).toMatch(/tampered/i);
  });

  it('still reports valid and missing signatures', async () => {
    expect((await show({ valid: true, signerKnown: true, signedByKeyId: 'ABCD' }, keyHolding('ABCD'))).badge).toMatch(/✓ valid signature/i);
    expect((await show({ valid: null, signerKnown: null, signedByKeyId: null }, null)).badge).toMatch(/no signature/i);
  });
});

describe('signed-only message', () => {
  const show = async (verified, signerId, contactKey) => {
    keyring.getContactKeyObject.mockResolvedValue(contactKey);
    verified.catch(() => {});
    core.verifyCleartextMessage.mockResolvedValue({ signatures: [{ keyID: signerId, verified }] });
    await read.handleVerifySignedBody(SIGNED);
    return text('signed-body-status');
  };

  it('says so when it was signed with a different key than the one we have', async () => {
    const status = await show(Promise.reject(new Error('no key')), 'ABCD', keyHolding('OTHER'));
    expect(status).toMatch(/not the key you have for alice@example\.com/i);
    expect(status).not.toMatch(/invalid|modified/i);
  });

  it('says so when we have no key for the sender', async () => {
    expect(await show(Promise.reject(new Error('no key')), 'ABCD', null)).toMatch(/no public key found for alice@example\.com/i);
  });

  it('still reports a failed check by a known signer as invalid, and a good one as valid', async () => {
    expect(await show(Promise.reject(new Error('bad')), 'ABCD', keyHolding('ABCD'))).toMatch(/invalid signature/i);
    expect(await show(Promise.resolve(true), 'ABCD', keyHolding('ABCD'))).toMatch(/✓ valid signature/i);
  });
});
