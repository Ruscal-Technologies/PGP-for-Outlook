// Telling "we don't have the signer's key" apart from "the signature is bad".
import { beforeAll, describe, expect, it } from 'vitest';
import * as openpgp from '../web/js/openpgp.min.mjs';
import { decryptMessage, isSignerKnown, verifyCleartextMessage } from '../web/js/pgp/pgp-core.js';

let alice;
let bob;
let me;
const makeKey = (name) => openpgp.generateKey({
  type: 'ecc', curve: 'curve25519', userIDs: [{ name, email: `${name}@example.com` }], format: 'object',
});
const send = async (signingKeys) => openpgp.encrypt({
  message: await openpgp.createMessage({ text: 'hello' }), encryptionKeys: me.publicKey, signingKeys,
});
const check = async (armored, keys) => (await decryptMessage(armored, me.privateKey, keys)).signatureResult;

beforeAll(async () => { [alice, bob, me] = await Promise.all(['alice', 'bob', 'me'].map(makeKey)); });

describe('decryptMessage', () => {
  it.each([['no keys', () => []], ["someone else's key", () => [bob.publicKey]]])(
    'reports an unknown signer, never a valid one, given %s', async (_name, keys) => {
      const result = await check(await send([alice.privateKey]), keys());
      expect(result).toMatchObject({ valid: false, signerKnown: false });
      expect(result.signedByKeyId).toBe(alice.privateKey.getKeyID().toHex().toUpperCase());
    },
  );

  it('reports a known signer', async () => {
    expect(await check(await send([alice.privateKey]), [alice.publicKey])).toMatchObject({ valid: true, signerKnown: true });
  });

  it('reports a bad signature by a known signer as invalid', async () => {
    const message = await openpgp.createMessage({ text: 'original' });
    const signature = await openpgp.sign({ message, signingKeys: alice.privateKey, detached: true, format: 'object' });
    const packets = new openpgp.PacketList();
    packets.push(...signature.packets, ...(await openpgp.createMessage({ text: 'altered' })).packets);
    const armored = await openpgp.encrypt({ message: new openpgp.Message(packets), encryptionKeys: me.publicKey });
    expect(await check(armored, [alice.publicKey])).toMatchObject({ valid: false, signerKnown: true });
  });

  it('has nothing to say about an unsigned message', async () => {
    expect(await check(await send([]), [alice.publicKey])).toEqual({ valid: null, signerKnown: null, signedByKeyId: null });
  });

  it.each([['first', () => [alice, bob]], ['last', () => [bob, alice]]])(
    'uses the signature it can check when there are several (known signer %s)', async (_name, signers) => {
      const armored = await send(signers().map((s) => s.privateKey));
      const result = await check(armored, [alice.publicKey]);
      expect(result).toMatchObject({ valid: true, signerKnown: true });
      expect(result.signedByKeyId).toBe(alice.privateKey.getKeyID().toHex().toUpperCase());
    },
  );
});

describe('verifyCleartextMessage', () => {
  it('puts the signature it can check first, and isSignerKnown() tells them apart', async () => {
    const armored = await openpgp.sign({
      message: await openpgp.createCleartextMessage({ text: 'hello' }), signingKeys: [alice.privateKey, bob.privateKey],
    });
    for (const signer of [alice, bob]) {
      const { signatures } = await verifyCleartextMessage(armored, [signer.publicKey]);
      await expect(signatures[0].verified).resolves.toBe(true);
      expect(signatures.map((s) => isSignerKnown(s, [signer.publicKey]))).toEqual([true, false]);
    }
  });
});
