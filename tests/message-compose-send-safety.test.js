// @vitest-environment jsdom
//
// Covers what must be true before MessageCompose.js sends on the user's
// behalf (#32), and pasted recipient keys surviving re-resolution (#33).
// Boots the real MessageCompose.html markup through the real Office.onReady
// callback, against a stateful fake Outlook item, so edits made "while
// encryption is running" behave the way they would in a live compose window.
import { readFileSync } from 'node:fs';
import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';

vi.mock('../web/js/pgp/key-storage.js', () => ({
  getPrivateKey: vi.fn(() => 'armored-priv-key'),
  getPublicKey: vi.fn(() => 'armored-pub-key'),
  hasKeyPair: vi.fn(() => true),
  getSignDefault: vi.fn(() => false),
  getAutoEncryptDefault: vi.fn(() => false),
  getAutoSendDefault: vi.fn(() => false),
  hasAcknowledgedWarning: vi.fn(() => true),
  saveAcknowledgedWarning: vi.fn(async () => {}),
}));

vi.mock('../web/js/pgp/pgp-core.js', async (importOriginal) => ({
  ...(await importOriginal()),
  readPublicKey: vi.fn(),
  encryptMessage: vi.fn(),
  encryptAttachment: vi.fn(),
  hasWeakEncryptionKey: vi.fn(),
  isSigningKeyTooWeak: vi.fn(),
  unlockPrivateKey: vi.fn(),
  isMessageEncryptedToAll: vi.fn(),
  getKeyInfo: vi.fn(),
}));

vi.mock('../web/js/pgp/key-discovery.js', () => ({
  resolveRecipients: vi.fn(),
  KeyStatus: { FOUND_LOCAL: 'found_local', NOT_FOUND: 'not_found', ERROR: 'error' },
}));

vi.mock('../web/js/pgp/org-config.js', () => ({
  loadOrgConfig: vi.fn(async () => ({})),
  isCompanyKeyEnabled: vi.fn(() => false),
  isCompanyKeyRequired: vi.fn(() => false),
  getCompanyKeyEmails: vi.fn(() => []),
  fetchCompanyKeys: vi.fn(async () => []),
  getMissingCompanyKeyEmails: vi.fn(() => []),
}));

const PAGE = readFileSync('web/MessageCompose.html', 'utf8');
const ARMOR = '-----BEGIN PGP MESSAGE-----\n\nabc\n-----END PGP MESSAGE-----';
const found = (email) => ({ email, key: { for: email }, status: 'found_local', source: 'Local', armoredKey: 'K' });
const missing = (email) => ({ email, key: null, status: 'not_found', source: null, armoredKey: null });

let outlook; // mutable state of the fake Outlook item
let compose;
let pgpCore;
let keyDiscovery;
let keyStorage;
let sendAsync;

/** Drives fake time forward until the given promise settles. */
async function settle(promise) {
  let done = false;
  const tracked = promise.finally(() => { done = true; });
  for (let i = 0; i < 200 && !done; i++) await vi.advanceTimersByTimeAsync(100);
  expect(done).toBe(true);
  return tracked;
}

const ok = (value) => ({ status: 'succeeded', value });
const failed = (message) => ({ status: 'failed', error: { message } });
const status = () => document.getElementById('status-bar').textContent;

async function openPane({ body = '<p>hello</p>', to = ['friend@example.com'], bcc = [], attachments = [] } = {}) {
  outlook = { body, to, cc: [], bcc, attachments, nextId: 100, addError: null, listError: null };
  sendAsync = vi.fn((cb) => cb(ok()));
  const recipientField = (field) => ({
    getAsync: (cb) => cb(ok(outlook[field].map((emailAddress) => ({ emailAddress })))),
  });

  let onReady;
  global.Office = {
    onReady: (cb) => { onReady = cb; },
    CoercionType: { Text: 'text', Html: 'html' },
    AsyncResultStatus: { Succeeded: 'succeeded', Failed: 'failed' },
    PlatformType: { OfficeOnline: 'OfficeOnline' },
    MailboxEnums: { AttachmentContentFormat: { Base64: 'base64', Eml: 'eml', ICalendar: 'iCalendar', Url: 'url' } },
    context: {
      platform: 'PC',
      requirements: { isSetSupported: () => true },
      mailbox: {
        userProfile: { emailAddress: 'me@example.com' },
        item: {
          to: recipientField('to'),
          cc: recipientField('cc'),
          bcc: recipientField('bcc'),
          sendAsync,
          getComposeTypeAsync: (cb) => cb(ok({ composeType: 'newMail' })),
          body: {
            getAsync: (type, cb) => {
              if (type === 'html') return cb(ok(outlook.body));
              const div = document.createElement('div');
              div.innerHTML = outlook.body;
              return cb(ok(div.textContent));
            },
            setAsync: (html, _opts, cb) => { outlook.body = html; cb(ok()); },
          },
          getAttachmentsAsync: (_opts, cb) => cb(
            outlook.listError ? failed(outlook.listError) : ok(outlook.attachments.map((a) => ({ ...a }))),
          ),
          getAttachmentContentAsync: (id, ...rest) => {
            const att = outlook.attachments.find((a) => a.id === id);
            rest.at(-1)(ok({ content: 'aGk=', format: att.format || 'base64' }));
          },
          removeAttachmentAsync: (id, ...rest) => {
            outlook.attachments = outlook.attachments.filter((a) => a.id !== id);
            rest.at(-1)(ok());
          },
          addFileAttachmentFromBase64Async: (_data, name, ...rest) => {
            if (outlook.addError) return rest.at(-1)(failed(outlook.addError));
            const id = `n${outlook.nextId++}`;
            outlook.attachments = [...outlook.attachments, { id, name, isInline: false }];
            return rest.at(-1)(ok(id));
          },
        },
      },
    },
  };

  document.body.innerHTML = new DOMParser().parseFromString(PAGE, 'text/html').body.innerHTML;
  compose = await import('../web/MessageCompose.js');
  await settle(onReady());
}

beforeEach(async () => {
  vi.resetModules();
  vi.useFakeTimers();
  vi.spyOn(console, 'error').mockImplementation(() => {});

  pgpCore = await import('../web/js/pgp/pgp-core.js');
  pgpCore.readPublicKey.mockReset().mockResolvedValue({ for: 'pasted-or-own' });
  pgpCore.encryptMessage.mockReset().mockResolvedValue(ARMOR);
  pgpCore.encryptAttachment.mockReset().mockResolvedValue(ARMOR);
  pgpCore.hasWeakEncryptionKey.mockReset().mockResolvedValue(false);
  pgpCore.isMessageEncryptedToAll.mockReset().mockResolvedValue(true);
  pgpCore.isSigningKeyTooWeak.mockReset().mockResolvedValue(false);
  pgpCore.unlockPrivateKey.mockReset();

  keyDiscovery = await import('../web/js/pgp/key-discovery.js');
  keyDiscovery.resolveRecipients.mockReset().mockImplementation(async (emails) => emails.map(found));

  keyStorage = await import('../web/js/pgp/key-storage.js');
  keyStorage.getAutoEncryptDefault.mockReset().mockReturnValue(false);
  keyStorage.getAutoSendDefault.mockReset().mockReturnValue(false);
  keyStorage.getSignDefault.mockReset().mockReturnValue(false);
});

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

/** Runs `edit` in the middle of encryption, like a user still typing. */
function whileEncrypting(edit) {
  pgpCore.encryptMessage.mockImplementation(async () => { edit(); return ARMOR; });
}

describe('Encrypt & Send: message changed while encrypting (#32)', () => {
  it('sends when nothing changed, with attachments encrypted', async () => {
    await openPane({ attachments: [{ id: 'a1', name: 'report.pdf', isInline: false }] });
    await settle(compose.runForceEncryptAndSend());

    expect(outlook.attachments.map((a) => a.name)).toEqual(['report.pdf.pgp']);
    expect(sendAsync).toHaveBeenCalledTimes(1);
  });

  it('does not send when a recipient was added', async () => {
    await openPane();
    whileEncrypting(() => { outlook.cc = ['late@example.com']; });
    await settle(compose.runForceEncryptAndSend());

    expect(sendAsync).not.toHaveBeenCalled();
    expect(status()).toMatch(/recipients changed/i);
  });

  it('does not send when a recipient was swapped for another', async () => {
    await openPane();
    whileEncrypting(() => { outlook.to = ['other@example.com']; });
    await settle(compose.runForceEncryptAndSend());

    expect(sendAsync).not.toHaveBeenCalled();
  });

  it('ignores differences in recipient order and letter case', async () => {
    await openPane({ to: ['a@example.com', 'b@example.com'] });
    whileEncrypting(() => { outlook.to = ['B@Example.com', 'a@example.com']; });
    await settle(compose.runForceEncryptAndSend());

    expect(sendAsync).toHaveBeenCalledTimes(1);
  });

  it.each([false, true])('does not send when a file was attached (inline: %s)', async (isInline) => {
    await openPane();
    whileEncrypting(() => { outlook.attachments = [{ id: 'x', name: 'late.png', isInline }]; });
    await settle(compose.runForceEncryptAndSend());

    expect(sendAsync).not.toHaveBeenCalled();
    expect(status()).toContain('late.png');
  });

  it('does not send when an encrypted attachment has gone missing', async () => {
    await openPane({ attachments: [{ id: 'a1', name: 'report.pdf', isInline: false }] });
    const { addFileAttachmentFromBase64Async } = Office.context.mailbox.item;
    Office.context.mailbox.item.addFileAttachmentFromBase64Async = (...args) => {
      addFileAttachmentFromBase64Async(...args);
      outlook.attachments = [];
    };
    await settle(compose.runForceEncryptAndSend());

    expect(sendAsync).not.toHaveBeenCalled();
  });

  it('does not send when the attachment list cannot be read back', async () => {
    await openPane();
    whileEncrypting(() => { outlook.listError = 'offline'; });
    await settle(compose.runForceEncryptAndSend());

    expect(sendAsync).not.toHaveBeenCalled();
  });

  it('still sends inline images the user explicitly chose to leave as they are', async () => {
    await openPane({
      body: '<p>hi <img src="cid:logo.png@1"></p>',
      attachments: [{ id: 'i1', name: 'logo.png', isInline: true }],
    });
    const run = compose.runForceEncryptAndSend();
    await vi.advanceTimersByTimeAsync(2000);
    document.getElementById('btn-cid-continue').click();
    await settle(run);

    expect(sendAsync).toHaveBeenCalledTimes(1);
  });
});

describe('auto-send: message changed while encrypting (#32)', () => {
  it('does not send when a recipient was added', async () => {
    await openPane();
    keyStorage.getAutoEncryptDefault.mockReturnValue(true);
    keyStorage.getAutoSendDefault.mockReturnValue(true);
    // The pane's own load already used up the once-per-session trigger check
    // with the preference off, which does not count as having fired.
    whileEncrypting(() => { outlook.cc = ['late@example.com']; });
    await settle(compose.maybeAutoEncryptForTest());

    expect(pgpCore.encryptMessage).toHaveBeenCalled();
    expect(sendAsync).not.toHaveBeenCalled();
    expect(status()).toMatch(/recipients changed/i);
  });
});

describe('Encrypt & Send: incomplete encryption is never treated as a send retry', () => {
  it('does not send when an attachment could not be encrypted, on the first try or a retry', async () => {
    await openPane({ attachments: [{ id: 'c1', name: 'cloud.docx', isInline: false, format: 'url' }] });

    await settle(compose.runForceEncryptAndSend());
    expect(outlook.body).toContain('BEGIN PGP MESSAGE'); // body WAS already replaced
    expect(sendAsync).not.toHaveBeenCalled();
    expect(status()).toContain('cloud/linked attachment');

    await settle(compose.runForceEncryptAndSend());
    expect(sendAsync).not.toHaveBeenCalled();
    expect(status()).toContain('cloud.docx');
  });

  it('keeps the original attachment when adding the encrypted copy fails', async () => {
    await openPane({ attachments: [{ id: 'a1', name: 'report.pdf', isInline: false }] });
    outlook.addError = 'quota exceeded';
    await settle(compose.runForceEncryptAndSend());

    expect(outlook.attachments.map((a) => a.name)).toEqual(['report.pdf']);
    expect(sendAsync).not.toHaveBeenCalled();
  });

  it('does not send an already-encrypted message to a recipient with no key', async () => {
    await openPane({ body: `<pre>${ARMOR}</pre>` });
    // Key available while waiting, gone by handleEncrypt()'s own re-check.
    keyDiscovery.resolveRecipients
      .mockImplementationOnce(async (emails) => emails.map(found))
      .mockImplementation(async (emails) => emails.map(missing));
    await settle(compose.runForceEncryptAndSend());

    expect(sendAsync).not.toHaveBeenCalled();
  });

  it('does not send an already-encrypted message that a current recipient cannot decrypt', async () => {
    await openPane({ body: `<pre>${ARMOR}</pre>` });
    pgpCore.isMessageEncryptedToAll.mockResolvedValue(false);
    await settle(compose.runForceEncryptAndSend());

    expect(pgpCore.isMessageEncryptedToAll).toHaveBeenCalledWith(
      expect.stringContaining('BEGIN PGP MESSAGE'), [{ for: 'friend@example.com' }],
    );
    expect(sendAsync).not.toHaveBeenCalled();
    expect(status()).toMatch(/recipients/i);
  });

  it('does not send plain text typed above a quoted encrypted message', async () => {
    await openPane({ body: `<p>my secret reply</p><pre>${ARMOR}</pre>` });
    await settle(compose.runForceEncryptAndSend());

    expect(sendAsync).not.toHaveBeenCalled();
  });

  it('retries sending a fully encrypted message', async () => {
    await openPane({
      body: `<pre>${ARMOR}</pre>`,
      attachments: [{ id: 'a1', name: 'report.pdf.pgp', isInline: false }],
    });
    await settle(compose.runForceEncryptAndSend());

    expect(sendAsync).toHaveBeenCalledTimes(1);
  });
});

describe('Bcc recipients', () => {
  const hideFlags = () => [
    pgpCore.encryptMessage.mock.calls[0][3],
    ...pgpCore.encryptAttachment.mock.calls.map((c) => c[4]),
  ];

  it('are encrypted to, with every recipient hidden in body and attachments', async () => {
    await openPane({ bcc: ['secret@example.com'], attachments: [{ id: 'a1', name: 'r.pdf', isInline: false }] });
    await settle(compose.runForceEncryptAndSend());

    expect(pgpCore.encryptMessage.mock.calls[0][1]).toContainEqual({ for: 'secret@example.com' });
    expect(pgpCore.encryptAttachment.mock.calls[0][2]).toContainEqual({ for: 'secret@example.com' });
    expect(hideFlags()).toEqual([{ hideRecipients: true }, { hideRecipients: true }]);
    expect(sendAsync).toHaveBeenCalledTimes(1);
  });

  it('are the only case in which recipients are hidden', async () => {
    await openPane({ attachments: [{ id: 'a1', name: 'r.pdf', isInline: false }] });
    await settle(compose.runForceEncryptAndSend());

    expect(hideFlags()).toEqual([{ hideRecipients: false }, { hideRecipients: false }]);
  });

  it('are enough on their own, with To and Cc empty', async () => {
    await openPane({ to: [], bcc: ['secret@example.com'] });
    expect(await settle(compose.handleEncrypt())).toBe(true);
  });

  it('block encryption when they have no key, and are labeled in the list', async () => {
    keyDiscovery.resolveRecipients.mockImplementation(async (emails) => emails.map(
      (e) => (e === 'secret@example.com' ? missing(e) : found(e)),
    ));
    await openPane({ bcc: ['secret@example.com'] });

    expect(await settle(compose.handleEncrypt())).toBe(false);
    const rows = [...document.querySelectorAll('.pgp-recipient-item__email')].map((n) => n.textContent.trim());
    expect(rows).toEqual(['friend@example.com', 'secret@example.com (Bcc)']);
  });

  it('stay labeled after a repeated key search', async () => {
    keyDiscovery.resolveRecipients.mockImplementation(async (emails) => emails.map(missing));
    await openPane({ to: [], bcc: ['secret@example.com'] });
    document.querySelector('.btn-retry-key').click();
    await vi.advanceTimersByTimeAsync(0);

    expect(document.querySelector('.pgp-recipient-item__email').textContent).toContain('(Bcc)');
  });

  it('stop the send when one is added while encrypting', async () => {
    await openPane();
    whileEncrypting(() => { outlook.bcc = ['late@example.com']; });
    await settle(compose.runForceEncryptAndSend());

    expect(sendAsync).not.toHaveBeenCalled();
    expect(status()).toMatch(/recipients changed/i);
  });

  it('stop the send when someone moves from To to Bcc while encrypting', async () => {
    // Same addresses overall, but the message was encrypted without hiding them.
    await openPane({ to: ['a@example.com', 'b@example.com'] });
    whileEncrypting(() => { outlook.to = ['a@example.com']; outlook.bcc = ['b@example.com']; });
    await settle(compose.runForceEncryptAndSend());

    expect(sendAsync).not.toHaveBeenCalled();
  });

  it('stop a send retry when the existing encrypted message does not hide its recipients', async () => {
    // isMessageEncryptedToAll() can only be true when key IDs are visible.
    await openPane({ bcc: ['secret@example.com'], body: `<pre>${ARMOR}</pre>` });
    await settle(compose.runForceEncryptAndSend());

    expect(sendAsync).not.toHaveBeenCalled();
    expect(status()).toMatch(/Bcc/);
  });
});

describe('manually pasted recipient key (#33)', () => {
  async function pasteKey() {
    document.querySelector('.btn-paste-key').click();
    document.getElementById('recipient-paste-key-0').value = 'PASTED ARMOR';
    document.querySelector('.btn-paste-key-confirm').click();
    await vi.advanceTimersByTimeAsync(0);
  }

  beforeEach(async () => {
    keyDiscovery.resolveRecipients.mockImplementation(async (emails) => emails.map(missing));
    await openPane();
    pgpCore.readPublicKey.mockImplementation(async (armor) => ({ for: armor }));
    await pasteKey();
  });

  it('is used by the ordinary Encrypt button', async () => {
    expect(await settle(compose.handleEncrypt())).toBe(true);
    expect(pgpCore.encryptMessage.mock.calls[0][1]).toContainEqual({ for: 'PASTED ARMOR' });
  });

  it('is used by Encrypt & Send', async () => {
    await settle(compose.runForceEncryptAndSend());
    expect(pgpCore.encryptMessage.mock.calls[0][1]).toContainEqual({ for: 'PASTED ARMOR' });
    expect(sendAsync).toHaveBeenCalledTimes(1);
  });

  it('is not applied to a different recipient', async () => {
    outlook.to = ['other@example.com'];
    expect(await settle(compose.handleEncrypt())).toBe(false);
    expect(pgpCore.encryptMessage).not.toHaveBeenCalled();
  });

  it('is discarded by an explicit recipient refresh', async () => {
    document.getElementById('btn-refresh-recipients').click();
    await vi.advanceTimersByTimeAsync(1000);
    expect(await settle(compose.handleEncrypt())).toBe(false);
  });
});

describe('company key', () => {
  const legal = { email: 'legal@example.com', key: { for: 'legal@example.com', armor: () => 'LEGAL' } };
  let org;
  let available; // whether the company key can currently be looked up

  beforeEach(async () => {
    available = true;
    org = await import('../web/js/pgp/org-config.js');
    let cached = [];
    org.isCompanyKeyEnabled.mockReturnValue(true);
    org.isCompanyKeyRequired.mockReturnValue(true);
    org.getCompanyKeyEmails.mockReturnValue([legal.email]);
    org.fetchCompanyKeys.mockImplementation(async () => { if (available) cached = [legal]; return cached; });
    org.getMissingCompanyKeyEmails.mockImplementation(() => (cached.length ? [] : [legal.email]));
    pgpCore.getKeyInfo.mockResolvedValue({ fingerprintFormatted: 'FP' });
  });

  afterEach(() => {
    org.isCompanyKeyEnabled.mockReset().mockReturnValue(false);
    org.isCompanyKeyRequired.mockReset().mockReturnValue(false);
    org.getCompanyKeyEmails.mockReset().mockReturnValue([]);
    org.fetchCompanyKeys.mockReset().mockResolvedValue([]);
    org.getMissingCompanyKeyEmails.mockReset().mockReturnValue([]);
  });

  const encrypt = async () => {
    document.getElementById('btn-encrypt').click();
    for (let i = 0; i < 50; i++) await vi.advanceTimersByTimeAsync(100);
  };
  const encryptedTo = () => pgpCore.encryptMessage.mock.calls.at(-1)[1].map((k) => k.for);

  it('is included when required', async () => {
    await openPane();
    await encrypt();
    expect(encryptedTo()).toContain(legal.email);
    expect(status()).toMatch(/message encrypted/i);
  });

  it('stops encryption, and changes nothing, when required but not found', async () => {
    available = false;
    await openPane({ attachments: [{ id: 'a1', name: 'report.pdf', isInline: false }] });
    await encrypt();

    expect(pgpCore.encryptMessage).not.toHaveBeenCalled();
    expect(outlook.body).toBe('<p>hello</p>');
    expect(outlook.attachments.map((a) => a.name)).toEqual(['report.pdf']);
    expect(status()).toMatch(/organization requires.*legal@example\.com/i);
  });

  it('is looked up again on the next try', async () => {
    available = false;
    await openPane();
    await encrypt();
    available = true;
    await encrypt();

    expect(encryptedTo()).toContain(legal.email);
    expect(status()).toMatch(/message encrypted/i);
  });

  it('stops when the policy requires a key but names no address', async () => {
    org.getCompanyKeyEmails.mockReturnValue([]);
    org.fetchCompanyKeys.mockResolvedValue([]);
    org.getMissingCompanyKeyEmails.mockReturnValue([]);
    await openPane();
    await encrypt();

    expect(pgpCore.encryptMessage).not.toHaveBeenCalled();
    expect(status()).toMatch(/organization requires/i);
  });

  it('is never sent without: Encrypt & Send stops too', async () => {
    available = false;
    await openPane();
    await settle(compose.runForceEncryptAndSend());
    expect(sendAsync).not.toHaveBeenCalled();
  });

  it('is checked for when sending a message that was already encrypted', async () => {
    await openPane({ body: `<pre>${ARMOR}</pre>` });
    pgpCore.isMessageEncryptedToAll.mockImplementation(async (_armor, keys) => !keys.includes(legal.key));
    await settle(compose.runForceEncryptAndSend());

    expect(sendAsync).not.toHaveBeenCalled();
    expect(status()).toMatch(/company key/i);
  });

  it('only warns when optional and not found', async () => {
    available = false;
    org.isCompanyKeyRequired.mockReturnValue(false);
    await openPane();
    expect(document.getElementById('company-key-list').textContent).toContain(legal.email);
    await encrypt();

    expect(encryptedTo()).not.toContain(legal.email);
    expect(status()).toMatch(/message encrypted.*without the company key.*legal@example\.com/i);
  });

  it('is left out without a warning when optional and switched off', async () => {
    available = false;
    org.isCompanyKeyRequired.mockReturnValue(false);
    await openPane();
    document.getElementById('company-key-toggle').checked = false;
    await encrypt();

    expect(encryptedTo()).not.toContain(legal.email);
    expect(status()).not.toMatch(/company key/i);
  });
});

describe('own key too weak to sign with', () => {
  const toggle = () => document.getElementById('sign-toggle');
  const noteHidden = () => document.getElementById('sign-weak-key-note').classList.contains('pgp-hidden');

  it('turns signing off, says why, and sends unsigned without asking for a passphrase', async () => {
    pgpCore.isSigningKeyTooWeak.mockResolvedValue(true);
    keyStorage.getSignDefault.mockReturnValue(true);
    await openPane();
    expect(toggle().checked).toBe(false);
    expect(toggle().disabled).toBe(true);
    expect(noteHidden()).toBe(false);

    await settle(compose.runForceEncryptAndSend());
    expect(pgpCore.unlockPrivateKey).not.toHaveBeenCalled();
    expect(pgpCore.encryptMessage.mock.calls[0][2]).toBeNull();
    expect(sendAsync).toHaveBeenCalledTimes(1);
  });

  it('turns signing off before auto-encrypt starts', async () => {
    pgpCore.isSigningKeyTooWeak.mockResolvedValue(true);
    keyStorage.getSignDefault.mockReturnValue(true);
    keyStorage.getAutoEncryptDefault.mockReturnValue(true);
    await openPane();
    await vi.advanceTimersByTimeAsync(5000);
    expect(pgpCore.encryptMessage.mock.calls[0][2]).toBeNull();
  });

  it('leaves the user\'s preference alone for any other key', async () => {
    keyStorage.getSignDefault.mockReturnValue(true);
    await openPane();
    expect(toggle().checked).toBe(true);
    expect(toggle().disabled).toBe(false);
    expect(noteHidden()).toBe(true);
  });
});
