'use strict';
/**
 * MessageCompose.js
 * Task pane for encrypting outgoing messages.
 *
 * Flow:
 *  1. On load, all To/CC recipients are resolved to their PGP public keys using
 *     the key-discovery chain: local keyring → WKD → VKS (keys.openpgp.org).
 *  2. For each recipient without a key the user can trigger a fresh search, or
 *     paste an armored key directly.  Keys discovered from WKD/VKS can be saved
 *     to the local keyring with one click.
 *  3. The company key (if org config enables it) is fetched from WKD/VKS and
 *     added to every encryption unconditionally (or optionally, per org policy).
 *  4. The "Sign this message" toggle is initialized from the user's stored
 *     pgp_sign_default preference (default: false / off).  The user can flip
 *     it for any individual message regardless of the stored default.
 *  5. Clicking "Encrypt Message":
 *       a. If signing is enabled, checks the session cache for an already-
 *          unlocked key.  If none, prompts for the passphrase, unlocks, and
 *          caches it for 15 minutes of inactivity.
 *       b. Assembles the full recipient list: all To/CC keys + own public key
 *          (encrypt-to-self so the sender can read sent mail) + company key(s).
 *       c. Gets the message body as HTML (preserving all formatting), encrypts
 *          the HTML string, then replaces the body with the plain-text PGP armor.
 *          When the recipient decrypts, they recover the original HTML exactly.
 *       d. For each non-inline attachment: reads, encrypts to a .pgp file,
 *          removes the original, and adds the encrypted version.
 *  6. After encryption, refreshComposeButtons() detects the PGP-armored body
 *     and hides the Encrypt button in favor of Decrypt (the actual double-encrypt
 *     guard is the detectPgpContent(bodyHtml) === 'encrypted' check inside
 *     handleEncrypt() itself).  The user then sends the message normally.
 *  7. Clicking "Decrypt" (shown whenever the body is currently PGP-armored)
 *     restores the original body and best-effort reverts any .pgp attachments
 *     back to their originals.
 *
 * Requires: Mailbox 1.5 minimum (ribbon buttons, body encrypt/decrypt).
 * Attachment encryption requires Mailbox 1.8 and is gated at runtime via _has18.
 */

import {
  unlockPrivateKey, readPublicKey, getKeyInfo,
  encryptMessage, encryptAttachment,
  decryptMessage, decryptAttachment,
  hasWeakEncryptionKey, isSigningKeyTooWeak,
  base64ToUint8Array, uint8ArrayToBase64, stripPgpExtension,
  detectPgpContent, isMessageEncryptedToAll,
} from './js/pgp/pgp-core.js';
import { hasKeyPair, getPrivateKey, getPublicKey, getSignDefault, getAutoEncryptDefault, getAutoSendDefault, hasAcknowledgedWarning, saveAcknowledgedWarning } from './js/pgp/key-storage.js';
import {
  cacheSessionKey, getSessionKey, clearSessionKey,
  getSessionEmail, getSessionShortId, onSessionCleared,
} from './js/pgp/session-cache.js';
import { resolveRecipients, KeyStatus } from './js/pgp/key-discovery.js';
import {
  loadOrgConfig, isCompanyKeyEnabled, isCompanyKeyRequired,
  getCompanyKeyEmails, fetchCompanyKeys, getMissingCompanyKeyEmails,
} from './js/pgp/org-config.js';
import {
  armReplyHandoffListener, stripPgpArmorBlock, pickSpliceMarker,
} from './js/pgp/reply-handoff-runtime-core.js';

export { stripPgpArmorBlock, pickSpliceMarker, refreshComposeButtons, handleEncrypt, handleDecrypt, promptPassphrase as promptPassphraseForTest, maybeAutoEncrypt as maybeAutoEncryptForTest, runForceEncryptAndSend };

// ── Session status ────────────────────────────────────────────────────────────

/**
 * Refresh the session status bar that shows whether an unlocked private key is
 * currently cached.  Called on load, after caching a new key, and whenever the
 * cache is cleared (via the onSessionCleared callback registered in onReady).
 */
function updateSessionStatus() {
  const bar   = el('session-status');
  const label = el('session-status-text');

  const email   = getSessionEmail();
  const shortId = getSessionShortId();

  if (email) {
    label.textContent = `Key unlocked: ${email}${shortId ? ' ·  …' + shortId : ''}`;
    bar.classList.remove('pgp-hidden');
  } else {
    bar.classList.add('pgp-hidden');
  }
}

// ── State ─────────────────────────────────────────────────────────────────────

/** @type {Array<{email:string, key:openpgp.Key|null, status:string, source:string|null, armoredKey:string|null, isBcc:boolean}>} */
let _recipientResults = [];

/** @type {Array<{id:string, name:string, contentType:string, size:number}>} */
let _attachments = [];

/** @type {Array<{id:string, name:string, contentType:string, size:number}>} */
let _inlineAttachments = [];

/**
 * True when the add-in is running in Outlook on the web (OWA).
 * Set once in Office.onReady — the platform never changes during a session.
 * Used to show/hide the inline-attachment Convert option (not available on
 * desktop because the Office API does not expose clipboard-pasted images).
 * @type {boolean}
 */
let _isWebOutlook = false;

/**
 * True when the host meets Mailbox 1.8 (Outlook 2021+ / Microsoft 365 / OWA).
 * Required for getAttachmentContentAsync and addFileAttachmentFromBase64Async.
 * Set once in Office.onReady via Office.context.requirements.isSetSupported().
 * @type {boolean}
 */
let _has18 = false;

/**
 * True when the host meets Mailbox 1.10. Required for getComposeTypeAsync,
 * used to confirm this compose window is actually a reply before setting up
 * the reply-handoff BroadcastChannel listener (see setupReplyHandoffListener).
 * Set once in Office.onReady via Office.context.requirements.isSetSupported().
 * @type {boolean}
 */
let _has110 = false;

/**
 * True when the host meets Mailbox 1.14. Required for item.inReplyTo, used
 * as a fallback scoping ID for the reply-handoff BroadcastChannel listener
 * when item.conversationId is unavailable (see setupReplyHandoffListener).
 * Set once in Office.onReady via Office.context.requirements.isSetSupported().
 * @type {boolean}
 */
let _has114 = false;

/**
 * Guards the auto-encrypt cascade so it can only ever fire once per pane
 * session — set true the instant maybeAutoEncrypt() is invoked, before any
 * async work, so a second call (there is none today, but this makes the
 * invariant explicit and test-verifiable) can never re-run it.
 * @type {boolean}
 */
let _autoEncryptFired = false;

/**
 * True while handleEncrypt() is actively running, from ANY trigger (a
 * manual click on btn-encrypt, or the auto-encrypt cascade). Prevents two
 * concurrent handleEncrypt() calls -- e.g. the user manually clicking
 * Encrypt during the window between handleAutoEncrypt()'s own pre-check and
 * its call into handleEncrypt() -- which would otherwise let two invocations
 * race over the same module-level recipient/attachment state at once.
 * @type {boolean}
 */
let _encryptInFlight = false;

/**
 * True for the duration of runForceEncryptAndSend()'s wait-for-recipients
 * phase and its own handleEncrypt() call. Forces btn-encrypt to stay
 * disabled even when updateEncryptButton() would otherwise enable it
 * (updateEncryptButton() is called repeatedly by loadRecipients(), which
 * waitForAllRecipientKeys() polls internally) -- prevents a manual Encrypt
 * click from racing ahead of the forced flow's own handleEncrypt() call,
 * which would otherwise hit the already-encrypted bailout and cause
 * Encrypt & Send to silently stop without ever sending.
 * @type {boolean}
 */
let _forceEncryptSendActive = false;

// ── Helpers ───────────────────────────────────────────────────────────────────

function el(id) { return document.getElementById(id); }

function escHtml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function showStatus(message, type = 'info') {
  const bar = el('status-bar');
  bar.className = `pgp-alert pgp-alert--${type}`;
  bar.textContent = message;
  bar.classList.remove('pgp-hidden');
}

function clearStatus() {
  el('status-bar').classList.add('pgp-hidden');
}

function statusBadge(status, source) {
  switch (status) {
    case KeyStatus.FOUND_LOCAL:
      return `<span class="pgp-badge pgp-badge--success">✓ Key found <span style="font-weight:400">(local keyring)</span></span>`;
    case KeyStatus.FOUND_WKD:
      return `<span class="pgp-badge pgp-badge--success">✓ Key found <span style="font-weight:400">(WKD)</span></span>`;
    case KeyStatus.FOUND_VKS:
      return `<span class="pgp-badge pgp-badge--success">✓ Key found <span style="font-weight:400">(${escHtml(source)})</span></span>`;
    case KeyStatus.NOT_FOUND:
      return `<span class="pgp-badge pgp-badge--error">✗ No key found</span>`;
    default:
      return `<span class="pgp-badge pgp-badge--warning">? Unknown</span>`;
  }
}

// ── Recipient resolution ──────────────────────────────────────────────────────

async function loadRecipients() {
  el('recipients-loading').classList.remove('pgp-hidden');
  el('recipient-list').classList.add('pgp-hidden');
  el('recipients-empty').classList.add('pgp-hidden');

  const item = Office.context.mailbox.item;

  // Gather all recipient fields
  const [toRaw, ccRaw, bccRaw] = await Promise.all([
    getRecipientsAsync(item.to),
    getRecipientsAsync(item.cc),
    getRecipientsAsync(item.bcc),
  ]);

  const visible = [...(toRaw || []), ...(ccRaw || [])];
  const all = [...visible, ...(bccRaw || [])];

  if (all.length === 0) {
    // Reset rather than leaving whatever was resolved last time -- a caller
    // that only checks "does everything currently in _recipientResults have
    // a key" must never see a stale, no-longer-current recipient list as
    // valid just because this branch didn't touch it.
    _recipientResults = [];
    el('recipients-loading').classList.add('pgp-hidden');
    el('recipients-empty').classList.remove('pgp-hidden');
    updateEncryptButton();
    return;
  }

  const emails = all.map(r => r.emailAddress);
  const fresh = await resolveRecipients(emails);
  // A pasted key exists only in _recipientResults, so key discovery can never
  // find it again. Carry it over here, in the one place that replaces the
  // list, so no caller can drop it. Limited to pasted keys: a discovered key
  // that has since disappeared should not be kept. Read after the await, so a
  // key pasted while the lookup was running also survives.
  _recipientResults = mergePreservingManuallyResolvedKeys(
    fresh, _recipientResults.filter(r => r.source === 'Pasted'),
  ).map((r, i) => ({ ...r, isBcc: i >= visible.length }));

  renderRecipientList();
  updateEncryptButton();
}

// Outlook's getAsync() only returns recipients it has *finished* resolving —
// a recipient that's still being "checked" (e.g. right after "Reply
// encrypted" pre-populates To/Cc, or moments after the user finishes typing)
// is simply omitted, not returned in some half-resolved state. There's no
// public API to force that resolution to happen; polling until two
// consecutive reads agree is the documented workaround.
function getRecipientsAsync(recipients, maxAttempts = 5, delayMs = 300) {
  return new Promise((resolve) => {
    let previous = null;
    let attempt = 0;

    const poll = () => {
      recipients.getAsync((result) => {
        const value = result.status === Office.AsyncResultStatus.Succeeded ? result.value : [];
        attempt++;
        if ((previous !== null && value.length === previous.length) || attempt >= maxAttempts) {
          resolve(value);
        } else {
          previous = value;
          setTimeout(poll, delayMs);
        }
      });
    };

    poll();
  });
}

function renderRecipientList() {
  const list = el('recipient-list');
  list.innerHTML = '';
  el('recipients-loading').classList.add('pgp-hidden');
  list.classList.remove('pgp-hidden');

  _recipientResults.forEach((r, idx) => {
    const li = document.createElement('li');
    li.className = 'pgp-recipient-item';
    li.dataset.idx = idx;

    const hasKey = !!r.key;
    let actionsHtml = '';
    if (!hasKey) {
      actionsHtml = `
        <button class="pgp-btn pgp-btn--secondary pgp-btn--sm btn-retry-key" data-idx="${idx}">Search</button>
        <button class="pgp-btn pgp-btn--secondary pgp-btn--sm btn-paste-key" data-idx="${idx}">Paste Key</button>`;
    }

    li.innerHTML = `
      <div class="pgp-recipient-item__header">
        <span class="pgp-recipient-item__email">${escHtml(r.email)}${r.isBcc ? ' (Bcc)' : ''}</span>
        <div class="pgp-recipient-item__actions">
          ${actionsHtml}
        </div>
      </div>
      <div>${statusBadge(r.status, r.source)}</div>
      <div id="recipient-paste-form-${idx}" class="pgp-hidden" style="margin-top:8px;">
        <textarea id="recipient-paste-key-${idx}" rows="4" style="width:100%;box-sizing:border-box;font-family:monospace;font-size:11px;padding:4px;border:1px solid #8a8886;border-radius:2px;" placeholder="-----BEGIN PGP PUBLIC KEY BLOCK-----"></textarea>
        <div class="pgp-row pgp-mt-sm">
          <button class="pgp-btn pgp-btn--primary pgp-btn--sm btn-paste-key-confirm" data-idx="${idx}">Use This Key</button>
          <button class="pgp-btn pgp-btn--secondary pgp-btn--sm btn-paste-key-cancel" data-idx="${idx}">Cancel</button>
        </div>
      </div>`;

    list.appendChild(li);
  });
}

// ── Company key panel ─────────────────────────────────────────────────────────

async function loadCompanyKeys() {
  if (!isCompanyKeyEnabled()) {
    el('company-key-disabled').classList.remove('pgp-hidden');
    el('company-key-panel').classList.add('pgp-hidden');
    return;
  }

  // When the company key is required by IT policy the user has no choices to
  // make here, so hide the entire section rather than showing a locked toggle.
  if (isCompanyKeyRequired()) {
    el('section-company-key').classList.add('pgp-hidden');
    await fetchCompanyKeys(); // so it is ready when the user clicks Encrypt
    return;
  }

  el('company-key-disabled').classList.add('pgp-hidden');
  el('company-key-panel').classList.remove('pgp-hidden');

  const companyKeys = await fetchCompanyKeys();

  const list = el('company-key-list');
  list.innerHTML = '';

  for (const email of getMissingCompanyKeyEmails()) {
    const li = document.createElement('li');
    li.className = 'pgp-empty';
    li.textContent = `⚠ No key found for ${email}. Messages will be encrypted without it.`;
    list.appendChild(li);
  }

  for (const ck of companyKeys) {
    const info = await getKeyInfo(ck.key.armor());
    const li = document.createElement('li');
    li.className = 'pgp-key-item';
    li.innerHTML = `
      <div class="pgp-key-item__email">${escHtml(ck.email)}</div>
      <span class="pgp-fingerprint">${escHtml(info.fingerprintFormatted)}</span>`;
    list.appendChild(li);
  }
}

/**
 * Looks up the company key(s) for the message about to be encrypted, including
 * any not found earlier. Throws if the organization requires the key and it
 * can't be included: "required" must never quietly mean "if available".
 *
 * @returns {Promise<{keys: openpgp.Key[], missing: string[]}>} missing: the
 *   addresses of optional keys that will be left out
 */
async function getCompanyKeysForMessage() {
  const required = isCompanyKeyEnabled() && isCompanyKeyRequired();
  if (!required && !(isCompanyKeyEnabled() && el('company-key-toggle').checked)) {
    return { keys: [], missing: [] };
  }

  showStatus('Checking company key…', 'info');
  const keys = (await fetchCompanyKeys()).map(ck => ck.key);
  const missing = getMissingCompanyKeyEmails();
  if (!required) return { keys, missing };

  if (getCompanyKeyEmails().length === 0) {
    throw new Error('Your organization requires a company key on every message, but its settings name no ' +
      'address for it. Nothing was encrypted. Contact your IT administrator.');
  }
  if (missing.length > 0) {
    throw new Error(`Your organization requires its company key on every message, but no key was found for ` +
      `${missing.join(', ')}. Nothing was encrypted. Check your connection and try again, or contact your ` +
      'IT administrator.');
  }
  return { keys, missing };
}

// ── Attachments ───────────────────────────────────────────────────────────────

function loadAttachments() {
  const item    = Office.context.mailbox.item;
  const list    = el('attachment-list');
  const empty   = el('attachments-empty');
  const loading = el('attachments-loading');
  const note    = el('attach-capability-note');

  // On Mailbox < 1.8 clients, swap the description to explain the limitation.
  if (!_has18 && note) {
    note.textContent =
      '⚠ Your version of Outlook does not support attachment encryption. ' +
      'Attachments must be removed before this message can be encrypted. ' +
      'Upgrade to Outlook 2021 or Microsoft 365 for full attachment support.';
    note.style.color = '#797775';
  }

  loading.classList.remove('pgp-hidden');
  empty.classList.add('pgp-hidden');

  // item.attachments is only updated for attachments added programmatically
  // in the current task-pane session.  getAttachmentsAsync() returns the full
  // list including any files the user attached before opening the pane.
  return new Promise((resolve) => {
    item.getAttachmentsAsync({}, (result) => {
      loading.classList.add('pgp-hidden');

      const raw = result.status === Office.AsyncResultStatus.Succeeded
        ? result.value
        : (item.attachments || []);   // graceful fallback for older hosts

      _attachments = raw.filter(a => !a.isInline);
      _inlineAttachments = raw.filter(a => a.isInline);

      if (_attachments.length === 0) {
        empty.classList.remove('pgp-hidden');
        resolve();
        return;
      }

      empty.classList.add('pgp-hidden');

      // Remove only the dynamically-added attachment items, leaving the
      // static #attachments-empty <li> in the DOM so subsequent calls
      // to loadAttachments() can find it via el('attachments-empty').
      Array.from(list.children).forEach(c => {
        if (c.id !== 'attachments-empty') c.remove();
      });

      _attachments.forEach(att => {
        const li = document.createElement('li');
        li.className = 'pgp-attachment-item';
        li.innerHTML = `
          <span class="pgp-attachment-item__name" title="${escHtml(att.name)}">${escHtml(att.name)}</span>
          <span class="pgp-badge pgp-badge--info pgp-badge--sm">→ ${escHtml(att.name)}.pgp</span>`;
        list.appendChild(li);
      });

      resolve();
    });
  });
}

// ── Encrypt button state ──────────────────────────────────────────────────────

function updateEncryptButton() {
  const allHaveKeys = _recipientResults.length > 0 &&
    _recipientResults.every(r => !!r.key);
  const ready = allHaveKeys && hasKeyPair();
  const disabled = !ready || _forceEncryptSendActive;
  const wasDisabled = el('btn-encrypt').disabled;
  el('btn-encrypt').disabled = disabled;
  if (!disabled && wasDisabled) el('btn-encrypt').focus(); // only on disabled→enabled transition
}

/**
 * Show Decrypt / hide Encrypt when the body is currently PGP-armored, and
 * vice versa. Called on load and after every Encrypt/Decrypt action so the
 * two buttons never both suggest an available action at once.
 */
async function refreshComposeButtons() {
  const bodyText = await getBodyAsync(Office.CoercionType.Text);
  const isEncrypted = detectPgpContent(bodyText) === 'encrypted';
  if (isEncrypted) {
    el('btn-decrypt').classList.remove('pgp-hidden');
    el('btn-encrypt').classList.add('pgp-hidden');
  } else {
    el('btn-encrypt').classList.remove('pgp-hidden');
    el('btn-decrypt').classList.add('pgp-hidden');
  }
}

// ── Passphrase modal ──────────────────────────────────────────────────────────

function promptPassphrase(message = 'Your private key passphrase is required to sign and encrypt this message.') {
  return new Promise((resolve, reject) => {
    const modal = el('passphrase-modal');
    const input = el('passphrase-input');
    const errEl = el('passphrase-error');
    el('passphrase-modal-msg').textContent = message;

    input.value = '';
    errEl.classList.add('pgp-hidden');
    modal.style.display = 'flex';
    modal.classList.remove('pgp-hidden');
    input.focus();

    function cleanup() {
      modal.style.display = '';
      modal.classList.add('pgp-hidden');
      input.removeEventListener('keydown', onKeydown);
      el('btn-passphrase-ok').removeEventListener('click', onOk);
      el('btn-passphrase-cancel').removeEventListener('click', onCancel);
    }

    function onOk() {
      const val = input.value;
      if (!val) {
        errEl.textContent = 'Passphrase is required.';
        errEl.classList.remove('pgp-hidden');
        return;
      }
      cleanup();
      resolve(val);
    }

    function onCancel() {
      cleanup();
      reject(new Error('Cancelled by user.'));
    }

    function onKeydown(e) {
      if (e.key === 'Enter') onOk();
      if (e.key === 'Escape') onCancel();
    }

    el('btn-passphrase-ok').addEventListener('click', onOk);
    el('btn-passphrase-cancel').addEventListener('click', onCancel);
    input.addEventListener('keydown', onKeydown);
  });
}

// ── Core encrypt flow ─────────────────────────────────────────────────────────

/**
 * What a runEncrypt() call did. Only ALREADY_ENCRYPTED may be treated as a
 * request to retry a send: FAILED can leave an armored body next to
 * attachments that are still unencrypted.
 */
const EncryptOutcome = Object.freeze({
  ENCRYPTED: 'encrypted',
  ALREADY_ENCRYPTED: 'already-encrypted',
  FAILED: 'failed',
  SKIPPED: 'skipped',
});

/**
 * @returns {Promise<boolean>} true only if THIS invocation actually
 *   encrypted the message successfully -- never inferred by a caller from
 *   ambient UI state (e.g. the status bar's CSS class), which could reflect
 *   a completely different invocation (see the in-flight guard below).
 */
async function handleEncrypt() {
  return (await runEncrypt()).outcome === EncryptOutcome.ENCRYPTED;
}

/**
 * @typedef {object} EncryptedState  What the message looked like as encrypted.
 * @property {string[]} visibleEmails  To/Cc recipients it was encrypted to.
 * @property {string[]} bccEmails    Bcc recipients it was encrypted to.
 * @property {number} pgpCount       Encrypted attachments it should now have.
 * @property {string[]} plainNames   Inline attachments the user chose to leave as they are.
 */

/**
 * The encrypt flow itself. Callers that go on to send need more than
 * handleEncrypt()'s boolean: why it stopped, and what exactly was encrypted.
 * @returns {Promise<{outcome: string, state?: EncryptedState}>}
 */
async function runEncrypt() {
  // Guard against two concurrent runs -- e.g. a manual click landing during
  // the gap between handleAutoEncrypt()'s own pre-check and its call into
  // this function, or a rapid double-click before btn-encrypt disables.
  // Neither trigger's status/UI updates run if this one no-ops -- and,
  // critically, this invocation reports it did NOT succeed, since it did
  // nothing; a caller must never infer success from some *other*
  // invocation's status-bar write that happens to still be visible.
  if (_encryptInFlight) return { outcome: EncryptOutcome.SKIPPED };
  _encryptInFlight = true;

  clearStatus();
  const btn = el('btn-encrypt');
  const spinner = el('encrypt-spinner');
  btn.disabled = true;
  spinner.classList.remove('pgp-hidden');

  try {
    // 0a. Re-check recipient resolution before doing anything else. If the
    //     compose window was just opened (e.g. via "Reply encrypted") or the
    //     user finished typing a recipient moments ago, Outlook may still be
    //     resolving the To/Cc fields — loadRecipients() re-polls and
    //     re-resolves keys so we don't encrypt against a stale/incomplete
    //     recipient list.
    showStatus('Checking recipients…', 'info');
    await loadRecipients();
    // An empty array vacuously passes .every(...) — explicitly require at
    // least one recipient too, so a message whose To/Cc emptied out between
    // the Encrypt click and this recheck (or during handleAutoEncrypt()'s
    // own pre-check window) can't silently proceed to encrypt against no
    // one but the sender/company key. updateEncryptButton() already treats
    // "no recipients" as not-ready for the same reason; this mirrors that.
    if (_recipientResults.length === 0 || !_recipientResults.every(r => !!r.key)) {
      throw new Error('Not all recipients have a resolved key yet — review the recipient list and try again.');
    }

    const companyKeys = await getCompanyKeysForMessage();

    // 0b. Refresh the attachment list in case attachments were added after the
    //    pane was first opened.  Must be awaited so _attachments is current
    //    before the encryption loop runs.
    await loadAttachments();

    // 1. Unlock the private key — only needed when signing is enabled.
    //    Encrypting to our own public key (step 2) does NOT require the
    //    private key; the public key alone is sufficient for encryption.
    const shouldSign = el('sign-toggle').checked;
    let signingKey = null;

    if (shouldSign) {
      // Check the session cache before prompting — the user may have already
      // entered their passphrase during this task pane session.
      signingKey = getSessionKey();

      if (!signingKey) {
        const passphrase = await promptPassphrase();
        signingKey = await unlockPrivateKey(getPrivateKey(), passphrase);

        // Cache the unlocked key for the remainder of the session (15-minute
        // inactivity timeout; cleared automatically when the pane is closed).
        const userEmail = Office.context.mailbox.userProfile?.emailAddress || '';
        const keyInfo   = await getKeyInfo(getPublicKey());
        cacheSessionKey(signingKey, userEmail, keyInfo.shortId);
        updateSessionStatus();
      }
    }

    // 2. Collect all encryption keys
    //    — own public key (encrypt to self so you can read sent mail)
    //    — all recipient keys
    //    — company keys if enabled
    const ownPublicKey = await readPublicKey(getPublicKey());
    const recipientKeys = _recipientResults.map(r => r.key).filter(Boolean);
    const visibleEmails = _recipientResults.filter(r => !r.isBcc).map(r => r.email);
    const bccEmails = _recipientResults.filter(r => r.isBcc).map(r => r.email);
    // An encrypted message lists the key ID of everyone it is encrypted to,
    // which would tell To/Cc recipients who was on Bcc.
    const encryptOptions = { hideRecipients: bccEmails.length > 0 };

    const allEncryptionKeys = [ownPublicKey, ...recipientKeys, ...companyKeys.keys];

    // 2b. Warn (but do not block) if any recipient uses a legacy key algorithm
    //     such as ElGamal. Encryption will still succeed via an automatic retry
    //     with a permissive config inside encryptMessage / encryptAttachment.
    if (await hasWeakEncryptionKey(recipientKeys)) {
      showStatus(
        '⚠ One or more recipients use a legacy key algorithm (e.g. ElGamal/DSA). ' +
        'Encryption will proceed, but their key offers reduced security compared to modern ECC or RSA-2048+ keys.',
        'warning'
      );
      // Brief pause so the user can read the warning before it is replaced by
      // the progress message below.
      await new Promise(r => setTimeout(r, 2000));
    }

    // 3. Get the message body as HTML so that all formatting, inline images, and
    //    rich-text markup are preserved exactly.  We encrypt the raw HTML string
    //    as the PGP payload.  The recipient's decrypt pane will detect that the
    //    decrypted content is HTML and render it in a sandboxed <iframe>.
    showStatus('Encrypting message body…', 'info');
    let bodyHtml = await getBodyAsync(Office.CoercionType.Html);

    // Refuse to double-encrypt.  When the body is HTML the PGP armor block will
    // appear as literal text inside the <body> element if already encrypted.
    if (detectPgpContent(bodyHtml) === 'encrypted') {
      showStatus('Message appears to already be PGP-encrypted.', 'warning');
      btn.disabled = false;
      spinner.classList.add('pgp-hidden');
      return { outcome: EncryptOutcome.ALREADY_ENCRYPTED };
    }

    // Warn if the message body contains inline images (e.g. embedded images).
    // These are incompatible with PGP encryption — the cid: URIs cannot be
    // resolved after the body is replaced with armor text.
    // reconcileInlineAttachments() supplements the API's isInline flag with a
    // direct body-HTML scan, because some Outlook environments (e.g. OWA) set
    // isInline=false for user-pasted images, or omit them from the API list.
    reconcileInlineAttachments(bodyHtml);
    if (_inlineAttachments.length > 0) {
      const choice = await confirmInlineAttachments();
      if (!choice) throw new Error('Cancelled by user.');
      if (choice === 'convert') {
        showStatus('Converting inline attachments to regular attachments…', 'info');
        const { cleaned, converted } = await convertInlineAttachments(bodyHtml);
        bodyHtml = cleaned;
        if (converted === 0) {
          // Outlook does not expose clipboard-pasted images through the
          // attachment API, so we can strip the cid: reference but cannot
          // read and re-attach the data.  The body has been cleaned; warn the
          // user so they can re-attach the image manually.
          showStatus(
            '⚠ The inline image(s) could not be accessed via the Outlook API ' +
            'and have been removed from the message body. To include the ' +
            'image(s), save each to disk and re-attach as a regular file.',
            'warning'
          );
          await new Promise(r => setTimeout(r, 4000));
        }
      }
    }

    // Anything still inline here was explicitly accepted ("Continue") above.
    const plainNames = _inlineAttachments.map(a => a.name);
    let pgpCount = 0;

    const encryptedBody = await encryptMessage(bodyHtml, allEncryptionKeys, signingKey, encryptOptions);

    // The outer body is plain-text PGP armor — recipients without the add-in
    // will see the raw armor; those with it will decrypt and render the HTML.
    await setBodyAsync(encryptedBody);

    // 4. Encrypt attachments
    if (_attachments.length > 0) {
      if (!_has18) {
        // Mailbox < 1.8: attachment APIs unavailable. Require explicit user
        // consent before removing attachments — never silently destroy data.
        const confirmed = await confirmAttachmentRemoval(_attachments.length);
        if (!confirmed) throw new Error('Cancelled by user.');
        await removeAllAttachments();
      } else {
        showStatus('Encrypting attachments…', 'info');
        pgpCount = await encryptAttachments(allEncryptionKeys, signingKey, encryptOptions);
      }
    }

    if (companyKeys.missing.length > 0) {
      showStatus(`✓ Message encrypted, but without the company key (none found for ${companyKeys.missing.join(', ')}).`, 'warning');
    } else {
      showStatus('✓ Message encrypted. Click Send when ready.', 'success');
    }
    return { outcome: EncryptOutcome.ENCRYPTED, state: { visibleEmails, bccEmails, pgpCount, plainNames } };

  } catch (e) {
    if (e.message === 'Cancelled by user.') {
      showStatus('Encryption cancelled.', 'info');
    } else {
      showStatus(`Encryption failed: ${e.message}`, 'error');
      console.error(e);
    }
    return { outcome: EncryptOutcome.FAILED };
  } finally {
    spinner.classList.add('pgp-hidden');
    try {
      await refreshComposeButtons();
    } catch (e) {
      console.error('refreshComposeButtons failed', e);
    }
    btn.disabled = false;
    _encryptInFlight = false;
  }
}

// ── Auto-encrypt / auto-send ───────────────────────────────────────────────────

/**
 * Merges a fresh loadRecipients() result with the recipient list as it stood
 * immediately before that poll, preserving any recipient's key that existed
 * before the poll if the fresh pass has none for that same email. Exported
 * for testing only.
 *
 * Why this is needed: resolveRecipients() (the local→WKD→VKS chain) has no
 * way to know about a key the user just pasted via the recipient list's own
 * "paste key" action (wireRecipientListEvents' btn-paste-key-confirm
 * handler) — that key lives only in the in-memory _recipientResults array
 * until the user explicitly saves it to the keyring. Without this merge, the
 * auto-encrypt wait loop's own periodic loadRecipients() calls would
 * silently discard a pasted key the moment the next poll ran, forcing the
 * user to re-paste it (or the loop to give up entirely, believing no
 * progress was made).
 *
 * @param {Array<{email:string, key:openpgp.Key|null}>} freshResults
 * @param {Array<{email:string, key:openpgp.Key|null}>} priorResults
 * @returns {Array<{email:string, key:openpgp.Key|null}>}
 */
export function mergePreservingManuallyResolvedKeys(freshResults, priorResults) {
  return freshResults.map(fresh => {
    if (fresh.key) return fresh;
    const priorMatch = priorResults.find(p => p.email === fresh.email);
    return priorMatch?.key ? priorMatch : fresh;
  });
}

/**
 * Waits/retries every 2 seconds, using loadRecipients() +
 * mergePreservingManuallyResolvedKeys(), until every currently-listed
 * recipient has a resolved key, or a pass makes no more progress than the
 * previous one (see the original maybeAutoEncrypt() reasoning this was
 * extracted from: no arbitrary invented timeout is needed, because
 * loadRecipients() already fully awaits both Outlook's own recipient-
 * resolution poll and the complete key-discovery chain before returning).
 * Calls loadRecipients() itself as its first step. Shared by
 * maybeAutoEncrypt() and the forced Encrypt & Send flow
 * (runForceEncryptAndSend()) so both reuse the exact same wait logic.
 *
 * @returns {Promise<boolean>} true once every currently-listed recipient has
 *   a key. False if there are no recipients at all, or if a pass made no
 *   progress over the previous one (gave up) — callers distinguish those two
 *   cases themselves via _recipientResults.length, since they warrant
 *   different status messages.
 */
async function waitForAllRecipientKeys() {
  await loadRecipients();
  if (_recipientResults.length === 0) return false;

  let previousSnapshot = null;
  while (true) {
    if (_recipientResults.length > 0 && _recipientResults.every(r => !!r.key)) return true;

    const snapshot = _recipientResults.map(r => `${r.email}:${!!r.key}`).join(',');
    if (snapshot === previousSnapshot) return false;
    previousSnapshot = snapshot;

    showStatus('Waiting for all recipients to resolve — encryption will run once ready…', 'info');
    await new Promise(r => setTimeout(r, 2000));

    // loadRecipients() unconditionally overwrites _recipientResults with a
    // fresh discovery pass -- preserve any recipient that already had a key
    // before this poll (e.g. one the user just pasted via the recipient
    // list's own "paste key" action, held only in this in-memory array
    // until explicitly saved to the keyring -- see wireRecipientListEvents'
    // btn-paste-key-confirm handler) if the fresh pass came back empty for
    // that same recipient. resolveRecipients() has no way to know about a
    // key the user pasted but hasn't saved yet.
    const beforePoll = _recipientResults;
    await loadRecipients();
    _recipientResults = mergePreservingManuallyResolvedKeys(_recipientResults, beforePoll);
  }
}

/**
 * Fires once, right after the compose pane loads, if the user's
 * auto-encrypt preference is on. See waitForAllRecipientKeys() for the full
 * wait/retry/give-up behavior this delegates to.
 */
async function maybeAutoEncrypt() {
  if (_autoEncryptFired || !getAutoEncryptDefault() || !hasKeyPair()) return;
  _autoEncryptFired = true;

  const ready = await waitForAllRecipientKeys();
  if (!ready) {
    // Only show the "didn't complete" notice when there WERE recipients to
    // wait on -- an empty To/Cc list is "nothing to encrypt to; leave as
    // manual", not a failure worth a warning (matches the pre-extraction
    // behavior exactly).
    if (_recipientResults.length > 0) {
      showStatus("Auto-encrypt didn't complete — not all recipients have a resolved key.", 'warning');
    }
    return;
  }

  await handleAutoEncrypt();
}

/**
 * Pre-checks the two interactive decision points inside handleEncrypt() —
 * inline attachments and the attachment-removal confirmation on Mailbox <1.8
 * hosts — and aborts (leaving the message for manual encryption, where the
 * user will see and can act on the same modal themselves) if either would be
 * needed. Signing is the one exception: if a passphrase prompt is needed,
 * handleEncrypt() shows it automatically, same as it would for a manual
 * click. handleEncrypt() itself is not modified; it redundantly re-runs
 * loadAttachments()/reconcileInlineAttachments() as part of its own existing
 * steps, which is a deliberate, accepted small inefficiency (both are
 * idempotent) in exchange for making zero changes to that already-tested
 * function.
 */
async function handleAutoEncrypt() {
  await loadAttachments();
  const bodyHtml = await getBodyAsync(Office.CoercionType.Html);
  reconcileInlineAttachments(bodyHtml);
  if (_inlineAttachments.length > 0) {
    showStatus('Auto-encrypt skipped — message contains inline images that need your attention.', 'warning');
    return;
  }
  if (_attachments.length > 0 && !_has18) {
    showStatus("Auto-encrypt skipped — this Outlook version can't encrypt attachments; review before sending.", 'warning');
    return;
  }

  // Gate on runEncrypt()'s own outcome, not on ambient status-bar
  // state (e.g. classList.contains('pgp-alert--success')) -- if this call
  // is skipped by the in-flight guard because a manual click already owns
  // handleEncrypt() at this moment, the status bar could still be showing a
  // stale success from a completely unrelated invocation. Any other
  // outcome here means THIS invocation performed no encryption, regardless
  // of what the status bar currently displays.
  const { outcome, state } = await runEncrypt();

  if (outcome === EncryptOutcome.ENCRYPTED) {
    await maybeAutoSend(state);
  }
}

// ── Pre-send checks ───────────────────────────────────────────────────────────
//
// Outlook leaves To/Cc/Bcc, attachments and the body editable while this pane is
// encrypting, and Office.js has no way to lock them. So everything is read back
// immediately before an automatic send. Each check returns a description of the
// problem, or null when it is safe to send; anything unreadable is a problem.

/**
 * The body must be one armor block and nothing else. detectPgpContent() also
 * matches a plaintext reply above a quoted encrypted message, which must never
 * be sent as though it were encrypted.
 */
function isEntirelyArmored(bodyText) {
  const text = bodyText.trim();
  return /^-----BEGIN PGP MESSAGE-----[\s\S]*-----END PGP MESSAGE-----$/.test(text) &&
    text.lastIndexOf('-----BEGIN PGP MESSAGE-----') === 0;
}

/** Reads the live attachment list; unlike loadAttachments(), rejects on failure. */
function readAttachmentsAsync() {
  return new Promise((resolve, reject) => {
    Office.context.mailbox.item.getAttachmentsAsync({}, (result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) resolve(result.value);
      else reject(new Error(result.error.message));
    });
  });
}

/** Names of attachments that are not encrypted, less one per allowed name. */
function findPlainAttachments(attachments, allowedNames = []) {
  const allowed = [...allowedNames];
  return attachments.map(a => a.name).filter((name) => {
    if (/\.pgp$/i.test(name)) return false;
    const idx = allowed.indexOf(name);
    if (idx === -1) return true;
    allowed.splice(idx, 1);
    return false;
  });
}

/** For a message this pane just encrypted. @param {EncryptedState} state */
async function findChangeSinceEncryption(state) {
  const item = Office.context.mailbox.item;
  const [to, cc, bcc, attachments, bodyText] = await Promise.all([
    getRecipientsAsync(item.to),
    getRecipientsAsync(item.cc),
    getRecipientsAsync(item.bcc),
    readAttachmentsAsync(),
    getBodyAsync(Office.CoercionType.Text),
  ]);

  // Visible and Bcc recipients are compared separately: moving someone from To
  // to Bcc keeps the same addresses, but the message would still identify them.
  const normalize = emails => emails.map(e => e.toLowerCase()).sort().join('\n');
  const matches = (recipients, emails) =>
    normalize(recipients.map(r => r.emailAddress)) === normalize(emails);
  if (!matches([...to, ...cc], state.visibleEmails) || !matches(bcc, state.bccEmails)) {
    return 'the recipients changed during encryption';
  }
  const plain = findPlainAttachments(attachments, state.plainNames);
  if (plain.length > 0) return `these attachments are not encrypted: ${plain.join(', ')}`;
  if (attachments.filter(a => /\.pgp$/i.test(a.name)).length !== state.pgpCount) {
    return 'the attachments changed during encryption';
  }
  if (!isEntirelyArmored(bodyText)) return 'the message body changed during encryption';
  return null;
}

/** For a message that was already encrypted when this pane got to it. */
async function findProblemWithEncryptedMessage() {
  const [attachments, bodyText] = await Promise.all([
    readAttachmentsAsync(),
    getBodyAsync(Office.CoercionType.Text),
  ]);

  if (!isEntirelyArmored(bodyText)) return 'the message contains text that is not encrypted';
  const plain = findPlainAttachments(attachments);
  if (plain.length > 0) return `these attachments are not encrypted: ${plain.join(', ')}`;
  // _recipientResults was refreshed by the runEncrypt() call just before this.
  // With Bcc, either the message hides its recipients and they can't be
  // checked, or it doesn't and would reveal the Bcc recipient.
  if (_recipientResults.some(r => r.isBcc)) {
    return "it was encrypted earlier and has Bcc recipients, so its recipients can't be confirmed";
  }
  if (!await isMessageEncryptedToAll(bodyText, _recipientResults.map(r => r.key))) {
    return 'it is not encrypted for all of the current recipients';
  }
  if (isCompanyKeyEnabled() && isCompanyKeyRequired()) {
    const { keys } = await getCompanyKeysForMessage();
    if (!await isMessageEncryptedToAll(bodyText, keys)) {
      return 'it is not encrypted with the company key your organization requires';
    }
  }
  return null;
}

/** Runs a check; if it finds a problem, shows it and returns true. */
async function stopIfUnsafeToSend(actionLabel, findProblem) {
  let problem;
  try {
    problem = await findProblem();
  } catch (e) {
    problem = `the message could not be checked (${e.message})`;
  }
  if (!problem) return false;
  showStatus(
    `${actionLabel} stopped — ${problem}. Nothing was sent. Review the message, then use Decrypt (if shown) and encrypt it again.`,
    'error'
  );
  return true;
}

/**
 * Calls Office.context.mailbox.item.sendAsync() and shows an error status if
 * it fails. Shows no status before or during sending, and none after a
 * genuine success -- per Microsoft's own sendAsync docs, code meant to run
 * after a successful send isn't guaranteed to execute (the add-in may
 * already be torn down). Shared by maybeAutoSend() (gated on preferences)
 * and the forced Encrypt & Send flow (runForceEncryptAndSend(), unconditional).
 *
 * @param {string} [actionLabel='Automatic send'] - Prefix used in the
 *   failure status message, so an explicit user-initiated send (Encrypt &
 *   Send) reads e.g. "Send failed: ..." rather than the misleading
 *   "Automatic send failed: ..." that only fits the background auto-send path.
 * @returns {Promise<void>}
 */
function performSend(actionLabel = 'Automatic send') {
  return new Promise((resolve) => {
    Office.context.mailbox.item.sendAsync((asyncResult) => {
      if (asyncResult.status === Office.AsyncResultStatus.Failed) {
        showStatus(`${actionLabel} failed: ${asyncResult.error.message}`, 'error');
      }
      resolve();
    });
  });
}

/**
 * Fires automatically once handleAutoEncrypt() confirms a successful
 * encrypt. Only runs when this host supports Mailbox 1.15 (required by
 * sendAsync) and the user's auto-send preference is on — both re-checked
 * locally at call time, never trusted from a value cached at pane load,
 * since roaming settings sync across devices and a preference enabled on a
 * 1.15-capable host could be read back on one that isn't.
 */
async function maybeAutoSend(state) {
  const has115 = Office.context.requirements.isSetSupported('Mailbox', '1.15');
  if (!has115 || !getAutoSendDefault()) return;
  if (await stopIfUnsafeToSend('Automatic send', () => findChangeSinceEncryption(state))) return;
  await performSend();
}

/**
 * Show the inline "Encrypt and send this message now?" confirmation panel
 * and resolve once the user picks Confirm (true) or Cancel (false). Uses the
 * same inline-panel pattern as confirmAttachmentRemoval()/
 * confirmInlineAttachments() rather than window.confirm(), which is blocked
 * in sandboxed Office task-pane iframes.
 */
function confirmEncryptSend() {
  return new Promise((resolve) => {
    const panel = el('panel-encrypt-send-confirm');
    panel.classList.remove('pgp-hidden');

    function cleanup() {
      panel.classList.add('pgp-hidden');
      el('btn-encrypt-send-confirm').removeEventListener('click', onConfirm);
      el('btn-encrypt-send-cancel').removeEventListener('click', onCancel);
    }
    function onConfirm() { cleanup(); resolve(true); }
    function onCancel()  { cleanup(); resolve(false); }

    el('btn-encrypt-send-confirm').addEventListener('click', onConfirm);
    el('btn-encrypt-send-cancel').addEventListener('click', onCancel);
  });
}

/**
 * Entry point for the "Encrypt & Send" ribbon button
 * (MessageCompose.html?mode=encryptSend, see Office.onReady below). Always
 * encrypts and sends, regardless of the user's stored auto-encrypt/auto-send
 * preferences:
 *
 *  1. Shows the one-time confirmation panel, unless already acknowledged
 *     (pgp_acknowledged_warnings, see key-storage.js) — confirming it once
 *     persists that acknowledgment so it never shows again until the user
 *     resets it via Manage PGP's "Reset All Warnings" button.
 *  2. Waits for every recipient to have a resolved key, reusing the exact
 *     same wait/retry/give-up loop as auto-encrypt (waitForAllRecipientKeys()).
 *  3. Calls handleEncrypt() DIRECTLY — not through handleAutoEncrypt()'s
 *     pre-check-and-abort wrapper — so its normal interactive prompts
 *     (the inline-attachment Convert/Continue/Cancel choice, and the
 *     attachment-removal confirmation on Mailbox <1.8) show normally and the
 *     flow continues after the user resolves them. This is a deliberate,
 *     explicit click, unlike the silent background auto-encrypt trigger, so
 *     prompting is expected here rather than surprising.
 *  4. Sends unconditionally on a genuine encrypt success, but only if this
 *     host supports Mailbox 1.15 (required by sendAsync) — checked live,
 *     same as maybeAutoSend(). On an older host it shows a status explaining
 *     that automatic sending isn't available and stops there, leaving the
 *     now-encrypted message for the user to send manually.
 */
async function runForceEncryptAndSend() {
  _forceEncryptSendActive = true;
  // Repaint immediately -- otherwise btn-encrypt stays in whatever state the
  // initial loadRecipients() left it (commonly enabled) through the
  // confirmation panel's await and the hasKeyPair()/hasAcknowledgedWarning()
  // checks below, since nothing else calls updateEncryptButton() until
  // waitForAllRecipientKeys()'s own loadRecipients() polls run. A manual
  // Encrypt click in that window can encrypt first, making this function's
  // own later handleEncrypt() call hit the already-encrypted bailout and
  // silently never send.
  updateEncryptButton();
  try {
    if (!hasKeyPair()) {
      showStatus("You don't have a PGP key pair — open Manage PGP to generate one.", 'error');
      return;
    }

    if (!hasAcknowledgedWarning('encryptSendConfirm')) {
      const confirmed = await confirmEncryptSend();
      if (!confirmed) return;
      try {
        await saveAcknowledgedWarning('encryptSendConfirm');
      } catch (e) {
        showStatus(`Could not save your confirmation: ${e.message}`, 'error');
        return;
      }
    }

    const ready = await waitForAllRecipientKeys();
    if (!ready) {
      // Disambiguate "gave up waiting" from "there was nothing to wait on" —
      // matches maybeAutoEncrypt()'s use of _recipientResults.length for the
      // same distinction.
      if (_recipientResults.length > 0) {
        showStatus("Encrypt & Send didn't complete — not all recipients have a resolved key.", 'warning');
      } else {
        showStatus('No recipients to send to.', 'warning');
      }
      return;
    }

    const { outcome, state } = await runEncrypt();
    let findProblem = () => findChangeSinceEncryption(state);
    if (outcome !== EncryptOutcome.ENCRYPTED) {
      // A failed run already showed why, and must never be sent: it can leave
      // an armored body beside attachments that are still unencrypted.
      if (outcome !== EncryptOutcome.ALREADY_ENCRYPTED) return;

      // The body was ALREADY PGP-armored (e.g. a previous Encrypt & Send attempt encrypted
      // successfully but its own performSend() then failed, or the user
      // separately clicked the ordinary Encrypt button first). In that
      // case, clicking "Encrypt & Send" again is almost certainly a retry
      // of the SEND, not a request to re-encrypt -- fall through to
      // sending the already-armored body instead of stopping with only
      // handleEncrypt()'s generic "already encrypted" warning and no way
      // to retry short of using Outlook's own Send button.
      // That earlier encrypt may have run in another pane session, so the
      // message itself has to show that it is complete.
      findProblem = findProblemWithEncryptedMessage;
    }

    if (await stopIfUnsafeToSend('Send', findProblem)) return;
    if (outcome === EncryptOutcome.ALREADY_ENCRYPTED) {
      showStatus('Message was already encrypted — sending now.', 'info');
    }

    const has115 = Office.context.requirements.isSetSupported('Mailbox', '1.15');
    if (!has115) {
      showStatus("✓ Message encrypted. This version of Outlook doesn't support automatic sending — click Send yourself.", 'warning');
      return;
    }

    await performSend('Send');
  } finally {
    _forceEncryptSendActive = false;
    updateEncryptButton();
  }
}

async function handleDecrypt() {
  clearStatus();
  const btn = el('btn-decrypt');
  const spinner = el('decrypt-spinner');
  btn.disabled = true;
  spinner.classList.remove('pgp-hidden');

  try {
    const bodyText = await getBodyAsync(Office.CoercionType.Text);
    if (detectPgpContent(bodyText) !== 'encrypted') {
      showStatus('This message does not appear to be PGP-encrypted.', 'error');
      return;
    }

    let privateKey = getSessionKey();
    if (!privateKey) {
      const passphrase = await promptPassphrase('Enter your passphrase to decrypt this message.');
      privateKey = await unlockPrivateKey(getPrivateKey(), passphrase);
      const userEmail = Office.context.mailbox.userProfile?.emailAddress || '';
      const keyInfo = await getKeyInfo(getPublicKey());
      cacheSessionKey(privateKey, userEmail, keyInfo.shortId);
      updateSessionStatus();
    }

    showStatus('Decrypting message body…', 'info');
    const { data: originalHtml } = await decryptMessage(bodyText, privateKey);
    await setBodyHtmlAsync(originalHtml);

    await loadAttachments();
    const pgpAttachments = _attachments.filter(a => /\.pgp$/i.test(a.name));
    const failedAttachments = [];

    if (pgpAttachments.length > 0) {
      showStatus('Decrypting attachments…', 'info');
      const item = Office.context.mailbox.item;

      for (const att of pgpAttachments) {
        try {
          const contentResult = await getAttachmentContentAsync(item, att.id);
          const armoredMessage = atob(contentResult.content.replace(/[^\x00-\x7F]/g, ''));
          const { data: decryptedBytes, filename } = await decryptAttachment(armoredMessage, privateKey);
          const recoveredName = filename || stripPgpExtension(att.name);

          // Add the decrypted file BEFORE removing the .pgp original: if
          // addAttachmentFromBase64Async then throws (quota, size limit,
          // transient Office error), the original .pgp is still attached and
          // this attachment is simply reported as failed, matching the
          // documented "left untouched on failure" behavior. Removing first
          // would instead delete the only copy before the add is confirmed.
          await addAttachmentFromBase64Async(item, uint8ArrayToBase64(decryptedBytes), recoveredName);
          await removeAttachmentAsync(item, att.id);
        } catch (e) {
          console.error(`Decrypt: failed to revert attachment "${att.name}"`, e);
          failedAttachments.push(att.name);
        }
      }

      await loadAttachments();
    }

    if (failedAttachments.length > 0) {
      showStatus(`✓ Body decrypted. Could not revert: ${failedAttachments.join(', ')}.`, 'warning');
    } else {
      showStatus('✓ Message decrypted.', 'success');
    }
  } catch (e) {
    if (e.message === 'Cancelled by user.') {
      showStatus('Decryption cancelled.', 'info');
    } else {
      showStatus(`Decryption failed: ${e.message}`, 'error');
      console.error(e);
    }
  } finally {
    spinner.classList.add('pgp-hidden');
    try {
      await refreshComposeButtons();
    } catch (e) {
      console.error('refreshComposeButtons failed', e);
    }
    el('btn-decrypt').disabled = false;
  }
}

/**
 * Warn the user that the message contains inline attachments which are
 * incompatible with PGP encryption, then let them choose what to do.
 * Resolves to:
 *   'convert'  – move inline attachments to regular attachments, then encrypt
 *   'continue' – encrypt as-is (inline images will break for the recipient)
 *   false      – abort
 */
function confirmInlineAttachments() {
  return new Promise((resolve) => {
    // Show the Convert option only on Outlook on the web, where
    // getAttachmentsAsync() exposes pasted inline images via the API.
    // On desktop builds those images are inaccessible, so we hide the button
    // and show a simpler "fix manually" hint instead.
    el('btn-cid-convert').classList.toggle('pgp-hidden', !_isWebOutlook);
    el('cid-hint-web').classList.toggle('pgp-hidden', !_isWebOutlook);
    el('cid-hint-desktop').classList.toggle('pgp-hidden', _isWebOutlook);

    const modal = el('cid-warning-modal');
    modal.style.display = 'flex';
    modal.classList.remove('pgp-hidden');

    function cleanup() {
      modal.style.display = '';
      modal.classList.add('pgp-hidden');
      el('btn-cid-convert').removeEventListener('click', onConvert);
      el('btn-cid-continue').removeEventListener('click', onContinue);
      el('btn-cid-cancel').removeEventListener('click', onCancel);
    }
    function onConvert()  { cleanup(); resolve('convert'); }
    function onContinue() { cleanup(); resolve('continue'); }
    function onCancel()   { cleanup(); resolve(false); }

    el('btn-cid-convert').addEventListener('click', onConvert);
    el('btn-cid-continue').addEventListener('click', onContinue);
    el('btn-cid-cancel').addEventListener('click', onCancel);
  });
}

/**
 * Supplement the API's isInline flag with a direct scan of the body HTML.
 *
 * Some Outlook environments (notably OWA) report user-pasted images with
 * isInline=false, or don't include them in getAttachmentsAsync() at all, even
 * though the body HTML references them via <img src="cid:…">.
 *
 * This function:
 *   1. Extracts every CID value from <img src="cid:…"> tags in the body.
 *   2. Moves any _attachments entry whose id matches a found CID into
 *      _inlineAttachments (reclassification of false-negative API results).
 *   3. For CIDs that have no matching attachment at all (orphaned), pushes a
 *      sentinel object into _inlineAttachments so the warning still fires and
 *      the img tag is stripped from the body during conversion.
 *
 * Must be called after both loadAttachments() and getBodyAsync() have settled.
 *
 * @param {string} bodyHtml  Current HTML body of the message.
 */
function reconcileInlineAttachments(bodyHtml) {
  const cidRefs = new Set(
    [...bodyHtml.matchAll(/<img\b[^>]*\bsrc=["']cid:([^"']+)["']/gi)].map(m => m[1])
  );
  if (cidRefs.size === 0) return;

  // 1. Reclassify regular attachments whose id matches a body CID.
  //    Single partition pass — avoids scanning _attachments twice.
  const keep = [], reclassified = [];
  for (const a of _attachments) {
    (cidRefs.has(a.id) ? reclassified : keep).push(a);
  }
  if (reclassified.length > 0) {
    _attachments       = keep;
    _inlineAttachments = [..._inlineAttachments, ...reclassified];
  }

  // 2. For CIDs that have no matching attachment by exact id, try matching by
  //    name prefix.  Outlook CIDs are typically "filename.ext@domain-part", so
  //    the part before the first "@" often matches the attachment's name field.
  //    This covers the common OWA case where the API returns isInline=false and
  //    assigns a short numeric id (e.g. "1") that doesn't match the body CID.
  const knownIds = new Set(_inlineAttachments.map(a => a.id));
  for (const cid of cidRefs) {
    if (knownIds.has(cid)) continue;

    const namePrefix  = cid.split('@')[0];
    const byName      = _attachments.find(a => a.name === namePrefix);

    if (byName) {
      // Real attachment found via name — move it to the inline list.
      _attachments       = _attachments.filter(a => a.id !== byName.id);
      _inlineAttachments = [..._inlineAttachments, byName];
      knownIds.add(byName.id);
    } else {
      // True orphan: CID appears in the body but no corresponding attachment
      // is accessible via the API (common for clipboard-pasted images in some
      // Outlook builds).  A sentinel ensures the warning fires and the <img>
      // tag is stripped from the body; read/remove/re-add is skipped for it.
      _inlineAttachments.push({ id: cid, name: namePrefix || cid, contentType: '', size: 0, isInline: true });
      knownIds.add(cid);
    }
  }
}

/**
 * Convert all inline attachments (isInline) to regular file attachments.
 *
 * For each inline attachment:
 *   1. Read its content via the Office API.
 *   2. Remove the inline attachment from the message.
 *   3. Re-add it as a regular (non-inline) file attachment.
 *
 * Also strips <img src="cid:…"> tags from the supplied body HTML (since the
 * cid: URIs will no longer resolve once the inline attachments are gone) and
 * persists the cleaned HTML back to the message body.
 *
 * Returns the cleaned body HTML so the caller can use it for encryption
 * without a redundant round-trip to the Office API.
 *
 * @param {string} bodyHtml  Current HTML body of the message.
 * @returns {Promise<string>} Cleaned HTML body (cid: image tags removed).
 */
async function convertInlineAttachments(bodyHtml) {
  const item = Office.context.mailbox.item;

  let converted = 0;

  for (const att of _inlineAttachments) {
    let contentResult;
    try {
      contentResult = await getAttachmentContentAsync(item, att.id);
    } catch (_) {
      // The attachment is not accessible via the Office API (e.g. a pasted
      // clipboard image that Outlook doesn't expose through getAttachmentsAsync).
      // Skip read/remove/re-add; the cid: img tag is still stripped below.
      continue;
    }
    await removeAttachmentAsync(item, att.id);
    await addAttachmentFromBase64Async(item, contentResult.content, att.name);
    converted++;
  }

  // Strip every <img> whose src is a cid: URI — those images are gone from
  // the body now that they have been promoted to regular file attachments.
  const cleaned = bodyHtml.replace(/<img\b[^>]*\bsrc=["']cid:[^"']*["'][^>]*\/?>/gi, '');

  await setBodyHtmlAsync(cleaned);

  _inlineAttachments = [];
  await loadAttachments();

  return { cleaned, converted };
}

/** Set the message body as HTML without any PGP-armor wrapping. */
function setBodyHtmlAsync(html) {
  return new Promise((resolve, reject) => {
    Office.context.mailbox.item.body.setAsync(
      html,
      { coercionType: Office.CoercionType.Html },
      (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) resolve();
        else reject(new Error(result.error.message));
      }
    );
  });
}

function getBodyAsync(coercionType = Office.CoercionType.Text) {
  return new Promise((resolve, reject) => {
    Office.context.mailbox.item.body.getAsync(
      coercionType,
      (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) resolve(result.value);
        else reject(new Error(result.error.message));
      }
    );
  });
}

function setBodyAsync(armoredText) {
  // Wrap the PGP armor in a <pre> block so Outlook preserves line breaks.
  // Setting CoercionType.Text in an HTML-mode compose window causes Outlook
  // to wrap lines in <p> tags (collapsing newlines), which corrupts the armor
  // structure and makes it undetectable when the recipient opens the message.
  const safe = armoredText
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
  const html = `<html><body><pre style="font-family:monospace;white-space:pre-wrap;">${safe}</pre></body></html>`;
  return setBodyHtmlAsync(html);
}

// ── Reply handoff (native-reply armor splice) ─────────────────────────────────
//
// For large decrypted messages, MessageRead.js's Reply/Reply All opens
// Outlook's NATIVE reply (displayReplyForm/displayReplyAllForm, no custom
// body) instead of building one from scratch — that quotes the ORIGINAL
// message as Outlook has it: still PGP-armored, since Outlook has no notion
// of decryption. MessageRead.js then hands the decrypted plaintext to this
// window over a BroadcastChannel (there's no way for it to pass a
// per-instance token into this window's URL, unlike the pop-out dialog),
// because Body.setAsync (1 MB limit) — called from inside this compose
// window's own script context — is the only body-write path not bound by
// the 32 KB htmlBody cap shared by displayNewMessageForm and
// displayReplyForm/displayReplyAllForm.
//
// BroadcastChannel is same-origin-wide, not scoped to just these two
// windows — any script running anywhere in the add-in's origin could listen
// in on decrypted plaintext if this were unconditional and indefinite. Two
// mitigations keep that blast radius narrow:
//   - The listener is only set up when this compose window is confirmed to
//     be a reply (getComposeTypeAsync, Mailbox 1.10+) — an ordinary new
//     message or forward never listens at all. Falls back to listening
//     unconditionally on older hosts that can't be asked (see setupReplyHandoffListener).
//   - Once set up, it only listens for a bounded amount of time -- a reply
//     window that was never the target of an actual handoff (e.g. the user
//     used Outlook's own Reply button on an encrypted-but-undecrypted
//     message) stops listening after a short grace period rather than for
//     the rest of the window's lifetime.
// The channel name itself is also derived from a scoping ID (conversation ID,
// or item.inReplyTo as a fallback) rather than fixed, so a listener needs to
// already know which conversation/message to target — see
// reply-handoff-channel.js's docblock for why this isn't a secrecy boundary
// on its own.
//
// The actual listener/splice logic lives in
// web/js/pgp/reply-handoff-runtime-core.js, shared with web/ReplyHandoffPane.js
// -- a dedicated minimal pane opened automatically (via an InsightMessage
// notification) on hosts where BroadcastChannel isn't available in the
// OnNewMessageCompose event handler's own runtime (see #22). This pane's own
// listener, armed here whenever the user manually opens this pane, is one of
// two ways the handoff gets armed now (the other being ReplyHandoffPane.js)
// -- kept exactly as before as a fallback: hosts below Mailbox 1.10 (no
// event-based activation at all), tenants that haven't yet re-approved the
// updated manifest, or simply a user who opens this pane manually before the
// automatic path completes.
export async function setupReplyHandoffListener(has110 = _has110, has114 = _has114) {
  await armReplyHandoffListener({ has110, has114, onStatus: showStatus });
}

/**
 * Show a blocking modal asking the user to confirm that their attachments will
 * be permanently removed before body-only encryption proceeds.
 * Returns a Promise<boolean> — true if the user clicked confirm, false if cancelled.
 */
function confirmAttachmentRemoval(count) {
  return new Promise((resolve) => {
    const countEl = el('attach-remove-count');
    countEl.textContent = `${count} attachment${count === 1 ? '' : 's'}`;

    const modal = el('attach-remove-modal');
    modal.style.display = 'flex';
    modal.classList.remove('pgp-hidden');

    function cleanup() {
      modal.style.display = '';
      modal.classList.add('pgp-hidden');
      el('btn-attach-remove-confirm').removeEventListener('click', onConfirm);
      el('btn-attach-remove-cancel').removeEventListener('click', onCancel);
    }
    function onConfirm() { cleanup(); resolve(true); }
    function onCancel()  { cleanup(); resolve(false); }

    el('btn-attach-remove-confirm').addEventListener('click', onConfirm);
    el('btn-attach-remove-cancel').addEventListener('click', onCancel);
  });
}

/**
 * Remove every non-inline attachment from the item and reset local state.
 * Called only on Mailbox < 1.8 after the user has explicitly confirmed removal.
 * Reuses the existing removeAttachmentAsync wrapper — no new Office API surface.
 */
async function removeAllAttachments() {
  const item = Office.context.mailbox.item;
  for (const att of _attachments) {
    await removeAttachmentAsync(item, att.id);
  }
  _attachments = [];
  _inlineAttachments = [];
  await loadAttachments();
}

async function encryptAttachments(encryptionKeys, signingKey, encryptOptions) {
  const item = Office.context.mailbox.item;
  let encryptedCount = 0;

  for (const att of _attachments) {
    // Read attachment content (requires Mailbox 1.8)
    const contentResult = await getAttachmentContentAsync(item, att.id);

    // getAttachmentContentAsync returns different formats depending on the
    // attachment type.  Regular files are Base64; dragged email items are Eml
    // (raw MIME text); calendar items are ICalendar (raw iCal text).
    // Cloud/URL attachments cannot be read as bytes through this API.
    let rawBytes;
    let encryptedName;
    const fmt = contentResult.format;
    if (fmt === Office.MailboxEnums.AttachmentContentFormat.Base64) {
      rawBytes = base64ToUint8Array(contentResult.content.replace(/[^\x00-\x7F]/g, ''));
      encryptedName = att.name + '.pgp';
    } else if (fmt === Office.MailboxEnums.AttachmentContentFormat.Eml) {
      rawBytes = new TextEncoder().encode(contentResult.content);
      // Ensure the decrypted file opens as .eml (email items have no extension in Outlook)
      const baseName = att.name.toLowerCase().endsWith('.eml') ? att.name : att.name + '.eml';
      encryptedName = baseName + '.pgp';
    } else if (fmt === Office.MailboxEnums.AttachmentContentFormat.ICalendar) {
      rawBytes = new TextEncoder().encode(contentResult.content);
      const baseName = att.name.toLowerCase().endsWith('.ics') ? att.name : att.name + '.ics';
      encryptedName = baseName + '.pgp';
    } else {
      throw new Error(
        `Cannot encrypt "${att.name}": it is a cloud/linked attachment. ` +
        `Download it to your device and re-attach the file before encrypting.`
      );
    }

    // Encrypt — use the corrected base name (e.g. "subject.eml") as the
    // filename stored in the PGP literal data packet so the decryptor
    // recovers the right extension, not a browser-guessed one.
    const plainName = encryptedName.replace(/\.pgp$/i, '');
    const armoredEncrypted = await encryptAttachment(
      rawBytes,
      plainName,
      encryptionKeys,
      signingKey,
      encryptOptions
    );

    // Add the encrypted version BEFORE removing the original (same order as
    // handleDecrypt()): if the add fails, the user still has their file.
    const encryptedBase64 = btoa(armoredEncrypted);
    await addAttachmentFromBase64Async(item, encryptedBase64, encryptedName);
    await removeAttachmentAsync(item, att.id);
    encryptedCount++;
  }

  // Refresh attachment list display
  _attachments = [];
  _inlineAttachments = [];
  await loadAttachments();
  return encryptedCount;
}

function getAttachmentContentAsync(item, attachmentId) {
  return new Promise((resolve, reject) => {
    item.getAttachmentContentAsync(attachmentId, (result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) resolve(result.value);
      else reject(new Error(result.error.message));
    });
  });
}

function removeAttachmentAsync(item, attachmentId) {
  return new Promise((resolve, reject) => {
    item.removeAttachmentAsync(attachmentId, (result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) resolve();
      else reject(new Error(result.error.message));
    });
  });
}

function addAttachmentFromBase64Async(item, base64, name) {
  return new Promise((resolve, reject) => {
    item.addFileAttachmentFromBase64Async(base64, name, { asyncContext: null }, (result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) resolve(result.value);
      else reject(new Error(result.error.message));
    });
  });
}

// ── Delegate recipient list interactions ──────────────────────────────────────

/**
 * Wire a single delegated click handler on the recipient list container.
 * Must be called exactly once after the container is in the DOM.
 *
 * Using event delegation means we can call renderRecipientList() to replace
 * the inner HTML without needing to re-attach listeners — the handler always
 * lives on the stable container element, not on individual buttons.
 */
function wireRecipientListEvents() {
  el('recipient-list').addEventListener('click', async (e) => {
    const idx = parseInt(e.target.closest('[data-idx]')?.dataset.idx ?? '-1');
    if (idx < 0) return;

    // Retry key lookup — re-runs the full WKD/VKS discovery chain
    if (e.target.classList.contains('btn-retry-key')) {
      e.target.disabled = true;
      e.target.textContent = '…';
      const result = await resolveRecipients([_recipientResults[idx].email]);
      _recipientResults[idx] = { ...result[0], isBcc: _recipientResults[idx].isBcc };
      renderRecipientList(); // replaces innerHTML; delegation keeps the handler alive
      updateEncryptButton();
    }

    // Toggle the inline paste form for a recipient
    if (e.target.classList.contains('btn-paste-key')) {
      el(`recipient-paste-form-${idx}`).classList.toggle('pgp-hidden');
    }

    // Cancel paste — hide the form
    if (e.target.classList.contains('btn-paste-key-cancel')) {
      el(`recipient-paste-form-${idx}`).classList.add('pgp-hidden');
    }

    // Validate and accept a manually pasted armored public key
    if (e.target.classList.contains('btn-paste-key-confirm')) {
      const armoredKey = el(`recipient-paste-key-${idx}`).value.trim();
      if (!armoredKey) return;
      try {
        const key = await readPublicKey(armoredKey);
        _recipientResults[idx].key = key;
        _recipientResults[idx].armoredKey = armoredKey;
        _recipientResults[idx].status = 'found_local';
        _recipientResults[idx].source = 'Pasted';
        renderRecipientList();
        updateEncryptButton();
      } catch (err) {
        alert(`Invalid PGP key: ${err.message}`);
      }
    }

  });
}

// ── Bootstrap ─────────────────────────────────────────────────────────────────

Office.onReady(async () => {
  const userEmail = Office.context.mailbox.userProfile?.emailAddress || '';
  _isWebOutlook = Office.context.platform === Office.PlatformType.OfficeOnline;
  _has18 = Office.context.requirements.isSetSupported('Mailbox', '1.8');
  _has110 = Office.context.requirements.isSetSupported('Mailbox', '1.10');
  _has114 = Office.context.requirements.isSetSupported('Mailbox', '1.14');

  // Fire-and-forget: inert for every ordinary compose window unless a
  // matching reply-handoff broadcast actually arrives (see its own docblock).
  setupReplyHandoffListener().catch((e) => console.error('Reply handoff: setup failed', e));

  // Load org config
  await loadOrgConfig(userEmail);

  // Check for own key pair
  if (!hasKeyPair()) {
    el('panel-no-key').classList.remove('pgp-hidden');
    el('btn-encrypt').disabled = true;
  }

  // Load data in parallel
  await Promise.all([
    loadRecipients(),
    loadCompanyKeys(),
  ]);
  loadAttachments();
  try {
    await refreshComposeButtons();
  } catch (e) {
    console.error('refreshComposeButtons failed', e);
  }

  // Apply the user's stored sign-by-default preference.
  // The user can flip the toggle for any individual message.
  // A key whose signatures would be rejected turns signing off. This must be
  // settled before the automatic flows below start.
  if (hasKeyPair() && await isSigningKeyTooWeak(getPublicKey())) {
    el('sign-toggle').checked = false;
    el('sign-toggle').disabled = true;
    el('sign-weak-key-note').classList.remove('pgp-hidden');
  } else {
    el('sign-toggle').checked = getSignDefault();
  }

  // The "Encrypt & Send" ribbon button opens this same pane with
  // ?mode=encryptSend (see manifest.xml's composeEncryptSendTaskPaneUrl)
  // instead of a separate task pane -- Outlook has no shared runtime, so a
  // UI-less ribbon function command can't reach into this pane's DOM or show
  // the passphrase modal; reusing this pane is the only way to get both.
  const forceEncryptSendMode =
    typeof window !== 'undefined' && window.location &&
    new URLSearchParams(window.location.search).get('mode') === 'encryptSend';

  if (forceEncryptSendMode) {
    // Deliberately NOT gated on the auto-encrypt/auto-send preferences --
    // this button always runs the cascade regardless of what's stored.
    runForceEncryptAndSend().catch((e) => console.error('Encrypt & Send failed', e));
  } else {
    // Fire-and-forget: inert unless the auto-encrypt preference is on and all
    // recipients already have (or come to have) a resolved key. See its own
    // docblock for the full wait/retry/abort behavior.
    maybeAutoEncrypt().catch((e) => console.error('Auto-encrypt failed', e));
  }

  // Reflect initial session cache state (user may have just come from KeyManagement)
  updateSessionStatus();

  // Keep the session status bar in sync whenever the cache is cleared (timeout
  // or the user clicking Lock).  onSessionCleared fires for both.
  onSessionCleared(updateSessionStatus);

  // Wire events
  el('btn-refresh-recipients').addEventListener('click', async () => {
    _recipientResults = [];
    await loadRecipients();
    // No need to call wireRecipientListEvents() again — it uses event
    // delegation on the container, which survives innerHTML replacement.
  });

  el('btn-encrypt').addEventListener('click', handleEncrypt);
  el('btn-decrypt').addEventListener('click', handleDecrypt);

  el('btn-lock-session').addEventListener('click', () => {
    clearSessionKey(); // triggers onSessionCleared → updateSessionStatus
  });

  // Wire the delegated recipient list handler exactly once.
  wireRecipientListEvents();
});
