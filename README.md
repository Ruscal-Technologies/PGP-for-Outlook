# PGP for Outlook

A modern Microsoft Outlook add-in that brings end-to-end PGP encryption to the
Outlook ribbon — on web, desktop, and mobile — without requiring any desktop
software, plugins, or IT-managed infrastructure.

---

## Features

| Feature | Details |
|---------|---------|
| **Key pair generation** | ECC (Ed25519/X25519) or RSA-4096 keys generated in-browser; private key stored passphrase-encrypted in Office roaming settings |
| **Key import** | Import an existing PGP private key from GnuPG, Kleopatra, Thunderbird, or any OpenPGP-compatible client; passphrase is verified before saving |
| **Key export / sharing** | Copy public key to clipboard, send via email, or download a passphrase-protected private key backup |
| **Contacts' keyring** | Store, search, and remove trusted contacts' public keys |
| **Key discovery** | Automatic lookup via WKD → VKS (keys.openpgp.org) → manual paste |
| **Message encryption** | Encrypts the message body and replaces it with PGP armor before sending |
| **Bcc support** | Encrypts to Bcc recipients too. Key IDs are hidden on those messages so To/Cc recipients can't see who was on Bcc, though they can still tell that additional keys were included |
| **Message signing** | Optionally signs outgoing messages so recipients can verify authorship; off by default, configurable per-user and per-message |
| **Encrypt to self** | Your own public key is always included so you can read your Sent items |
| **Company / legal key** | Org-level key added to every encrypted message (configurable, optional or required) |
| **Attachment encryption** | Each attachment encrypted individually to `filename.ext.pgp`. Supports regular files, dragged email items (encrypted as `subject.eml.pgp`, decrypts to a standard `.eml` file), and calendar items (`subject.ics.pgp`). Cloud/linked attachments (OneDrive, SharePoint) must be downloaded to device first |
| **Decrypt from Compose** | Restores the original body and reverts `.pgp` attachments on a message you've already encrypted, so recipients, body, or attachments can be edited before re-encrypting |
| **Inline image handling** | Detects inline (embedded) images before encryption and warns the user. On Outlook on the web, offers automatic conversion to regular file attachments. On Outlook desktop the Office API does not expose clipboard-pasted images, so the image is removed from the message body with guidance to re-attach manually. |
| **Message decryption** | Detects and decrypts PGP-encrypted message bodies; works on desktop, OWA, and Outlook mobile. Includes extra sanitization for Outlook Desktop's Word-based rendering engine (non-ASCII artifact stripping, armor header normalization) for broad compatibility with third-party PGP clients |
| **Attachment decryption** | One-click decrypt and download for `.pgp` attachments |
| **Signature verification** | Verifies inline signatures against the local keyring or WKD, and says so when the signer's key isn't available instead of reporting the signature as invalid |
| **Signed-only messages** | Displays and verifies PGP cleartext-signed messages |
| **Encrypted reply** | After decrypting, the **Encrypted Reply** section in the read task pane opens a new compose window pre-filled with recipients (To/CC), subject (`Re: …`), and the decrypted content quoted with sender attribution and timestamp — on desktop and OWA. On iOS/Android, an in-pane workaround encrypts the reply and copies the armor to the clipboard for pasting into a normal Outlook reply |
| **Session key cache** | Unlocked private key cached in memory for 15 minutes; passphrase is never stored |
| **Auto-encrypt / auto-send** | Opt-in preferences (off by default, set in Manage PGP → Personal Preferences) that encrypt automatically once every recipient has a resolved key, and — separately, and only on hosts new enough to support it — send automatically once that encrypt succeeds. There is no confirmation step before an auto-send goes out, so enable it only once you're comfortable trusting the automation |
| **Encrypt & Send** | One-click ribbon button that always encrypts and sends immediately, regardless of your auto-encrypt/auto-send preferences. Shows a one-time confirmation the first time (resettable in Manage PGP). Stops without sending if recipients or attachments changed during encryption, or if anything could not be encrypted. (on hosts below Mailbox 1.15, it encrypts and leaves the message for you to send manually) |

---

## Requirements

| Requirement | Minimum version |
|-------------|----------------|
| Microsoft 365 / Outlook | Any current subscription (web, Windows, Mac) |
| Office JavaScript API | Mailbox **1.8** (required for compose-side attachment access) |
| Auto-send | Mailbox **1.15** (older hosts can still use auto-*encrypt*, but the auto-*send* toggle is hidden and its stored preference is left untouched) |
| Browser / WebView2 | Edge WebView2 or any modern browser (Chrome 90+, Firefox 90+, Safari 15+) |

> **Outlook 2019 and earlier (perpetual license):** The add-in will load in
> read mode, but compose-side attachment encryption requires Mailbox 1.8, which
> is only available in Microsoft 365.  Message body encryption/decryption will
> still work.

---

## Platform notes

Support is not uniform across every Outlook surface.  The table below is a
quick reference; the subsections that follow explain the important caveats.

### Compatibility matrix

| Platform | Compose & Encrypt | Decrypt | Encrypted Reply | Attachment Encryption | Inline Image Conversion |
|---|---|---|---|---|---|
| **Outlook on the Web (OWA)** | ✓ | ✓ | ✓ task-pane new compose | ✓ | ✓ automatic |
| **Outlook Desktop — Win32 (Microsoft 365)** | ✓ | ✓ | ✓ task-pane new compose | ✓ | ✗ manual only |
| **Outlook Desktop — Win32 (perpetual 2019+)** | ✓ body only¹ | ✓ | ✓ task-pane new compose | ✗ | ✗ |
| **Outlook for Mac (Microsoft 365)** | ✓ | ✓ | ✓ task-pane new compose | ✓ | ✗ manual only |
| **Outlook on iOS** | ✗ | ✓ | ✓ in-pane workaround | — | — |
| **Outlook on Android** | ✗ | ✓ | ✓ in-pane workaround | — | — |

> ¹ Compose-side **attachment** encryption requires Mailbox API 1.8, which is only
> available in Microsoft 365 subscriptions.  Message body encryption works on all
> perpetual versions that support add-ins (Outlook 2016+).

---

### Outlook on the Web (OWA)

Full feature set.  OWA is the reference platform for this add-in:

- Compose, encrypt, and sign outgoing messages with full ribbon integration.
- Pasted inline images (clipboard images embedded in the body) are exposed by the
  Office API, so the add-in can offer to **convert them automatically** to regular
  file attachments before encrypting.
- Decryption, signature verification, and attachment decryption all work as expected.

---

### Outlook Desktop — Windows (classic Win32)

Nearly full feature set, with one notable limitation:

- **Inline images pasted from the clipboard** (as opposed to images inserted via
  *Insert → Pictures*) are not exposed through the Office attachment API in the
  Win32 host.  The add-in detects the broken `cid:` URI in the message body and
  warns you, but cannot read or re-attach the image programmatically.
  **Workaround:** before encrypting, right-click the image, save it to disk,
  delete it from the message body, and re-insert it using *Insert → Attach File*
  so it appears as a regular file attachment.
- Images inserted through *Insert → Pictures* are standard file attachments and
  are encrypted normally along with the rest of the attachments.
- The add-in's HTML body-extraction logic applies extra sanitization for the
  Word-based rendering engine that Outlook Desktop uses internally — stripping
  non-ASCII artifacts, normalizing armor headers, and excluding injected `<style>`
  content.  This improves compatibility with third-party PGP clients that produce
  slightly non-standard armor formatting.
- **Encrypted reply** — after decrypting a message, the **Encrypted Reply** section
  at the top of the task pane provides **Reply All** and **Reply Sender** buttons.
  For most messages this opens a *new* compose window (not a standard reply)
  pre-filled with the correct recipients, a `Re:` subject, and the decrypted
  content quoted with sender attribution and the original send time. For very
  large decrypted messages, it instead opens Outlook's own native reply (real
  `In-Reply-To`/`References` threading) and inserts the decrypted content into
  it automatically — on classic Outlook for Windows, a brief notification with
  an "Insert decrypted reply" link appears if you need to complete it yourself.
  Click **Encrypt** in the ribbon before sending to encrypt your reply.

---

### Outlook for Mac

Behaves the same as Outlook Desktop on Windows for all practical purposes.  The
inline image limitation applies equally: clipboard-pasted images are not
accessible via the Office API and must be removed and re-attached as files before
encrypting.

---

### Outlook on iOS and Android

Microsoft does not support compose-mode add-ins on Outlook mobile.  The add-in
therefore cannot open a task pane when you tap *New Message* or *Reply*.

**What works on mobile:**

- **Decryption** — open an encrypted message, tap the add-in button, and the
  read pane decrypts and displays the message normally.
- **Signature verification** — works as on desktop.
- **`.pgp` attachment decryption** — tap *Decrypt & Download* for each encrypted
  attachment.

**Encrypted replies on mobile:**

Because there is no compose pane on mobile, the add-in provides an in-pane
workaround in the read task pane:

1. After decrypting an incoming message, tap **↩ Reply All** (or **Reply Sender**)
   in the **Encrypted Reply** section at the top of the task pane.
2. The in-pane compose area opens with a plain-text quote of the decrypted
   original pre-filled for context.  Type your reply above it.
3. Tap **Encrypt Reply** — the armor is placed in the text area and automatically
   copied to the clipboard (supported on both iOS and Android).
4. Start a normal Outlook reply, clear the body, and paste.

The encrypted reply is always unsigned when triggered this way unless you had
already unlocked your key (by decrypting the incoming message first) and have
signing on by default.

**Things that do not work on mobile:**

- You cannot encrypt a *new* outgoing message from mobile — you must draft and
  encrypt it from a desktop or web client.
- The pop-out decrypted-content window (`Open in full window` button) is
  hidden entirely on mobile, since mobile WebViews block `window.open()`.
  The decrypted content is still readable in the task pane itself.
- Attachment decryption produces a download, but mobile browsers may handle the
  resulting file differently depending on the app and OS file associations.

---

### Outlook 2019 / 2021 (perpetual license)

The add-in loads and the read pane works fully.  On the compose side, message
body encryption works, but **attachment encryption is unavailable** because
`getAttachmentContentAsync` and `addFileAttachmentFromBase64Async` require
Mailbox API 1.8, which Microsoft 365 subscription builds provide but perpetual
builds do not.

---

## Project structure

```
manifest/
├── manifest.xml                      ← Office add-in XML manifest (classic)
└── manifest.json                     ← Unified manifest (Teams / new Outlook)

web/                                  ← Web app (host on any HTTPS server)
├── MessageRead.html / .js            ← Decrypt & verify incoming messages
├── MessageCompose.html / .js         ← Encrypt outgoing messages
├── KeyManagement.html / .js          ← Key generation, keyring, org settings
├── Functions/
│   └── FunctionFile.html / .js       ← UI-less ribbon action host
├── js/
│   ├── openpgp.min.mjs               ← OpenPGP.js v6 (ES module; copied from npm)
│   ├── wkd.js                        ← WKD client
│   └── pgp/                          ← Shared PGP modules
│       ├── pgp-core.js               ← Cryptographic operations
│       ├── key-storage.js            ← Office roaming settings wrapper
│       ├── keyring.js                ← Contacts' key management
│       ├── key-discovery.js          ← WKD / VKS / keyring lookup
│       ├── org-config.js            ← Organization-level configuration
│       └── session-cache.js          ← In-memory unlocked-key cache
├── css/
│   └── pgp-addon.css                 ← Shared styles
└── images/                           ← Add-in icons

docs/
└── company-config.example.json      ← Example org config file (see below)
```

---

## Architecture

```
┌──────────────────────────────────────────────────────────────┐
│                      Outlook ribbon                          │
│  [ Encrypt ]  [ Decrypt ]  [ Manage PGP ]                    │
└────────┬───────────────┬──────────────┬──────────────────────┘
         │               │              │
    Compose          Read pane      Key Mgmt
    task pane        task pane      task pane
         │                │              │
         └───────┬────────┘              │
                 │                       │
         ┌───────▼───────────────────────▼─────────┐
         │           Shared JS modules             │
         │  pgp-core ─ key-storage ─ keyring       │
         │  key-discovery ─ org-config             │
         └───────────────────────────────────────┬─┘
                                                 │
                          ┌──────────────────────┼──────────────────────┐
                          │                      │                      │
               Office Roaming           WKD / VKS             Well-known URL
               Settings (32 KB)         key lookup             org config
               (private key,            (network)              (network)
               public key,
               keyring,
               org override)
```

The five modules in `js/pgp/` have a strict dependency direction:

```
pgp-core.js        ← Only file that imports openpgp.min.mjs directly
key-storage.js     ← Only file that calls Office.context.roamingSettings
keyring.js         ← calls key-storage + pgp-core
key-discovery.js   ← calls keyring + pgp-core + wkd.js
org-config.js      ← calls key-storage + key-discovery
```

Page scripts (`MessageRead.js` etc.) import from the modules above and from
Office.js.  No page script imports Office.js internals from another page script.

---

## Security model

### Key storage
The private key is **never stored in plaintext**.  It is stored in armored
format, encrypted with AES-256 using the user's passphrase (standard OpenPGP
S2K + symmetric cipher).  Only the encrypted blob is written to Office roaming
settings; the plaintext private key material exists in browser memory only
during the brief window of a single encrypt/decrypt/sign operation.

### Passphrase handling
The passphrase unlocks the private key once per session.  The **unlocked key
object** is held in browser memory for up to 15 minutes of inactivity, then
discarded automatically.  The passphrase itself is **never retained** after the
unlock step — only the derived in-memory key object is cached.

The session can be locked at any time with the **Lock** button in the read pane.
Navigating away from a message or closing the task pane also clears the cache
because the in-memory state is not persisted to sessionStorage or any other
durable store.

### Key discovery trust
Keys discovered automatically from WKD or VKS are shown with their source
before the user can save them.  VKS keys (keys.openpgp.org) have had their
email addresses verified by the owner.  WKD keys are authoritative for the
domain that published them.

**Important:** Even verified keys should have their fingerprints confirmed
out-of-band (phone call, Signal, in-person) before sending truly sensitive data
to a new contact.

### Scope of encryption
The add-in encrypts the **HTML content** of the message body (preserving
formatting) and replaces it with PGP armor.  When the recipient decrypts, the
original HTML is recovered and rendered in a sandboxed iframe, where scripts
can't run and remote images stay hidden until the user chooses to show them.  Subject lines,
sender/recipient headers, and message metadata are **not** encrypted (this is a
fundamental limitation of OpenPGP applied to email; metadata encryption requires
a different transport layer entirely).

---

## Deployment

### 1. Host the web app

The `web/` folder is a static web app — no server-side code, no database.
Host it on any HTTPS-enabled server.

---

#### Option A: GitHub Pages (recommended — no infrastructure needed)

This repository includes a ready-to-use GitHub Actions workflow
(`.github/workflows/deploy-pages.yml`) that publishes the add-in automatically
on every push to `main`/`master`.

**One-time setup:**

1. Push the repository to GitHub (public or private — Pages works for both).
2. Go to your repository's **Settings → Pages**.
3. Under *Build and deployment*, select **GitHub Actions** as the source.
4. Push any commit to `main`; the workflow runs and your Pages URL appears in
   the Settings → Pages panel, e.g.:
   ```
   https://<your-org-or-username>.github.io/<repo-name>/
   ```
5. Update the manifest (see step 2 below) with that URL.

> **HTTPS is automatic** — GitHub Pages always serves over HTTPS.

---

#### Option B: Azure Static Web Apps

Drag and drop the `web/` folder into the Azure portal,
or connect it to the repository for automatic deployment.  Free tier available.

#### Option C: SharePoint

Host the folder as a SharePoint App Page.  Useful for organizations that want
the add-in files inside their Microsoft 365 tenant.

#### Option D: IIS / Apache / Nginx

Copy the folder to a virtual directory configured for HTTPS.

> HTTPS is **required** in all cases.  Office add-ins will not load over plain HTTP.

---

### 2. Update the manifest

The manifest in this repository is pre-configured to point at the GitHub Pages
deployment for this project (`https://pgp-outlook.ruscaltech.com`).
If you fork the project or host the `web/` folder elsewhere, open
`manifest/manifest.xml` and update every URL accordingly.  Do **not** include a
trailing slash:

```xml
<!-- Example: update all resource URLs for a fork -->
<bt:Url id="messageReadTaskPaneUrl"
        DefaultValue="https://your-org.github.io/your-repo/MessageRead.html"/>
```

A quick way to do all substitutions at once (Linux / macOS):

```bash
sed -i 's|https://pgp-outlook.ruscaltech.com|https://your-org.github.io/your-repo|g' \
    manifest/manifest.xml
```

Also replace the `<Id>` GUID with a freshly generated one so the manifest has
a unique identity in your tenant:

```xml
<Id>YOUR-NEW-GUID-HERE</Id>
```

Generate a GUID with `uuidgen` (Linux/macOS) or PowerShell's `[guid]::NewGuid()`.

### 3. Deploy the manifest

**Personal / testing:**
Outlook → Get Add-ins → My Add-ins → Custom add-ins → **+ Add from file** →
upload the XML.

**Enterprise (centralised deployment):**
Microsoft 365 Admin Center → Settings → Integrated Apps → Upload custom app.
Or use the `New-OrganizationAddIn` PowerShell cmdlet.

> **Admin note — auto-send permission escalation:** the auto-send feature
> requires the manifest's `ReadWriteMailbox` permission (a step up from
> `ReadWriteItem`), which Outlook shows a distinct, more visible consent
> description for. Re-deploying a manifest update that bumps this permission
> should be expected to require fresh admin re-approval in each tenant before
> auto-send will work anywhere, independent of when the manifest itself is
> re-uploaded.

That wizard also accepts a **link to a manifest file** instead of a manual
upload. This repository's CI publishes a rolling GitHub Release, tagged
`latest`, containing the current `manifest/manifest.xml` — updated
automatically whenever a push to `main`/`master` changes that file and the
test suite passes. Point the admin center at its stable download URL and it
will always reflect the current manifest, with no re-upload needed after
future changes:

```
https://github.com/<your-org-or-username>/<repo-name>/releases/latest/download/manifest.xml
```

(Only useful once you've updated the manifest for your own fork per step 2
above — the URL always serves *this repo's* current `manifest.xml`.)

---

## Organization configuration (company / legal key)

IT administrators can enable the company key feature — which automatically adds
a designated legal or compliance key to every encrypted message — by publishing
a small JSON file on their domain.

### Step 1: Create the config file

```json
{
  "companyKeyEnabled": true,
  "companyKeyRequired": false,
  "companyKeyEmails": ["legal@your-company.com"]
}
```

See `docs/company-config.example.json` for the full documented template.

| Field | Type | Default | Meaning |
|-------|------|---------|---------|
| `companyKeyEnabled` | boolean | `false` | Whether the company key feature is active |
| `companyKeyRequired` | boolean | `false` | If `true`, users cannot opt out per-message, and messages can't be encrypted while a company key can't be found. If `false`, they are encrypted without it and the user is told |
| `companyKeyEmails` | string[] | `[]` | Email addresses whose keys are added to every encryption |
| `hideSupportButton` | boolean | `false` | If `true`, hides the Ko-fi support button from the Key Management pane (a plain link; no third-party script is loaded) |
| `companyDecryptedExtensionPrefix` | string | `""` | Inserted before the extension of every decrypted attachment's filename, e.g. `"pgpDecrypted"` turns `report.xlsx` into `report.pgpDecrypted.xlsx`. Leave `""` (default) for no change; `null`/absent also means no change |

### Step 2: Publish it

Upload the file to your web server at one of the following paths (the add-in
tries them in order, using the first that returns a successful response):

```
Primary:  https://<your-email-domain>/.well-known/pgp-for-outlook-addin/company-config.json
Fallback: https://openpgpkey.<your-email-domain>/.well-known/pgp-for-outlook-addin/company-config.json
```

The add-in derives the URL from the signed-in user's email domain automatically.
For `alice@acme.com` it first tries
`https://acme.com/.well-known/pgp-for-outlook-addin/company-config.json`, then
`https://openpgpkey.acme.com/.well-known/pgp-for-outlook-addin/company-config.json`.

The fallback path lets organisations that already run a WKD server on
`openpgpkey.<domain>` co-locate the add-in config there without needing to
publish anything at the apex domain.

The file must be served without authentication.  If your add-in is hosted on a
different origin you may need to add a CORS header:

```
Access-Control-Allow-Origin: https://your-addin-host.example.com
```

### Step 3: Publish the company public key

The email address(es) in `companyKeyEmails` must have their PGP public keys
discoverable via **WKD** (preferred) or **VKS** (keys.openpgp.org).

If you set `companyKeyRequired`, publish the key via WKD on your own domain.
Encryption is blocked while a required key can't be found, so with a key that is
only on keys.openpgp.org, an outage there stops everyone in your organization
from encrypting.

### Fallback: manual override

If your org cannot host a well-known file, an admin (or the user themselves)
can set the org config manually via **Manage PGP → Organization Settings →
Manual Override → Save Override**.  This stores the config in the user's own
roaming settings and takes precedence over any well-known URL.

---

## First-run guide (for users)

### Initial setup

1. Open any email in Outlook and click **Manage PGP** in the ribbon.
2. Set up your key pair — choose one of:
   - **Generate New Key Pair** — choose ECC (recommended) or RSA-4096 for
     legacy compatibility, fill in your name, email, and a strong passphrase.
   - **Import Existing Key** — paste your armored private key block (from
     GnuPG, Kleopatra, Thunderbird, etc.), or click **Choose File…** to load
     it from a `.asc` file, then enter its passphrase to verify. Any OpenPGP
     key type is accepted (RSA, ECC, DSA/ElGamal).
3. Click **Copy Public Key** and share it with contacts who need to send you
   encrypted mail (email it, upload to [keys.openpgp.org](https://keys.openpgp.org),
   or publish via WKD).
4. Optionally, go to **Personal Preferences** and enable **Sign encrypted
   messages by default** if you want signing on for every message without
   toggling it each time.

If you imported an old DSA/ElGamal key, signing is turned off, because
recipients using this add-in would see its signatures as invalid. To sign, click
**Add Modern ECC Subkeys** in Manage PGP, then share your updated public key.
Encrypting works either way, and old mail still opens.

### Adding a contact's key

1. In **Manage PGP → Contacts' Keyring**, type the contact's email and click
   **Find** — the add-in checks WKD and keys.openpgp.org automatically.
2. If their key is found, verify the fingerprint with them out-of-band, then
   click **Save to Keyring**.
3. If no key is found, ask them to send you their public key and click
   **Import** to paste it in.

### Encrypting a message

1. Compose a new message and add recipients normally.
2. Click **Encrypt** in the ribbon.
   - The add-in always re-checks the To/CC fields the moment you click Encrypt,
     so a message sent immediately after **Encrypted Reply** pre-fills
     recipients still resolves them correctly — you don't need to click into
     the field first.
3. The pane shows key status for each recipient.  Resolve any missing keys.
4. Optionally enable **Sign this message** (requires your passphrase at send
   time).  The toggle starts in the state you set in Personal Preferences and
   can be flipped for any individual message.
5. Click **Encrypt Message** and enter your passphrase if signing is enabled.
   - If the message contains **inline images** (e.g. pasted from the clipboard),
     a warning appears. On **Outlook on the web** you can click **Convert to
     Regular Attachments** to move them automatically. On **Outlook desktop**
     the Office API does not expose pasted images, so you must save the image
     to disk, remove it from the body, and re-attach it as a file before
     encrypting.
6. Click Outlook's normal **Send** button.

### Decrypting a message

1. Open the encrypted message and click **Decrypt** in the ribbon.
2. Enter your passphrase — the decrypted content appears in the task pane.
3. For `.pgp` attachments, click **Decrypt & Download** next to each file.

### Replying encrypted

After decrypting, the **Encrypted Reply** section appears at the top of the
task pane (above the decrypted content):

- **Reply All** — opens a new compose window addressed to the sender and all
  other original recipients, with a `Re:` subject and the decrypted message
  quoted (including sender name and original send time).
- **Reply Sender** — same, but addressed to the sender only.

On desktop/OWA, click **Encrypt** in the ribbon before sending.  On mobile,
use the in-pane compose area that opens when you tap either button.

For a very large decrypted message, both buttons instead open Outlook's own
native reply (proper threading) and insert the decrypted content into it
automatically. On classic Outlook for Windows this normally completes on its
own within a few seconds; if you see a notification offering to "Insert
decrypted reply," click it to finish.  If neither completes in time, a
second, plain-text-quoted reply window opens as a fallback — close whichever
one you don't need.

---

## Roadmap

Recommended enhancements not yet implemented, roughly in priority order:

### High priority

**Key expiration**
`generateKeyPair()` currently creates keys with no expiration.  Best practice
is a 2-year default.  Add a date picker to the generate form and pass
`keyExpirationTime` to `openpgp.generateKey()`.

**Revocation certificate**
When generating a key pair, immediately generate a revocation certificate and
prompt the user to save it.  If the private key is ever compromised, the cert
can be uploaded to keyservers to invalidate the key.

### Medium priority

**One-click public key import from message body**
When the read pane detects a `public-key` type in the message body, show an
**Import to Keyring** button alongside the existing instructions.

**Key refresh**
Periodically re-fetch contact keys from WKD/VKS to pick up revocations and
replacements.  A staleness threshold of ~7 days, checked silently on pane open,
would cover most use cases.

**Multiple UIDs per key**
OpenPGP keys can carry multiple email addresses.  The current keyring uses a
single email as the lookup key.  A fuller implementation would index by
fingerprint and maintain a multi-email reverse index.

### Lower priority

**Inline image conversion on Outlook desktop**
The Office.js `getAttachmentsAsync()` API does not expose clipboard-pasted
inline images in Outlook desktop (Win32 / Mac).  The add-in detects the broken
`cid:` reference in the body HTML and warns the user, but cannot read the image
data to re-attach it programmatically.  A future solution could use the
Microsoft Graph API (with delegated mail permissions) to retrieve the inline
attachment bytes and re-upload them — but this requires an OAuth token exchange
outside the scope of the current task-pane-only architecture.

**Test suite**
Implemented: a Vitest suite in `tests/` covering `pgp-core.js` (real crypto round trips — multi-recipient, unicode, empty string, RSA-4096; tampering and wrong-key failure modes; legacy DSA+ElGamal key support via a real fixture key, including `hasWeakEncryptionKey`/`hasModernSubkeys`/`addModernSubkeys`/`extractPublicKey`), `key-storage.js` (including its `saveAsync` failure path), `keyring.js`, `key-discovery.js`, `org-config.js`, `session-cache.js`, and `wkd.js` (`encodeZBase32` plus `lookup()`'s advanced/direct URL fallback and error handling) — no DOM required, run with `npm test` (or `npm run test:coverage` for a v8 coverage report, currently ~97% for these files). Wired into CI (`.github/workflows/deploy-pages.yml`) as a gate before the GitHub Pages deploy; the coverage report is uploaded as a workflow artifact for visibility (not a gate).
Still outstanding: integration tests for the compose/read/key-management task panes using Office mock libraries and a DOM environment (jsdom), and the SHA-1-self-signature legacy-key retry path specifically (narrower than before — the ElGamal/DSA weak-key rejection path is now covered).

**Audit log**
For compliance environments, log encryption/decryption events (which keys,
which user, timestamp) to a company endpoint configurable via the org config.

---

## Development

### Prerequisites

- Any HTTPS-capable local development server
- A Microsoft 365 developer account
  ([free via M365 Developer Program](https://developer.microsoft.com/microsoft-365/dev-program))

### Run locally

The web app has no build step — it is plain HTML/CSS/ES modules.

```bash
# Install a dev server with self-signed HTTPS certs
npm install -g office-addin-dev-certs http-server
office-addin-dev-certs install

# Serve the web app — http-server's --ssl flag looks for cert.pem/key.pem in
# the current directory by default, not the certs office-addin-dev-certs just
# installed, so point at those explicitly (otherwise: "Could not find
# certificate cert.pem"):
http-server web --ssl --cert "$HOME/.office-addin-dev-certs/localhost.crt" --key "$HOME/.office-addin-dev-certs/localhost.key" --port 3000
```

PowerShell equivalent for the last command:
```powershell
http-server web --ssl --cert "$env:USERPROFILE\.office-addin-dev-certs\localhost.crt" --key "$env:USERPROFILE\.office-addin-dev-certs\localhost.key" --port 3000
```

Update the manifest to point at `https://localhost:3000/`, then sideload it in
Outlook following
[Microsoft's sideloading guide](https://docs.microsoft.com/en-us/office/dev/add-ins/testing/test-debug-office-add-ins).

---

## Dependencies

| Library | Version | License | Purpose |
|---------|---------|---------|---------|
| [OpenPGP.js](https://openpgpjs.org/) | 6.3.3 | LGPL-3.0 | All cryptographic operations |
| [wkd-client](https://github.com/wiktor-k/openpgp-wkd) | bundled | LGPL-3.0 | WKD key lookup |
| [Office.js](https://docs.microsoft.com/en-us/javascript/api/overview/outlook) | CDN | MIT | Outlook add-in API |

---

## License

Copyright (C) 2025 Ruscal Technologies.
This project is licensed under the [GNU Affero General Public License v3.0](LICENSE) (AGPL-3.0).

In brief: you may use, modify, and distribute this software, but any modified
version — including one run as a network service — must also be released under
the AGPL-3.0 with source code made available.  See the [LICENSE](LICENSE) file
for the full terms.

Third-party dependencies are under their own licenses (see the Dependencies
table above).

## AI Assistance

Documentation and code review for this project may have been assisted by
[Claude Code](https://claude.ai/code) (Anthropic).  All content is the
property of Ruscal Technologies.

---

[![ko-fi](https://ko-fi.com/img/githubbutton_sm.svg)](https://ko-fi.com/R6R61WMZMW)
