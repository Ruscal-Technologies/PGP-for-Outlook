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

The `web/` folder is a static web app. It has no server-side code and no database.
Put it on a web server that uses HTTPS.

> HTTPS is **required** in all cases. Outlook does not load add-ins through HTTP.

---

#### Option A: GitHub Pages (recommended — no infrastructure needed)

This repository includes a GitHub Actions workflow
(`.github/workflows/deploy-pages.yml`). The workflow publishes the add-in
after each push to `main` or `master`.

**One-time setup:**

1. Push the repository to GitHub. The repository can be public or private.
2. In your repository, go to **Settings → Pages**.
3. Below *Build and deployment*, select **GitHub Actions** as the source.
4. Push a commit to `main`. The workflow starts.
5. When the workflow is complete, find your URL in **Settings → Pages**. For example:
   ```
   https://<your-org-or-username>.github.io/<repo-name>/
   ```
6. Put that URL in the manifest. Refer to "2. Update the manifest" below.

GitHub Pages always uses HTTPS.

---

#### Option B: Azure Static Web Apps

Drag the `web/` folder into the Azure portal. As an alternative, connect Azure to
the repository for automatic deployment. A free tier is available.

#### Option C: SharePoint

Host the folder as a SharePoint App Page. Use this option to keep the add-in
files in your Microsoft 365 tenant.

#### Option D: IIS / Apache / Nginx

Copy the folder to a virtual directory that uses HTTPS.

---

### 2. Update the manifest

The manifest in this repository uses the GitHub Pages site of this project
(`https://pgp-outlook.ruscaltech.com`). If you use that site, do not change the
manifest.

If you host the `web/` folder at a different address, do these steps:

1. Open `manifest/manifest.xml`.
2. Change each URL to your address. Do **not** put a slash at the end of your
   address.

   ```xml
   <!-- Example: update all resource URLs for a fork -->
   <bt:Url id="messageReadTaskPaneUrl"
           DefaultValue="https://your-org.github.io/your-repo/MessageRead.html"/>
   ```

   On Linux or macOS, this command changes all the URLs:

   ```bash
   sed -i 's|https://pgp-outlook.ruscaltech.com|https://your-org.github.io/your-repo|g' \
       manifest/manifest.xml
   ```

3. Make a new GUID. Use `uuidgen` on Linux or macOS, or `[guid]::NewGuid()` in
   PowerShell.
4. Put the new GUID in the `<Id>` element. The manifest must have a unique
   identity in your tenant.

   ```xml
   <Id>YOUR-NEW-GUID-HERE</Id>
   ```

### 3. Deploy the manifest

**For one person, or for tests:**

1. In Outlook, go to **Get Add-ins → My Add-ins → Custom add-ins**.
2. Click **+ Add from file**.
3. Upload the XML file.

**For an organization (centralized deployment):**

1. In the Microsoft 365 admin center, go to **Settings → Integrated Apps**.
2. Click **Upload custom app**.
3. Upload the XML file, or enter a link to the manifest file.

As an alternative, use the `New-OrganizationAddIn` PowerShell cmdlet.

**Link to the manifest file:** Use this link to always get the current manifest:

```
https://github.com/<your-org-or-username>/<repo-name>/releases/latest/download/manifest.xml
```

The link gives the manifest of the repository in the URL. If you use your own
fork, update the manifest in that fork first (step 2 above).

The CI workflow of the repository publishes this file in a GitHub Release with
the tag `latest`. It updates the file when a push to `main` or `master` changes the
manifest and the tests pass. You do not have to upload the manifest again.

> **Note for administrators — permission for automatic sending:** The automatic
> send feature needs the `ReadWriteMailbox` permission in the manifest. Earlier
> versions used `ReadWriteItem`, which gives less access. Outlook shows a
> different consent description for the new permission. After this change, an
> administrator in each tenant must usually approve the add-in again. Automatic
> sending does not work in a tenant before that approval.

---

## Organization configuration (company / legal key)

The add-in can encrypt each message to a company key also. This can be a legal
or compliance key. To use this feature, an IT administrator publishes a small
JSON file on the domain of the organization.

### Step 1: Create the config file

```json
{
  "companyKeyEnabled": true,
  "companyKeyRequired": false,
  "companyKeyEmails": ["legal@your-company.com"]
}
```

For the full template, refer to `docs/company-config.example.json`.

| Field | Type | Default | Meaning |
|-------|------|---------|---------|
| `companyKeyEnabled` | boolean | `false` | If `true`, the company key feature is on |
| `companyKeyRequired` | boolean | `false` | If `true`, users cannot turn off the company key for a message. If the add-in cannot find a company key, it does not encrypt the message. If `false`, the add-in encrypts the message without the missing key and tells the user |
| `companyKeyEmails` | string[] | `[]` | The add-in adds the keys of these email addresses to each encrypted message |
| `hideSupportButton` | boolean | `false` | If `true`, the Key Management pane does not show the Ko-fi support button. The button is only a link. It does not load a third-party script |
| `companyDecryptedExtensionPrefix` | string | `""` | The add-in puts this text before the extension of each decrypted attachment. For example, `"pgpDecrypted"` changes `report.xlsx` to `report.pgpDecrypted.xlsx`. If the value is `""`, `null` or absent, the name does not change |

### Step 2: Publish it

Upload the file to one of these addresses on your web server:

```
Primary:  https://<your-email-domain>/.well-known/pgp-for-outlook-addin/company-config.json
Fallback: https://openpgpkey.<your-email-domain>/.well-known/pgp-for-outlook-addin/company-config.json
```

The add-in gets the domain from the email address of the user. It tries the
primary address first, and then the fallback address. It uses the first address
that gives a successful response. For example, for `alice@acme.com` it tries:

1. `https://acme.com/.well-known/pgp-for-outlook-addin/company-config.json`
2. `https://openpgpkey.acme.com/.well-known/pgp-for-outlook-addin/company-config.json`

If you have a WKD server on `openpgpkey.<domain>`, you can put the file there.
Then it is not necessary to publish a file on your primary domain.

The web server must supply the file without authentication. If the add-in is on
a different origin, it can be necessary to add this CORS header:

```
Access-Control-Allow-Origin: https://your-addin-host.example.com
```

### Step 3: Publish the company public key

Publish a PGP public key for each email address in `companyKeyEmails`. Use
**WKD** (recommended) or **VKS** (keys.openpgp.org).

If `companyKeyRequired` is `true`, publish the key through WKD on your own domain.
The add-in cannot encrypt messages when it cannot find a required key. If the
key is only on keys.openpgp.org and that server is not available, no user in your
organization can encrypt.

### Fallback: manual override

If your organization cannot host the file, set the configuration in the add-in.
An administrator or the user can do these steps:

1. Open **Manage PGP** and go to **Organization Settings → Manual Override**.
2. Enter the settings.
3. Click **Save Override**.

Outlook keeps this configuration in the roaming settings of the user. The add-in
uses it instead of the file on your domain.

---

## First-run guide (for users)

### Initial setup

1. Open an email in Outlook and click **Manage PGP** in the ribbon.
2. Make a new key pair, or import a key pair that you have.

   **To make a new key pair:**
   1. Click **Generate New Key Pair**.
   2. Select ECC (recommended). Select RSA-4096 only if you must exchange mail
      with old software.
   3. Enter your name and your email address.
   4. Enter a strong passphrase two times.
   5. Click **Generate**.

   **To import a key pair:**
   1. Click **Import Existing Key**.
   2. Paste your armored private key block, or click **Choose File…** and select an
      `.asc` file. You can use a key from GnuPG, Kleopatra, Thunderbird or other
      OpenPGP software. The key type can be RSA, ECC or DSA/ElGamal.
   3. Enter the passphrase of the key and click **Import Key**.
   4. If the key is an old DSA/ElGamal key, the add-in shows a warning. Read it. To
      continue, click **I understand — import anyway**.
3. Click **Copy Public Key**.
4. Give the public key to the persons who will send you encrypted mail. You can
   send it by email, upload it to [keys.openpgp.org](https://keys.openpgp.org), or
   publish it through WKD.
5. If you want to sign all your encrypted messages, go to **Personal Preferences**.
   Set **Sign encrypted messages by default** to on, and click **Save Preferences**.

**If you import an old DSA/ElGamal key,** the add-in sets signing to off.
Recipients who use this add-in would see the signatures of that key as invalid.
You can encrypt messages and read old mail as before. To sign messages:

1. Click **Add Modern ECC Subkeys** in Manage PGP. A form opens.
2. Enter your passphrase and click **Add Modern Subkeys**.
3. Click **Copy Public Key**, and give the updated public key to your contacts.

### Adding a contact's key

1. In **Manage PGP → Contacts' Keyring**, enter the email address of the contact.
2. Click **Find**. The add-in looks for the key through WKD and on keys.openpgp.org.
3. If the add-in finds a key:
   1. Speak to the contact, for example by telephone. Do not use email for this check.
   2. Make sure that the fingerprint is correct.
   3. Click **Save to Keyring**.
4. If the add-in does not find a key:
   1. Ask the contact to send you their public key.
   2. Click **Import**. A form opens.
   3. Enter the email address of the contact again in the form.
   4. Paste the key and click **Save Key**.

### Encrypting a message

1. Write a new message and add the recipients.
2. Click **Encrypt** in the ribbon. The pane shows the key status of each recipient.
3. If a key is missing, add it. You cannot encrypt until each recipient has a key.
4. If you want to sign this message, set **Sign this message** to on. Your
   preference in **Personal Preferences** sets the initial position. A change here
   applies only to this message.
5. Click **Encrypt Message**. The add-in examines the recipients again before it
   encrypts.
6. If you sign the message, enter your passphrase when the add-in asks for it.
7. Click **Send** in Outlook.

**If the message contains inline images,** for example an image that you pasted, the
add-in shows a warning:

- **In Outlook on the web,** click **Convert to Regular Attachments**. The add-in
  moves the images for you.
- **In Outlook desktop,** the add-in cannot read pasted images. Do these steps
  before you encrypt:
  1. Save the image to your disk.
  2. Remove the image from the message.
  3. Attach the saved image as a file.

### Decrypting a message

1. Open the encrypted message and click **Decrypt** in the ribbon.
2. If the add-in asks for your passphrase, enter it. The task pane shows the
   decrypted message.
3. To open a `.pgp` attachment, click **Decrypt & Download** adjacent to the file.

### Replying encrypted

After you decrypt a message, the **Encrypted Reply** section shows at the top of
the task pane. It has two buttons:

- **Reply All** opens a reply to the sender and all the other recipients.
- **Reply Sender** opens a reply to the sender only.

The reply has a `Re:` subject. It includes the decrypted message, the name of the
sender and the time of the message.

**In Outlook desktop and Outlook on the web:**

1. Write your reply.
2. Click **Encrypt** in the ribbon, and then click **Encrypt Message**.
3. Click **Send**.

**In Outlook mobile,** write your reply in the task pane. Refer to "Outlook on iOS
and Android" above.

**If the decrypted message is very large,** the buttons open a standard Outlook
reply. The add-in then puts the decrypted text into that reply. In classic Outlook
for Windows, this usually occurs in a few seconds.

- If you see a notification with **Insert decrypted reply**, click it.
- If the text is not in the reply after approximately 20 seconds, a second reply
  window opens. It contains the message as plain text. Close the window that you do
  not need.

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
