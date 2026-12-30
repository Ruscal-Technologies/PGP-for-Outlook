# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project overview

A Microsoft Outlook add-in (MailApp) that provides end-to-end PGP encryption in Outlook web, desktop, and mobile. It is a **zero-build-step** static web app — plain HTML/CSS/ES modules served over HTTPS. There is no bundler and no transpilation step; npm is used only for tests and to obtain OpenPGP.js (see "Updating OpenPGP.js" below).

## Local development

```bash
# One-time: install a dev HTTPS server and trust its self-signed cert
npm install -g office-addin-dev-certs http-server
office-addin-dev-certs install

# Serve the add-in — http-server's --ssl flag defaults to looking for
# cert.pem/key.pem in the current directory, NOT the certs office-addin-dev-certs
# just installed, so those must be pointed to explicitly or the server fails
# with "Could not find certificate cert.pem":
http-server web --ssl --cert "$HOME/.office-addin-dev-certs/localhost.crt" --key "$HOME/.office-addin-dev-certs/localhost.key" --port 3000
```

PowerShell equivalent for the last command:
```powershell
http-server web --ssl --cert "$env:USERPROFILE\.office-addin-dev-certs\localhost.crt" --key "$env:USERPROFILE\.office-addin-dev-certs\localhost.key" --port 3000
```

Update `manifest/manifest.xml` to point at `https://localhost:3000/`, then sideload it in Outlook following Microsoft's [sideloading guide](https://docs.microsoft.com/en-us/office/dev/add-ins/testing/test-debug-office-add-ins). Sideloading (not installing from Microsoft Marketplace/the Office Store) is Microsoft's own documented method for testing event-based-activation features (see `web/ReplyHandoffRuntime.js`) locally — it works on classic Outlook Windows, new Outlook Windows, web, and Mac.

### Tests

A Vitest suite in `tests/` covers the shared business-logic modules in `web/js/pgp/*.js` plus `web/js/wkd.js` — crypto round trips including multi-recipient, empty-string, unicode, and RSA-4096 (`pgp-core.js`), tampering/wrong-key failure modes (corrupted ciphertext, decrypting with a non-recipient key, malformed armor), legacy DSA+ElGamal key support (`hasWeakEncryptionKey`, `hasModernSubkeys`, `addModernSubkeys`, `extractPublicKey`) against a real fixture key in `tests/fixtures/`, storage (`key-storage.js`, mocked `Office.context.roamingSettings`, including its `saveAsync` failure path), the contact keyring (`keyring.js`), key discovery precedence and fallbacks (`key-discovery.js`, mocked WKD/fetch), org config parsing and merging (`org-config.js`, mocked fetch), the in-memory session cache/timeout (`session-cache.js`, fake timers), and `wkd.js`'s `lookup()` (advanced/direct URL fallback, hashing, error handling — mocked fetch, real WebCrypto). Run it with:

```bash
npm ci
npm test              # vitest run
npm run test:watch
npm run test:coverage # adds a v8 coverage report (text + html + lcov in coverage/)
npm run test:browser  # recorded OpenPGP.js checks in headless Edge/Chrome (Node 22+)
npm run test:gnupg    # GnuPG opens what the add-in writes (needs gpg)
```

Coverage is scoped to `web/js/pgp/**` + `web/js/wkd.js` (see `vitest.config.js`) — it's currently ~97% statements/~97% functions for those files, reported for visibility only, with no enforced threshold (see gaps below for why a hard gate would be misleading right now).

**Known gaps** (not covered — see the "Scope decision" reasoning in the PR that added the suite): the four Office.js UI entry points (`MessageCompose.js`, `MessageRead.js`, `KeyManagement.js`, `Functions/FunctionFile.js`) plus the `DecryptedPopup.js` dialog page — these execute `Office.onReady()` against real DOM element IDs and need a DOM environment plus a fuller Office.js mock to test properly. Narrow exceptions, all using plain object stubs for `Office`/`document`/`window` rather than a real DOM, since these are pure decision/rendering logic that don't touch the rest of either file's `Office.onReady`-gated setup: `tests/message-read-popout.test.js` and `tests/decrypted-popup.test.js` unit-test `handleDialogOpenFailure` (exported from `MessageRead.js`) and `renderPayload` (exported from `DecryptedPopup.js`) directly; `tests/message-read-reply-body.test.js` unit-tests `buildQuotedReplyHtml` (exported from `MessageRead.js`) with a hand-rolled `DOMParser` stub; `tests/message-read-native-reply-handoff.test.js` unit-tests `openNativeReplyWithHandoff` (also exported) with plain-object `Office`/`document` stubs; `tests/message-read-reply-button-wiring.test.js` asserts the reply-button labels and wiring directly against the `web/MessageRead.html`/`.js` source text, needing no `Office`/`document` stub at all; `tests/message-compose-decrypt.test.js` unit-tests `refreshComposeButtons`/`handleDecrypt` (both exported from `MessageCompose.js`) the same way, with plain-object `Office`/`document` stubs and no real DOM; the same file's `describe('auto-encrypt on pane load', ...)` and `describe('auto-send after auto-encrypt', ...)` blocks cover `maybeAutoEncrypt()`/`handleAutoEncrypt()`/`maybeAutoSend()` (none exported except a `maybeAutoEncrypt as maybeAutoEncryptForTest` test-only alias) the same way. `tests/message-compose-send-safety.test.js` covers the pre-send checks and pasted-key handling by booting the real `MessageCompose.html` markup under jsdom against a stateful fake Outlook item. `tests/message-compose.test.js` and `tests/reply-handoff-runtime-core.test.js` are the other exceptions to "no real DOM": between them they unit-test `stripPgpArmorBlock`/`pickSpliceMarker`/`armReplyHandoffListener` (all in `web/js/pgp/reply-handoff-runtime-core.js`, re-exported from `MessageCompose.js` for backward compatibility — see "Reply / Reply All quoting" below), which parse/mutate/re-serialize HTML via `document.createElement('div').innerHTML`, and the reply-handoff `BroadcastChannel` flow end-to-end — both run under a real DOM (`// @vitest-environment jsdom`, `jsdom` devDependency, per-file override of this repo's default `environment: 'node'`) rather than a hand-rolled stub, since a hand-rolled fake DOM risks subtly diverging from real HTML parsing/serialization semantics for exactly the function whose correctness matters most here. `tests/reply-handoff-channel.test.js` covers `getReplyHandoffChannelName`/`HANDOFF_PENDING_MARKER` directly (plain Node, no DOM needed). Also not covered: the three event-based-activation entry points added for #22 — `web/ReplyHandoffRuntime.html`/`.js`, `web/Functions/ReplyHandoffRuntime.classic.js`, and `web/ReplyHandoffPane.js` — none of which have any automated test coverage at all. All three are thin Office.js glue around the already-tested `armReplyHandoffListener()` core (or, for the classic file, plain string/callback logic with no shared module to test against, per its own no-ES-modules constraint); their actual behavior (does the event fire, does the notification post and gate correctly, does the pane open/splice/close) can only be verified by live sideload testing, which is how #22 was actually validated — see that PR's description for what was manually confirmed on classic Outlook Desktop specifically. On every pull request, `.github/workflows/tests.yml` runs `npm test`, `npm run test:browser` and `npm run test:gnupg`. The browser check replays `tests/fixtures/openpgp-compat/` through the real `pgp-core.js` in the runner's own Edge, because browser crypto differs from Node's; it covers crypto and hostile message HTML, not Office.js or the panes. The GnuPG check has GnuPG open messages (including with hidden recipients) and attachments the add-in writes, and verify their signatures, since the other tests only show that OpenPGP.js can read its own output. On pushes to `main`, CI (`.github/workflows/deploy-pages.yml`) runs `npm run test:coverage` in the `build` job before packaging/deploying, uploading the coverage report as a workflow artifact — a failing test blocks the GitHub Pages deploy; coverage itself is not a gate.

## Regenerating icons

```bash
pip install Pillow
python generate_icons.py
```

Outputs PNG files to `web/images/` at all required sizes. There are four icon families: `Icon*` (group button), `IconEncrypt*`, `IconDecrypt*`, `IconKeys*`. Sizes generated: 16, 32, 64, 80, 128, 192 px. The 128 px variant (`Icon128.png`) is required by AppSource for `HighResolutionIconUrl` in mail add-ins.

## Architecture

The add-in has four entry points in `web/`:

| File | Purpose | Office API requirement |
|------|---------|----------------------|
| `MessageCompose.html/.js` | Encrypt/decrypt outgoing messages, manage recipient keys | Mailbox 1.5 min; attachment encryption gates on `_has18` (1.8) at runtime |
| `MessageRead.html/.js` | Decrypt incoming messages, verify signatures | Mailbox 1.5 min; attachment decrypt gates on `_has18` (1.8); sender info gates on `_has17` (1.7) |
| `KeyManagement.html/.js` | Key generation, import, export, contacts keyring, org settings, Ko-fi support link (hidden by `hideSupportButton` org config); personal preferences including auto-encrypt/auto-send; links to the online User's Guide | Mailbox 1.1 |
| `Functions/FunctionFile.html/.js` | UI-less ribbon action host | Mailbox 1.1 |

`web/DecryptedPopup.html/.js` is a fifth page, but not a ribbon/task-pane entry point — it's a dialog spawned by `MessageRead.js`'s "Pop Out" button via `Office.context.ui.displayDialogAsync` (Mailbox 1.4+), receiving the decrypted payload over a same-origin `BroadcastChannel` rather than Office's `Dialog.messageChild` (which needs Mailbox 1.9). Below 1.4, if `BroadcastChannel` is unavailable, or if the dialog opens but its handshake never completes / it reports its own failure / it closes unexpectedly, `MessageRead.js` falls back to the legacy `window.open()`-based `openDecryptedPopup()` — see `triggerPopoutFallback()`, the single chokepoint all of those failure signals funnel through. On mobile the "Pop Out" button is hidden entirely (mobile WebViews block `window.open()`), so neither path is reachable there.

Three more non-ribbon pages exist for the reply-handoff feature (see "Reply / Reply All quoting" → "Event-based activation" below for the full picture):
- `web/ReplyHandoffRuntime.html`/`.js` — the browser-runtime `OnNewMessageCompose` event handler (web/new Outlook Windows/new Mac UI). Currently a no-op stub; real logic deferred.
- `web/Functions/ReplyHandoffRuntime.classic.js` — the classic-Windows `OnNewMessageCompose` event handler, declared via the manifest's `<Runtimes>`/`<Override>` elements rather than a ribbon command.
- `web/ReplyHandoffPane.html`/`.js` — a dedicated minimal task pane, opened by that classic handler's notification action (also has its own `msgComposeReplyHandoffButton` ribbon control as a manual fallback).

All four main entry points import from the shared modules in `web/js/pgp/`. The strict dependency order (no reverse imports):

```
pgp-core.js                   ← sole importer of openpgp.min.mjs
key-storage.js                ← sole caller of Office.context.roamingSettings
keyring.js                    ← calls key-storage + pgp-core
key-discovery.js              ← calls keyring + pgp-core + wkd.js
org-config.js                 ← calls key-storage + key-discovery
session-cache.js              ← standalone (in-memory only, no imports from pgp/)
quoted-content.js             ← standalone (no imports) — shared by MessageRead.js and MessageCompose.js, which otherwise have no dependency on each other
untrusted-html.js             ← standalone (no imports) — the only place that parses or displays message HTML
reply-handoff-channel.js      ← standalone (no imports) — BroadcastChannel name derivation + HANDOFF_PENDING_MARKER
reply-handoff-runtime-core.js ← calls quoted-content.js + untrusted-html.js + reply-handoff-channel.js — shared reply-handoff listener/splice logic (MessageCompose.js's own listener + web/ReplyHandoffPane.js)
```

`pgp-core.js` is the only file that touches the OpenPGP.js library. All crypto goes through it.

### Updating OpenPGP.js

`web/js/openpgp.min.mjs` is an unmodified, committed copy of the npm package, so the web app still needs no build step. `package.json` pins the exact version under `dependencies`, which is what lets Dependabot raise alerts for it (a file on its own is invisible to Dependabot). To change the version:

```bash
npm run compat:generate   # FIRST: records what the outgoing version does
npm install --save-exact openpgp@<version>
npm run vendor            # copies it into web/js/
npm test
```

**Record fixtures before each upgrade, and commit them with it.** `scripts/generate-compat-fixtures.mjs` uses the version currently in `web/js/` to write `tests/fixtures/openpgp-compat/<version>.json`: throwaway keys, messages, attachments and signatures across key types, ciphers and failure cases, plus what the add-in did with each. `tests/openpgp-compat.test.js` replays every recorded version against the current code, so users' existing keys and mail keep working. If the upgrade is already in place (a Dependabot branch, say), run the generator from a checkout of `main` instead. Notes:

- Outcomes are coarse on purpose ("opens, signature valid", "refused"); error wording isn't compared. The shared checks are in `tests/helpers/compat-checks.js`; ones added there that need new recorded data only apply to later recordings.
- Never edit or regenerate a recorded file. If a different outcome is really wanted, add it with a reason to `ACCEPTED_CHANGES` in that helper. A stricter or looser result nobody asked for is a regression.
- Never put a real key in the generator.

`tests/vendored-openpgp.test.js` fails if the served copy differs from the installed package, so **a Dependabot PR for `openpgp` needs fixtures recorded from `main`, and `npm run vendor` run on its branch, before merging**. Never edit or reformat the copied files; `.gitattributes` keeps their line endings intact.

OpenPGP.js v6 is stricter than v5 about keys users already have. `pgp-core.js` deliberately keeps accepting keys without key flags, and signatures and encryption using the modern subkeys of a weak (DSA or RSA-1024) key upgraded with "Add Modern Subkeys"; signatures made by the weak key itself stay rejected. `tests/pgp-core-old-keys.test.js` covers this. Check it, and the release notes, before any major upgrade.

Message and attachment encryption also enable DEFLATE compression (`config.preferredCompressionAlgorithm`) to shrink the armored payload. This is a soft opt-in: OpenPGP.js only compresses when every recipient key's self-signature advertises support for it, silently falling back to uncompressed otherwise — so it's safe for legacy/stripped keys. Decompression is fully automatic on the decrypt side (the packet carries its own algorithm ID); no decrypt-side code or config is needed.

## Storage model

Everything persists in **Office roaming settings** (32 KB total cap, syncs across devices):

| Key | Content |
|-----|---------|
| `pgp_private_key` | Armored, passphrase-encrypted private key |
| `pgp_public_key` | Armored public key |
| `pgp_key_meta` | `{ name, email, fingerprint, keyId, created, expires, algorithm }` |
| `pgp_keyring` | `{ "email": "armored public key", … }` — contacts' keys |
| `pgp_org_override` | Manual org config override |
| `pgp_sign_default` | Boolean — user's default for the sign-messages toggle |
| `pgp_auto_encrypt` | Boolean — auto-encrypt once all recipients have a resolved key (defaults to false) |
| `pgp_auto_send` | Boolean — auto-send once auto-encryption succeeds (defaults to false; forced false whenever `pgp_auto_encrypt` is false) |
| `pgp_acknowledged_warnings` | `{ [warningKey]: true, ... }` — one-time warnings the user has confirmed (currently just the Encrypt & Send button's send-immediately confirmation). Cleared entirely by Manage PGP's "Reset All Warnings" button. |

Storage budget is tight: ~8–10 ECC contact keys fit comfortably. Call `estimateStorageUsage()` to warn users before hitting the limit. RSA-4096 keys are ~2–3× larger than ECC keys.

## Recipient resolution (MessageCompose.js)

`item.to.getAsync()` / `item.cc.getAsync()` / `item.bcc.getAsync()` only return recipients Outlook has *finished* resolving — a recipient that's still being resolved (e.g. right after "Encrypted Reply" pre-populates To/Cc, or moments after the user finishes typing) is silently omitted rather than returned in some partial state. There is no public Office.js API to force that resolution (no `checkNames()`/`resolveRecipients()` equivalent), so `getRecipientsAsync()` polls up to 5 times at 300ms intervals until two consecutive reads agree on the recipient count. `handleEncrypt()` calls `loadRecipients()` (which uses this polling read and re-runs key discovery for any newly-resolved recipient) as its first step, before unlocking the signing key or touching attachments, and aborts with a status message if any recipient still lacks a resolved key afterward. This prevents encrypting against a stale/incomplete recipient list when the user clicks Encrypt quickly.

## Session cache (`session-cache.js`)

The unlocked private key is held **only in the JavaScript heap** — never written to any persistent storage. Key facts:
- Each task pane (Compose / Read / KeyManagement) is a separate WebView with its own module scope; the cache is per-pane by design.
- Default timeout: 15 minutes of inactivity (no `getSessionKey()` calls). Every call resets the timer.
- The passphrase itself is never retained — only the derived in-memory key object is cached.
- `clearSessionKey()` is the programmatic lock.

## Manifest

`manifest/manifest.xml` is an XML-format Office add-in manifest (VersionOverrides 1.0). It targets `MailApp` type with a 2-tier Mailbox requirement: a legacy `<Requirements>` block pinned to 1.1 for the add-in to load at all, and a `DefaultMinVersion="1.5"` inside `VersionOverrides` for the ribbon/task-pane surface. Attachment encryption (1.8) and sender-info APIs (1.7) are feature-detected at runtime via `_has18`/`_has17` rather than gated in the manifest — see the entry-points table above. It also declares Office.js event-based activation (`<Runtimes>` + `<ExtensionPoint xsi:type="LaunchEvent">`, `OnNewMessageCompose`) and an extra `msgComposeReplyHandoffButton` ribbon control for the reply-handoff feature — see "Reply / Reply All quoting" → "Event-based activation" below for the full rationale. `DefaultMinVersion` deliberately stays at 1.5 rather than being bumped to 1.10 for this.

The manifest in the repo points to `https://pgp-outlook.ruscaltech.com`. When forking or self-hosting, replace every URL in the file and regenerate the `<Id>` GUID. The `<AppDomains>` section controls task-pane navigation only, **not** `fetch()`/XHR (which is governed by CORS on the target server).

**Every merge to `main` that changes what users get (`web/` or `manifest/`) needs its own new version**, in both manifest files, because merging deploys it. Format is `major.minor.release.build`: raise minor for new or changed behavior users will notice, release for fixes and library updates, and reset the numbers after it to 0. Changes only to tests, CI or docs keep the current version.

The root `<Version>` element must strictly increase on any change that will be re-imported through admin-managed deployment (Microsoft 365 admin center → Integrated Apps) — it rejects a re-upload whose version isn't higher than what's currently installed, even for manifest changes that don't touch functionality. `manifest/manifest.json` (the unified/JSON manifest used by the separate tag-triggered `v*` release, see below) is kept in sync with the same version number by convention, though its own schema/content is otherwise independent.

### Rolling "latest" release

`.github/workflows/deploy-pages.yml`'s `build` job publishes/updates a GitHub Release tagged `latest` containing only `manifest/manifest.xml`, whenever a push to `main`/`master` both changes that file (checked via `dorny/paths-filter`, comparing against the prior commit) and passes the test suite. This gives IT admins a stable import-by-URL target for Exchange Online / M365 admin center's Integrated Apps (`https://github.com/<org>/<repo>/releases/latest/download/manifest.xml`) that updates itself — distinct from the separate, tag-triggered (`v*`) release which bundles `manifest.json` + icons instead.

## Key discovery chain

`key-discovery.js` resolves a recipient email to a public key in this order:
1. Local keyring (`key-storage.js`)
2. WKD (Web Key Directory) — authoritative for the recipient's domain
3. VKS (keys.openpgp.org) — email-verified keys

Automatically discovered keys are always shown with their source before the user can save them. The company key (org config) is fetched via the same WKD→VKS chain.

## Organization config

IT admins publish a JSON file at:
```
https://<email-domain>/.well-known/pgp-for-outlook-addin/company-config.json
```
(fallback: `https://openpgpkey.<email-domain>/...`). See `docs/company-config.example.json` for the schema. The add-in fetches it anonymously and derives the URL from the signed-in user's email domain. A manual override stored in roaming settings takes precedence.

Key config fields: `companyKeyEnabled`, `companyKeyRequired`, `companyKeyEmails[]`, `hideSupportButton` (hides the Ko-fi donation link in the Key Management pane), and `companyDecryptedExtensionPrefix` (string, default `""`; when set, inserted before the extension of every decrypted attachment filename in `MessageRead.js`, e.g. `"pgpDecrypted"` turns `report.xlsx` into `report.pgpDecrypted.xlsx`; empty/`null`/absent leaves filenames unchanged).

**Company key:** `getCompanyKeysForMessage()` (`MessageCompose.js`) looks the key(s) up as part of every encryption; `fetchCompanyKeys()` caches only keys it found, so missing ones are retried. When `companyKeyRequired` is set, a missing key (or a policy that names no address) stops encryption before anything is changed, and a send retry of an already-encrypted message is checked for it too. When it is optional, encryption goes ahead and the status says which key was left out. Known gap: if `company-config.json` itself can't be fetched, the add-in can't tell that from an organization without one, so no policy applies.

## Signature results

`decryptMessage()` returns `valid` and `signerKnown`. `valid: false` with `signerKnown: false` means none of our keys made the signature, so it couldn't be checked: `MessageRead.js` shows "Signed, but not verified", not "Invalid signature", and warns more strongly when we do have a key for the sender but it isn't the one used. Decide this by comparing key IDs (`isSignerKnown()`), never by error text. With several signatures, one we have a key for is preferred.

A signature made by a DSA key itself always counts as invalid here, although GnuPG accepts it. So `MessageCompose.js` turns the sign toggle off, with a note, when `isSigningKeyTooWeak()` says the user's own key would sign that way (DSA or short RSA without modern subkeys). It does this before auto-encrypt or Encrypt & Send starts.

## Handling message HTML

Senders control message HTML completely, and the add-in's pages share an origin with the user's private key and passphrase. So:

- **Never** assign message HTML to `innerHTML` of an element made by the page's own `document` (handlers can run even while it is detached), or write it into a window. Use `web/js/pgp/untrusted-html.js`: `parseUntrustedHtml()` to read it, `showDecryptedHtml()` to display it, or `buildDecryptedDocument()` inside a sandboxed iframe. (`quoted-content.js` uses `DOMParser`, which is equally safe for reading.)
- Displayed content has two independent protections: an iframe `sandbox` without `allow-scripts`, and a policy placed before the message's first character. Remote images are blocked until the user clicks "Show images"; the fallback pop-out window has no such button. Replying quotes the message into Outlook's own compose window, where Outlook decides what loads.
- **Don't add a Content-Security-Policy to the add-in's own pages.** 1.2.0.0 had one that allowed only our files and `appsforoffice.microsoft.com`, and the panes never started for some users: depending on the Outlook version, Office.js loads `MicrosoftAjax.js` from `ajax.aspnetcdn.com` (which redirects elsewhere), so the hosts can't be listed reliably. A page opened outside Outlook doesn't show this, because Office.js only loads its host-specific files inside Outlook. `tests/untrusted-html.test.js` checks this, and that pages have no third-party or inline scripts.
- `npm run test:browser` gives hostile HTML to each of these places in a real browser and checks that nothing runs or loads. Add a case there for any new place that handles message HTML.

## Encryption scope

The add-in encrypts the **HTML body** of the message and replaces it with PGP armor. Subject lines, sender/recipient headers, and metadata are not encrypted (fundamental OpenPGP-over-email limitation). On decrypt, the original HTML is recovered and rendered in a sandboxed iframe.

Attachments are encrypted individually to `filename.ext.pgp`. Inline (clipboard-pasted) images in the body cannot be read by the Office API on Outlook desktop; the add-in detects the broken `cid:` reference and warns the user. On Outlook Web it can convert them to regular attachments automatically. On decrypt, `MessageRead.js` offers both per-attachment "Decrypt & Download" buttons and a "Save All" button that decrypts and downloads every PGP attachment on the message sequentially, prompting for the passphrase only once.

### Decrypting from Compose

Encrypting to your own public key is always done unconditionally alongside recipient/company keys (so the sender can read their own sent mail) — this also means the sender's own private key is always sufficient to reverse an encrypt performed from this add-in's own compose pane, regardless of which recipients were chosen. A "Decrypt" button (`refreshComposeButtons()`/`handleDecrypt()` in `MessageCompose.js`) appears whenever the compose body is currently PGP-armored, letting the user restore the original body and revert any `.pgp` attachments back to their originals so recipients, body, or attachments can be edited before re-encrypting (#25). Attachment reversal is best-effort per file: a `.pgp` attachment that fails to decrypt (e.g. hand-corrupted armor) is left alone and named in a warning status, without blocking the body restore or any other attachment. The decrypted file is added *before* the `.pgp` original is removed (not the reverse) — if `addFileAttachmentFromBase64Async` itself fails (quota, size limit, transient Office error), the original stays attached and the attachment is simply reported as failed, rather than being deleted with nothing to replace it.

### Encrypt & Send (one-click, ignores preferences)

A second compose-ribbon button, "Encrypt & Send", opens the same `MessageCompose.html` pane as the ordinary Encrypt button but with `?mode=encryptSend` appended to its URL (`manifest.xml`'s `composeEncryptSendTaskPaneUrl`) — Outlook has no shared runtime, so a UI-less ribbon function command can't reach into an already-open task pane's DOM or show the passphrase modal, and reusing this same pane is the only way to get both. `MessageCompose.js`'s `Office.onReady` detects the mode via `URLSearchParams(window.location.search)` and calls `runForceEncryptAndSend()` instead of `maybeAutoEncrypt()`.

Unlike auto-encrypt/auto-send (below), this button is entirely independent of the `pgp_auto_encrypt`/`pgp_auto_send` preferences — it always encrypts and sends, regardless of what's stored. It reuses two helpers extracted from the auto-encrypt/auto-send code specifically so all four flows (manual Encrypt, auto-encrypt, auto-send, Encrypt & Send) share the same tested primitives rather than duplicating logic: `waitForAllRecipientKeys()` (the wait/retry/give-up loop `maybeAutoEncrypt()` also uses) and `performSend()` (the `sendAsync()` call `maybeAutoSend()` also uses). Unlike `handleAutoEncrypt()`, `runForceEncryptAndSend()` calls `runEncrypt()` directly rather than through a pre-check-and-abort wrapper — since this is a deliberate, explicit click rather than a silent background trigger, `handleEncrypt()`'s normal interactive prompts (the inline-attachment Convert/Continue/Cancel choice, the attachment-removal confirmation on Mailbox <1.8) are expected to show, and the flow continues once the user resolves them. Sending itself still requires Mailbox 1.15 (`sendAsync`), checked live exactly like `maybeAutoSend()`; on an older host it encrypts and stops, telling the user to click Send themselves.

Because this button sends unconditionally — even for a user who never opted into (or saw the safety warning for) auto-send — clicking it shows a one-time inline confirmation ("Encrypt and send this message now?") the first time, persisted via a new generic `pgp_acknowledged_warnings` bucket in roaming settings (`key-storage.js`'s `hasAcknowledgedWarning`/`saveAcknowledgedWarning`/`resetAllAcknowledgedWarnings`) so it doesn't reappear on every subsequent click. Manage PGP's Personal Preferences section has a "Reset All Warnings" button that clears the entire bucket (not just this one key), so future one-time warnings can reuse the same mechanism. `runForceEncryptAndSend()` checks `hasKeyPair()` before ever showing that confirmation panel or touching the acknowledgment bucket — without this, a user with no key pair could confirm the one-time warning (permanently spending it) only to have the flow fail afterward with nothing to show for it, since there's no key to encrypt with.

This is deliberately lighter-weight than auto-send's two-toggle-plus-standing-warning gate: auto-send fires silently in the background once left on, so it needs to keep reminding the user it's active; Encrypt & Send is a distinct, explicitly-labeled button the user clicks in the moment they want this exact outcome, so a single acknowledgment (resettable in Manage PGP) is considered sufficient — the user is actively choosing the action each time, not being surprised by a standing preference.

### Pre-send checks (auto-send and Encrypt & Send)

Outlook leaves To/Cc, attachments and the body editable while the pane is encrypting, and Office.js cannot lock them. Both automatic-send paths therefore call `stopIfUnsafeToSend()` immediately before `performSend()`, and anything that can't be read back counts as unsafe (#32). There are two checks, because there are two different things to compare against:

- **Just encrypted by this pane** — `findChangeSinceEncryption(state)` compares the live message with the `state` that `runEncrypt()` returned: same To/Cc and same Bcc addresses (compared separately), the expected number of `.pgp` attachments, no unencrypted attachment except inline images the user chose to leave ("Continue"), and a body that is nothing but armor.
- **Already encrypted when Encrypt & Send was clicked** (a send retry) — the earlier encrypt may have happened in another pane session, so there is no `state`. `findProblemWithEncryptedMessage()` checks the message itself: body nothing but armor, every attachment `.pgp`, and `isMessageEncryptedToAll()` (`pgp-core.js`) confirming the armor's key IDs cover every current recipient. A retry with any Bcc recipient always stops, because hidden key IDs can't be checked (see below).

`runEncrypt()` holds the encrypt flow and returns `{ outcome, state }`; `handleEncrypt()` is a boolean wrapper around it. Only `ALREADY_ENCRYPTED` may lead to a send retry. **Never infer that from an armored body:** the body is replaced before attachments are encrypted, so a failed attachment leaves an armored body beside plaintext files. Likewise use `isEntirelyArmored()`, not `detectPgpContent()`, when deciding whether to send — the latter also matches plaintext typed above a quoted encrypted message.

`encryptAttachments()` adds each `.pgp` copy before removing the original, so a failed add can't lose the user's file. A short gap between the check and Outlook processing `sendAsync()` is unavoidable.

### Bcc recipients

`loadRecipients()` resolves keys for To, Cc and Bcc, marking Bcc entries `isBcc`; a Bcc recipient without a key blocks encryption like any other. OpenPGP messages normally list the key ID of everyone they are encrypted to, which would reveal Bcc recipients to To/Cc recipients. So whenever there is at least one Bcc recipient, the body and every attachment are encrypted with `{ hideRecipients: true }` (OpenPGP.js's `wildcard`), which blanks *all* key IDs — blanking only the Bcc one would mark it out. Recipients' software then tries each of its private keys. The number of keys, and each key's algorithm, remain visible, so a To/Cc recipient can still tell that extra keys were included, just not whose. Without Bcc, key IDs stay visible, for the best compatibility and so send retries can be checked.

### Auto-encrypt and auto-send (Manage PGP → Personal Preferences)

Two opt-in preferences (`pgp_auto_encrypt`, `pgp_auto_send` in `key-storage.js`; both default `false`) let a user skip clicking Encrypt (and, separately, Send) for the common case. Both are gated on a single human action — opening the compose pane's Encrypt view — not on any live per-keystroke event; there is no `RecipientsChanged` listener anywhere in this add-in.

`maybeAutoEncrypt()` (`MessageCompose.js`) runs once, immediately after the pane's initial recipient load, and only if `getAutoEncryptDefault()` is on. If not every recipient already has a resolved key, it shows a waiting status and re-runs `loadRecipients()` every 2 seconds — reusing the existing recipient/key-resolution logic outright rather than duplicating it — for as long as each pass makes forward progress (a new recipient appears, or a previously-keyless one gets a key). It gives up, with a status explaining why, the moment a pass produces the exact same recipient/key-found snapshot as the one before it; this needs no arbitrary invented timeout because `loadRecipients()` already fully awaits both Outlook's own recipient-resolution poll and the complete local→WKD→VKS key-discovery chain before returning.

Once eligible, `handleAutoEncrypt()` pre-checks the two interactive decision points inside `handleEncrypt()` — inline attachments needing the Convert/Continue/Cancel choice, and the attachment-removal confirmation on Mailbox <1.8 hosts — and aborts (leaves the message for manual encryption) if either would be needed, rather than deciding on the user's behalf. Signing is the one exception: if the sign-by-default preference is on and no session key is cached, the passphrase modal pops up automatically, exactly as a manual click would trigger it. `handleAutoEncrypt()` is a thin wrapper around the same `runEncrypt()` flow the manual button uses, at the cost of redundantly (but harmlessly, since both are idempotent) re-running `loadAttachments()`/`reconcileInlineAttachments()` a second time inside that flow's own steps.

`handleEncrypt()` guards against two concurrent runs via a module-level `_encryptInFlight` flag (set before any `await`, cleared in its `finally`): a manual click on the Encrypt button landing during the narrow window between `handleAutoEncrypt()`'s own pre-check and its call into `handleEncrypt()` no-ops instead of racing a second invocation over the same module-level recipient/attachment state. `loadRecipients()` also resets `_recipientResults` to `[]` when the To/Cc list is currently empty, rather than leaving a stale prior result in place — otherwise a caller checking "does everything in `_recipientResults` have a key" could see a no-longer-current recipient list as still valid.

`handleEncrypt()` returns a `boolean` — `true` only for the specific invocation that actually performed a successful encrypt, `false` for every other exit (skipped by the in-flight guard, cancelled, failed, or the already-encrypted bailout). `handleAutoEncrypt()` gates `maybeAutoSend()` on the underlying `runEncrypt()` outcome, never on ambient UI state like `el('status-bar').classList.contains('pgp-alert--success')` — the status bar is shared, module-wide state, so a call skipped by the in-flight guard could otherwise see a *different*, unrelated invocation's leftover success class and incorrectly conclude it succeeded. `handleEncrypt()`'s own recipient re-check also requires a non-empty `_recipientResults` explicitly (`.length === 0 || !...every(...)`), not just `.every(...)` alone — an empty array vacuously passes `.every()`, which would otherwise let a message whose To/Cc emptied out between the Encrypt click and this recheck proceed to encrypt (and, with auto-send on, send) to no external recipient at all, only the sender/company key.

The auto-encrypt wait loop's own retries merge each fresh `loadRecipients()` result with the recipient list as it stood immediately beforehand (`mergePreservingManuallyResolvedKeys()`, exported for testing), preserving any key that already existed before that poll if the fresh pass has none for the same email. This matters because a key the user manually pastes via the recipient list's own "paste key" action lives only in the in-memory `_recipientResults` array until explicitly saved to the keyring — `resolveRecipients()` has no way to know about it, so without this merge the wait loop's own periodic re-polling would silently discard a just-pasted key. `loadRecipients()` itself applies the same merge, limited to entries whose `source` is `'Pasted'`, so a pasted key also survives `handleEncrypt()`'s own re-check (#33); the recipient list's Refresh button clears `_recipientResults` first and so deliberately discards pasted keys.

Auto-send (`maybeAutoSend()`) fires only once `handleAutoEncrypt()` sees `runEncrypt()` report a genuine success for *that* call and the pre-send checks above pass — a *warning* status (e.g. a legacy-algorithm recipient key) does not block it, only a hard failure (or the call being skipped entirely by `_encryptInFlight`) does. It requires `Office.context.mailbox.item.sendAsync()`, which needs **Mailbox 1.15** — a materially newer requirement set than any other capability this add-in gates on — and the manifest's `<Permissions>` element was bumped from `ReadWriteItem` to `ReadWriteMailbox` to allow it (`manifest/manifest.json`, the unified manifest, already declared the equivalent `Mailbox.ReadWrite.User` permission and needed no change). Because roaming settings sync across devices, `maybeAutoSend()` calls `Office.context.requirements.isSetSupported('Mailbox', '1.15')` live at call time — not a cached module-level flag set once in `Office.onReady` (unlike `_has17`/`_has18`/`_has110`/`_has114` elsewhere in this file) — so a preference enabled on a 1.15-capable desktop can't silently fire on an older host the same user later composes from. `KeyManagement.js` is different: it does cache its own `_has115`, set once in its own `Office.onReady`, purely to gate the auto-send preference checkbox's visibility in the Manage PGP pane. The Manage PGP pane's auto-send checkbox is hidden entirely (not shown-but-disabled) wherever `_has115` is false, matching this add-in's existing `_has17`/`_has18`/`_has110`/`_has114` degradation pattern; it's also hidden whenever auto-encrypt itself is off. Saving preferences computes the *final* desired auto-send value up front — `autoEncryptDefault && checkbox.checked` when `_has115` is true (matching what's on screen), or whatever is already stored when it's false — and persists both preferences together via `saveAutoEncryptAndSendDefaults()`, a single atomic write (one `saveAsync()` call). This has to be one write, not two: `saveAutoEncryptDefault(false)` on its own force-clears auto-send as a side effect (correct and intended on a host that can show both checkboxes), so restoring the prior value via a *second*, separate `saveAsync()` call would leave a real gap — if that second save failed (a genuine, already-handled failure mode; every write function in `key-storage.js` propagates a roaming-settings sync/quota failure as a rejection), the first save's force-off would already be persisted remotely, permanently losing the value on a host that can't even render the auto-send toggle to let the user knowingly change it. Per Microsoft's own `sendAsync` docs, code meant to run after a *successful* send isn't guaranteed to execute (the add-in may already be torn down) — `maybeAutoSend()` shows no status before or during sending, matching this; a *failed* send is still reliably caught and shown as an error status.

**Permission-change rollout note:** bumping `<Permissions>` is a real, user/admin-visible escalation — Outlook shows a different consent description for `ReadWriteMailbox` than `ReadWriteItem` — and, consistent with this add-in's experience shipping event-based activation (see "Event-based activation (#22)" below), should be expected to require fresh admin re-approval per tenant before auto-send works anywhere, independent of when the code itself ships.

### Reply / Reply All quoting

The two reply buttons' DOM ids (`btn-reply-all-encrypted`, `btn-reply-sender-encrypted`, `web/MessageRead.html`) were renamed to match their own displayed labels ("Reply All" / "Reply Sender") after the *previous* ids (`btn-reply-encrypted` / `btn-reply-all-encrypted`, which predated a relabel and no longer matched what the buttons said on screen) caused the click handlers' `replyAll` boolean to be silently swapped twice — once when "fixed" for issue #20 by matching the boolean to the misleading old id name instead of the label. `tests/message-read-reply-button-wiring.test.js` asserts the HTML labels and the JS wiring directly against the source text, so a future copy-paste error in either file fails a test instead of shipping silently a third time.

**Normal-sized messages** (the common case): `MessageRead.js`'s reply buttons call `Office.context.mailbox.displayNewMessageFormAsync`/`displayNewMessageForm` with a quoted copy of the decrypted body as `formData.htmlBody`. Office.js caps `htmlBody` at 32 KB (32,768 characters) — confirmed to be the exact same cap on `Office.ReplyFormData.htmlBody` (used by `displayReplyForm`/`displayReplyAllForm`), so switching APIs alone would not raise it — and Outlook Classic enforces this synchronously, throwing `Sys.ArgumentOutOfRangeException` if exceeded. `buildQuotedReplyHtml()` (exported from `MessageRead.js`) keeps the quote under that limit: it returns `{ html, truncated }` — `html` unchanged and `truncated: false` when it fits; if the formatted HTML would exceed the limit it falls back to a plain-text quote (never truncates raw HTML, to avoid emitting unbalanced tags) and `truncated` is already `true` at that point — falling back to plain text is itself a real degradation (all formatting lost), even if the resulting plain text turns out short enough that no further cutting is needed; if even that is too large, it additionally truncates the text and appends a visible "[Original message truncated...]" notice. Callers branch on the `truncated` flag itself, not by searching `html` for the notice text — the decrypted message can legitimately *contain* that exact string (e.g. quoting an earlier reply that itself got truncated), which would make a substring check false-positive on an otherwise normal-sized message. Content formatting itself (HTML-vs-plain-text rendering, `<head><style>` preservation — see below) is delegated to the shared `web/js/pgp/quoted-content.js` module (`formatDecryptedContentAsHtml`/`formatDecryptedContentAsPlainTextHtml`).

Office also rejects a nested `<html>` tag inside `htmlBody`, so the HTML quote uses only `doc.body.innerHTML` from the decrypted document — but it explicitly carries forward any `<style>` block(s) from `<head>` too. Outlook Desktop's Word-based HTML export commonly relies on such a rule (e.g. `p.MsoNormal { margin:0 }`) to render single-spaced lines correctly; the decrypt preview iframe and pop-out window render the full document (`<head>` intact) so they're unaffected, but a bare `doc.body.innerHTML` would silently drop it, letting default browser paragraph margins reappear as extra blank lines in the reply compose window only.

**Large messages** (when `buildQuotedReplyHtml()` returns `truncated: true`): `handleReplyEncrypted()` instead calls `Office.context.mailbox.item.displayReplyForm({ htmlBody: HANDOFF_PENDING_MARKER })`/`displayReplyAllForm({ htmlBody: HANDOFF_PENDING_MARKER })` — `formData` is a required parameter of both APIs despite commonly being called with none, so *some* value is required to avoid a synchronous throw. The `ReplyFormData` **object** form is required here, not a bare string: confirmed live that passing the marker as a plain string inserts no visible text into the reply body on classic Outlook Desktop, despite Microsoft's own docs example showing exactly that usage (no documented or community-confirmed explanation found). `HANDOFF_PENDING_MARKER` (`web/js/pgp/reply-handoff-channel.js`) is used instead of an empty string specifically so the classic-Windows event handler (see below) can tell, from the body alone, that this particular reply was opened for a handoff — Outlook prepends it above its own native quote, letting Outlook build its native reply — proper `In-Reply-To`/`References` threading, recipients (self excluded from Reply All automatically), and "Re:" subject, all handled by Outlook itself. Outlook's native quote still shows the original message *as Outlook has it: PGP-armored*, since Outlook has no notion of decryption. `MessageRead.js` then hands the decrypted plaintext (captured into locals before starting, so a later reading-pane navigation/decrypt can't leak a different message's plaintext into an in-flight handoff) to the new compose window over a `BroadcastChannel`, repeating the broadcast every ~400 ms (since a message posted before the compose window's listener is ready is silently dropped, with no queueing for late subscribers) for up to `REPLY_HANDOFF_TIMEOUT_MS` (20 s — doubled from the original 10 s for extra breathing room on a resource-constrained system/connection, #22).

The channel name is derived from the message's `conversationId` (`getReplyHandoffChannelName()`, `web/js/pgp/reply-handoff-channel.js`, standalone/no imports so both sides can never derive it differently) rather than fixed — there is no way to control the new window's URL the way the pop-out dialog does, so there's nowhere to embed a per-instance token for it to read on load, and a single hardcoded name would let *any* same-origin script (BroadcastChannel is same-origin-wide, not scoped to just these two windows) passively collect every large-message reply's plaintext across the whole product. It uses the conversation ID directly (URI-encoded), not a hash of it — a fixed-width hash has a real collision probability at scale, which would make two unrelated conversations share a channel name and cross-talk (one conversation's plaintext spliced into, or leaked to, another's reply); the conversation ID itself isn't secret (anyone with message access already has it), so encoding it directly costs nothing and can't collide. If `conversationId` is missing, both sides fall back to a second scoping ID before giving up: `MessageRead.js` tries `item.internetMessageId` (available since Mailbox 1.1 — broader coverage than `conversationId` itself), and `MessageCompose.js` tries `item.inReplyTo` (Mailbox 1.14, gated behind a `_has114` check — "the internet message ID of the original message being replied to", i.e. the same value the read side computed). **Only if *neither* ID is available do both sides independently refuse the handoff entirely** rather than falling back to the shared base channel name (which would reintroduce the broad-exposure problem this whole scheme exists to avoid): `openNativeReplyWithHandoff()` (exported for testing) skips straight to the existing `displayNewMessageForm` path without even opening a native reply, and `setupReplyHandoffListener()` (also exported, with both `has110` and `has114` explicit parameters for testing) never subscribes at all. None of this is a secrecy boundary on its own, just a floor against the broadest, most trivial form of that exposure — see `MessageCompose.js`'s other mitigations below.

The listener/splice logic itself (`armReplyHandoffListener()`, `applyReplyHandoff()`, `stripPgpArmorBlock()`, `pickSpliceMarker()`) lives in `web/js/pgp/reply-handoff-runtime-core.js`, shared between `MessageCompose.js`'s own listener and `web/ReplyHandoffPane.js` (see "Event-based activation" below) so both provably run the same code. `armReplyHandoffListener()` only listens when the compose window is confirmed to be a reply (`getComposeTypeAsync()`, Mailbox 1.10+ — Office's `ComposeType` enum has only `Reply`/`NewMail`/`Forward`, no separate value for Reply All, so a plain reply and a reply-all report the same `composeType`; an ordinary new message or forward never listens at all; falls back to listening unconditionally on older hosts that can't be asked), and only for a bounded time (~24 s, kept proportionally ahead of `REPLY_HANDOFF_TIMEOUT_MS`) — a reply window that was never the target of an actual handoff (e.g. the user used Outlook's own Reply button on an encrypted-but-undecrypted message) stops listening after a short grace period rather than for the rest of its lifetime. `MessageCompose.js`'s exported `setupReplyHandoffListener(has110, has114)` is now a thin wrapper (`armReplyHandoffListener({ has110, has114, onStatus: showStatus })`) kept for its own pane's use and for existing tests — both params stay explicit (default: the real feature-detected flags) so every branch is directly testable. `armReplyHandoffListener()` also accepts an optional `requirePendingMarker` flag: when true, it bails out immediately with a clear "No pending decrypted reply to insert on this message" result unless `HANDOFF_PENDING_MARKER` is already in the body, rather than arming a listener that would otherwise silently time out after ~24s. `web/ReplyHandoffPane.js` (opened by the always-visible "Insert Decrypted Reply" ribbon button — Outlook has no supported way to dynamically hide/show an individual ribbon control in any host, confirmed against Microsoft's own docs: dynamic control visibility via `Office.ribbon.requestUpdate` is Excel/PowerPoint/Word-only and requires a shared runtime Outlook doesn't support at all) passes this as true. `MessageCompose.js`'s own call (armed automatically on every reply-compose-pane load, not tied to a button click) leaves it false, preserving its existing behavior. If a splice attempt fails, the listener stays open (rather than closing outright) so a later re-broadcast from `MessageRead.js`'s retry loop gets another chance to succeed before the timeout — only a *successful* splice closes the channel and stops listening. `applyReplyHandoff()` itself shows no status — it returns `{ success, message }` and the caller decides when to surface `message` (via `onStatus`), showing a failure warning only once rather than on every retry (a splice that fails once typically fails identically on every subsequent ~400ms re-broadcast for the full ~20s window, so re-showing it each time would flicker the status bar). An optional `onSettled(result)` callback fires once, on every settle path (ack, timeout, or an immediate skip like "not a reply"/"no scoping ID") — `MessageCompose.js` doesn't pass one (preserving its exact pre-extraction resolve-immediately-after-arming timing, since existing tests depend on it), but `web/ReplyHandoffPane.js` does, to decide when to close itself.

`stripPgpArmorBlock()` locates and removes the armor block by replacing it with an internal splitting marker, serializing the DOM once, then splitting the resulting HTML string on that marker (see its docblock for why, over reconstructing partial DOM structure by hand). Since the input is attacker-influenceable PGP message content, the marker isn't assumed unique on its own: `pickSpliceMarker()` checks the raw input first and falls back to a suffixed variant if the base marker already appears there, and the split result is validated to be exactly 2 parts before use — anything else (marker never landed in the output, or more copies of it turned up than expected) is treated the same as "armor not found" rather than risking a corrupted splice.

On receipt of a handoff, it reads its own current body via `item.body.getAsync` (already-open compose items write via `Body.setAsync`, which is capped at 1 MB — not the 32 KB `htmlBody` cap — since this is the one Office.js body-write path not bound by the constraint the whole large-message path exists to avoid), locates and removes the PGP armor block via the exported `stripPgpArmorBlock()` (walks a detached DOM the same way `MessageRead.js`'s `extractArmorFromHtml()` does — same `<pre>`/`<br>`/block-element handling — but tracks text-node offsets so the located range can be removed rather than only extracted; robust to the armor being split across sibling nodes, or wrapped in a `<pre>` the way this add-in's own `setBodyAsync()` sends it), and splices the formatted decrypted content in at that location. **Only once that splice is confirmed to have written successfully** does it ack — never before attempting it — because an ack sent early would make `MessageRead.js` treat the handoff as done and never trigger its own fallback below, leaving the user with a still-armored body and no backup window. If the armor block can't be found, or `getAsync`/`setAsync` throws, the body is left untouched, a warning status is shown, and (critically) no ack is sent.

If no ack arrives within the timeout — whether because the compose side never got the broadcast, isn't a reply, or the splice itself failed — `MessageRead.js` falls back to the **normal-sized-message path** above (`displayNewMessageForm` + `buildQuotedReplyHtml`, truncation and all). `openNativeReplyWithHandoff()` falls back to this path for four distinct reasons (`HandoffFallbackReason`, all handled by `openReplyComposeForm()`'s `handoffFallbackReason` parameter), and only two of them actually leave a second window open: a missing scoping ID and a `displayReplyForm`/`displayReplyAllForm` throw both happen *before* any native reply is opened, so the fallback becomes the only window and its warning says so; a `BroadcastChannel` construction failure and a handoff timeout both happen *after* the native reply already succeeded, so the fallback opens a genuine *second* window and its warning tells the user to close the other (still-blank/still-armored) one.

While a native-reply handoff from a given reading pane is in flight (between `displayReplyForm`/`displayReplyAllForm` succeeding and the handoff settling), that pane's Reply/Reply All buttons are disabled and a second click is refused with a status message (`_nativeReplyHandoffInFlight` in `MessageRead.js`) — this narrows, but does not eliminate, the case where two concurrent large-message replies on the same conversation cross-wire the shared conversation-scoped `BroadcastChannel`: it only guards against two attempts from the *same* pane, not two separate Outlook windows racing each other on the same thread.

#### Event-based activation (#22)

Everything above still depends on `MessageCompose.js`'s listener actually running — which, historically, only happened if the user manually opened this add-in's task pane inside the new reply window (Outlook never loads a task pane's JS just because a compose window exists). `manifest/manifest.xml` now also declares Office.js **event-based activation**: a `<Runtimes>` element plus an `<ExtensionPoint xsi:type="LaunchEvent">` registering `OnNewMessageCompose` (Mailbox 1.10), which fires automatically the instant *any* new compose window opens (New Mail, Reply, Reply All, or Forward) — no task pane required. `DefaultMinVersion` stays at 1.5 in that `VersionOverridesV1_1` node (bumping it would gate the whole node, including `MobileFormFactor`, behind 1.10) — hosts below 1.10 simply never fire the event, same graceful-degradation pattern as `_has110`/`_has114` elsewhere.

Two different runtime files back this, declared via the same `<Runtimes>` element:
- `web/ReplyHandoffRuntime.html`/`.js` — used by Outlook on the web, new Outlook on Windows, and new Mac UI (full browser runtime: modern JS, ES modules, `BroadcastChannel` all fine). **Not yet implemented beyond a no-op** — confirmed live that the event does not fire there via sideload even with the manifest genuinely active (ruled out a stale-sideload false negative); root cause unconfirmed, deferred.
- `web/Functions/ReplyHandoffRuntime.classic.js` — used by **classic** Outlook on Windows. Runs in Outlook's stripped-down "JavaScript-only runtime", confirmed live to have **neither `document` nor `BroadcastChannel`** — so unlike the browser-runtime file, it cannot receive or splice the decrypted payload itself. Must also avoid `async`/`await` and the ternary operator (both break the add-in on classic builds before ~April 2024 / Build 17425.20000) and `import`/ES modules (single flat file, nothing bundled) — see its own comments.

Every alternative for getting the payload into that restricted runtime was considered and ruled out: `Office.context.mailbox.item.sessionData` doesn't bridge across items (the original message and the new reply are two different items with separate `sessionData` stores, and it's compose-mode-only besides) and is capped at 50,000 characters on hosts ≤ Mailbox 1.15 anyway; `Office.addin.showAsTaskpane()`/`hide()` require `SharedRuntime`, which Outlook does not support at all (confirmed: "Shared runtimes aren't supported in Outlook" — each of task pane / function command / event-based task / dialog gets its own runtime); raw temp-file I/O isn't exposed to JS in either runtime (no `fs`-equivalent; the browser File System Access API needs a user gesture per call, so nothing can write or read one silently in the background).

The actual design: `ReplyHandoffRuntime.classic.js` posts an `Office.MailboxEnums.ItemNotificationMessageType.InsightMessage` notification (Mailbox 1.10) whose one supported action (`actionType: 'showTaskPane'` — passed as a plain string, not `Office.MailboxEnums.ActionType.ShowTaskPane`, since that enum may not be populated in this restricted runtime and an undefined-property access inside an async callback throws silently, uncatchable by the surrounding try/catch which has already returned by the time the callback runs) opens `web/ReplyHandoffPane.html`/`.js` — a **dedicated minimal pane** (its own `msgComposeReplyHandoffButton` ribbon control, also manually clickable as a fallback), deliberately separate from the full Encrypt/Decrypt pane so the user isn't shown unrelated recipient/sign UI for what should be a one-click action. Because opening a task pane this way is a real user gesture (clicking the notification's action), not a programmatic pane-open, it's unaffected by the `SharedRuntime` restriction above. That pane has a full browser runtime (a real `BroadcastChannel`), arms `armReplyHandoffListener()` exactly like `MessageCompose.js`'s own pane, and — once the handoff settles successfully — closes itself via `Office.context.ui.closeContainer()` (plain Mailbox 1.5, not `SharedRuntime`-gated; confirmed to be the same mechanism third-party add-ins like KnowBe4's Phish Alert Button use for an equivalent "submit, then auto-close" flow). It stays open on failure so the user can read why, rather than auto-closing and hiding the one signal that something needs attention.

The classic-Windows handler also gates its notification so it only appears on a reply this add-in actually opened for a handoff — not on every reply to every encrypted message. `HANDOFF_PENDING_MARKER` (`web/js/pgp/reply-handoff-channel.js`) is passed as the `htmlBody` of the `ReplyFormData` object given to `openNativeReplyWithHandoff()`'s `displayReplyForm`/`displayReplyAllForm` call instead of an empty string; the classic handler checks the reply body for that literal text (via `body.getAsync`) before posting anything, and `applyReplyHandoff()` strips it as part of the same splice that replaces the PGP armor. The marker deliberately contains no quotes or HTML-reserved characters, so a plain string search/removal is robust regardless of how either runtime (de)serializes it. `ReplyHandoffRuntime.classic.js` can't import `reply-handoff-channel.js` (no ES modules in its runtime), so it duplicates the literal string — `tests/reply-handoff-channel.test.js` asserts the two stay in sync.

This currently only fully closes the loop on **classic Outlook Desktop** — the browser-runtime file's real listener logic (for web/new Outlook/Mac) is deferred pending the `OnNewMessageCompose`-not-firing-there investigation above. `MessageCompose.js`'s own listener (armed only when the user manually opens the pane) remains the fallback for every platform: hosts below Mailbox 1.10, tenants that haven't yet re-approved the updated manifest (event-based add-ins require fresh admin consent on every manifest change, per Microsoft's docs — the whole add-in is blocked until re-approved, not just the new feature), or simply a user who gets there first on their own.

## Skill routing

When the user's request matches an available skill, invoke it via the Skill tool. The
skill has multi-step workflows, checklists, and quality gates that produce better
results than an ad-hoc answer. When in doubt, invoke the skill. A false positive is
cheaper than a false negative.

Key routing rules:
- Product ideas, "is this worth building", brainstorming → invoke /office-hours
- Strategy, scope, "think bigger", "what should we build" → invoke /plan-ceo-review
- Architecture, "does this design make sense" → invoke /plan-eng-review
- Design system, brand, "how should this look" → invoke /design-consultation
- Design review of a plan → invoke /plan-design-review
- Developer experience of a plan → invoke /plan-devex-review
- "Review everything", full review pipeline → invoke /autoplan
- Bugs, errors, "why is this broken", "wtf", "this doesn't work" → invoke /investigate
- Test the site, find bugs, "does this work" → invoke /qa (or /qa-only for report only)
- Code review, check the diff, "look at my changes" → invoke /review
- Visual polish, design audit, "this looks off" → invoke /design-review
- Developer experience audit, try onboarding → invoke /devex-review
- Ship, deploy, create a PR, "send it" → invoke /ship
- Merge + deploy + verify → invoke /land-and-deploy
- Configure deployment → invoke /setup-deploy
- Post-deploy monitoring → invoke /canary
- Update docs after shipping → invoke /document-release
- Weekly retro, "how'd we do" → invoke /retro
- Second opinion, codex review → invoke /codex
- Safety mode, careful mode, lock it down → invoke /careful or /guard
- Restrict edits to a directory → invoke /freeze or /unfreeze
- Upgrade gstack → invoke /gstack-upgrade
- Save progress, "save my work" → invoke /context-save
- Resume, restore, "where was I" → invoke /context-restore
- Security audit, OWASP, "is this secure" → invoke /cso
- Make a PDF, document, publication → invoke /make-pdf
- Launch real browser for QA → invoke /open-gstack-browser
- Import cookies for authenticated testing → invoke /setup-browser-cookies
- Performance regression, page speed, benchmarks → invoke /benchmark
- Review what gstack has learned → invoke /learn
- Tune question sensitivity → invoke /plan-tune
- Code quality dashboard → invoke /health
