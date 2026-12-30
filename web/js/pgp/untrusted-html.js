/**
 * untrusted-html.js
 * The only place that parses or displays HTML from a message. Senders control
 * that HTML completely, and anything it could run would run in the add-in's
 * own origin, next to the user's private key and passphrase.
 *
 * Standalone (no imports).
 */

/**
 * Parse HTML into a <div> for reading. Uses a separate document that isn't
 * displayed: there, unlike in a <div> created by the page's own document,
 * event handlers never run and images never load, even while detached.
 *
 * @param {string} html
 * @returns {HTMLDivElement}
 */
export function parseUntrustedHtml(html) {
  const div = document.implementation.createHTMLDocument('').createElement('div');
  div.innerHTML = html;
  return div;
}

/**
 * Build a document that shows decrypted HTML with nothing active in it and
 * nothing loaded from the network. Must be shown in a sandboxed iframe.
 *
 * The policy goes before the message's first character, so no content can come
 * ahead of it. The parser ignores the message's own doctype and <html>/<head>
 * tags after that, but keeps its styles.
 *
 * @param {string}  html
 * @param {boolean} [allowRemoteImages]
 * @returns {string}
 */
export function buildDecryptedDocument(html, allowRemoteImages = false) {
  const images = allowRemoteImages ? 'data: https: http:' : 'data:';
  return '<!DOCTYPE html><meta charset="UTF-8">' +
    '<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; ' +
    `img-src ${images}; style-src 'unsafe-inline'; font-src data:; form-action 'none'; base-uri 'none'">` +
    html;
}

/**
 * Whether the message seems to use remote images. Only decides whether to
 * offer showing them; blocking them doesn't depend on it.
 */
export function hasRemoteImages(html) {
  return /\b(?:src|srcset|background)\s*=\s*["']?\s*(?:https?:)?\/\/|url\(\s*(?:["']|&quot;|&#39;)?\s*(?:https?:)?\/\//i.test(html);
}

/**
 * Show decrypted HTML in a sandboxed iframe. Remote images tell the sender
 * when and where a message is read, so they load only if the user asks.
 *
 * @param {HTMLIFrameElement} frame  - Must have a sandbox attribute without allow-scripts
 * @param {HTMLElement|null}  notice - Shown when images were blocked; its button loads them
 * @param {string}            html
 */
export function showDecryptedHtml(frame, notice, html) {
  frame.srcdoc = buildDecryptedDocument(html);
  if (!notice) return;
  notice.classList.toggle('pgp-hidden', !hasRemoteImages(html));
  notice.querySelector('button').onclick = () => {
    notice.classList.add('pgp-hidden');
    frame.srcdoc = buildDecryptedDocument(html, true);
  };
}
