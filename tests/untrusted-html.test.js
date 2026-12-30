// @vitest-environment jsdom
// Whether hostile content is really contained can only be tested in a real
// browser; scripts/browser-check.mjs does that. These cover the rest.
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import {
  buildDecryptedDocument, hasRemoteImages, parseUntrustedHtml, showDecryptedHtml,
} from '../web/js/pgp/untrusted-html.js';

const imagePolicy = (html) => html.match(/img-src ([^;]*);/)[1];

describe('parseUntrustedHtml', () => {
  it('uses a document that is not displayed, and keeps the content as it was', () => {
    const html = '<style>p{margin:0}</style><p class="a">x<br>y</p>';
    const div = parseUntrustedHtml(html);
    expect(div.ownerDocument.defaultView).toBeNull();
    expect(div.innerHTML).toBe(html);
  });
});

describe('buildDecryptedDocument', () => {
  it('puts the policy ahead of everything in the message, and keeps its styles', () => {
    const doc = new DOMParser().parseFromString(
      buildDecryptedDocument('<!-- <head > --><html><head><style>p{margin:0}</style></head><body><p>x</p></body></html>'),
      'text/html',
    );
    expect(doc.head.children[1].httpEquiv).toBe('Content-Security-Policy');
    expect(doc.head.querySelector('style').textContent).toBe('p{margin:0}');
    expect(doc.body.innerHTML).toBe('<p>x</p>');
  });

  it('allows remote images only when asked', () => {
    expect(imagePolicy(buildDecryptedDocument('x'))).toBe('data:');
    expect(imagePolicy(buildDecryptedDocument('x', true))).toBe('data: https: http:');
  });
});

describe('hasRemoteImages', () => {
  it.each([
    '<img src="https://example.com/a.png">', "<img alt='' src = 'http://example.com/a.png'>",
    '<img src=//example.com/a.png>', '<td background="https://example.com/a.png">',
    '<p style="background:url(&quot;https://example.com/a.png&quot;)">', '<style>p{background:url(https://example.com/a)}</style>',
  ])('finds %s', (html) => expect(hasRemoteImages(html)).toBe(true));

  it.each(['<p>https://example.com</p>', '<a href="https://example.com">x</a>', '<img src="data:image/png;base64,AA==">'])(
    'ignores %s', (html) => expect(hasRemoteImages(html)).toBe(false),
  );
});

describe('showDecryptedHtml', () => {
  const setUp = () => {
    document.body.innerHTML = '<div id="notice" class="pgp-hidden"><button></button></div><iframe></iframe>';
    return { frame: document.querySelector('iframe'), notice: document.getElementById('notice') };
  };

  it('offers to show blocked images, and shows them only for that message', () => {
    const { frame, notice } = setUp();
    showDecryptedHtml(frame, notice, '<img src="https://example.com/a.png">');
    expect(notice.classList.contains('pgp-hidden')).toBe(false);
    expect(imagePolicy(frame.srcdoc)).toBe('data:');

    notice.querySelector('button').click();
    expect(notice.classList.contains('pgp-hidden')).toBe(true);
    expect(imagePolicy(frame.srcdoc)).toBe('data: https: http:');

    showDecryptedHtml(frame, notice, '<img src="https://example.com/b.png">');
    expect(notice.classList.contains('pgp-hidden')).toBe(false);
    expect(imagePolicy(frame.srcdoc)).toBe('data:');
  });

  it('shows no notice when there is nothing to load', () => {
    const { frame, notice } = setUp();
    showDecryptedHtml(frame, notice, '<p>x</p>');
    expect(notice.classList.contains('pgp-hidden')).toBe(true);
  });
});

const web = join(import.meta.dirname, '../web');
const pages = ['', 'Functions/'].flatMap((dir) => readdirSync(join(web, dir))
  .filter((name) => name.endsWith('.html')).map((name) => dir + name));
const scriptPages = pages.filter((page) => readFileSync(join(web, page), 'utf8').includes('<script'));

it('finds the pages that run scripts', () => {
  expect(scriptPages.length).toBeGreaterThanOrEqual(7);
});

describe.each(scriptPages)('%s', (page) => {
  const doc = new DOMParser().parseFromString(readFileSync(join(web, page), 'utf8'), 'text/html');

  it('sets a script policy without inline script, before its first script', () => {
    const first = doc.querySelector('meta[http-equiv="Content-Security-Policy"], script');
    expect(first.tagName).toBe('META');
    const scripts = first.content.match(/script-src ([^;]*)/)[1].split(' ');
    expect(scripts.sort()).toEqual(["'self'", "'unsafe-eval'", 'https://appsforoffice.microsoft.com'].sort());
  });

  it('has no script the policy would block', () => {
    for (const script of doc.querySelectorAll('script')) {
      expect(script.getAttribute('src')).toMatch(/^(https:\/\/appsforoffice\.microsoft\.com\/|(?!\w+:|\/\/))/);
    }
    for (const element of doc.querySelectorAll('*')) {
      expect(element.getAttributeNames().filter((name) => name.startsWith('on'))).toEqual([]);
    }
  });
});
