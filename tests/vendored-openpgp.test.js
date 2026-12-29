import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';

// The add-in serves web/js/openpgp.min.mjs, but Dependabot only sees the
// version in package.json. This keeps the two identical, so that a version
// Dependabot considers patched is the one users actually get.
it.each(['openpgp.min.mjs', 'openpgp.min.mjs.map'])(
  'web/js/%s is the installed npm version (if not, run "npm run vendor")',
  (file) => {
    const served = readFileSync(`web/js/${file}`);
    const installed = readFileSync(`node_modules/openpgp/dist/${file}`);
    expect(served.equals(installed)).toBe(true);
  },
);
