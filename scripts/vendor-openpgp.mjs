// Copies the npm-installed OpenPGP.js into web/js/, which is what the add-in
// serves. Run via `npm run vendor` after changing the version in package.json.
// tests/vendored-openpgp.test.js fails if this step was forgotten.
import { copyFileSync } from 'node:fs';

for (const file of ['openpgp.min.mjs', 'openpgp.min.mjs.map']) {
  copyFileSync(
    new URL(`../node_modules/openpgp/dist/${file}`, import.meta.url),
    new URL(`../web/js/${file}`, import.meta.url),
  );
  console.log(`web/js/${file} updated`);
}
