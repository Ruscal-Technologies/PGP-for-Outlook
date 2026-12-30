// Holds the current code to what earlier OpenPGP.js versions did with the same
// keys, messages, attachments and signatures. See "Updating OpenPGP.js" in
// CLAUDE.md for how the fixtures are recorded.
import { readdirSync, readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import * as core from '../web/js/pgp/pgp-core.js';
import { buildChecks, requiredOutcomes } from './helpers/compat-checks.js';

const dir = new URL('./fixtures/openpgp-compat/', import.meta.url);
const files = readdirSync(dir).filter((name) => name.endsWith('.json'));

it('has fixtures from 5.5.0, the first recorded version', () => {
  expect(files).toContain('5.5.0.json');
});

describe.each(files)('same outcomes as OpenPGP.js %s', (file) => {
  const fixtures = JSON.parse(readFileSync(new URL(file, dir), 'utf8'));
  const required = requiredOutcomes(fixtures);
  const checks = buildChecks(fixtures);

  it('checks everything that was recorded', () => {
    expect(checks.map(({ id }) => id).sort()).toEqual(Object.keys(required).sort());
  });

  it.each(checks)('$id', async ({ id, run }) => {
    expect(await run(core)).toEqual(required[id]);
  });
});
