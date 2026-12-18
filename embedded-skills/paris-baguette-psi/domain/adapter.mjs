import assert from 'node:assert/strict';
import { join } from 'node:path';
import { python } from './python.mjs';
export { install } from './python.mjs';

const ENGINE = join(import.meta.dirname, 'pb_engine.py');

function runEngine(command, { input, rules, runtime }) {
  const args = [ENGINE, command];
  if (rules && Object.keys(rules).length) {
    args.push('--rules-json', JSON.stringify(rules));
  }
  const result = python(args, runtime?.dir, { input });
  assert.equal(result.status, 0, result.stderr || result.stdout || `pb_engine ${command} failed`);
  return result.stdout;
}

export const steps = [
  { name: 'validate-job', run: (input, { rules, runtime }) => runEngine('validate', { input, rules, runtime }) },
  { name: 'build-paris-baguette-psi', run: (input, { rules, runtime }) => runEngine('run', { input, rules, runtime }) },
];

export function verify(output, { runtime } = {}) {
  const res = JSON.parse(runEngine('verify', { input: output, runtime }));
  assert.equal(res.ok, true);
}

export function test({ rules, runtime }) {
  const checks = JSON.parse(runEngine('test', { rules, runtime }));
  assert.ok(Array.isArray(checks) && checks.length >= 3, 'Expected Paris Baguette synthetic acceptance checks');
  return checks;
}
