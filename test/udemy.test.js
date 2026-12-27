import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import Jasmine from 'jasmine-core';

const read = (name) => readFileSync(new URL(`../udemy-coding-exercise/${name}`, import.meta.url), 'utf8');

/** 学習者の code と評価 file を続けて動かし、合格した数を返す */
async function countPassed(code) {
  const { jasmine, describe, it, beforeEach, expect, spyOn } = Jasmine.noGlobals();
  const env = jasmine.getEnv();
  env.configure({ random: false });
  let passed = 0;
  env.addReporter({ specDone: (result) => { if (result.status === 'passed') passed += 1; } });
  const run = new Function('describe', 'it', 'beforeEach', 'expect', 'spyOn', `${code}\n${read('evaluation.spec.js')}`);
  run(describe, it, beforeEach, expect, spyOn);
  await env.execute();
  return passed;
}

test('Udemy: 解答は 2 問とも合格し、スターターは 2 問とも不合格になる', async () => {
  assert.equal(await countPassed(read('solution.js')), 2);
  assert.equal(await countPassed(read('starter.js')), 0);
});
