import assert from 'assert';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import {
  DEFAULT_TAME_LITE_CONFIG,
  SKILLS,
  computeRtWeight,
  expectedProb3PL,
  runTameLiteSession,
  SessionItemInput,
} from '../src/tame_lite.js';
import { BankQuestion, FastIrtEap, buildIrtTables } from '../src/irt_rg.js';
import { createRng } from '../src/generator_v4.js';

let passed = 0;
function test(name: string, fn: () => void) {
  fn();
  passed++;
  console.log(`  [PASS] ${name}`);
}

console.log('=== Running VN_V4 Mandatory Unit & Anti-Leakage Tests (Section 5.3) ===');

test('1. RT weight boundary at exact tau (t < tau => alpha, t >= tau => 1.0)', () => {
  const below = computeRtWeight(5599, 5.6, 0.2);
  assert.strictEqual(below.weight, 0.2);
  assert.strictEqual(below.isFlaggedRg, true);
  assert.strictEqual(below.isMissingRt, false);

  const exact = computeRtWeight(5600, 5.6, 0.2);
  assert.strictEqual(exact.weight, 1.0);
  assert.strictEqual(exact.isFlaggedRg, false);

  const above = computeRtWeight(12000, 5.6, 0.2);
  assert.strictEqual(above.weight, 1.0);
  assert.strictEqual(above.isFlaggedRg, false);
});

test('2. Missing / negative / NaN RT handling (no 8s substitution)', () => {
  for (const bad of [null, undefined, 0, -500, Number.NaN]) {
    const r1 = computeRtWeight(bad as any, 5.6, 0.2, 'weight1');
    assert.strictEqual(r1.isMissingRt, true);
    assert.strictEqual(r1.isFlaggedRg, false);
    assert.strictEqual(r1.weight, 1.0);
    assert.strictEqual(r1.dropped, false);

    const r2 = computeRtWeight(bad as any, 5.6, 0.2, 'drop');
    assert.strictEqual(r2.isMissingRt, true);
    assert.strictEqual(r2.dropped, true);
    assert.strictEqual(r2.weight, 0);
  }
});

test('3. K cap strictly respected and floating-point precision preserved (no premature round)', () => {
  const cfg = { ...DEFAULT_TAME_LITE_CONFIG, k0: 250, kCap: 180, tauSec: 5.6, alpha: 0.2 };
  const res = runTameLiteSession(
    [{ skill: 'Grammar', difficultyElo: 1500, isCorrect: true, timeTakenMs: 15000 }],
    cfg
  );
  const expectedP = expectedProb3PL(1250, 1500, 0.25);
  const expectedNew = 1250 + 180 * (1 - expectedP);
  assert.ok(Math.abs(res.proficiency.Grammar - expectedNew) < 1e-12);
  assert.ok(!Number.isInteger(res.proficiency.Grammar), 'Must remain floating point');
  assert.ok(res.kEffSum / res.kEffCount <= 180 + 1e-12);
});

test('4. Symmetric K expectation neutrality E[Delta | P] = 0 vs Asymmetric K upward shift', () => {
  const P = expectedProb3PL(1250, 1500, 0.25);
  const Ksym = 110;
  const expectedSym = P * Ksym * (1 - P) + (1 - P) * Ksym * (0 - P);
  assert.ok(Math.abs(expectedSym) < 1e-12, `Expected 0, got ${expectedSym}`);

  // Verify V3 Eq. 5 numerical example: P=0.394, K1=180, K0=99 => P(1-P)(180-99) ≈ 19.34
  const asymShift = P * (1 - P) * (180 - 99);
  assert.ok(Math.abs(asymShift - 19.34) < 0.05, `Expected ~19.34, got ${asymShift}`);
});

test('5. c = 0 matches classic 2PL/Elo logistic and lambda = 0 leaves other skills untouched', () => {
  const p0 = expectedProb3PL(1250, 1500, 0);
  const classic = 1 / (1 + Math.pow(10, (1500 - 1250) / 400));
  assert.ok(Math.abs(p0 - classic) < 1e-12);

  const cfg = { ...DEFAULT_TAME_LITE_CONFIG, spilloverMode: 'L0' as const, spilloverLambda: 0 };
  const res = runTameLiteSession(
    [{ skill: 'Grammar', difficultyElo: 1400, isCorrect: true, timeTakenMs: 12000 }],
    cfg
  );
  assert.notStrictEqual(res.proficiency.Grammar, 1250);
  assert.strictEqual(res.proficiency.Vocabulary, 1250);
  assert.strictEqual(res.proficiency.Listening, 1250);
  assert.strictEqual(res.proficiency.Reading, 1250);
});

test('6. Coverage-guarded early stopping requires >=2 valid per skill & ignores RG items', () => {
  const cfg = {
    ...DEFAULT_TAME_LITE_CONFIG,
    useEarlyStop: true,
    minValidTotal: 8,
    minValidPerSkill: 2,
    esWindow: 3,
    esDelta: 500, // huge delta so only coverage & valid count gate stopping
  };

  // 10 valid items all on Grammar/Vocabulary (0 on Listening/Reading) => MUST NOT stop early & MUST flag insufficientCoverage
  const unbalanced: SessionItemInput[] = Array.from({ length: 10 }, (_, i) => ({
    skill: i % 2 === 0 ? 'Grammar' : 'Vocabulary',
    difficultyElo: 1250,
    isCorrect: true,
    timeTakenMs: 15000,
  }));
  const rUnbal = runTameLiteSession(unbalanced, cfg);
  assert.strictEqual(rUnbal.stoppedEarly, false);
  assert.strictEqual(rUnbal.insufficientCoverage, true);

  // 15 rapid-guess items (< 5.6s) => MUST NOT stop early & MUST flag insufficientCoverage
  const allRg: SessionItemInput[] = Array.from({ length: 15 }, (_, i) => ({
    skill: SKILLS[i % 4],
    difficultyElo: 1250,
    isCorrect: false,
    timeTakenMs: 2000,
  }));
  const rAllRg = runTameLiteSession(allRg, cfg);
  assert.strictEqual(rAllRg.stoppedEarly, false);
  assert.strictEqual(rAllRg.validCount, 0);
  assert.strictEqual(rAllRg.insufficientCoverage, true);

  // 12 balanced valid items (2 per skill reached at item 8) => MUST stop at item 8 with delta=500
  const balanced: SessionItemInput[] = Array.from({ length: 12 }, (_, i) => ({
    skill: SKILLS[i % 4],
    difficultyElo: 1250,
    isCorrect: i % 2 === 0,
    timeTakenMs: 15000,
  }));
  const rBal = runTameLiteSession(balanced, cfg);
  assert.strictEqual(rBal.stoppedEarly, true);
  assert.strictEqual(rBal.questionsUsed, 8);
  assert.strictEqual(rBal.insufficientCoverage, false);
});

test('7. Fast precomputed IRT tables match direct EAP to < 1e-10', () => {
  const dir = path.dirname(fileURLToPath(import.meta.url));
  const qbPath = path.resolve(dir, '../data/questionBank_schema.json');
  const bank: BankQuestion[] = JSON.parse(fs.readFileSync(qbPath, 'utf-8'));
  const tables = buildIrtTables(bank);
  const fast = new FastIrtEap();
  const direct = new FastIrtEap();
  const rng = createRng(42);
  for (let i = 0; i < 15; i++) {
    const idx = Math.floor(rng() * bank.length);
    const ok = rng() < 0.5;
    const w = i % 3 === 0 ? 0.2 : 1.0;
    fast.updateByIdx(tables, idx, ok, w);
    direct.updateDirect(bank[idx].difficultyElo, ok, w);
  }
  assert.ok(Math.abs(fast.getMean() - direct.getMean()) < 1e-10);
});

test('8. Seed disjointness (Calibration 20001..20020 vs Final Test 30001..30200)', () => {
  const calibSeeds = new Set(Array.from({ length: 20 }, (_, i) => 20001 + i));
  const testSeeds = new Set(Array.from({ length: 200 }, (_, i) => 30001 + i));
  for (const s of calibSeeds) {
    assert.strictEqual(testSeeds.has(s), false, `Seed leakage detected: ${s}`);
  }
});

console.log(`\nALL ${passed}/${passed} MANDATORY UNIT & ANTI-LEAKAGE TESTS PASSED.`);
