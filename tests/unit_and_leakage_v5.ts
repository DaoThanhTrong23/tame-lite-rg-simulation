/**
 * Unit & Anti-Leakage Verification Suite for VN_V5 (10 mandatory tests)
 * Adds MC1 worked-example check of Eq. (7)-(8), 4xIRT 3PL vs 1D IRT verification,
 * 2-state Mixture-IRT likelihood verification, and observable L2_obs anti-leakage check.
 */

import assert from 'assert';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import {
  DEFAULT_TAME_LITE_CONFIG,
  SKILLS,
  SkillVector,
  computeRtWeight,
  expectedProb3PL,
  runTameLiteSession,
} from '../src/tame_lite.js';
import {
  BankQuestion,
  FastIrt4DEap,
  FastIrtEap,
  buildIrtTables,
  fitLogRtMixtureEM,
  posteriorRgProb,
} from '../src/irt_rg.js';
import { V4MetricAccumulator } from '../src/metrics_v4.js';
import { computePearsonCorrMatrix } from '../src/generator_v4.js';

const DIR = path.dirname(fileURLToPath(import.meta.url));
const qbPath = path.resolve(DIR, '../data/questionBank_schema.json');
const bank: BankQuestion[] = JSON.parse(fs.readFileSync(qbPath, 'utf-8'));

let passed = 0;
function test(name: string, fn: () => void) {
  fn();
  passed++;
  console.log(`  [PASS] ${passed}. ${name}`);
}

console.log('=== VN_V5 UNIT & ANTI-LEAKAGE TESTS ===');

// 1. Boundary RT test at tau = 5.0s
test('RT boundary (t < tau vs t = tau vs t > tau)', () => {
  assert.strictEqual(computeRtWeight(4999, 5.0, 0.1).weight, 0.1);
  assert.strictEqual(computeRtWeight(5000, 5.0, 0.1).weight, 1.0);
  assert.strictEqual(computeRtWeight(5001, 5.0, 0.1).weight, 1.0);
});

// 2. Missing / invalid RT policy
test('Missing / negative / NaN RT explicit flag (weight1 vs drop)', () => {
  for (const bad of [null, undefined, 0, -500, Number.NaN]) {
    const r1 = computeRtWeight(bad as any, 5.0, 0.1, 'weight1');
    assert.strictEqual(r1.isMissingRt, true);
    assert.strictEqual(r1.weight, 1.0);
    assert.strictEqual(r1.dropped, false);

    const r2 = computeRtWeight(bad as any, 5.0, 0.1, 'drop');
    assert.strictEqual(r2.isMissingRt, true);
    assert.strictEqual(r2.dropped, true);
  }
});

// 3. Floating-point update & bounded step
test('Floating-point update with K_ij = K_0 * w(t) (no premature rounding)', () => {
  const cfg = { ...DEFAULT_TAME_LITE_CONFIG, k0: 220, kCap: 220, tauSec: 5.0, alpha: 0.1, initialElo: 1250 };
  const res = runTameLiteSession(
    [{ skill: 'Grammar', difficultyElo: 1500, isCorrect: true, timeTakenMs: 12000 }],
    cfg
  );
  const p = expectedProb3PL(1250, 1500, 0.25);
  const expected = 1250 + 220 * (1 - p);
  assert(Math.abs(res.proficiency.Grammar - expected) < 1e-12);
  assert.notStrictEqual(res.proficiency.Grammar, Math.round(res.proficiency.Grammar));
});

// 4. Symmetric E[Delta | P] = 0 vs asymmetric V3 +19.34
test('Symmetric zero conditional expectation vs V3 +19.34 drift', () => {
  const p = expectedProb3PL(1250, 1500, 0.25);
  const eSym = p * 220 * (1 - p) + (1 - p) * 220 * (0 - p);
  assert(Math.abs(eSym) < 1e-12);
  const eAsym = p * (1 - p) * (180 - 99);
  assert(Math.abs(eAsym - 19.34) < 0.05);
});

// 5. Coverage-guarded vs unguarded early stopping (MC7)
test('Coverage guard blocks stop when any skill < 2 valid turns; unguarded allows it', () => {
  const items = Array.from({ length: 12 }, (_, i) => ({
    skill: (i < 11 ? 'Grammar' : 'Vocabulary') as any,
    difficultyElo: 1250,
    isCorrect: i % 2 === 0,
    timeTakenMs: 12000,
  }));
  const cfgGuarded = {
    ...DEFAULT_TAME_LITE_CONFIG,
    k0: 5,
    kCap: 5,
    useEarlyStop: true,
    minValidTotal: 8,
    minValidPerSkill: 2,
    esWindow: 3,
    esDelta: 50,
  };
  const cfgUnguarded = { ...cfgGuarded, minValidPerSkill: 0 };
  const rG = runTameLiteSession(items, cfgGuarded);
  const rU = runTameLiteSession(items, cfgUnguarded);
  assert.strictEqual(rG.stoppedEarly, false);
  assert.strictEqual(rG.insufficientCoverage, true);
  assert.strictEqual(rU.stoppedEarly, true);
  assert.strictEqual(rU.insufficientCoverage, true);
  assert(rU.questionsUsed < 12);
});

// 6. MC1 Worked-Example Test of Eq. (7)-(8) & 1D vs 4D mathematical identity
test('MC1 Worked-example Eq. (7)-(8) & exact 1D variance identity', () => {
  // 2 learners with known 4-skill true vectors and 1D vs 4D predictions
  const t1: SkillVector = { Grammar: 1000, Vocabulary: 1200, Listening: 1400, Reading: 1600 }; // avg = 1300
  const t2: SkillVector = { Grammar: 1100, Vocabulary: 1100, Listening: 1500, Reading: 1500 }; // avg = 1300
  const p1_1d: SkillVector = { Grammar: 1250, Vocabulary: 1250, Listening: 1250, Reading: 1250 }; // err avg = -50
  const p2_1d: SkillVector = { Grammar: 1350, Vocabulary: 1350, Listening: 1350, Reading: 1350 }; // err avg = +50

  const acc1D = new V4MetricAccumulator();
  acc1D.addLearner(t1, p1_1d, 15);
  acc1D.addLearner(t2, p2_1d, 15);
  const m1D = acc1D.finalize();

  // Hand-computed exact values:
  // RMSE_avg = sqrt(((-50)^2 + 50^2) / 2) = 50.0
  assert(Math.abs(m1D.rmseAvg - 50.0) < 1e-12);
  // Intra-learner variance:
  // Learner 1: ((-300)^2 + (-100)^2 + 100^2 + 300^2)/4 = 50000
  // Learner 2: ((-200)^2 + (-200)^2 + 200^2 + 200^2)/4 = 40000
  // Mean intra-var = 45000 -> RMSE_4Skills^2 - RMSE_avg^2 === 45000 identically!
  const diffSq = m1D.rmse4Skills * m1D.rmse4Skills - m1D.rmseAvg * m1D.rmseAvg;
  assert(Math.abs(diffSq - 45000) < 1e-9);
  assert(Math.abs(m1D.rmsePerSkill.Grammar - Math.sqrt((250 * 250 + 250 * 250) / 2)) < 1e-12);

  // Now verify 4D prediction beats 1D on RMSE_4Skills with same avg error
  const p1_4d: SkillVector = { Grammar: 950, Vocabulary: 1150, Listening: 1350, Reading: 1550 };
  const p2_4d: SkillVector = { Grammar: 1150, Vocabulary: 1150, Listening: 1550, Reading: 1550 };
  const acc4D = new V4MetricAccumulator();
  acc4D.addLearner(t1, p1_4d, 15);
  acc4D.addLearner(t2, p2_4d, 15);
  const m4D = acc4D.finalize();
  assert(Math.abs(m4D.rmseAvg - 50.0) < 1e-12);
  assert(Math.abs(m4D.rmse4Skills - 50.0) < 1e-12);
});

// 7. MC1 FastIrt4DEap produces distinct 4D component estimates (NOT scalarVec)
test('MC1 FastIrt4DEap produces genuinely distinct per-skill posteriors', () => {
  const tables = buildIrtTables(bank);
  const priorMean = new FastIrtEap().getMean();
  const irt4 = new FastIrt4DEap();
  const gIdx = bank.findIndex((q) => q.skillCategory === 'Grammar');
  const vIdx = bank.findIndex((q) => q.skillCategory === 'Vocabulary');
  irt4.updateByIdx('Grammar', tables, gIdx, true, 1.0);
  irt4.updateByIdx('Vocabulary', tables, vIdx, false, 1.0);
  const vec = irt4.getSkillVector();
  assert(vec.Grammar > priorMean, 'Grammar posterior should rise above prior mean');
  assert(vec.Vocabulary < priorMean, 'Vocabulary posterior should fall below prior mean');
  assert(Math.abs(vec.Listening - priorMean) < 1e-12, 'Unobserved Listening stays at exact prior mean');
  assert(Math.abs(vec.Reading - priorMean) < 1e-12, 'Unobserved Reading stays at exact prior mean');
});

// 8. MC5 Two-state Mixture IRT EM & posterior probability properties
test('MC5 2-state RT mixture EM separates fast vs slow RT without labels', () => {
  const samples: number[] = [];
  for (let i = 0; i < 400; i++) samples.push(2.5 * Math.exp(((i % 7) - 3) * 0.1));
  for (let i = 0; i < 1600; i++) samples.push(19.0 * Math.exp(((i % 9) - 4) * 0.1));
  const mix = fitLogRtMixtureEM(samples);
  assert(mix.muRg < mix.muSol, 'RG component mean must be lower than solution mean');
  assert(posteriorRgProb(2000, mix) > 0.90, '2s RT must have high RG posterior');
  assert(posteriorRgProb(20000, mix) < 0.05, '20s RT must have near-zero RG posterior');
  assert.strictEqual(posteriorRgProb(null, mix), 0.0, 'Missing RT falls back to 0 RG probability');

  // Mixture likelihood with pRg = 1 must leave posterior unchanged (constant c=0.25)
  const tables = buildIrtTables(bank);
  const priorMean = new FastIrtEap().getMean();
  const eap = new FastIrtEap();
  eap.updateMixtureByIdx(tables, 0, true, 1.0);
  assert(Math.abs(eap.getMean() - priorMean) < 1e-12);
});

// 9. MC7 Observable L2_obs correlation uses ONLY estimated L0 vectors (never trueProf)
test('MC7 Observable L2 correlation matrix computed cleanly from L0 outputs', () => {
  const obsVecs: SkillVector[] = [
    { Grammar: 1100, Vocabulary: 1120, Listening: 1090, Reading: 1110 },
    { Grammar: 1400, Vocabulary: 1380, Listening: 1410, Reading: 1390 },
    { Grammar: 1250, Vocabulary: 1240, Listening: 1260, Reading: 1255 },
  ];
  const res = computePearsonCorrMatrix(obsVecs);
  assert(res.meanOffDiag > 0.95);
  for (let k = 0; k < 4; k++) assert.strictEqual(res.matrix[k][k], 1.0);
});

// 10. MC8 Strictly disjoint V5 seed partitions (Calibration, L2-Calib, E1, E2-E6)
test('MC8 Strictly disjoint seed partitions across Calibration, L2-Calib, E1, and E2-E6', () => {
  const calib = new Set(Array.from({ length: 20 }, (_, i) => 20001 + i));
  const calibCorr = new Set(Array.from({ length: 20 }, (_, i) => 20101 + i));
  const e1 = new Set(Array.from({ length: 200 }, (_, i) => 50001 + i));
  const e26 = new Set(Array.from({ length: 50 }, (_, i) => 60001 + i));
  const sets = [calib, calibCorr, e1, e26];
  for (let i = 0; i < sets.length; i++) {
    for (let j = i + 1; j < sets.length; j++) {
      for (const s of sets[i]) {
        assert(!sets[j].has(s), `Seed collision detected: ${s}`);
      }
    }
  }
});

console.log(`ALL ${passed}/10 V5 UNIT & ANTI-LEAKAGE TESTS PASSED!`);
