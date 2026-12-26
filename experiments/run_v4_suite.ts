import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import {
  DEFAULT_TAME_LITE_CONFIG,
  SKILLS,
  Skill,
  SkillVector,
  TameLiteConfig,
  computeRtWeight,
  createSkillVector,
  expectedProb3PL,
  runTameLiteSession,
} from '../src/tame_lite.js';
import {
  BankQuestion,
  FastIrtEap,
  PrecomputedBankTables,
  buildIrtTables,
  selectNextItemFisherFast,
} from '../src/irt_rg.js';
import {
  GeneratedDataset,
  OverlapLevel,
  ProfileStructure,
  V3Condition,
  generateV4Dataset,
} from '../src/generator_v4.js';
import {
  BANDS,
  PairedStat,
  SeedMetrics,
  StatSummary,
  V4MetricAccumulator,
  applyHolmBonferroni,
  summarizeArr,
  summarizePaired,
} from '../src/metrics_v4.js';
import {
  FAME_KT_CONFIG,
  PROD_EQUIVALENT_OPTIONS,
  applySkillSpillover,
  checkEarlyStop,
  checkEarlyStopVariant,
  createNewUserProficiency,
  updateAdvancedElo,
  updateTameVariant,
  calculateTimeFactorVariant,
} from '../src/v3_legacy/tame-ablation-helper.js';

const DIR = path.dirname(fileURLToPath(import.meta.url));
const RESEARCH_ROOT = path.resolve(DIR, '..');
const CONFIG_DIR = path.join(RESEARCH_ROOT, 'configs');
const RES_DIR = path.join(RESEARCH_ROOT, 'results', 'summary');
fs.mkdirSync(CONFIG_DIR, { recursive: true });
fs.mkdirSync(RES_DIR, { recursive: true });

// Load 100-item question bank schema
const qbPath = path.join(RESEARCH_ROOT, 'data', 'questionBank_schema.json');
const bank: BankQuestion[] = JSON.parse(fs.readFileSync(qbPath, 'utf-8'));
const LEVELS = ['A1', 'A2', 'B1', 'B2', 'C1'] as const;
const bankByCefrIdx: Record<string, number[]> = {};
for (const lvl of LEVELS) bankByCefrIdx[lvl] = [];
bank.forEach((q, idx) => {
  if (bankByCefrIdx[q.cefr]) bankByCefrIdx[q.cefr].push(idx);
});
const irtTables: PrecomputedBankTables = buildIrtTables(bank);

// Strictly disjoint seed ranges (anti-leakage)
const CALIB_SEEDS = Array.from({ length: 20 }, (_, i) => 20001 + i);
const CALIB_CORR_SEEDS = Array.from({ length: 20 }, (_, i) => 20101 + i);
const E1_TEST_SEEDS = Array.from({ length: 200 }, (_, i) => 30001 + i);
const SUB_TEST_SEEDS = Array.from({ length: 50 }, (_, i) => 30001 + i);

const N_CALIB_LEARNERS = 500;
const N_TEST_LEARNERS = 1000;

function scalarVec(elo: number): SkillVector {
  return { Grammar: elo, Vocabulary: elo, Listening: elo, Reading: elo };
}

// ============================================================================
// MODEL RUNNERS ON A SINGLE DATASET
// ============================================================================
function evalClassic1D(ds: GeneratedDataset, k: number, maxLen: number = 15): SeedMetrics {
  const acc = new V4MetricAccumulator();
  for (const l of ds.learners) {
    let elo = 1250;
    for (let j = 0; j < maxLen; j++) {
      const idx = l.stratifiedItemIndices[j];
      const b = ds.estBankDifficulties[idx];
      const S = l.stratifiedInteractions[j].isCorrect ? 1 : 0;
      const e = 1 / (1 + Math.pow(10, (b - elo) / 400));
      elo += k * (S - e);
    }
    acc.addLearner(l.trueProf, scalarVec(elo), maxLen, false, false, k * maxLen, maxLen, 0);
  }
  return acc.finalize();
}

function evalTameLite(
  ds: GeneratedDataset,
  cfg: TameLiteConfig,
  maxLen: number = 15,
  oracleRgFilter: boolean = false
): SeedMetrics {
  const acc = new V4MetricAccumulator();
  for (const l of ds.learners) {
    const items = [];
    for (let j = 0; j < maxLen; j++) {
      const idx = l.stratifiedItemIndices[j];
      const inter = l.stratifiedInteractions[j];
      const predRg = computeRtWeight(inter.timeTakenMs, cfg.tauSec, cfg.alpha, cfg.missingRtPolicy).isFlaggedRg;
      acc.addRgCheck(inter.isRapidGuess, predRg);

      // Oracle RG diagnostic upper bound: sets timeTakenMs = 100ms when true G = 1, 15000ms when G = 0
      const effectiveTime = oracleRgFilter ? (inter.isRapidGuess ? 100 : 15000) : inter.timeTakenMs;
      items.push({
        skill: bank[idx].skillCategory,
        difficultyElo: ds.estBankDifficulties[idx],
        isCorrect: inter.isCorrect,
        timeTakenMs: effectiveTime,
      });
    }
    const res = runTameLiteSession(items, cfg);
    acc.addLearner(
      l.trueProf,
      res.proficiency,
      res.questionsUsed,
      res.stoppedEarly,
      res.insufficientCoverage,
      res.kEffSum,
      res.kEffCount,
      res.maxSingleJump
    );
  }
  return acc.finalize();
}

function evalIrtStratified(
  ds: GeneratedDataset,
  useRg: boolean,
  tauSec: number,
  rgWeight: number,
  maxLen: number = 15,
  noisyBank: boolean = false
): SeedMetrics {
  const acc = new V4MetricAccumulator();
  for (const l of ds.learners) {
    const eap = new FastIrtEap();
    for (let j = 0; j < maxLen; j++) {
      const idx = l.stratifiedItemIndices[j];
      const inter = l.stratifiedInteractions[j];
      let w = 1.0;
      if (useRg) {
        const rtRes = computeRtWeight(inter.timeTakenMs, tauSec, rgWeight, 'weight1');
        w = rtRes.weight;
      }
      if (noisyBank) {
        eap.updateDirect(ds.estBankDifficulties[idx], inter.isCorrect, w);
      } else {
        eap.updateByIdx(irtTables, idx, inter.isCorrect, w);
      }
    }
    const est = eap.getMean();
    acc.addLearner(l.trueProf, scalarVec(est), maxLen);
  }
  return acc.finalize();
}

function evalIrtCat(
  ds: GeneratedDataset,
  useRg: boolean,
  tauSec: number,
  rgWeight: number,
  maxLen: number = 15,
  noisyBank: boolean = false
): SeedMetrics {
  const acc = new V4MetricAccumulator();
  const nItems = bank.length;
  for (let li = 0; li < ds.learners.length; li++) {
    const l = ds.learners[li];
    const eap = new FastIrtEap();
    const used = new Uint8Array(nItems);
    let theta = 1300;
    for (let j = 0; j < maxLen; j++) {
      const itemIdx = selectNextItemFisherFast(irtTables, theta, used);
      used[itemIdx] = 1;
      const inter = ds.evalPotentialOutcome(li, itemIdx);
      let w = 1.0;
      if (useRg) {
        const rtRes = computeRtWeight(inter.timeTakenMs, tauSec, rgWeight, 'weight1');
        w = rtRes.weight;
      }
      if (noisyBank) {
        eap.updateDirect(ds.estBankDifficulties[itemIdx], inter.isCorrect, w);
      } else {
        eap.updateByIdx(irtTables, itemIdx, inter.isCorrect, w);
      }
      theta = eap.getMean();
    }
    acc.addLearner(l.trueProf, scalarVec(theta), maxLen);
  }
  return acc.finalize();
}

/** Reference B7: Exact V3 TAME-full, TAME-noAsymK, TAME-noRT-matchedK */
function evalV3Reference(
  ds: GeneratedDataset,
  variant: 'full' | 'noAsymK' | 'matchedK',
  fixedLen: boolean = false
): SeedMetrics {
  const acc = new V4MetricAccumulator();
  // Compute empirical mean T_f if matchedK
  let empMeanTf = 1.0;
  if (variant === 'matchedK') {
    let sumTf = 0;
    let cnt = 0;
    for (const l of ds.learners) {
      for (let j = 0; j < 15; j++) {
        const ms = l.stratifiedInteractions[j].timeTakenMs ?? 8000;
        sumTf += calculateTimeFactorVariant(ms);
        cnt++;
      }
    }
    empMeanTf = cnt > 0 ? sumTf / cnt : 1.0;
  }

  for (const l of ds.learners) {
    const prof = createNewUserProficiency();
    const eloHistory: number[] = [];
    let qUsed = 0;
    let stopped = false;

    for (let j = 0; j < 15; j++) {
      qUsed++;
      const idx = l.stratifiedItemIndices[j];
      const sk = bank[idx].skillCategory;
      const b = ds.estBankDifficulties[idx];
      const inter = l.stratifiedInteractions[j];
      const ms = inter.timeTakenMs ?? 8000;

      if (variant === 'full') {
        const oldElo = prof[sk];
        const res = updateAdvancedElo(
          oldElo,
          b,
          inter.isCorrect,
          ms,
          FAME_KT_CONFIG.IRT.DEFAULT_GUESSING_PROBABILITY,
          FAME_KT_CONFIG.ELO.K_DIAGNOSTIC
        );
        prof[sk] = res.newUserElo;
        applySkillSpillover(prof, sk, oldElo, inter.isCorrect);
        if (ms >= FAME_KT_CONFIG.TIME_FACTOR.ANTI_BOT_THRESHOLD_SEC * 1000) {
          const avg = Math.round((prof.Grammar + prof.Vocabulary + prof.Reading + prof.Listening) / 4);
          eloHistory.push(avg);
        }
        if (!fixedLen && checkEarlyStop(eloHistory)) {
          stopped = true;
          break;
        }
      } else {
        const opts =
          variant === 'noAsymK'
            ? { ...PROD_EQUIVALENT_OPTIONS, useAsymK: false, useEarlyStop: !fixedLen }
            : { ...PROD_EQUIVALENT_OPTIONS, useRT: false, constantTimeFactor: empMeanTf, useEarlyStop: !fixedLen };
        const oldElo = prof[sk];
        const res = updateTameVariant(oldElo, b, inter.isCorrect, ms, opts, FAME_KT_CONFIG.ELO.K_DIAGNOSTIC);
        prof[sk] = res.newUserElo;
        applySkillSpillover(prof, sk, oldElo, inter.isCorrect);
        if (!opts.useRT || ms >= FAME_KT_CONFIG.TIME_FACTOR.ANTI_BOT_THRESHOLD_SEC * 1000) {
          const avg = Math.round((prof.Grammar + prof.Vocabulary + prof.Reading + prof.Listening) / 4);
          eloHistory.push(avg);
        }
        if (!fixedLen && checkEarlyStopVariant(eloHistory, opts)) {
          stopped = true;
          break;
        }
      }
    }
    acc.addLearner(l.trueProf, prof, qUsed, stopped, false);
  }
  return acc.finalize();
}

// ============================================================================
// AGGREGATION HELPER
// ============================================================================
interface AggregatedModel {
  rmseAvg: StatSummary;
  rmse4Skills: StatSummary;
  rmsePerSkill: Record<Skill, StatSummary>;
  biasAvg: StatSummary;
  biasByBand: StatSummary[];
  exactAccPct: StatSummary;
  within1Pct: StatSummary;
  majorityExactPct: StatSummary;
  majorityWithin1Pct: StatSummary;
  macroF1: StatSummary;
  balancedAccPct: StatSummary;
  weightedKappa: StatSummary;
  recallByBand: StatSummary[];
  avgQuestions: StatSummary;
  sdQuestions: StatSummary;
  earlyStopPct: StatSummary;
  insufficientCoveragePct: StatSummary;
  meanKEff: StatSummary;
  maxSingleJump: StatSummary;
  rgPrecision: StatSummary | null;
  rgRecall: StatSummary | null;
  rgF1: StatSummary | null;
  rgFpr: StatSummary;
  confusionMatrixTotal: number[][];
}

function aggregateSeeds(list: SeedMetrics[]): AggregatedModel {
  const confTotal = Array.from({ length: 5 }, () => [0, 0, 0, 0, 0]);
  for (const s of list) {
    for (let r = 0; r < 5; r++) {
      for (let c = 0; c < 5; c++) confTotal[r][c] += s.confusionMatrix[r][c];
    }
  }
  const hasRg = list.every((s) => s.rgPrecision !== null && s.rgRecall !== null);
  return {
    rmseAvg: summarizeArr(list.map((s) => s.rmseAvg)),
    rmse4Skills: summarizeArr(list.map((s) => s.rmse4Skills)),
    rmsePerSkill: {
      Grammar: summarizeArr(list.map((s) => s.rmsePerSkill.Grammar)),
      Vocabulary: summarizeArr(list.map((s) => s.rmsePerSkill.Vocabulary)),
      Listening: summarizeArr(list.map((s) => s.rmsePerSkill.Listening)),
      Reading: summarizeArr(list.map((s) => s.rmsePerSkill.Reading)),
    },
    biasAvg: summarizeArr(list.map((s) => s.biasAvg)),
    biasByBand: [0, 1, 2, 3, 4].map((b) => summarizeArr(list.map((s) => s.biasByBand[b]))),
    exactAccPct: summarizeArr(list.map((s) => s.exactAccPct)),
    within1Pct: summarizeArr(list.map((s) => s.within1Pct)),
    majorityExactPct: summarizeArr(list.map((s) => s.majorityExactPct)),
    majorityWithin1Pct: summarizeArr(list.map((s) => s.majorityWithin1Pct)),
    macroF1: summarizeArr(list.map((s) => s.macroF1)),
    balancedAccPct: summarizeArr(list.map((s) => s.balancedAccPct)),
    weightedKappa: summarizeArr(list.map((s) => s.weightedKappa)),
    recallByBand: [0, 1, 2, 3, 4].map((b) => summarizeArr(list.map((s) => s.recallByBand[b]))),
    avgQuestions: summarizeArr(list.map((s) => s.avgQuestions)),
    sdQuestions: summarizeArr(list.map((s) => s.sdQuestions)),
    earlyStopPct: summarizeArr(list.map((s) => s.earlyStopPct)),
    insufficientCoveragePct: summarizeArr(list.map((s) => s.insufficientCoveragePct)),
    meanKEff: summarizeArr(list.map((s) => s.meanKEff)),
    maxSingleJump: summarizeArr(list.map((s) => s.maxSingleJump)),
    rgPrecision: hasRg ? summarizeArr(list.map((s) => (s.rgPrecision as number) * 100)) : null,
    rgRecall: hasRg ? summarizeArr(list.map((s) => (s.rgRecall as number) * 100)) : null,
    rgF1: hasRg ? summarizeArr(list.map((s) => (s.rgF1 as number) * 100)) : null,
    rgFpr: summarizeArr(list.map((s) => s.rgFpr * 100)),
    confusionMatrixTotal: confTotal,
  };
}

// ============================================================================
// STAGE 2: CALIBRATION ON 20 DISJOINT SEEDS (20001..20020) — ZERO TEST LEAKAGE
// ============================================================================
interface LockedConfig {
  calibSeeds: number[];
  testSeedsRange: [number, number];
  b1ClassicK: number;
  b2MultiEloK: number;
  p1K0: number;
  p1KCap: number;
  p1TauSec: number;
  p1Alpha: number;
  b6IrtRgWeight: number;
  p2K0: number;
  p2SpilloverLambda: number;
  p2EsDelta: number;
  calibCorrMatrices: Record<ProfileStructure, number[][]>;
  calibrationLog: Record<string, any>;
}

function runCalibration(): LockedConfig {
  console.log('\n[STAGE 2: CALIBRATION] Tuning on 20 independent seeds (20001..20020, N=500)...');
  const dsInf = CALIB_SEEDS.map((s) => generateV4Dataset(s, N_CALIB_LEARNERS, bank, bankByCefrIdx, { condition: 'informative' }));
  const dsRg = CALIB_SEEDS.map((s) => generateV4Dataset(s, N_CALIB_LEARNERS, bank, bankByCefrIdx, { condition: 'rapid_guessing' }));

  // 1. Tune B1 Classic Elo 1D (K_0 grid from Section 8)
  const gridB1 = [45, 60, 90, 110, 120, 160];
  let bestB1K = 60;
  let bestB1Score = Infinity;
  const b1GridLog: any[] = [];
  for (const k of gridB1) {
    const m = dsInf.reduce((a, d) => a + evalClassic1D(d, k).rmseAvg, 0) / dsInf.length;
    b1GridLog.push({ k, rmseAvg: Number(m.toFixed(2)) });
    if (m < bestB1Score) {
      bestB1Score = m;
      bestB1K = k;
    }
  }

  // 2. Tune B2 Multi-Elo (c=0.25, noRT, symmetric K, L0) capped at K_cap = 220
  const gridK = [90, 110, 120, 160, 180, 220];
  let bestB2K = 180;
  let bestB2Score = Infinity;
  const b2GridLog: any[] = [];
  for (const k of gridK) {
    const cfg: TameLiteConfig = { ...DEFAULT_TAME_LITE_CONFIG, k0: k, kCap: 220, alpha: 1.0, tauSec: 0, spilloverMode: 'L0' };
    const mInf = dsInf.reduce((a, d) => a + evalTameLite(d, cfg).rmseAvg, 0) / dsInf.length;
    const mRg = dsRg.reduce((a, d) => a + evalTameLite(d, cfg).rmseAvg, 0) / dsRg.length;
    const avg = (mInf + mRg) / 2;
    b2GridLog.push({ k, rmseInf: Number(mInf.toFixed(2)), rmseRg: Number(mRg.toFixed(2)), avg: Number(avg.toFixed(2)) });
    if (avg < bestB2Score) {
      bestB2Score = avg;
      bestB2K = k;
    }
  }

  // 3. Tune P1 (TAME-Lite soft down-weighting: alpha > 0, K_cap in {100, 180, 220}, K_0 in {110, 160, 180, 220})
  // Note: B3 tests hard filtering alpha = 0 at the same calibrated (K_0, K_cap, tau) so P1 vs B3 is an exact contrast.
  const gridTau = [4.0, 5.0, 5.6, 7.0];
  const gridAlphaSoft = [0.1, 0.2, 0.4];
  const gridKCap = [180, 220];
  let bestP1 = { k0: 180, kCap: 220, tauSec: 5.6, alpha: 0.2, score: Infinity };
  const p1GridLog: any[] = [];

  for (const k0 of [110, 160, 180, 220]) {
    for (const kCap of gridKCap) {
      if (kCap < k0) continue;
      for (const tauSec of gridTau) {
        for (const alpha of gridAlphaSoft) {
          const cfg: TameLiteConfig = { ...DEFAULT_TAME_LITE_CONFIG, k0, kCap, tauSec, alpha, spilloverMode: 'L0' };
          const mInf = dsInf.reduce((a, d) => a + evalTameLite(d, cfg).rmseAvg, 0) / dsInf.length;
          const mRg = dsRg.reduce((a, d) => a + evalTameLite(d, cfg).rmseAvg, 0) / dsRg.length;
          const score = 0.5 * mInf + 0.5 * mRg;
          if (score < bestP1.score) {
            bestP1 = { k0, kCap, tauSec, alpha, score };
          }
          if (k0 === 180 && kCap === 220) {
            p1GridLog.push({ tauSec, alpha, rmseInf: Number(mInf.toFixed(2)), rmseRg: Number(mRg.toFixed(2)), score: Number(score.toFixed(2)) });
          }
        }
      }
    }
  }

  // 4. Tune B6 (IRT 3PL with RG handling) weight at same calibrated tau
  let bestB6W = 0.0;
  let bestB6Score = Infinity;
  for (const w of [0.0, 0.1, 0.2, 0.4]) {
    const mInf = dsInf.reduce((a, d) => a + evalIrtStratified(d, true, bestP1.tauSec, w).rmseAvg, 0) / dsInf.length;
    const mRg = dsRg.reduce((a, d) => a + evalIrtStratified(d, true, bestP1.tauSec, w).rmseAvg, 0) / dsRg.length;
    const sc = 0.5 * mInf + 0.5 * mRg;
    if (sc < bestB6Score) {
      bestB6Score = sc;
      bestB6W = w;
    }
  }

  // 5. Jointly tune P2_L1 (k0, lambda) on calibration seeds minimizing joint RMSE_4Skills
  let bestP2K0 = 160;
  let bestLam = 0.25;
  let bestLamScore = Infinity;
  for (const k0 of [110, 140, 160, 180, 220]) {
    for (const lam of [0.10, 0.25, 0.50]) {
      const cfg: TameLiteConfig = {
        ...DEFAULT_TAME_LITE_CONFIG,
        k0,
        kCap: bestP1.kCap,
        tauSec: bestP1.tauSec,
        alpha: bestP1.alpha,
        spilloverMode: 'L1',
        spilloverLambda: lam,
      };
      const mInf = dsInf.reduce((a, d) => a + evalTameLite(d, cfg).rmse4Skills, 0) / dsInf.length;
      const mRg = dsRg.reduce((a, d) => a + evalTameLite(d, cfg).rmse4Skills, 0) / dsRg.length;
      const sc = 0.5 * mInf + 0.5 * mRg;
      if (sc < bestLamScore) {
        bestLamScore = sc;
        bestP2K0 = k0;
        bestLam = lam;
      }
    }
  }

  // 6. Estimate empirical correlation matrices for L2 strictly from separate calibration seeds (20101..20120)
  const calibCorrMatrices = {} as Record<ProfileStructure, number[][]>;
  for (const ps of ['v3_default', 'rho_00', 'rho_03', 'rho_07', 'spiky'] as ProfileStructure[]) {
    const accMat = Array.from({ length: 4 }, () => [0, 0, 0, 0]);
    for (const s of CALIB_CORR_SEEDS) {
      const d = generateV4Dataset(s, N_CALIB_LEARNERS, bank, bankByCefrIdx, { condition: 'informative', profileStructure: ps });
      for (let r = 0; r < 4; r++) {
        for (let c = 0; c < 4; c++) accMat[r][c] += d.realizedCorrMatrix[r][c] / CALIB_CORR_SEEDS.length;
      }
    }
    calibCorrMatrices[ps] = accMat.map((row) => row.map((v) => Number(v.toFixed(4))));
  }

  const locked: LockedConfig = {
    calibSeeds: CALIB_SEEDS,
    testSeedsRange: [E1_TEST_SEEDS[0], E1_TEST_SEEDS[E1_TEST_SEEDS.length - 1]],
    b1ClassicK: bestB1K,
    b2MultiEloK: bestB2K,
    p1K0: bestP1.k0,
    p1KCap: bestP1.kCap,
    p1TauSec: bestP1.tauSec,
    p1Alpha: bestP1.alpha,
    b6IrtRgWeight: bestB6W,
    p2K0: bestP2K0,
    p2SpilloverLambda: bestLam,
    p2EsDelta: 10,
    calibCorrMatrices,
    calibrationLog: { b1GridLog, b2GridLog, p1GridSample: p1GridLog },
  };

  fs.writeFileSync(path.join(CONFIG_DIR, 'final_locked.json'), JSON.stringify(locked, null, 2));
  console.log(
    `[LOCKED CONFIG] B1_K=${locked.b1ClassicK}, B2_K=${locked.b2MultiEloK}, P1=(K0=${locked.p1K0}, Kcap=${locked.p1KCap}, tau=${locked.p1TauSec}s, alpha=${locked.p1Alpha}), B6_rgW=${locked.b6IrtRgWeight}, P2_L1=(K0=${locked.p2K0}, lam=${locked.p2SpilloverLambda})`
  );
  return locked;
}

// ============================================================================
// MAIN SUITE RUNNER (E1 - E6)
// ============================================================================
function main() {
  const t0 = Date.now();
  const locked = runCalibration();

  // Base configs derived strictly from locked calibration config
  const cfgB2: TameLiteConfig = {
    ...DEFAULT_TAME_LITE_CONFIG,
    k0: locked.b2MultiEloK,
    kCap: Math.max(locked.b2MultiEloK, 270),
    tauSec: 0,
    alpha: 1.0,
    spilloverMode: 'L0',
  };
  const cfgB3: TameLiteConfig = {
    ...DEFAULT_TAME_LITE_CONFIG,
    k0: locked.p1K0,
    kCap: locked.p1KCap,
    tauSec: locked.p1TauSec,
    alpha: 0.0, // hard filter w = 0 for t < tau
    spilloverMode: 'L0',
  };
  const cfgP1: TameLiteConfig = {
    ...DEFAULT_TAME_LITE_CONFIG,
    k0: locked.p1K0,
    kCap: locked.p1KCap,
    tauSec: locked.p1TauSec,
    alpha: locked.p1Alpha,
    spilloverMode: 'L0',
  };
  const cfgP2_L1: TameLiteConfig = {
    ...cfgP1,
    k0: locked.p2K0,
    spilloverMode: 'L1',
    spilloverLambda: locked.p2SpilloverLambda,
  };
  const cfgP2_ES: TameLiteConfig = {
    ...cfgP1,
    useEarlyStop: true,
    esDelta: locked.p2EsDelta,
  };
  const cfgP2_L1_ES: TameLiteConfig = {
    ...cfgP2_L1,
    useEarlyStop: true,
    esDelta: locked.p2EsDelta,
  };
  const cfgOracle: TameLiteConfig = {
    ...cfgP1,
    tauSec: 1.0,
    alpha: 0.0, // w = 0 on ground-truth rapid guesses
    spilloverMode: 'L0',
  };

  // ==========================================================================
  // E1 (P0): 4 V3 CONDITIONS x 200 INDEPENDENT TEST SEEDS x 1,000 LEARNERS
  // ==========================================================================
  console.log('\n[E1 - P0] Running 200 test seeds x 1,000 learners x 4 RT conditions...');
  const E1_MODELS = [
    'B1_Classic1D',
    'B2_MultiEloNoRT',
    'B3_MultiEloHardRG',
    'B5_IrtStrat',
    'B5_IrtCAT',
    'B6_IrtRgStrat',
    'B6_IrtRgCAT',
    'B7_TameFullV3',
    'B7_TameNoAsymK',
    'B7_TameMatchedK',
    'P1_TameLite',
    'P2_Lite_L1',
    'P2_Lite_ES',
    'P2_Lite_L1_ES',
    'O_OracleRG',
  ] as const;
  type E1Model = (typeof E1_MODELS)[number];

  const e1Results: Record<string, any> = {};
  const e1CsvLines = ['condition,model,rmseAvg_mean,rmseAvg_sd,rmse4Skills_mean,rmse4Skills_sd,biasAvg,exactAccPct,within1Pct,macroF1,balancedAccPct,wKappa,avgQ,earlyStopPct,insuffCovPct,meanKEff,recallA1,recallA2,recallB1,recallB2,recallC1,rgPrec,rgRec,rgFpr'];
  const e1PairedCsvLines = ['condition,comparison,dRmseAvg_mean,ci95Low,ci95High,relPct,tStat,pRaw,pHolm,dRmse4Skills_mean,dMacroF1_mean'];

  const confirmatoryPairs: PairedStat[] = [];

  for (const cond of ['informative', 'weak', 'shuffled_null', 'rapid_guessing'] as V3Condition[]) {
    const perModel: Record<E1Model, SeedMetrics[]> = {} as any;
    for (const m of E1_MODELS) perModel[m] = [];

    for (let si = 0; si < E1_TEST_SEEDS.length; si++) {
      const ds = generateV4Dataset(E1_TEST_SEEDS[si], N_TEST_LEARNERS, bank, bankByCefrIdx, { condition: cond });
      perModel.B1_Classic1D.push(evalClassic1D(ds, locked.b1ClassicK));
      perModel.B2_MultiEloNoRT.push(evalTameLite(ds, cfgB2));
      perModel.B3_MultiEloHardRG.push(evalTameLite(ds, cfgB3));
      perModel.B5_IrtStrat.push(evalIrtStratified(ds, false, locked.p1TauSec, 1.0));
      perModel.B5_IrtCAT.push(evalIrtCat(ds, false, locked.p1TauSec, 1.0));
      perModel.B6_IrtRgStrat.push(evalIrtStratified(ds, true, locked.p1TauSec, locked.b6IrtRgWeight));
      perModel.B6_IrtRgCAT.push(evalIrtCat(ds, true, locked.p1TauSec, locked.b6IrtRgWeight));
      perModel.B7_TameFullV3.push(evalV3Reference(ds, 'full', false));
      perModel.B7_TameNoAsymK.push(evalV3Reference(ds, 'noAsymK', false));
      perModel.B7_TameMatchedK.push(evalV3Reference(ds, 'matchedK', false));
      perModel.P1_TameLite.push(evalTameLite(ds, cfgP1));
      perModel.P2_Lite_L1.push(evalTameLite(ds, cfgP2_L1));
      perModel.P2_Lite_ES.push(evalTameLite(ds, cfgP2_ES));
      perModel.P2_Lite_L1_ES.push(evalTameLite(ds, cfgP2_L1_ES));
      perModel.O_OracleRG.push(evalTameLite(ds, cfgOracle, 15, true));
    }

    const modelsAgg: Record<string, AggregatedModel> = {};
    for (const m of E1_MODELS) {
      const agg = aggregateSeeds(perModel[m]);
      modelsAgg[m] = agg;
      e1CsvLines.push(
        [
          cond,
          m,
          agg.rmseAvg.mean,
          agg.rmseAvg.sd,
          agg.rmse4Skills.mean,
          agg.rmse4Skills.sd,
          agg.biasAvg.mean,
          agg.exactAccPct.mean,
          agg.within1Pct.mean,
          agg.macroF1.mean,
          agg.balancedAccPct.mean,
          agg.weightedKappa.mean,
          agg.avgQuestions.mean,
          agg.earlyStopPct.mean,
          agg.insufficientCoveragePct.mean,
          agg.meanKEff.mean,
          agg.recallByBand[0].mean,
          agg.recallByBand[1].mean,
          agg.recallByBand[2].mean,
          agg.recallByBand[3].mean,
          agg.recallByBand[4].mean,
          agg.rgPrecision ? agg.rgPrecision.mean : 'NA',
          agg.rgRecall ? agg.rgRecall.mean : 'NA',
          agg.rgFpr.mean,
        ].join(',')
      );
    }

    // Pre-specified paired contrasts (A - B; negative RMSE favors A)
    const pairsSpec: [string, E1Model, E1Model, boolean][] = [
      ['P1 - B2_NoRT', 'P1_TameLite', 'B2_MultiEloNoRT', true],
      ['P1 - B3_HardRG', 'P1_TameLite', 'B3_MultiEloHardRG', true],
      ['P1 - B6_IrtRgStrat', 'P1_TameLite', 'B6_IrtRgStrat', true],
      ['P1 - B6_IrtRgCAT', 'P1_TameLite', 'B6_IrtRgCAT', false],
      ['P1 - B7_TameFullV3', 'P1_TameLite', 'B7_TameFullV3', false],
      ['P2_L1 - B2_NoRT', 'P2_Lite_L1', 'B2_MultiEloNoRT', true],
      ['P2_L1 - P1', 'P2_Lite_L1', 'P1_TameLite', false],
      ['P2_L1 - B7_TameFullV3', 'P2_Lite_L1', 'B7_TameFullV3', false],
      ['P2_L1 - B6_IrtRgStrat', 'P2_Lite_L1', 'B6_IrtRgStrat', false],
      ['P1 - O_OracleRG', 'P1_TameLite', 'O_OracleRG', false],
    ];
    const pairedMap: Record<string, any> = {};
    for (const [label, mA, mB, isConfirmatory] of pairsSpec) {
      const pRmse = summarizePaired(
        perModel[mA].map((s) => s.rmseAvg),
        perModel[mB].map((s) => s.rmseAvg)
      );
      const pRmse4 = summarizePaired(
        perModel[mA].map((s) => s.rmse4Skills),
        perModel[mB].map((s) => s.rmse4Skills)
      );
      const pF1 = summarizePaired(
        perModel[mA].map((s) => s.macroF1),
        perModel[mB].map((s) => s.macroF1)
      );
      if (isConfirmatory) confirmatoryPairs.push(pRmse);
      pairedMap[label] = { dRmseAvg: pRmse, dRmse4Skills: pRmse4, dMacroF1: pF1 };
    }
    e1Results[cond] = { models: modelsAgg, paired: pairedMap };
    console.log(
      `  E1 [${cond}] P1=${modelsAgg.P1_TameLite.rmseAvg.mean.toFixed(2)}, P2_L1=${modelsAgg.P2_Lite_L1.rmseAvg.mean.toFixed(2)}, B2=${modelsAgg.B2_MultiEloNoRT.rmseAvg.mean.toFixed(2)}, B3=${modelsAgg.B3_MultiEloHardRG.rmseAvg.mean.toFixed(2)}, B6_Strat=${modelsAgg.B6_IrtRgStrat.rmseAvg.mean.toFixed(2)}, B7_V3=${modelsAgg.B7_TameFullV3.rmseAvg.mean.toFixed(2)}`
    );
  }

  // Apply Holm-Bonferroni across confirmatory contrasts
  applyHolmBonferroni(confirmatoryPairs);
  for (const cond of ['informative', 'weak', 'shuffled_null', 'rapid_guessing'] as V3Condition[]) {
    for (const [label, obj] of Object.entries<any>(e1Results[cond].paired)) {
      const r = obj.dRmseAvg as PairedStat;
      e1PairedCsvLines.push(
        [
          cond,
          label,
          r.mean,
          r.ci95Low,
          r.ci95High,
          r.relPct,
          r.tStat,
          r.pValueRaw,
          r.pValueHolm ?? 'exploratory',
          obj.dRmse4Skills.mean,
          obj.dMacroF1.mean,
        ].join(',')
      );
    }
  }

  // ==========================================================================
  // E2 (P0): RG ROBUSTNESS (pi in {0..40%} x 3 RT OVERLAP LEVELS), 50 SEEDS
  // ==========================================================================
  console.log('\n[E2 - P0] Running RG rate x RT overlap robustness (50 seeds)...');
  const e2Results: any[] = [];
  const e2CsvLines = ['overlap,rgRatePct,P1_rmse,P1_ciL,P1_ciH,P2_L1_rmse,B2_rmse,B3_rmse,B6_Strat_rmse,B6_CAT_rmse,B7_V3_rmse,rgPrec,rgRec,rgF1,rgFpr'];

  for (const ov of ['low', 'medium', 'high'] as OverlapLevel[]) {
    for (const pi of [0, 0.05, 0.1, 0.2, 0.3, 0.4]) {
      const sP1: SeedMetrics[] = [];
      const sP2: SeedMetrics[] = [];
      const sB2: SeedMetrics[] = [];
      const sB3: SeedMetrics[] = [];
      const sB6S: SeedMetrics[] = [];
      const sB6C: SeedMetrics[] = [];
      const sB7: SeedMetrics[] = [];

      for (const seed of SUB_TEST_SEEDS) {
        const ds = generateV4Dataset(seed, N_TEST_LEARNERS, bank, bankByCefrIdx, {
          condition: 'informative',
          rgRate: pi,
          overlap: ov,
        });
        sP1.push(evalTameLite(ds, cfgP1));
        sP2.push(evalTameLite(ds, cfgP2_L1));
        sB2.push(evalTameLite(ds, cfgB2));
        sB3.push(evalTameLite(ds, cfgB3));
        sB6S.push(evalIrtStratified(ds, true, locked.p1TauSec, locked.b6IrtRgWeight));
        sB6C.push(evalIrtCat(ds, true, locked.p1TauSec, locked.b6IrtRgWeight));
        sB7.push(evalV3Reference(ds, 'full', false));
      }
      const aP1 = aggregateSeeds(sP1);
      const aP2 = aggregateSeeds(sP2);
      const aB2 = aggregateSeeds(sB2);
      const aB3 = aggregateSeeds(sB3);
      const aB6S = aggregateSeeds(sB6S);
      const aB6C = aggregateSeeds(sB6C);
      const aB7 = aggregateSeeds(sB7);

      const rec = {
        overlap: ov,
        rgRatePct: Math.round(pi * 100),
        P1: aP1.rmseAvg,
        P2_L1: aP2.rmseAvg,
        B2: aB2.rmseAvg,
        B3: aB3.rmseAvg,
        B6_Strat: aB6S.rmseAvg,
        B6_CAT: aB6C.rmseAvg,
        B7_V3: aB7.rmseAvg,
        rgPrecision: aP1.rgPrecision ? aP1.rgPrecision.mean : null,
        rgRecall: aP1.rgRecall ? aP1.rgRecall.mean : null,
        rgF1: aP1.rgF1 ? aP1.rgF1.mean : null,
        rgFpr: aP1.rgFpr.mean,
      };
      e2Results.push(rec);
      e2CsvLines.push(
        [
          ov,
          rec.rgRatePct,
          aP1.rmseAvg.mean,
          aP1.rmseAvg.ci95Low,
          aP1.rmseAvg.ci95High,
          aP2.rmseAvg.mean,
          aB2.rmseAvg.mean,
          aB3.rmseAvg.mean,
          aB6S.rmseAvg.mean,
          aB6C.rmseAvg.mean,
          aB7.rmseAvg.mean,
          rec.rgPrecision ?? 'NA',
          rec.rgRecall ?? 'NA',
          rec.rgF1 ?? 'NA',
          rec.rgFpr,
        ].join(',')
      );
    }
  }
  console.log('  E2 complete.');

  // ==========================================================================
  // E3 (P0): CORRELATION STRUCTURES (rho=0, 0.3, 0.7 & SPIKY) x L0/L1/L2
  // ==========================================================================
  console.log('\n[E3 - P0] Running correlation & spiky-profile spillover evaluation (50 seeds)...');
  const e3Results: any[] = [];
  const e3CsvLines = ['condition,profile,realizedRho,variant,rmseAvg,rmse4Skills,biasAvg,dRmse4_vs_L0,ci95Low,ci95High'];

  for (const cond of ['informative', 'rapid_guessing'] as V3Condition[]) {
    for (const ps of ['rho_00', 'rho_03', 'rho_07', 'spiky'] as ProfileStructure[]) {
      const variants: [string, TameLiteConfig][] = [
        ['L0_none', { ...cfgP1, spilloverMode: 'L0', spilloverLambda: 0 }],
        ['L1_010', { ...cfgP1, spilloverMode: 'L1', spilloverLambda: 0.1 }],
        ['L1_025', { ...cfgP1, spilloverMode: 'L1', spilloverLambda: 0.25 }],
        ['L1_050', { ...cfgP1, spilloverMode: 'L1', spilloverLambda: 0.5 }],
        [
          'L2_calib',
          {
            ...cfgP1,
            spilloverMode: 'L2',
            spilloverLambda: 0.35,
            corrMatrix: locked.calibCorrMatrices[ps],
          },
        ],
      ];
      const byVar: Record<string, SeedMetrics[]> = {};
      for (const [vn] of variants) byVar[vn] = [];
      let sumRho = 0;

      for (const seed of SUB_TEST_SEEDS) {
        const ds = generateV4Dataset(seed, N_TEST_LEARNERS, bank, bankByCefrIdx, {
          condition: cond,
          profileStructure: ps,
        });
        sumRho += ds.realizedMeanCorr;
        for (const [vn, vcfg] of variants) {
          byVar[vn].push(evalTameLite(ds, vcfg));
        }
      }
      const meanRho = Number((sumRho / SUB_TEST_SEEDS.length).toFixed(3));
      const l0R4 = byVar.L0_none.map((s) => s.rmse4Skills);

      for (const [vn] of variants) {
        const agg = aggregateSeeds(byVar[vn]);
        const dVsL0 = summarizePaired(byVar[vn].map((s) => s.rmse4Skills), l0R4);
        e3Results.push({
          condition: cond,
          profile: ps,
          realizedRho: meanRho,
          variant: vn,
          rmseAvg: agg.rmseAvg,
          rmse4Skills: agg.rmse4Skills,
          biasAvg: agg.biasAvg,
          dRmse4VsL0: dVsL0,
        });
        e3CsvLines.push(
          [
            cond,
            ps,
            meanRho,
            vn,
            agg.rmseAvg.mean,
            agg.rmse4Skills.mean,
            agg.biasAvg.mean,
            dVsL0.mean,
            dVsL0.ci95Low,
            dVsL0.ci95High,
          ].join(',')
        );
      }
    }
  }
  console.log('  E3 complete.');

  // ==========================================================================
  // E4 (P0): ACCURACY-LENGTH FRONTIER & COVERAGE-GUARDED EARLY STOPPING
  // ==========================================================================
  console.log('\n[E4 - P0] Running accuracy-length & coverage-guarded early stopping (50 seeds)...');
  const e4Results: Record<string, any> = {};
  const e4CsvLines = ['condition,config,avgQ_mean,avgQ_sd,rmseAvg,rmse4Skills,macroF1,recallA1,recallC1,insuffCovPct,earlyStopPct'];

  for (const cond of ['informative', 'rapid_guessing'] as V3Condition[]) {
    const fixedEntries: any[] = [];
    const esEntries: any[] = [];

    // Fixed lengths 8, 10, 12, 15
    for (const L of [8, 10, 12, 15]) {
      const mP1: SeedMetrics[] = [];
      const mP2L1: SeedMetrics[] = [];
      const mB2: SeedMetrics[] = [];
      const mB3: SeedMetrics[] = [];
      const mB6S: SeedMetrics[] = [];
      const mB6C: SeedMetrics[] = [];

      for (const seed of SUB_TEST_SEEDS) {
        const ds = generateV4Dataset(seed, N_TEST_LEARNERS, bank, bankByCefrIdx, { condition: cond });
        mP1.push(evalTameLite(ds, cfgP1, L));
        mP2L1.push(evalTameLite(ds, cfgP2_L1, L));
        mB2.push(evalTameLite(ds, cfgB2, L));
        mB3.push(evalTameLite(ds, cfgB3, L));
        mB6S.push(evalIrtStratified(ds, true, locked.p1TauSec, locked.b6IrtRgWeight, L));
        mB6C.push(evalIrtCat(ds, true, locked.p1TauSec, locked.b6IrtRgWeight, L));
      }
      for (const [nm, arr] of [
        [`P1_fixed_${L}`, mP1],
        [`P2_L1_fixed_${L}`, mP2L1],
        [`B2_fixed_${L}`, mB2],
        [`B3_fixed_${L}`, mB3],
        [`B6_Strat_fixed_${L}`, mB6S],
        [`B6_CAT_fixed_${L}`, mB6C],
      ] as [string, SeedMetrics[]][]) {
        const a = aggregateSeeds(arr);
        fixedEntries.push({
          config: nm,
          length: L,
          avgQ: a.avgQuestions.mean,
          sdQ: a.sdQuestions.mean,
          rmseAvg: a.rmseAvg.mean,
          rmse4Skills: a.rmse4Skills.mean,
          macroF1: a.macroF1.mean,
          recallA1: a.recallByBand[0].mean,
          recallC1: a.recallByBand[4].mean,
          insuffCovPct: a.insufficientCoveragePct.mean,
        });
        e4CsvLines.push(
          [
            cond,
            nm,
            a.avgQuestions.mean,
            a.sdQuestions.mean,
            a.rmseAvg.mean,
            a.rmse4Skills.mean,
            a.macroF1.mean,
            a.recallByBand[0].mean,
            a.recallByBand[4].mean,
            a.insufficientCoveragePct.mean,
            0,
          ].join(',')
        );
      }
    }

    // Coverage-guarded early stopping sweep across delta in {5, 10, 25, 40}
    for (const delta of [5, 10, 25, 40]) {
      const mEsP1: SeedMetrics[] = [];
      const mEsP2: SeedMetrics[] = [];
      for (const seed of SUB_TEST_SEEDS) {
        const ds = generateV4Dataset(seed, N_TEST_LEARNERS, bank, bankByCefrIdx, { condition: cond });
        mEsP1.push(evalTameLite(ds, { ...cfgP1, useEarlyStop: true, esDelta: delta }));
        mEsP2.push(evalTameLite(ds, { ...cfgP2_L1, useEarlyStop: true, esDelta: delta }));
      }
      for (const [nm, arr] of [
        [`P1_ES_d${delta}`, mEsP1],
        [`P2_L1_ES_d${delta}`, mEsP2],
      ] as [string, SeedMetrics[]][]) {
        const a = aggregateSeeds(arr);
        esEntries.push({
          config: nm,
          delta,
          avgQ: a.avgQuestions.mean,
          sdQ: a.sdQuestions.mean,
          rmseAvg: a.rmseAvg.mean,
          rmse4Skills: a.rmse4Skills.mean,
          macroF1: a.macroF1.mean,
          recallA1: a.recallByBand[0].mean,
          recallC1: a.recallByBand[4].mean,
          insuffCovPct: a.insufficientCoveragePct.mean,
          earlyStopPct: a.earlyStopPct.mean,
        });
        e4CsvLines.push(
          [
            cond,
            nm,
            a.avgQuestions.mean,
            a.sdQuestions.mean,
            a.rmseAvg.mean,
            a.rmse4Skills.mean,
            a.macroF1.mean,
            a.recallByBand[0].mean,
            a.recallByBand[4].mean,
            a.insufficientCoveragePct.mean,
            a.earlyStopPct.mean,
          ].join(',')
        );
      }
    }
    e4Results[cond] = { fixed: fixedEntries, earlyStop: esEntries };
  }
  console.log('  E4 complete.');

  // ==========================================================================
  // E5 (P1): SENSITIVITY (tau, alpha, K0, Kcap, R0, Missing RT 0/10/30%)
  // ==========================================================================
  console.log('\n[E5 - P1] Running parameter & missing-RT sensitivity (50 seeds)...');
  const e5Results: any[] = [];
  const e5CsvLines = ['param,value,inf_rmseAvg,inf_bias,rg_rmseAvg,rg_bias,rg_prec,rg_rec,rg_fpr'];

  const runSensRow = (param: string, label: string, cfgMod: Partial<TameLiteConfig>, missRate: number = 0) => {
    const sInf: SeedMetrics[] = [];
    const sRg: SeedMetrics[] = [];
    const c = { ...cfgP1, ...cfgMod };
    for (const seed of SUB_TEST_SEEDS) {
      const dInf = generateV4Dataset(seed, N_TEST_LEARNERS, bank, bankByCefrIdx, { condition: 'informative', missingRtRate: missRate });
      const dRg = generateV4Dataset(seed, N_TEST_LEARNERS, bank, bankByCefrIdx, { condition: 'rapid_guessing', missingRtRate: missRate });
      sInf.push(evalTameLite(dInf, c));
      sRg.push(evalTameLite(dRg, c));
    }
    const aInf = aggregateSeeds(sInf);
    const aRg = aggregateSeeds(sRg);
    const row = {
      param,
      value: label,
      infRmseAvg: aInf.rmseAvg.mean,
      infBias: aInf.biasAvg.mean,
      rgRmseAvg: aRg.rmseAvg.mean,
      rgBias: aRg.biasAvg.mean,
      rgPrec: aRg.rgPrecision ? aRg.rgPrecision.mean : null,
      rgRec: aRg.rgRecall ? aRg.rgRecall.mean : null,
      rgFpr: aRg.rgFpr.mean,
    };
    e5Results.push(row);
    e5CsvLines.push([param, label, row.infRmseAvg, row.infBias, row.rgRmseAvg, row.rgBias, row.rgPrec ?? 'NA', row.rgRec ?? 'NA', row.rgFpr].join(','));
  };

  for (const tau of [3.0, 4.0, 5.6, 7.0, 9.0]) runSensRow('tauSec', String(tau), { tauSec: tau });
  for (const alpha of [0.0, 0.2, 0.6, 1.0]) runSensRow('alpha', String(alpha), { alpha });
  for (const kCap of [100, 180, 220, 9999]) runSensRow('kCap', kCap === 9999 ? 'Infinity' : String(kCap), { kCap });
  for (const r0 of [1100, 1250, 1350]) runSensRow('R0', String(r0), { initialElo: r0 });
  for (const mr of [0.1, 0.3]) {
    runSensRow('missingRT_weight1', `${Math.round(mr * 100)}%`, { missingRtPolicy: 'weight1' }, mr);
    runSensRow('missingRT_drop', `${Math.round(mr * 100)}%`, { missingRtPolicy: 'drop' }, mr);
  }
  console.log('  E5 complete.');

  // ==========================================================================
  // E6 (P1): STRESS TESTS (cold-start noisy b_j, fast high-ability, varying a_j)
  // ==========================================================================
  console.log('\n[E6 - P1] Running stress tests (50 seeds)...');
  const e6Results: Record<string, any> = {};
  const e6CsvLines = ['stressTest,model,rmseAvg,rmse4Skills,biasAvg,rgFpr,macroF1'];

  const stressSpecs: [string, any, boolean][] = [
    ['cold_start_noisy_b120', { condition: 'rapid_guessing', noisyItemSd: 120 }, true],
    ['fast_high_ability', { condition: 'rapid_guessing', fastHighAbilityShift: 0.55 }, false],
    ['varying_disc_035', { condition: 'rapid_guessing', varyingDiscSd: 0.35 }, false],
  ];

  for (const [sname, sspec, isNoisy] of stressSpecs) {
    const out: Record<string, SeedMetrics[]> = {
      B2_MultiEloNoRT: [],
      B3_MultiEloHardRG: [],
      B6_IrtRgStrat: [],
      B6_IrtRgCAT: [],
      B7_TameFullV3: [],
      P1_TameLite: [],
      P2_Lite_L1: [],
    };
    for (const seed of SUB_TEST_SEEDS) {
      const ds = generateV4Dataset(seed, N_TEST_LEARNERS, bank, bankByCefrIdx, sspec);
      out.B2_MultiEloNoRT.push(evalTameLite(ds, cfgB2));
      out.B3_MultiEloHardRG.push(evalTameLite(ds, cfgB3));
      out.B6_IrtRgStrat.push(evalIrtStratified(ds, true, locked.p1TauSec, locked.b6IrtRgWeight, 15, isNoisy));
      out.B6_IrtRgCAT.push(evalIrtCat(ds, true, locked.p1TauSec, locked.b6IrtRgWeight, 15, isNoisy));
      out.B7_TameFullV3.push(evalV3Reference(ds, 'full', false));
      out.P1_TameLite.push(evalTameLite(ds, cfgP1));
      out.P2_Lite_L1.push(evalTameLite(ds, cfgP2_L1));
    }
    e6Results[sname] = {};
    for (const [mn, arr] of Object.entries(out)) {
      const a = aggregateSeeds(arr);
      e6Results[sname][mn] = {
        rmseAvg: a.rmseAvg,
        rmse4Skills: a.rmse4Skills,
        biasAvg: a.biasAvg,
        biasByBand: a.biasByBand,
        rgFpr: a.rgFpr.mean,
        macroF1: a.macroF1.mean,
      };
      e6CsvLines.push([sname, mn, a.rmseAvg.mean, a.rmse4Skills.mean, a.biasAvg.mean, a.rgFpr.mean, a.macroF1.mean].join(','));
    }
  }
  console.log('  E6 complete.');

  // ==========================================================================
  // SAVE ALL JSON & CSV ARTIFACTS
  // ==========================================================================
  const elapsedSec = ((Date.now() - t0) / 1000).toFixed(1);
  const fullBundle = {
    metadata: {
      elapsedSec: Number(elapsedSec),
      nCalibSeeds: CALIB_SEEDS.length,
      nE1TestSeeds: E1_TEST_SEEDS.length,
      nSubTestSeeds: SUB_TEST_SEEDS.length,
      nTestLearners: N_TEST_LEARNERS,
      lockedConfig: locked,
    },
    E1: e1Results,
    E2: e2Results,
    E3: e3Results,
    E4: e4Results,
    E5: e5Results,
    E6: e6Results,
  };

  fs.writeFileSync(path.join(RES_DIR, 'v4_full_results.json'), JSON.stringify(fullBundle, null, 2));
  fs.writeFileSync(path.join(RES_DIR, 'E1_main.csv'), e1CsvLines.join('\n'));
  fs.writeFileSync(path.join(RES_DIR, 'E1_paired.csv'), e1PairedCsvLines.join('\n'));
  fs.writeFileSync(path.join(RES_DIR, 'E2_robustness.csv'), e2CsvLines.join('\n'));
  fs.writeFileSync(path.join(RES_DIR, 'E3_correlation.csv'), e3CsvLines.join('\n'));
  fs.writeFileSync(path.join(RES_DIR, 'E4_stopping.csv'), e4CsvLines.join('\n'));
  fs.writeFileSync(path.join(RES_DIR, 'E5_sensitivity.csv'), e5CsvLines.join('\n'));
  fs.writeFileSync(path.join(RES_DIR, 'E6_stress.csv'), e6CsvLines.join('\n'));

  console.log(`\n=== VN_V4 FULL SUITE COMPLETED IN ${elapsedSec}s ===`);
  console.log(`Saved JSON & 7 CSV logs to: ${RES_DIR}`);
}

main();
