/**
 * VN_V5 Reproducible Benchmark Suite — Addressing MC1-MC8 (Phieu_phan_bien_VN_V4_HUIT.docx)
 * & V2 Review (Thu_phan_bien_FAME_KT_VN_V2.docx)
 *
 * Strictly disjoint seed partitions:
 *   - Calibration:       20001..20020 (20 seeds x 500 learners) -> configs/final_locked_v5.json
 *   - L2_obs Calib:      20101..20120 (20 seeds x 500 learners, observed L0 Elo only — zero latent truth!)
 *   - E1 Main Test:      50001..50200 (200 fresh seeds x 1,000 learners)
 *   - E2-E6 Extended:    60001..60050 (50 fresh seeds disjoint from E1 x 1,000 learners)
 */

import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import {
  DEFAULT_TAME_LITE_CONFIG,
  SKILLS,
  SkillVector,
  TameLiteConfig,
  computeRtWeight,
  runTameLiteSession,
} from '../src/tame_lite.js';
import {
  BankQuestion,
  FastIrt4DEap,
  FastIrtEap,
  PrecomputedBankTables,
  RtMixtureModel,
  buildIrtTables,
  fitLogRtMixtureEM,
  posteriorRgProb,
  selectNextItemFisherFast,
} from '../src/irt_rg.js';
import {
  GeneratedDataset,
  OverlapLevel,
  ProfileStructure,
  V3Condition,
  computePearsonCorrMatrix,
  generateV4Dataset,
} from '../src/generator_v4.js';
import {
  PairedStat,
  SeedMetrics,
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
} from '../src/v3_legacy/tame-ablation-helper.js';

const DIR = path.dirname(fileURLToPath(import.meta.url));
const RESEARCH_ROOT = path.resolve(DIR, '..');
const CONFIG_DIR = path.join(RESEARCH_ROOT, 'configs');
const RES_DIR = path.join(RESEARCH_ROOT, 'results', 'v5');
fs.mkdirSync(CONFIG_DIR, { recursive: true });
fs.mkdirSync(RES_DIR, { recursive: true });

const qbPath = path.join(RESEARCH_ROOT, 'data', 'questionBank_schema.json');
const bank: BankQuestion[] = JSON.parse(fs.readFileSync(qbPath, 'utf-8'));
const LEVELS = ['A1', 'A2', 'B1', 'B2', 'C1'] as const;
const bankByCefrIdx: Record<string, number[]> = {};
for (const lvl of LEVELS) bankByCefrIdx[lvl] = [];
bank.forEach((q, idx) => {
  if (bankByCefrIdx[q.cefr]) bankByCefrIdx[q.cefr].push(idx);
});
const irtTables: PrecomputedBankTables = buildIrtTables(bank);

// Strictly disjoint seed partitions (MC8)
const CALIB_SEEDS = Array.from({ length: 20 }, (_, i) => 20001 + i);
const CALIB_CORR_SEEDS = Array.from({ length: 20 }, (_, i) => 20101 + i);
const E1_TEST_SEEDS = Array.from({ length: 200 }, (_, i) => 50001 + i);
const E26_TEST_SEEDS = Array.from({ length: 50 }, (_, i) => 60001 + i);

const N_CALIB_LEARNERS = 500;
const N_TEST_LEARNERS = 1000;

function scalarVec(elo: number): SkillVector {
  return { Grammar: elo, Vocabulary: elo, Listening: elo, Reading: elo };
}

// ============================================================================
// MODEL RUNNERS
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

/** 1D IRT 3PL EAP (Stratified) — standard, threshold-RG, or 2-state RT-mixture */
function evalIrt1DStrat(
  ds: GeneratedDataset,
  mode: 'none' | 'threshold' | 'mixture',
  tauSec: number,
  rgWeight: number,
  mixModel?: RtMixtureModel,
  maxLen: number = 15,
  noisyBank: boolean = false
): SeedMetrics {
  const acc = new V4MetricAccumulator();
  for (const l of ds.learners) {
    const eap = new FastIrtEap();
    for (let j = 0; j < maxLen; j++) {
      const idx = l.stratifiedItemIndices[j];
      const inter = l.stratifiedInteractions[j];
      if (mode === 'mixture' && mixModel) {
        const pRg = posteriorRgProb(inter.timeTakenMs, mixModel);
        if (noisyBank) eap.updateMixtureDirect(ds.estBankDifficulties[idx], inter.isCorrect, pRg);
        else eap.updateMixtureByIdx(irtTables, idx, inter.isCorrect, pRg);
      } else {
        let w = 1.0;
        if (mode === 'threshold') {
          w = computeRtWeight(inter.timeTakenMs, tauSec, rgWeight, 'weight1').weight;
        }
        if (noisyBank) eap.updateDirect(ds.estBankDifficulties[idx], inter.isCorrect, w);
        else eap.updateByIdx(irtTables, idx, inter.isCorrect, w);
      }
    }
    acc.addLearner(l.trueProf, scalarVec(eap.getMean()), maxLen);
  }
  return acc.finalize();
}

/** 1D IRT 3PL CAT (Fisher information selection) */
function evalIrt1DCat(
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
      if (useRg) w = computeRtWeight(inter.timeTakenMs, tauSec, rgWeight, 'weight1').weight;
      if (noisyBank) eap.updateDirect(ds.estBankDifficulties[itemIdx], inter.isCorrect, w);
      else eap.updateByIdx(irtTables, itemIdx, inter.isCorrect, w);
      theta = eap.getMean();
    }
    acc.addLearner(l.trueProf, scalarVec(theta), maxLen);
  }
  return acc.finalize();
}

/**
 * 4D Between-Item IRT 3PL EAP (4xIRT 3PL — MC1 & MC5 fix):
 * Maintains 4 independent 3PL EAP posteriors on identical stratified items.
 */
function evalIrt4DStrat(
  ds: GeneratedDataset,
  mode: 'none' | 'threshold' | 'mixture',
  tauSec: number,
  rgWeight: number,
  mixModel?: RtMixtureModel,
  maxLen: number = 15,
  noisyBank: boolean = false
): SeedMetrics {
  const acc = new V4MetricAccumulator();
  for (const l of ds.learners) {
    const irt4 = new FastIrt4DEap();
    const validPerSkill = { Grammar: 0, Vocabulary: 0, Listening: 0, Reading: 0 };
    for (let j = 0; j < maxLen; j++) {
      const idx = l.stratifiedItemIndices[j];
      const sk = bank[idx].skillCategory;
      const inter = l.stratifiedInteractions[j];
      if (mode === 'mixture' && mixModel) {
        const pRg = posteriorRgProb(inter.timeTakenMs, mixModel);
        if (pRg < 0.5) validPerSkill[sk]++;
        if (noisyBank) irt4.updateMixtureDirect(sk, ds.estBankDifficulties[idx], inter.isCorrect, pRg);
        else irt4.updateMixtureByIdx(sk, irtTables, idx, inter.isCorrect, pRg);
      } else {
        let w = 1.0;
        if (mode === 'threshold') {
          const rtRes = computeRtWeight(inter.timeTakenMs, tauSec, rgWeight, 'weight1');
          w = rtRes.weight;
          if (!rtRes.isFlaggedRg) validPerSkill[sk]++;
        } else {
          validPerSkill[sk]++;
        }
        if (noisyBank) irt4.updateDirect(sk, ds.estBankDifficulties[idx], inter.isCorrect, w);
        else irt4.updateByIdx(sk, irtTables, idx, inter.isCorrect, w);
      }
    }
    const insuffCov = SKILLS.some((s) => validPerSkill[s] < 2);
    acc.addLearner(l.trueProf, irt4.getSkillVector(), maxLen, false, insuffCov);
  }
  return acc.finalize();
}

/** Internal Reference B7: V3 TAME-full & TAME-noAsymK */
function evalV3Reference(ds: GeneratedDataset, variant: 'full' | 'noAsymK'): SeedMetrics {
  const acc = new V4MetricAccumulator();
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
      const tMs = inter.timeTakenMs === null ? 8000 : inter.timeTakenMs;
      const oldElo = prof[sk];

      let res: { newUserElo: number; newQuestionElo: number };
      if (variant === 'full') {
        res = updateAdvancedElo(oldElo, b, inter.isCorrect, tMs, FAME_KT_CONFIG.IRT.DEFAULT_GUESSING_PROBABILITY, FAME_KT_CONFIG.ELO.K_DIAGNOSTIC);
      } else {
        res = updateTameVariant(oldElo, b, inter.isCorrect, tMs, {
          ...PROD_EQUIVALENT_OPTIONS,
          useAsymK: false,
          kBase: FAME_KT_CONFIG.ELO.K_DIAGNOSTIC,
        });
      }
      prof[sk] = res.newUserElo;
      applySkillSpillover(prof, sk, oldElo, inter.isCorrect);

      const avgNow = Math.round((prof.Grammar + prof.Vocabulary + prof.Listening + prof.Reading) / 4);
      eloHistory.push(avgNow);
      const stop = variant === 'full' ? checkEarlyStop(eloHistory) : checkEarlyStopVariant(eloHistory, true);
      if (stop) {
        stopped = true;
        break;
      }
    }
    acc.addLearner(l.trueProf, prof, qUsed, stopped, false);
  }
  return acc.finalize();
}

function aggregateSeeds(seeds: SeedMetrics[]) {
  const cmTotal = Array.from({ length: 5 }, () => [0, 0, 0, 0, 0]);
  for (const s of seeds) {
    for (let r = 0; r < 5; r++) for (let c = 0; c < 5; c++) cmTotal[r][c] += s.confusionMatrix[r][c];
  }
  const rgPrecs = seeds.map((s) => s.rgPrecision).filter((v): v is number => v !== null);
  const rgRecs = seeds.map((s) => s.rgRecall).filter((v): v is number => v !== null);
  const rgF1s = seeds.map((s) => s.rgF1).filter((v): v is number => v !== null);
  return {
    rmseAvg: summarizeArr(seeds.map((s) => s.rmseAvg)),
    rmse4Skills: summarizeArr(seeds.map((s) => s.rmse4Skills)),
    rmsePerSkill: {
      Grammar: summarizeArr(seeds.map((s) => s.rmsePerSkill.Grammar)),
      Vocabulary: summarizeArr(seeds.map((s) => s.rmsePerSkill.Vocabulary)),
      Listening: summarizeArr(seeds.map((s) => s.rmsePerSkill.Listening)),
      Reading: summarizeArr(seeds.map((s) => s.rmsePerSkill.Reading)),
    },
    biasAvg: summarizeArr(seeds.map((s) => s.biasAvg)),
    biasByBand: [0, 1, 2, 3, 4].map((b) => summarizeArr(seeds.map((s) => s.biasByBand[b]))),
    exactAccPct: summarizeArr(seeds.map((s) => s.exactAccPct)),
    within1Pct: summarizeArr(seeds.map((s) => s.within1Pct)),
    majorityExactPct: summarizeArr(seeds.map((s) => s.majorityExactPct)),
    majorityWithin1Pct: summarizeArr(seeds.map((s) => s.majorityWithin1Pct)),
    macroF1: summarizeArr(seeds.map((s) => s.macroF1)),
    balancedAccPct: summarizeArr(seeds.map((s) => s.balancedAccPct)),
    weightedKappa: summarizeArr(seeds.map((s) => s.weightedKappa)),
    recallByBand: [0, 1, 2, 3, 4].map((b) => summarizeArr(seeds.map((s) => s.recallByBand[b]))),
    avgQuestions: summarizeArr(seeds.map((s) => s.avgQuestions)),
    sdQuestions: summarizeArr(seeds.map((s) => s.sdQuestions)),
    earlyStopPct: summarizeArr(seeds.map((s) => s.earlyStopPct)),
    insufficientCoveragePct: summarizeArr(seeds.map((s) => s.insufficientCoveragePct)),
    rgPrecision: rgPrecs.length > 0 ? summarizeArr(rgPrecs) : null,
    rgRecall: rgRecs.length > 0 ? summarizeArr(rgRecs) : null,
    rgF1: rgF1s.length > 0 ? summarizeArr(rgF1s) : null,
    rgFpr: summarizeArr(seeds.map((s) => s.rgFpr)),
    confusionMatrixTotal: cmTotal,
  };
}

// ============================================================================
// STAGE 2: CALIBRATION (20 SEEDS 20001..20020) -> LOCKED BEFORE TEST
// ============================================================================
interface LockedV5Config {
  lockedAtIso: string;
  calibSeeds: number[];
  calibCorrSeeds: number[];
  e1TestSeedsRange: [number, number];
  e26TestSeedsRange: [number, number];
  b1ClassicK: number;
  b2MultiEloK: number;
  p1K0: number;
  p1TauSec: number;
  p1Alpha: number;
  b6Irt1DRgWeight: number;
  b6Irt4DRgWeight: number;
  p2K0: number;
  p2SpilloverLambda: number;
  rtMixCalib: RtMixtureModel;
  calibObsCorrMatrices: Record<ProfileStructure, number[][]>;
  calibObsMeanRho: Record<ProfileStructure, number>;
}

function runCalibrationV5(): LockedV5Config {
  console.log('\n[STAGE 2 - V5 CALIBRATION] Running on 20 seeds (20001..20020, N=500)...');
  const dsInf = CALIB_SEEDS.map((s) => generateV4Dataset(s, N_CALIB_LEARNERS, bank, bankByCefrIdx, { condition: 'informative' }));
  const dsRg = CALIB_SEEDS.map((s) => generateV4Dataset(s, N_CALIB_LEARNERS, bank, bankByCefrIdx, { condition: 'rapid_guessing' }));

  // 1. Classic 1D Elo K
  let bestB1K = 45, bestB1Score = Infinity;
  for (const k of [25, 32, 40, 45, 55, 65, 80]) {
    const sc = dsInf.reduce((a, d) => a + evalClassic1D(d, k).rmseAvg, 0) / dsInf.length;
    if (sc < bestB1Score) { bestB1Score = sc; bestB1K = k; }
  }

  // 2. Multi-Elo No-RT K
  let bestB2K = 220, bestB2Score = Infinity;
  for (const k of [75, 110, 140, 180, 220, 260]) {
    const cfg: TameLiteConfig = { ...DEFAULT_TAME_LITE_CONFIG, k0: k, kCap: k, tauSec: 0, alpha: 1.0, spilloverMode: 'L0' };
    const sc = dsInf.reduce((a, d) => a + evalTameLite(d, cfg).rmseAvg, 0) / dsInf.length;
    if (sc < bestB2Score) { bestB2Score = sc; bestB2K = k; }
  }

  // 3. TAME-Lite P1 (K_0, tau, alpha) minimizing 0.5*Inf + 0.5*RG RMSE_avg (no separate vacuous K_cap: K_ij = K_0 * w(t))
  let bestP1 = { k0: 220, tauSec: 5.0, alpha: 0.1, score: Infinity };
  for (const k0 of [110, 140, 180, 220, 260]) {
    for (const tauSec of [4.0, 5.0, 5.6, 6.5]) {
      for (const alpha of [0.0, 0.1, 0.2]) {
        const cfg: TameLiteConfig = { ...DEFAULT_TAME_LITE_CONFIG, k0, kCap: k0, tauSec, alpha, spilloverMode: 'L0' };
        const mInf = dsInf.reduce((a, d) => a + evalTameLite(d, cfg).rmseAvg, 0) / dsInf.length;
        const mRg = dsRg.reduce((a, d) => a + evalTameLite(d, cfg).rmseAvg, 0) / dsRg.length;
        const sc = 0.5 * mInf + 0.5 * mRg;
        if (sc < bestP1.score) bestP1 = { k0, tauSec, alpha, score: sc };
      }
    }
  }
  // Note: if alpha=0.0 wins calibration (confirming MC2!), record the optimal alpha AND keep soft alpha=0.1 explicitly for P1 vs B3 comparison!
  console.log(`  [CALIB NOTE] Grid-best (K0, tau, alpha) = (${bestP1.k0}, ${bestP1.tauSec}s, alpha=${bestP1.alpha}), score=${bestP1.score.toFixed(2)}`);

  // 4. B6-1D and B6-4D threshold weight calibration at same tau
  let bestB61DW = 0.0, bestB61DScore = Infinity;
  let bestB64DW = 0.0, bestB64DScore = Infinity;
  for (const w of [0.0, 0.1, 0.2, 0.4]) {
    const s1 = 0.5 * (dsInf.reduce((a, d) => a + evalIrt1DStrat(d, 'threshold', bestP1.tauSec, w).rmseAvg, 0) / dsInf.length)
             + 0.5 * (dsRg.reduce((a, d) => a + evalIrt1DStrat(d, 'threshold', bestP1.tauSec, w).rmseAvg, 0) / dsRg.length);
    if (s1 < bestB61DScore) { bestB61DScore = s1; bestB61DW = w; }

    const s4 = 0.5 * (dsInf.reduce((a, d) => a + evalIrt4DStrat(d, 'threshold', bestP1.tauSec, w).rmse4Skills, 0) / dsInf.length)
             + 0.5 * (dsRg.reduce((a, d) => a + evalIrt4DStrat(d, 'threshold', bestP1.tauSec, w).rmse4Skills, 0) / dsRg.length);
    if (s4 < bestB64DScore) { bestB64DScore = s4; bestB64DW = w; }
  }

  // 5. Unsupervised 2-state log-RT Mixture EM fitted strictly on calibration RG RT samples (NO true RG labels!)
  const calibRtSamples: number[] = [];
  for (const d of dsRg) {
    for (const l of d.learners) {
      for (const inter of l.stratifiedInteractions) {
        if (inter.timeTakenMs !== null) calibRtSamples.push(inter.timeTakenMs / 1000);
      }
    }
  }
  const rtMixCalib = fitLogRtMixtureEM(calibRtSamples);
  console.log(`  [CALIB MIX-EM] Unsupervised log-RT mixture: piRg=${rtMixCalib.piRg}, medRg=${Math.exp(rtMixCalib.muRg).toFixed(2)}s (sd=${rtMixCalib.sdRg}), medSol=${Math.exp(rtMixCalib.muSol).toFixed(2)}s (sd=${rtMixCalib.sdSol})`);

  // 6. P2_L1 (K0, lambda) on calibration seeds minimizing joint RMSE_4Skills
  let bestP2K0 = 160, bestLam = 0.5, bestLamScore = Infinity;
  for (const k0 of [110, 140, 160, 180, 220]) {
    for (const lam of [0.10, 0.25, 0.50]) {
      const cfg: TameLiteConfig = { ...DEFAULT_TAME_LITE_CONFIG, k0, kCap: k0, tauSec: bestP1.tauSec, alpha: 0.0, spilloverMode: 'L1', spilloverLambda: lam };
      const sc = 0.5 * (dsInf.reduce((a, d) => a + evalTameLite(d, cfg).rmse4Skills, 0) / dsInf.length)
               + 0.5 * (dsRg.reduce((a, d) => a + evalTameLite(d, cfg).rmse4Skills, 0) / dsRg.length);
      if (sc < bestLamScore) { bestLamScore = sc; bestP2K0 = k0; bestLam = lam; }
    }
  }

  // 7. MC7 FIX: Observable L2_obs correlation matrix estimated PURELY from observed L0 Elo outputs on CALIB_CORR_SEEDS (ZERO latent truth!)
  const calibObsCorrMatrices = {} as Record<ProfileStructure, number[][]>;
  const calibObsMeanRho = {} as Record<ProfileStructure, number>;
  const cfgL0Obs: TameLiteConfig = { ...DEFAULT_TAME_LITE_CONFIG, k0: bestP1.k0, kCap: bestP1.k0, tauSec: bestP1.tauSec, alpha: 0.0, spilloverMode: 'L0' };
  for (const ps of ['v3_default', 'rho_00', 'rho_03', 'rho_07', 'spiky'] as ProfileStructure[]) {
    const estProfs: SkillVector[] = [];
    for (const s of CALIB_CORR_SEEDS) {
      const d = generateV4Dataset(s, N_CALIB_LEARNERS, bank, bankByCefrIdx, { condition: 'rapid_guessing', profileStructure: ps });
      for (const l of d.learners) {
        const items = l.stratifiedItemIndices.map((idx, j) => ({
          skill: bank[idx].skillCategory,
          difficultyElo: d.estBankDifficulties[idx],
          isCorrect: l.stratifiedInteractions[j].isCorrect,
          timeTakenMs: l.stratifiedInteractions[j].timeTakenMs,
        }));
        estProfs.push(runTameLiteSession(items, cfgL0Obs).proficiency);
      }
    }
    const obsCorr = computePearsonCorrMatrix(estProfs);
    calibObsCorrMatrices[ps] = obsCorr.matrix.map((row) => row.map((v) => Number(v.toFixed(4))));
    calibObsMeanRho[ps] = Number(obsCorr.meanOffDiag.toFixed(4));
  }
  console.log(`  [CALIB L2_OBS] Observable L0 Elo mean correlations:`, calibObsMeanRho);

  const locked: LockedV5Config = {
    lockedAtIso: new Date().toISOString(),
    calibSeeds: CALIB_SEEDS,
    calibCorrSeeds: CALIB_CORR_SEEDS,
    e1TestSeedsRange: [E1_TEST_SEEDS[0], E1_TEST_SEEDS[E1_TEST_SEEDS.length - 1]],
    e26TestSeedsRange: [E26_TEST_SEEDS[0], E26_TEST_SEEDS[E26_TEST_SEEDS.length - 1]],
    b1ClassicK: bestB1K,
    b2MultiEloK: bestB2K,
    p1K0: bestP1.k0,
    p1TauSec: bestP1.tauSec,
    p1Alpha: 0.1, // Fixed soft option (0.1) explicitly contrasted against hard B3 (alpha = 0.0) per MC2
    b6Irt1DRgWeight: bestB61DW,
    b6Irt4DRgWeight: bestB64DW,
    p2K0: bestP2K0,
    p2SpilloverLambda: bestLam,
    rtMixCalib,
    calibObsCorrMatrices,
    calibObsMeanRho,
  };
  fs.writeFileSync(path.join(CONFIG_DIR, 'final_locked_v5.json'), JSON.stringify(locked, null, 2));
  return locked;
}

// ============================================================================
// MAIN V5 SUITE RUNNER
// ============================================================================
function main() {
  const t0 = Date.now();
  const locked = runCalibrationV5();

  const cfgB2: TameLiteConfig = { ...DEFAULT_TAME_LITE_CONFIG, k0: locked.b2MultiEloK, kCap: locked.b2MultiEloK, tauSec: 0, alpha: 1.0, spilloverMode: 'L0' };
  const cfgB3: TameLiteConfig = { ...DEFAULT_TAME_LITE_CONFIG, k0: locked.p1K0, kCap: locked.p1K0, tauSec: locked.p1TauSec, alpha: 0.0, spilloverMode: 'L0' };
  const cfgP1: TameLiteConfig = { ...DEFAULT_TAME_LITE_CONFIG, k0: locked.p1K0, kCap: locked.p1K0, tauSec: locked.p1TauSec, alpha: locked.p1Alpha, spilloverMode: 'L0' };
  const cfgP1NoGuess: TameLiteConfig = { ...cfgB3, guessingC: 0.0 };
  const cfgP2_L1: TameLiteConfig = { ...cfgB3, k0: locked.p2K0, kCap: locked.p2K0, spilloverMode: 'L1', spilloverLambda: locked.p2SpilloverLambda };

  // ==========================================================================
  // E1: 4 RT CONDITIONS x 200 FRESH SEEDS (50001..50200)
  // ==========================================================================
  console.log('\n[E1 - V5] Running 4 RT conditions x 200 fresh seeds (50001..50200)...');
  const e1ModelNames = [
    'B1_Classic1D',
    'B2_MultiEloNoRT',
    'B3_MultiEloHardRG',
    'P1_SoftRG',
    'P1_NoGuessing',
    'P2_Hard_L1',
    'B5_Irt1DStrat',
    'B5_Irt1DCAT',
    'B6_Irt1DRgStrat',
    'B6_Irt1DRgCAT',
    'B6_Irt1DMixStrat',
    'B5_Irt4DStrat',
    'B6_Irt4DHardStrat',
    'B6_Irt4DSoftStrat',
    'B6_Irt4DMixStrat',
    'B7_TameFullV3',
    'B7_TameNoAsymK',
    'O_OracleRG',
  ] as const;

  const e1Results: Record<string, any> = {};
  const e1CsvLines = ['condition,model,rmseAvg,rmseAvgSD,rmse4Skills,rmseG,rmseV,rmseL,rmseR,biasAvg,exactAcc,within1,macroF1,balAcc,wKappa,avgQ,insuffCovPct,rgPrec,rgRec,rgFpr'];
  const e1PairedCsvLines = ['condition,contrast,dRmseAvg,ciAvgL,ciAvgH,relAvgPct,pRaw,pHolm,dRmse4,ci4L,ci4H'];
  const confirmatoryPairs: PairedStat[] = [];

  for (const cond of ['informative', 'weak', 'shuffled_null', 'rapid_guessing'] as V3Condition[]) {
    const perModel: Record<string, SeedMetrics[]> = {};
    for (const m of e1ModelNames) perModel[m] = [];

    for (const seed of E1_TEST_SEEDS) {
      const ds = generateV4Dataset(seed, N_TEST_LEARNERS, bank, bankByCefrIdx, { condition: cond });
      perModel.B1_Classic1D.push(evalClassic1D(ds, locked.b1ClassicK));
      perModel.B2_MultiEloNoRT.push(evalTameLite(ds, cfgB2));
      perModel.B3_MultiEloHardRG.push(evalTameLite(ds, cfgB3));
      perModel.P1_SoftRG.push(evalTameLite(ds, cfgP1));
      perModel.P1_NoGuessing.push(evalTameLite(ds, cfgP1NoGuess));
      perModel.P2_Hard_L1.push(evalTameLite(ds, cfgP2_L1));
      perModel.B5_Irt1DStrat.push(evalIrt1DStrat(ds, 'none', locked.p1TauSec, 1.0));
      perModel.B5_Irt1DCAT.push(evalIrt1DCat(ds, false, locked.p1TauSec, 1.0));
      perModel.B6_Irt1DRgStrat.push(evalIrt1DStrat(ds, 'threshold', locked.p1TauSec, locked.b6Irt1DRgWeight));
      perModel.B6_Irt1DRgCAT.push(evalIrt1DCat(ds, true, locked.p1TauSec, locked.b6Irt1DRgWeight));
      perModel.B6_Irt1DMixStrat.push(evalIrt1DStrat(ds, 'mixture', locked.p1TauSec, 0, locked.rtMixCalib));
      perModel.B5_Irt4DStrat.push(evalIrt4DStrat(ds, 'none', locked.p1TauSec, 1.0));
      perModel.B6_Irt4DHardStrat.push(evalIrt4DStrat(ds, 'threshold', locked.p1TauSec, 0.0));
      perModel.B6_Irt4DSoftStrat.push(evalIrt4DStrat(ds, 'threshold', locked.p1TauSec, 0.1));
      perModel.B6_Irt4DMixStrat.push(evalIrt4DStrat(ds, 'mixture', locked.p1TauSec, 0, locked.rtMixCalib));
      perModel.B7_TameFullV3.push(evalV3Reference(ds, 'full'));
      perModel.B7_TameNoAsymK.push(evalV3Reference(ds, 'noAsymK'));
      perModel.O_OracleRG.push(evalTameLite(ds, cfgB3, 15, true));
    }

    const modelsAgg: Record<string, any> = {};
    for (const m of e1ModelNames) {
      const a = aggregateSeeds(perModel[m]);
      modelsAgg[m] = a;
      e1CsvLines.push([
        cond, m, a.rmseAvg.mean, a.rmseAvg.sd, a.rmse4Skills.mean,
        a.rmsePerSkill.Grammar.mean, a.rmsePerSkill.Vocabulary.mean, a.rmsePerSkill.Listening.mean, a.rmsePerSkill.Reading.mean,
        a.biasAvg.mean, a.exactAccPct.mean, a.within1Pct.mean, a.macroF1.mean, a.balancedAccPct.mean, a.weightedKappa.mean,
        a.avgQuestions.mean, a.insufficientCoveragePct.mean,
        a.rgPrecision ? a.rgPrecision.mean : 'NA', a.rgRecall ? a.rgRecall.mean : 'NA', a.rgFpr.mean,
      ].join(','));
    }

    const contrastSpecs: [string, string, string, boolean][] = [
      ['B3_Hard - B2_NoRT', 'B3_MultiEloHardRG', 'B2_MultiEloNoRT', true],
      ['P1_Soft - B2_NoRT', 'P1_SoftRG', 'B2_MultiEloNoRT', true],
      ['P1_Soft - B3_Hard', 'P1_SoftRG', 'B3_MultiEloHardRG', true],
      ['B3_Hard - B6_4DHard', 'B3_MultiEloHardRG', 'B6_Irt4DHardStrat', true],
      ['B3_Hard - B6_4DMix', 'B3_MultiEloHardRG', 'B6_Irt4DMixStrat', true],
      ['B3_Hard - B6_1DRgStrat', 'B3_MultiEloHardRG', 'B6_Irt1DRgStrat', false],
      ['B3_Hard - P1_NoGuess', 'B3_MultiEloHardRG', 'P1_NoGuessing', false],
      ['P2_L1 - B2_NoRT', 'P2_Hard_L1', 'B2_MultiEloNoRT', true],
      ['P2_L1 - B7_V3', 'P2_Hard_L1', 'B7_TameFullV3', false],
      ['B3_Hard - O_Oracle', 'B3_MultiEloHardRG', 'O_OracleRG', false],
    ];
    const pairedMap: Record<string, any> = {};
    for (const [lbl, mA, mB, isConf] of contrastSpecs) {
      const pAvg = summarizePaired(perModel[mA].map((s) => s.rmseAvg), perModel[mB].map((s) => s.rmseAvg));
      const p4 = summarizePaired(perModel[mA].map((s) => s.rmse4Skills), perModel[mB].map((s) => s.rmse4Skills));
      if (isConf) confirmatoryPairs.push(pAvg);
      pairedMap[lbl] = { dRmseAvg: pAvg, dRmse4Skills: p4 };
    }
    e1Results[cond] = { models: modelsAgg, paired: pairedMap };
    console.log(
      `  E1 [${cond}] B2=${modelsAgg.B2_MultiEloNoRT.rmseAvg.mean.toFixed(2)}, B3(a=0)=${modelsAgg.B3_MultiEloHardRG.rmseAvg.mean.toFixed(2)}, P1(a=0.1)=${modelsAgg.P1_SoftRG.rmseAvg.mean.toFixed(2)}, B6_4DHard=${modelsAgg.B6_Irt4DHardStrat.rmseAvg.mean.toFixed(2)} (4Sk=${modelsAgg.B6_Irt4DHardStrat.rmse4Skills.mean.toFixed(2)}), B6_4DMix=${modelsAgg.B6_Irt4DMixStrat.rmseAvg.mean.toFixed(2)}, B6_1D=${modelsAgg.B6_Irt1DRgStrat.rmseAvg.mean.toFixed(2)}`
    );
  }

  applyHolmBonferroni(confirmatoryPairs);
  for (const cond of ['informative', 'weak', 'shuffled_null', 'rapid_guessing'] as V3Condition[]) {
    for (const [lbl, obj] of Object.entries<any>(e1Results[cond].paired)) {
      const r = obj.dRmseAvg as PairedStat;
      const r4 = obj.dRmse4Skills as PairedStat;
      e1PairedCsvLines.push([
        cond, lbl, r.mean, r.ci95Low, r.ci95High, r.relPct, r.pValueRaw, r.pValueHolm ?? 'exploratory',
        r4.mean, r4.ci95Low, r4.ci95High,
      ].join(','));
    }
  }

  // ==========================================================================
  // E2: RG RATE (0..40%) x 3 RT OVERLAP LEVELS — 50 DISJOINT SEEDS (60001..60050)
  // Includes paired 95% CIs for P1-B3, B3-B6_4DHard, B3-B6_4DMix (MC2 & MC5)
  // ==========================================================================
  console.log('\n[E2 - V5] Running RG rate x RT overlap on 50 disjoint seeds (60001..60050)...');
  const e2Results: any[] = [];
  const e2CsvLines = [
    'overlap,rgRatePct,B2_avg,B3_avg,B3_4Sk,P1_avg,P1_4Sk,B6_4DHard_avg,B6_4DHard_4Sk,B6_4DSoft_avg,B6_4DMix_avg,B6_4DMix_4Sk,B6_1DStrat_avg,B6_1DCAT_avg,dP1_B3_avg,dP1_B3_ciL,dP1_B3_ciH,dB3_4DHard_avg,dB3_4DHard_ciL,dB3_4DHard_ciH,dB3_4DMix_avg,dB3_4DMix_ciL,dB3_4DMix_ciH,rgPrec,rgRec',
  ];

  for (const ov of ['low', 'medium', 'high'] as OverlapLevel[]) {
    for (const pi of [0, 0.1, 0.2, 0.3, 0.4]) {
      const sB2: SeedMetrics[] = [], sB3: SeedMetrics[] = [], sP1: SeedMetrics[] = [];
      const s4H: SeedMetrics[] = [], s4S: SeedMetrics[] = [], s4M: SeedMetrics[] = [];
      const s1S: SeedMetrics[] = [], s1C: SeedMetrics[] = [];

      for (const seed of E26_TEST_SEEDS) {
        const ds = generateV4Dataset(seed, N_TEST_LEARNERS, bank, bankByCefrIdx, {
          condition: 'informative',
          rgRate: pi,
          overlap: ov,
        });
        sB2.push(evalTameLite(ds, cfgB2));
        sB3.push(evalTameLite(ds, cfgB3));
        sP1.push(evalTameLite(ds, cfgP1));
        s4H.push(evalIrt4DStrat(ds, 'threshold', locked.p1TauSec, 0.0));
        s4S.push(evalIrt4DStrat(ds, 'threshold', locked.p1TauSec, 0.1));
        s4M.push(evalIrt4DStrat(ds, 'mixture', locked.p1TauSec, 0, locked.rtMixCalib));
        s1S.push(evalIrt1DStrat(ds, 'threshold', locked.p1TauSec, locked.b6Irt1DRgWeight));
        s1C.push(evalIrt1DCat(ds, true, locked.p1TauSec, locked.b6Irt1DRgWeight));
      }

      const aB2 = aggregateSeeds(sB2), aB3 = aggregateSeeds(sB3), aP1 = aggregateSeeds(sP1);
      const a4H = aggregateSeeds(s4H), a4S = aggregateSeeds(s4S), a4M = aggregateSeeds(s4M);
      const a1S = aggregateSeeds(s1S), a1C = aggregateSeeds(s1C);

      const dP1_B3_avg = summarizePaired(sP1.map((x) => x.rmseAvg), sB3.map((x) => x.rmseAvg));
      const dP1_B3_4Sk = summarizePaired(sP1.map((x) => x.rmse4Skills), sB3.map((x) => x.rmse4Skills));
      const dB3_4H_avg = summarizePaired(sB3.map((x) => x.rmseAvg), s4H.map((x) => x.rmseAvg));
      const dB3_4H_4Sk = summarizePaired(sB3.map((x) => x.rmse4Skills), s4H.map((x) => x.rmse4Skills));
      const dB3_4M_avg = summarizePaired(sB3.map((x) => x.rmseAvg), s4M.map((x) => x.rmseAvg));
      const dB3_4M_4Sk = summarizePaired(sB3.map((x) => x.rmse4Skills), s4M.map((x) => x.rmse4Skills));

      const rec = {
        overlap: ov,
        rgRatePct: Math.round(pi * 100),
        B2: { avg: aB2.rmseAvg, r4: aB2.rmse4Skills },
        B3: { avg: aB3.rmseAvg, r4: aB3.rmse4Skills },
        P1: { avg: aP1.rmseAvg, r4: aP1.rmse4Skills },
        B6_4DHard: { avg: a4H.rmseAvg, r4: a4H.rmse4Skills },
        B6_4DSoft: { avg: a4S.rmseAvg, r4: a4S.rmse4Skills },
        B6_4DMix: { avg: a4M.rmseAvg, r4: a4M.rmse4Skills },
        B6_1DStrat: { avg: a1S.rmseAvg, r4: a1S.rmse4Skills },
        B6_1DCAT: { avg: a1C.rmseAvg, r4: a1C.rmse4Skills },
        paired: { dP1_B3_avg, dP1_B3_4Sk, dB3_4H_avg, dB3_4H_4Sk, dB3_4M_avg, dB3_4M_4Sk },
        rgPrecision: aB3.rgPrecision ? aB3.rgPrecision.mean : null,
        rgRecall: aB3.rgRecall ? aB3.rgRecall.mean : null,
        rgFpr: aB3.rgFpr.mean,
      };
      e2Results.push(rec);
      e2CsvLines.push([
        ov, rec.rgRatePct,
        aB2.rmseAvg.mean, aB3.rmseAvg.mean, aB3.rmse4Skills.mean, aP1.rmseAvg.mean, aP1.rmse4Skills.mean,
        a4H.rmseAvg.mean, a4H.rmse4Skills.mean, a4S.rmseAvg.mean, a4M.rmseAvg.mean, a4M.rmse4Skills.mean,
        a1S.rmseAvg.mean, a1C.rmseAvg.mean,
        dP1_B3_avg.mean, dP1_B3_avg.ci95Low, dP1_B3_avg.ci95High,
        dB3_4H_avg.mean, dB3_4H_avg.ci95Low, dB3_4H_avg.ci95High,
        dB3_4M_avg.mean, dB3_4M_avg.ci95Low, dB3_4M_avg.ci95High,
        rec.rgPrecision ?? 'NA', rec.rgRecall ?? 'NA',
      ].join(','));
    }
  }
  console.log('  E2 complete.');

  // ==========================================================================
  // E3: CORRELATION STRUCTURES (L0 / L1 / Observable L2_obs) — 50 DISJOINT SEEDS
  // Reports BOTH dRmseAvg and dRmse4Skills with 95% CI (MC7)
  // ==========================================================================
  console.log('\n[E3 - V5] Running correlation & spiky spillover with observable L2_obs (50 disjoint seeds)...');
  const e3Results: any[] = [];
  const e3CsvLines = ['condition,profile,realizedRho,obsCalibRho,variant,rmseAvg,rmse4Skills,biasAvg,dAvg_vs_L0,dAvg_ciL,dAvg_ciH,d4Sk_vs_L0,d4Sk_ciL,d4Sk_ciH'];

  for (const cond of ['informative', 'rapid_guessing'] as V3Condition[]) {
    for (const ps of ['rho_00', 'rho_03', 'rho_07', 'spiky'] as ProfileStructure[]) {
      const variants: [string, TameLiteConfig][] = [
        ['L0_none', { ...cfgB3, spilloverMode: 'L0', spilloverLambda: 0 }],
        ['L1_010', { ...cfgB3, spilloverMode: 'L1', spilloverLambda: 0.1 }],
        ['L1_025', { ...cfgB3, spilloverMode: 'L1', spilloverLambda: 0.25 }],
        ['L1_050', { ...cfgB3, spilloverMode: 'L1', spilloverLambda: 0.5 }],
        ['L2_obs', { ...cfgB3, spilloverMode: 'L2', spilloverLambda: 0.35, corrMatrix: locked.calibObsCorrMatrices[ps] }],
      ];
      const byVar: Record<string, SeedMetrics[]> = {};
      for (const [vn] of variants) byVar[vn] = [];
      let sumRho = 0;

      for (const seed of E26_TEST_SEEDS) {
        const ds = generateV4Dataset(seed, N_TEST_LEARNERS, bank, bankByCefrIdx, { condition: cond, profileStructure: ps });
        sumRho += ds.realizedMeanCorr;
        for (const [vn, vcfg] of variants) byVar[vn].push(evalTameLite(ds, vcfg));
      }
      const meanRho = Number((sumRho / E26_TEST_SEEDS.length).toFixed(3));
      const l0Avg = byVar.L0_none.map((s) => s.rmseAvg);
      const l0R4 = byVar.L0_none.map((s) => s.rmse4Skills);

      for (const [vn] of variants) {
        const agg = aggregateSeeds(byVar[vn]);
        const dAvg = summarizePaired(byVar[vn].map((s) => s.rmseAvg), l0Avg);
        const d4 = summarizePaired(byVar[vn].map((s) => s.rmse4Skills), l0R4);
        e3Results.push({
          condition: cond,
          profile: ps,
          realizedRho: meanRho,
          obsCalibRho: locked.calibObsMeanRho[ps],
          variant: vn,
          rmseAvg: agg.rmseAvg,
          rmse4Skills: agg.rmse4Skills,
          biasAvg: agg.biasAvg,
          dAvgVsL0: dAvg,
          d4SkVsL0: d4,
        });
        e3CsvLines.push([
          cond, ps, meanRho, locked.calibObsMeanRho[ps], vn,
          agg.rmseAvg.mean, agg.rmse4Skills.mean, agg.biasAvg.mean,
          dAvg.mean, dAvg.ci95Low, dAvg.ci95High,
          d4.mean, d4.ci95Low, d4.ci95High,
        ].join(','));
      }
    }
  }
  console.log('  E3 complete.');

  // ==========================================================================
  // E4: FRONTIER + GUARDED vs UNGUARDED EARLY STOPPING (MC7) — 50 DISJOINT SEEDS
  // ==========================================================================
  console.log('\n[E4 - V5] Running frontier & guarded vs unguarded early stopping (50 disjoint seeds)...');
  const e4Results: any = { rapid_guessing: [] };
  const e4CsvLines = ['config,avgQ_mean,avgQ_sd,rmseAvg,rmse4Skills,macroF1,insuffCovPct,earlyStopPct'];

  const e4Runs: [string, (ds: GeneratedDataset) => SeedMetrics][] = [
    ['B3_fixed_8', (ds) => evalTameLite(ds, cfgB3, 8)],
    ['B3_fixed_10', (ds) => evalTameLite(ds, cfgB3, 10)],
    ['B3_fixed_12', (ds) => evalTameLite(ds, cfgB3, 12)],
    ['B3_fixed_15', (ds) => evalTameLite(ds, cfgB3, 15)],
    ['P2_L1_fixed_15', (ds) => evalTameLite(ds, cfgP2_L1, 15)],
    ['B3_ES_guard_d10', (ds) => evalTameLite(ds, { ...cfgB3, useEarlyStop: true, minValidPerSkill: 2, esDelta: 10 }, 15)],
    ['B3_ES_noguard_d10', (ds) => evalTameLite(ds, { ...cfgB3, useEarlyStop: true, minValidPerSkill: 0, esDelta: 10 }, 15)],
    ['B3_ES_guard_d40', (ds) => evalTameLite(ds, { ...cfgB3, useEarlyStop: true, minValidPerSkill: 2, esDelta: 40 }, 15)],
    ['B3_ES_noguard_d40', (ds) => evalTameLite(ds, { ...cfgB3, useEarlyStop: true, minValidPerSkill: 0, esDelta: 40 }, 15)],
    ['P2_ES_guard_d40', (ds) => evalTameLite(ds, { ...cfgP2_L1, useEarlyStop: true, minValidPerSkill: 2, esDelta: 40 }, 15)],
    ['P2_ES_noguard_d40', (ds) => evalTameLite(ds, { ...cfgP2_L1, useEarlyStop: true, minValidPerSkill: 0, esDelta: 40 }, 15)],
    ['B2_fixed_15', (ds) => evalTameLite(ds, cfgB2, 15)],
    ['B6_4DHard_fixed_15', (ds) => evalIrt4DStrat(ds, 'threshold', locked.p1TauSec, 0.0, undefined, 15)],
    ['B6_1DStrat_fixed_15', (ds) => evalIrt1DStrat(ds, 'threshold', locked.p1TauSec, locked.b6Irt1DRgWeight, undefined, 15)],
  ];
  const e4ByCfg: Record<string, SeedMetrics[]> = {};
  for (const [k] of e4Runs) e4ByCfg[k] = [];
  for (const seed of E26_TEST_SEEDS) {
    const ds = generateV4Dataset(seed, N_TEST_LEARNERS, bank, bankByCefrIdx, { condition: 'rapid_guessing' });
    for (const [k, fn] of e4Runs) e4ByCfg[k].push(fn(ds));
  }
  for (const [k] of e4Runs) {
    const a = aggregateSeeds(e4ByCfg[k]);
    const rec = {
      config: k,
      avgQ: a.avgQuestions.mean,
      sdQ: a.sdQuestions.mean,
      rmseAvg: a.rmseAvg.mean,
      rmse4Skills: a.rmse4Skills.mean,
      macroF1: a.macroF1.mean,
      insuffCovPct: a.insufficientCoveragePct.mean,
      earlyStopPct: a.earlyStopPct.mean,
    };
    e4Results.rapid_guessing.push(rec);
    e4CsvLines.push([k, rec.avgQ, rec.sdQ, rec.rmseAvg, rec.rmse4Skills, rec.macroF1, rec.insuffCovPct, rec.earlyStopPct].join(','));
  }
  console.log('  E4 complete.');

  // ==========================================================================
  // E5 & E6: SENSITIVITY, MISSING RT & STRESS TESTS — 50 DISJOINT SEEDS
  // Explicitly computes P1(a=0.1) - B3(a=0) paired 95% CI under fast_high_ability (MC2!)
  // ==========================================================================
  console.log('\n[E5-E6 - V5] Running sensitivity, missing RT & stress tests (50 disjoint seeds)...');
  const e5Results: any[] = [];
  const e5CsvLines = ['param,value,infRmseAvg,rgRmseAvg,rgRmse4Skills,rgBias,rgFpr'];
  const evalE5 = (param: string, value: string, cfg: TameLiteConfig, missRate = 0) => {
    const sInf: SeedMetrics[] = [], sRg: SeedMetrics[] = [];
    for (const seed of E26_TEST_SEEDS) {
      const dI = generateV4Dataset(seed, N_TEST_LEARNERS, bank, bankByCefrIdx, { condition: 'informative', missingRtRate: missRate });
      const dR = generateV4Dataset(seed, N_TEST_LEARNERS, bank, bankByCefrIdx, { condition: 'rapid_guessing', missingRtRate: missRate });
      sInf.push(evalTameLite(dI, cfg));
      sRg.push(evalTameLite(dR, cfg));
    }
    const aI = aggregateSeeds(sInf), aR = aggregateSeeds(sRg);
    const rec = {
      param, value,
      infRmseAvg: aI.rmseAvg.mean,
      rgRmseAvg: aR.rmseAvg.mean,
      rgRmse4Skills: aR.rmse4Skills.mean,
      rgBias: aR.biasAvg.mean,
      rgFpr: aR.rgFpr.mean,
    };
    e5Results.push(rec);
    e5CsvLines.push([param, value, rec.infRmseAvg, rec.rgRmseAvg, rec.rgRmse4Skills, rec.rgBias, rec.rgFpr].join(','));
  };

  for (const tau of [3.0, 5.0, 5.6, 9.0]) evalE5('tauSec', String(tau), { ...cfgB3, tauSec: tau });
  for (const a of [0.0, 0.1, 0.2, 1.0]) evalE5('alpha', String(a), { ...cfgB3, alpha: a });
  for (const r0 of [1100, 1250, 1350]) evalE5('R0', String(r0), { ...cfgB3, initialElo: r0 });
  for (const mr of [0.1, 0.3]) {
    evalE5('missingRT_weight1', `${Math.round(mr * 100)}%`, { ...cfgB3, missingRtPolicy: 'weight1' }, mr);
    evalE5('missingRT_drop', `${Math.round(mr * 100)}%`, { ...cfgB3, missingRtPolicy: 'drop' }, mr);
  }

  const e6Specs: [string, any, boolean][] = [
    ['cold_start_noisy_b120', { condition: 'rapid_guessing', noisyItemSd: 120 }, true],
    ['fast_high_ability', { condition: 'rapid_guessing', fastHighAbilityShift: 0.55 }, false],
    ['fast_high_ability_clean', { condition: 'informative', fastHighAbilityShift: 0.55 }, false],
    ['varying_disc_035', { condition: 'rapid_guessing', varyingDiscSd: 0.35 }, false],
  ];
  const e6Results: Record<string, any> = {};
  const e6CsvLines = ['stress,model,rmseAvg,rmse4Skills,biasAvg,rgFpr'];

  for (const [sname, spec, isNoisy] of e6Specs) {
    const mRuns: Record<string, SeedMetrics[]> = {
      B2: [], B3: [], P1: [], P2_L1: [], B6_4DHard: [], B6_4DMix: [], B6_1DStrat: [], B7_V3: [],
    };
    for (const seed of E26_TEST_SEEDS) {
      const ds = generateV4Dataset(seed, N_TEST_LEARNERS, bank, bankByCefrIdx, spec);
      mRuns.B2.push(evalTameLite(ds, cfgB2));
      mRuns.B3.push(evalTameLite(ds, cfgB3));
      mRuns.P1.push(evalTameLite(ds, cfgP1));
      mRuns.P2_L1.push(evalTameLite(ds, cfgP2_L1));
      mRuns.B6_4DHard.push(evalIrt4DStrat(ds, 'threshold', locked.p1TauSec, 0.0, undefined, 15, isNoisy));
      mRuns.B6_4DMix.push(evalIrt4DStrat(ds, 'mixture', locked.p1TauSec, 0, locked.rtMixCalib, 15, isNoisy));
      mRuns.B6_1DStrat.push(evalIrt1DStrat(ds, 'threshold', locked.p1TauSec, locked.b6Irt1DRgWeight, undefined, 15, isNoisy));
      mRuns.B7_V3.push(evalV3Reference(ds, 'full'));
    }
    e6Results[sname] = {
      models: {} as Record<string, any>,
      paired_P1_minus_B3_avg: summarizePaired(mRuns.P1.map((x) => x.rmseAvg), mRuns.B3.map((x) => x.rmseAvg)),
      paired_P1_minus_B3_4Sk: summarizePaired(mRuns.P1.map((x) => x.rmse4Skills), mRuns.B3.map((x) => x.rmse4Skills)),
    };
    for (const [mk, arr] of Object.entries(mRuns)) {
      const a = aggregateSeeds(arr);
      e6Results[sname].models[mk] = { rmseAvg: a.rmseAvg, rmse4Skills: a.rmse4Skills, biasAvg: a.biasAvg, rgFpr: a.rgFpr.mean };
      e6CsvLines.push([sname, mk, a.rmseAvg.mean, a.rmse4Skills.mean, a.biasAvg.mean, a.rgFpr.mean].join(','));
    }
    console.log(
      `  E6 [${sname}] B3=${e6Results[sname].models.B3.rmseAvg.mean.toFixed(2)}, P1=${e6Results[sname].models.P1.rmseAvg.mean.toFixed(2)} (P1-B3=${e6Results[sname].paired_P1_minus_B3_avg.mean.toFixed(2)}), B6_4DHard=${e6Results[sname].models.B6_4DHard.rmseAvg.mean.toFixed(2)}, B6_4DMix=${e6Results[sname].models.B6_4DMix.rmseAvg.mean.toFixed(2)}, FPR=${e6Results[sname].models.B3.rgFpr.toFixed(2)}%`
    );
  }

  // Save all outputs
  const fullBundle = {
    metadata: {
      version: 'VN_V5',
      generatedAt: new Date().toISOString(),
      elapsedSec: Number(((Date.now() - t0) / 1000).toFixed(1)),
      lockedConfig: locked,
    },
    E1: e1Results,
    E2: e2Results,
    E3: e3Results,
    E4: e4Results,
    E5: e5Results,
    E6: e6Results,
  };
  fs.writeFileSync(path.join(RES_DIR, 'v5_full_results.json'), JSON.stringify(fullBundle, null, 2));
  fs.writeFileSync(path.join(RES_DIR, 'E1_main_v5.csv'), e1CsvLines.join('\n'));
  fs.writeFileSync(path.join(RES_DIR, 'E1_paired_v5.csv'), e1PairedCsvLines.join('\n'));
  fs.writeFileSync(path.join(RES_DIR, 'E2_robustness_v5.csv'), e2CsvLines.join('\n'));
  fs.writeFileSync(path.join(RES_DIR, 'E3_correlation_v5.csv'), e3CsvLines.join('\n'));
  fs.writeFileSync(path.join(RES_DIR, 'E4_stopping_v5.csv'), e4CsvLines.join('\n'));
  fs.writeFileSync(path.join(RES_DIR, 'E5_sensitivity_v5.csv'), e5CsvLines.join('\n'));
  fs.writeFileSync(path.join(RES_DIR, 'E6_stress_v5.csv'), e6CsvLines.join('\n'));
  console.log(`\n=== ALL V5 EXPERIMENTS COMPLETED IN ${fullBundle.metadata.elapsedSec}s ===`);
}

main();
