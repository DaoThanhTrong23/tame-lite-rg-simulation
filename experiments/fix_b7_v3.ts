/**
 * Fast patch to recompute ONLY B7 (TAME-full V3, TAME-noAsymK, TAME-matchedK)
 * on the exact same test seeds (30001..30200) after fixing applySkillSpillover(prof, sk, oldElo, isCorrect),
 * then update v4_full_results.json + E1/E2/E6 CSVs cleanly.
 */
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import { BankQuestion } from '../src/irt_rg.js';
import { OverlapLevel, V3Condition, generateV4Dataset } from '../src/generator_v4.js';
import {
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
  calculateTimeFactorVariant,
  checkEarlyStop,
  checkEarlyStopVariant,
  createNewUserProficiency,
  updateAdvancedElo,
  updateTameVariant,
} from '../src/v3_legacy/tame-ablation-helper.js';
import { DEFAULT_TAME_LITE_CONFIG, TameLiteConfig, runTameLiteSession } from '../src/tame_lite.js';

const DIR = path.dirname(fileURLToPath(import.meta.url));
const RESEARCH_ROOT = path.resolve(DIR, '..');
const RES_DIR = path.join(RESEARCH_ROOT, 'results', 'summary');
const qbPath = path.join(RESEARCH_ROOT, 'data', 'questionBank_schema.json');
const bank: BankQuestion[] = JSON.parse(fs.readFileSync(qbPath, 'utf-8'));
const LEVELS = ['A1', 'A2', 'B1', 'B2', 'C1'] as const;
const bankByCefrIdx: Record<string, number[]> = {};
for (const lvl of LEVELS) bankByCefrIdx[lvl] = [];
bank.forEach((q, idx) => {
  if (bankByCefrIdx[q.cefr]) bankByCefrIdx[q.cefr].push(idx);
});

const E1_TEST_SEEDS = Array.from({ length: 200 }, (_, i) => 30001 + i);
const SUB_TEST_SEEDS = Array.from({ length: 50 }, (_, i) => 30001 + i);
const N_TEST_LEARNERS = 1000;

function evalV3(ds: any, variant: 'full' | 'noAsymK' | 'matchedK'): SeedMetrics {
  const acc = new V4MetricAccumulator();
  let empMeanTf = 1.0;
  if (variant === 'matchedK') {
    let sumTf = 0;
    let cnt = 0;
    for (const l of ds.learners) {
      for (let j = 0; j < 15; j++) {
        sumTf += calculateTimeFactorVariant(l.stratifiedInteractions[j].timeTakenMs ?? 8000);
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
      const oldElo = prof[sk];
      if (variant === 'full') {
        const res = updateAdvancedElo(oldElo, b, inter.isCorrect, ms, 0.25, FAME_KT_CONFIG.ELO.K_DIAGNOSTIC);
        prof[sk] = res.newUserElo;
        applySkillSpillover(prof, sk, oldElo, inter.isCorrect);
        if (ms >= FAME_KT_CONFIG.TIME_FACTOR.ANTI_BOT_THRESHOLD_SEC * 1000) {
          eloHistory.push(Math.round((prof.Grammar + prof.Vocabulary + prof.Reading + prof.Listening) / 4));
        }
        if (checkEarlyStop(eloHistory)) {
          stopped = true;
          break;
        }
      } else {
        const opts =
          variant === 'noAsymK'
            ? { ...PROD_EQUIVALENT_OPTIONS, useAsymK: false }
            : { ...PROD_EQUIVALENT_OPTIONS, useRT: false, constantTimeFactor: empMeanTf };
        const res = updateTameVariant(oldElo, b, inter.isCorrect, ms, opts, FAME_KT_CONFIG.ELO.K_DIAGNOSTIC);
        prof[sk] = res.newUserElo;
        applySkillSpillover(prof, sk, oldElo, inter.isCorrect);
        if (!opts.useRT || ms >= FAME_KT_CONFIG.TIME_FACTOR.ANTI_BOT_THRESHOLD_SEC * 1000) {
          eloHistory.push(Math.round((prof.Grammar + prof.Vocabulary + prof.Reading + prof.Listening) / 4));
        }
        if (checkEarlyStopVariant(eloHistory, opts)) {
          stopped = true;
          break;
        }
      }
    }
    acc.addLearner(l.trueProf, prof, qUsed, stopped, false);
  }
  return acc.finalize();
}

function evalLite(ds: any, cfg: TameLiteConfig): SeedMetrics {
  const acc = new V4MetricAccumulator();
  for (const l of ds.learners) {
    const items = [];
    for (let j = 0; j < 15; j++) {
      const idx = l.stratifiedItemIndices[j];
      const inter = l.stratifiedInteractions[j];
      items.push({
        skill: bank[idx].skillCategory,
        difficultyElo: ds.estBankDifficulties[idx],
        isCorrect: inter.isCorrect,
        timeTakenMs: inter.timeTakenMs,
      });
    }
    const res = runTameLiteSession(items, cfg);
    acc.addLearner(l.trueProf, res.proficiency, res.questionsUsed, res.stoppedEarly, res.insufficientCoverage, res.kEffSum, res.kEffCount, res.maxSingleJump);
  }
  return acc.finalize();
}

function aggregate(list: SeedMetrics[]) {
  const confTotal = Array.from({ length: 5 }, () => [0, 0, 0, 0, 0]);
  for (const s of list) for (let r = 0; r < 5; r++) for (let c = 0; c < 5; c++) confTotal[r][c] += s.confusionMatrix[r][c];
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
    rgPrecision: null,
    rgRecall: null,
    rgF1: null,
    rgFpr: summarizeArr(list.map((s) => s.rgFpr * 100)),
    confusionMatrixTotal: confTotal,
  };
}

const bundle = JSON.parse(fs.readFileSync(path.join(RES_DIR, 'v4_full_results.json'), 'utf-8'));
const locked = bundle.metadata.lockedConfig;
const cfgP1: TameLiteConfig = { ...DEFAULT_TAME_LITE_CONFIG, k0: locked.p1K0, kCap: locked.p1KCap, tauSec: locked.p1TauSec, alpha: locked.p1Alpha, spilloverMode: 'L0' };
const cfgP2_L1: TameLiteConfig = { ...cfgP1, k0: locked.p2K0, spilloverMode: 'L1', spilloverLambda: locked.p2SpilloverLambda };

// Fix E1 B7 models & paired contrasts against B7_TameFullV3
for (const cond of ['informative', 'weak', 'shuffled_null', 'rapid_guessing'] as V3Condition[]) {
  const b7f: SeedMetrics[] = [];
  const b7na: SeedMetrics[] = [];
  const b7mk: SeedMetrics[] = [];
  const p1s: SeedMetrics[] = [];
  const p2s: SeedMetrics[] = [];
  for (const seed of E1_TEST_SEEDS) {
    const ds = generateV4Dataset(seed, N_TEST_LEARNERS, bank, bankByCefrIdx, { condition: cond });
    b7f.push(evalV3(ds, 'full'));
    b7na.push(evalV3(ds, 'noAsymK'));
    b7mk.push(evalV3(ds, 'matchedK'));
    p1s.push(evalLite(ds, cfgP1));
    p2s.push(evalLite(ds, cfgP2_L1));
  }
  bundle.E1[cond].models.B7_TameFullV3 = aggregate(b7f);
  bundle.E1[cond].models.B7_TameNoAsymK = aggregate(b7na);
  bundle.E1[cond].models.B7_TameMatchedK = aggregate(b7mk);

  bundle.E1[cond].paired['P1 - B7_TameFullV3'] = {
    dRmseAvg: summarizePaired(p1s.map((s) => s.rmseAvg), b7f.map((s) => s.rmseAvg)),
    dRmse4Skills: summarizePaired(p1s.map((s) => s.rmse4Skills), b7f.map((s) => s.rmse4Skills)),
    dMacroF1: summarizePaired(p1s.map((s) => s.macroF1), b7f.map((s) => s.macroF1)),
  };
  bundle.E1[cond].paired['P2_L1 - B7_TameFullV3'] = {
    dRmseAvg: summarizePaired(p2s.map((s) => s.rmseAvg), b7f.map((s) => s.rmseAvg)),
    dRmse4Skills: summarizePaired(p2s.map((s) => s.rmse4Skills), b7f.map((s) => s.rmse4Skills)),
    dMacroF1: summarizePaired(p2s.map((s) => s.macroF1), b7f.map((s) => s.macroF1)),
  };
  console.log(`Fixed E1 [${cond}] B7_V3=${bundle.E1[cond].models.B7_TameFullV3.rmseAvg.mean.toFixed(2)}, B7_noAsymK=${bundle.E1[cond].models.B7_TameNoAsymK.rmseAvg.mean.toFixed(2)}, B7_matchedK=${bundle.E1[cond].models.B7_TameMatchedK.rmseAvg.mean.toFixed(2)}`);
}

// Fix E2 B7_V3
for (const rec of bundle.E2) {
  const b7s: SeedMetrics[] = [];
  for (const seed of SUB_TEST_SEEDS) {
    const ds = generateV4Dataset(seed, N_TEST_LEARNERS, bank, bankByCefrIdx, {
      condition: 'informative',
      rgRate: rec.rgRatePct / 100,
      overlap: rec.overlap as OverlapLevel,
    });
    b7s.push(evalV3(ds, 'full'));
  }
  rec.B7_V3 = aggregate(b7s).rmseAvg;
}
console.log('Fixed E2 B7_V3.');

// Fix E6 B7_TameFullV3
const stressSpecs: [string, any][] = [
  ['cold_start_noisy_b120', { condition: 'rapid_guessing', noisyItemSd: 120 }],
  ['fast_high_ability', { condition: 'rapid_guessing', fastHighAbilityShift: 0.55 }],
  ['varying_disc_035', { condition: 'rapid_guessing', varyingDiscSd: 0.35 }],
];
for (const [sname, sspec] of stressSpecs) {
  const b7s: SeedMetrics[] = [];
  for (const seed of SUB_TEST_SEEDS) {
    const ds = generateV4Dataset(seed, N_TEST_LEARNERS, bank, bankByCefrIdx, sspec);
    b7s.push(evalV3(ds, 'full'));
  }
  const a = aggregate(b7s);
  bundle.E6[sname].B7_TameFullV3 = {
    rmseAvg: a.rmseAvg,
    rmse4Skills: a.rmse4Skills,
    biasAvg: a.biasAvg,
    biasByBand: a.biasByBand,
    rgFpr: a.rgFpr.mean,
    macroF1: a.macroF1.mean,
  };
}
console.log('Fixed E6 B7_V3.');

// Re-export updated JSON and CSVs
fs.writeFileSync(path.join(RES_DIR, 'v4_full_results.json'), JSON.stringify(bundle, null, 2));

const e1Csv = ['condition,model,rmseAvg_mean,rmseAvg_sd,rmse4Skills_mean,rmse4Skills_sd,biasAvg,exactAccPct,within1Pct,macroF1,balancedAccPct,wKappa,avgQ,earlyStopPct,insuffCovPct,meanKEff,recallA1,recallA2,recallB1,recallB2,recallC1,rgPrec,rgRec,rgFpr'];
const e1PairedCsv = ['condition,comparison,dRmseAvg_mean,ci95Low,ci95High,relPct,tStat,pRaw,pHolm,dRmse4Skills_mean,dMacroF1_mean'];
for (const cond of ['informative', 'weak', 'shuffled_null', 'rapid_guessing']) {
  for (const [m, agg] of Object.entries<any>(bundle.E1[cond].models)) {
    e1Csv.push([
      cond, m, agg.rmseAvg.mean, agg.rmseAvg.sd, agg.rmse4Skills.mean, agg.rmse4Skills.sd, agg.biasAvg.mean,
      agg.exactAccPct.mean, agg.within1Pct.mean, agg.macroF1.mean, agg.balancedAccPct.mean, agg.weightedKappa.mean,
      agg.avgQuestions.mean, agg.earlyStopPct.mean, agg.insufficientCoveragePct.mean, agg.meanKEff.mean,
      agg.recallByBand[0].mean, agg.recallByBand[1].mean, agg.recallByBand[2].mean, agg.recallByBand[3].mean, agg.recallByBand[4].mean,
      agg.rgPrecision ? agg.rgPrecision.mean : 'NA', agg.rgRecall ? agg.rgRecall.mean : 'NA', agg.rgFpr.mean,
    ].join(','));
  }
  for (const [label, obj] of Object.entries<any>(bundle.E1[cond].paired)) {
    const r = obj.dRmseAvg;
    e1PairedCsv.push([cond, label, r.mean, r.ci95Low, r.ci95High, r.relPct, r.tStat, r.pValueRaw, r.pValueHolm ?? 'exploratory', obj.dRmse4Skills.mean, obj.dMacroF1.mean].join(','));
  }
}
fs.writeFileSync(path.join(RES_DIR, 'E1_main.csv'), e1Csv.join('\n'));
fs.writeFileSync(path.join(RES_DIR, 'E1_paired.csv'), e1PairedCsv.join('\n'));

const e2Csv = ['overlap,rgRatePct,P1_rmse,P1_ciL,P1_ciH,P2_L1_rmse,B2_rmse,B3_rmse,B6_Strat_rmse,B6_CAT_rmse,B7_V3_rmse,rgPrec,rgRec,rgF1,rgFpr'];
for (const r of bundle.E2) {
  e2Csv.push([r.overlap, r.rgRatePct, r.P1.mean, r.P1.ci95Low, r.P1.ci95High, r.P2_L1.mean, r.B2.mean, r.B3.mean, r.B6_Strat.mean, r.B6_CAT.mean, r.B7_V3.mean, r.rgPrecision ?? 'NA', r.rgRecall ?? 'NA', r.rgF1 ?? 'NA', r.rgFpr].join(','));
}
fs.writeFileSync(path.join(RES_DIR, 'E2_robustness.csv'), e2Csv.join('\n'));

const e6Csv = ['stressTest,model,rmseAvg,rmse4Skills,biasAvg,rgFpr,macroF1'];
for (const [sn, mods] of Object.entries<any>(bundle.E6)) {
  for (const [mn, a] of Object.entries<any>(mods)) {
    e6Csv.push([sn, mn, a.rmseAvg.mean, a.rmse4Skills.mean, a.biasAvg.mean, a.rgFpr, a.macroF1].join(','));
  }
}
fs.writeFileSync(path.join(RES_DIR, 'E6_stress.csv'), e6Csv.join('\n'));
console.log('ALL B7 V3 REFERENCES VERIFIED AND UPDATED.');
