/**
 * Fast V6 Supplement (MC2 Recommended):
 * 1. Sweep alpha in {0.0, 0.05, 0.10, 0.20, 0.40, 1.00} with fixed K0=260, tau=5.0s
 *    on the E26 extended seed set (60001..60050) across Informative, RG 20%, High-Overlap 40%,
 *    and Fast High-Ability Clean (0% RG).
 * 2. Independently tune (K0, tau) on calibration seeds (20001..20020) specifically for alpha=0.10
 *    and compare against independently tuned alpha=0.0 on E26 (60001..60050) to verify whether
 *    fixing (K0, tau) altered the B3 vs P1 conclusion (MC2).
 */

import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import { DEFAULT_TAME_LITE_CONFIG, TameLiteConfig, runTameLiteSession } from '../src/tame_lite.js';
import { BankQuestion } from '../src/irt_rg.js';
import { generateV4Dataset } from '../src/generator_v4.js';
import { SeedMetrics, V4MetricAccumulator, summarizeArr, summarizePaired } from '../src/metrics_v4.js';

const DIR = path.dirname(fileURLToPath(import.meta.url));
const RESEARCH_ROOT = path.resolve(DIR, '..');
const RES_DIR = path.join(RESEARCH_ROOT, 'results', 'v5');
const qbPath = path.join(RESEARCH_ROOT, 'data', 'questionBank_schema.json');
const bank: BankQuestion[] = JSON.parse(fs.readFileSync(qbPath, 'utf-8'));

const LEVELS = ['A1', 'A2', 'B1', 'B2', 'C1'] as const;
const bankByCefrIdx: Record<string, number[]> = {};
for (const lvl of LEVELS) bankByCefrIdx[lvl] = [];
bank.forEach((q, idx) => {
  if (bankByCefrIdx[q.cefr]) bankByCefrIdx[q.cefr].push(idx);
});

const CALIB_SEEDS = Array.from({ length: 20 }, (_, i) => 20001 + i);
const E26_SEEDS = Array.from({ length: 50 }, (_, i) => 60001 + i);

function evalCfg(ds: ReturnType<typeof generateV4Dataset>, cfg: TameLiteConfig): SeedMetrics {
  const acc = new V4MetricAccumulator();
  for (const l of ds.learners) {
    const items = l.stratifiedItemIndices.map((idx, j) => ({
      skill: bank[idx].skillCategory,
      difficultyElo: ds.estBankDifficulties[idx],
      isCorrect: l.stratifiedInteractions[j].isCorrect,
      timeTakenMs: l.stratifiedInteractions[j].timeTakenMs,
    }));
    const res = runTameLiteSession(items, cfg);
    acc.addLearner(l.trueProf, res.proficiency, res.questionsUsed, res.stoppedEarly, res.insufficientCoverage);
  }
  return acc.finalize();
}

function main() {
  const t0 = Date.now();
  // Part 1: Independent calibration check for alpha = 0.0 vs alpha = 0.10 on CALIB_SEEDS (20001..20020)
  const dsCalInf = CALIB_SEEDS.map((s) => generateV4Dataset(s, 500, bank, bankByCefrIdx, { condition: 'informative' }));
  const dsCalRg = CALIB_SEEDS.map((s) => generateV4Dataset(s, 500, bank, bankByCefrIdx, { condition: 'rapid_guessing' }));

  const bestByAlpha: Record<string, { k0: number; tauSec: number; score: number }> = {};
  for (const alpha of [0.0, 0.05, 0.10, 0.20, 0.40]) {
    let best = { k0: 260, tauSec: 5.0, score: Infinity };
    for (const k0 of [180, 220, 260]) {
      for (const tauSec of [4.0, 5.0, 5.6, 6.5]) {
        const cfg: TameLiteConfig = { ...DEFAULT_TAME_LITE_CONFIG, k0, kCap: k0, tauSec, alpha, spilloverMode: 'L0' };
        const mInf = dsCalInf.reduce((a, d) => a + evalCfg(d, cfg).rmseAvg, 0) / dsCalInf.length;
        const mRg = dsCalRg.reduce((a, d) => a + evalCfg(d, cfg).rmseAvg, 0) / dsCalRg.length;
        const sc = 0.5 * mInf + 0.5 * mRg;
        if (sc < best.score) best = { k0, tauSec, score: Number(sc.toFixed(4)) };
      }
    }
    bestByAlpha[String(alpha)] = best;
    console.log(`  [CALIB alpha=${alpha}] best (K0=${best.k0}, tau=${best.tauSec}s), score=${best.score}`);
  }

  // Part 2: Sweep alpha in {0, 0.05, 0.10, 0.20, 0.40, 1.00} on E26_SEEDS (60001..60050)
  const alphas = [0.0, 0.05, 0.10, 0.20, 0.40, 1.0];
  const scenarios: [string, any][] = [
    ['informative', { condition: 'informative' }],
    ['rapid_guessing_20', { condition: 'rapid_guessing' }],
    ['high_overlap_40', { condition: 'informative', rgRate: 0.4, overlap: 'high' }],
    ['fast_high_ability_clean', { condition: 'informative', fastHighAbilityShift: 0.55 }],
  ];

  const sweepOut: Record<string, any> = {};
  const csvLines = ['scenario,alpha,rmseAvg,rmse4Skills,biasAvg,dAvg_vs_a0,ciAvgL,ciAvgH,d4Sk_vs_a0'];

  for (const [sname, spec] of scenarios) {
    const byA: Record<string, SeedMetrics[]> = {};
    for (const a of alphas) byA[String(a)] = [];
    for (const seed of E26_SEEDS) {
      const ds = generateV4Dataset(seed, 1000, bank, bankByCefrIdx, spec);
      for (const a of alphas) {
        const cfg: TameLiteConfig = { ...DEFAULT_TAME_LITE_CONFIG, k0: 260, kCap: 260, tauSec: 5.0, alpha: a, spilloverMode: 'L0' };
        byA[String(a)].push(evalCfg(ds, cfg));
      }
    }
    const baseAvg = byA['0'].map((x) => x.rmseAvg);
    const base4 = byA['0'].map((x) => x.rmse4Skills);
    sweepOut[sname] = {};
    for (const a of alphas) {
      const k = String(a);
      const rAvg = summarizeArr(byA[k].map((x) => x.rmseAvg));
      const r4 = summarizeArr(byA[k].map((x) => x.rmse4Skills));
      const bias = summarizeArr(byA[k].map((x) => x.biasAvg));
      const dAvg = summarizePaired(byA[k].map((x) => x.rmseAvg), baseAvg);
      const d4 = summarizePaired(byA[k].map((x) => x.rmse4Skills), base4);
      sweepOut[sname][k] = { rmseAvg: rAvg, rmse4Skills: r4, biasAvg: bias, dAvgVsA0: dAvg, d4SkVsA0: d4 };
      csvLines.push([sname, a, rAvg.mean, r4.mean, bias.mean, dAvg.mean, dAvg.ci95Low, dAvg.ci95High, d4.mean].join(','));
    }
    console.log(
      `  [${sname}] a=0:${sweepOut[sname]['0'].rmseAvg.mean.toFixed(2)} | a=0.05:${sweepOut[sname]['0.05'].rmseAvg.mean.toFixed(2)} | a=0.1:${sweepOut[sname]['0.1'].rmseAvg.mean.toFixed(2)} | a=0.2:${sweepOut[sname]['0.2'].rmseAvg.mean.toFixed(2)} | a=0.4:${sweepOut[sname]['0.4'].rmseAvg.mean.toFixed(2)} | a=1:${sweepOut[sname]['1'].rmseAvg.mean.toFixed(2)}`
    );
  }

  const outJson = {
    elapsedSec: Number(((Date.now() - t0) / 1000).toFixed(1)),
    independentCalibByAlpha: bestByAlpha,
    sweep: sweepOut,
  };
  fs.writeFileSync(path.join(RES_DIR, 'v6_alpha_sweep.json'), JSON.stringify(outJson, null, 2));
  fs.writeFileSync(path.join(RES_DIR, 'E5_alpha_sweep_v6.csv'), csvLines.join('\n'));
  console.log(`V6 alpha sweep finished in ${outJson.elapsedSec}s`);
}

main();
