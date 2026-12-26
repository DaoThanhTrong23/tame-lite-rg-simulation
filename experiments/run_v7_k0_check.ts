/**
 * V7 Supplement — Addressing MC1 (K_0 upper-boundary calibration check) from pbien_v6.docx:
 * 1. Expands the calibration grid for K_0 beyond 260 on the strictly separate calibration partition
 *    CALIB_SEEDS (20001..20020, N=500) using the exact pre-registered objective:
 *      score = 0.5 * RMSE_avg(Informative) + 0.5 * RMSE_avg(RG 20%)
 *    across K_0 in {110, 140, 170, 200, 230, 260, 290, 320, 360, 400, 450}
 *    and tau in {4.0, 5.0, 5.6, 6.5} for every alpha in {0.0, 0.05, 0.10, 0.20, 0.40},
 *    plus B2 (no RT).
 * 2. Evaluates sensitivity of B3 (alpha=0) vs P1 (alpha=0.1) across K_0 in {220, 260, 290, 320, 360, 400}
 *    (at tau=5.0s) on the independent extended test partition E26 (60001..60050, N=1,000)
 *    across Informative, RG 20%, High-Overlap 40%, and Fast-High-Ability Clean.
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
  const kGrid = [110, 140, 170, 200, 230, 260, 290, 320, 360, 400, 450];
  const tauGrid = [4.0, 5.0, 5.6, 6.5];
  const alphaGrid = [0.0, 0.05, 0.10, 0.20, 0.40];

  console.log('[MC1] Running expanded K0 calibration check on CALIB_SEEDS (20001..20020, N=500)...');
  const dsCalInf = CALIB_SEEDS.map((s) => generateV4Dataset(s, 500, bank, bankByCefrIdx, { condition: 'informative' }));
  const dsCalRg = CALIB_SEEDS.map((s) => generateV4Dataset(s, 500, bank, bankByCefrIdx, { condition: 'rapid_guessing' }));

  // 1. B2 (no RT) expanded calibration curve
  const b2Curve: { k0: number; infAvg: number; rgAvg: number; inf4Sk: number; rg4Sk: number; jointScore: number }[] = [];
  let bestB2 = { k0: 260, score: Infinity };
  for (const k0 of kGrid) {
    const cfg: TameLiteConfig = { ...DEFAULT_TAME_LITE_CONFIG, k0, kCap: k0, tauSec: 0, alpha: 1.0, spilloverMode: 'L0' };
    const infRes = dsCalInf.map((d) => evalCfg(d, cfg));
    const rgRes = dsCalRg.map((d) => evalCfg(d, cfg));
    const infAvg = infRes.reduce((a, r) => a + r.rmseAvg, 0) / infRes.length;
    const rgAvg = rgRes.reduce((a, r) => a + r.rmseAvg, 0) / rgRes.length;
    const inf4Sk = infRes.reduce((a, r) => a + r.rmse4Skills, 0) / infRes.length;
    const rg4Sk = rgRes.reduce((a, r) => a + r.rmse4Skills, 0) / rgRes.length;
    const jointScore = 0.5 * infAvg + 0.5 * rgAvg;
    b2Curve.push({
      k0,
      infAvg: Number(infAvg.toFixed(4)),
      rgAvg: Number(rgAvg.toFixed(4)),
      inf4Sk: Number(inf4Sk.toFixed(4)),
      rg4Sk: Number(rg4Sk.toFixed(4)),
      jointScore: Number(jointScore.toFixed(4)),
    });
    if (jointScore < bestB2.score) bestB2 = { k0, score: Number(jointScore.toFixed(4)) };
  }
  console.log(`  [B2 no-RT] best K0=${bestB2.k0}, jointScore=${bestB2.score}`);

  // 2. Elo-RG expanded calibration by alpha
  const bestByAlpha: Record<string, { k0: number; tauSec: number; infAvg: number; rgAvg: number; inf4Sk: number; rg4Sk: number; score: number }> = {};
  const curveAlpha0: { k0: number; infAvg: number; rgAvg: number; inf4Sk: number; rg4Sk: number; jointScore: number }[] = [];
  const curveAlpha01: { k0: number; infAvg: number; rgAvg: number; inf4Sk: number; rg4Sk: number; jointScore: number }[] = [];

  for (const alpha of alphaGrid) {
    let best = { k0: 260, tauSec: 5.0, infAvg: 0, rgAvg: 0, inf4Sk: 0, rg4Sk: 0, score: Infinity };
    for (const k0 of kGrid) {
      for (const tauSec of tauGrid) {
        const cfg: TameLiteConfig = { ...DEFAULT_TAME_LITE_CONFIG, k0, kCap: k0, tauSec, alpha, spilloverMode: 'L0' };
        const infRes = dsCalInf.map((d) => evalCfg(d, cfg));
        const rgRes = dsCalRg.map((d) => evalCfg(d, cfg));
        const infAvg = infRes.reduce((a, r) => a + r.rmseAvg, 0) / infRes.length;
        const rgAvg = rgRes.reduce((a, r) => a + r.rmseAvg, 0) / rgRes.length;
        const inf4Sk = infRes.reduce((a, r) => a + r.rmse4Skills, 0) / infRes.length;
        const rg4Sk = rgRes.reduce((a, r) => a + r.rmse4Skills, 0) / rgRes.length;
        const sc = 0.5 * infAvg + 0.5 * rgAvg;
        if (tauSec === 5.0 && alpha === 0.0) {
          curveAlpha0.push({
            k0,
            infAvg: Number(infAvg.toFixed(4)),
            rgAvg: Number(rgAvg.toFixed(4)),
            inf4Sk: Number(inf4Sk.toFixed(4)),
            rg4Sk: Number(rg4Sk.toFixed(4)),
            jointScore: Number(sc.toFixed(4)),
          });
        }
        if (tauSec === 5.0 && alpha === 0.1) {
          curveAlpha01.push({
            k0,
            infAvg: Number(infAvg.toFixed(4)),
            rgAvg: Number(rgAvg.toFixed(4)),
            inf4Sk: Number(inf4Sk.toFixed(4)),
            rg4Sk: Number(rg4Sk.toFixed(4)),
            jointScore: Number(sc.toFixed(4)),
          });
        }
        if (sc < best.score) {
          best = {
            k0,
            tauSec,
            infAvg: Number(infAvg.toFixed(4)),
            rgAvg: Number(rgAvg.toFixed(4)),
            inf4Sk: Number(inf4Sk.toFixed(4)),
            rg4Sk: Number(rg4Sk.toFixed(4)),
            score: Number(sc.toFixed(4)),
          };
        }
      }
    }
    bestByAlpha[String(alpha)] = best;
    console.log(`  [alpha=${alpha}] best (K0=${best.k0}, tau=${best.tauSec}s): joint=${best.score} (Inf=${best.infAvg}, RG=${best.rgAvg}; 4Sk Inf=${best.inf4Sk}, RG=${best.rg4Sk})`);
  }

  console.log('\n  [Calibration curve at tau=5.0s, alpha=0.0]:');
  for (const r of curveAlpha0) {
    console.log(`    K0=${r.k0}: joint=${r.jointScore.toFixed(2)} | InfAvg=${r.infAvg.toFixed(2)} | RGAvg=${r.rgAvg.toFixed(2)} | Inf4Sk=${r.inf4Sk.toFixed(2)} | RG4Sk=${r.rg4Sk.toFixed(2)}`);
  }

  // 3. Independent E26 test sensitivity across K0 in {220, 260, 290, 320, 360, 400}
  console.log('\n[MC1] Evaluating K0 sensitivity on independent E26 seeds (60001..60050, N=1000)...');
  const testK0s = [220, 260, 290, 320, 360, 400];
  const scenarios: [string, any][] = [
    ['informative', { condition: 'informative' }],
    ['rapid_guessing_20', { condition: 'rapid_guessing' }],
    ['high_overlap_40', { condition: 'informative', rgRate: 0.4, overlap: 'high' }],
    ['fast_high_ability_clean', { condition: 'informative', fastHighAbilityShift: 0.55 }],
  ];

  const e26Out: Record<string, any> = {};
  const csvLines = ['scenario,k0,B3_rmseAvg,B3_rmse4Skills,P1_rmseAvg,P1_rmse4Skills,dP1_B3_avg,ciAvgL,ciAvgH,dP1_B3_4Sk'];

  for (const [sname, spec] of scenarios) {
    e26Out[sname] = {};
    const byKey: Record<string, SeedMetrics[]> = {};
    for (const k0 of testK0s) {
      byKey[`B3_${k0}`] = [];
      byKey[`P1_${k0}`] = [];
    }
    for (const seed of E26_SEEDS) {
      const ds = generateV4Dataset(seed, 1000, bank, bankByCefrIdx, spec);
      for (const k0 of testK0s) {
        const cfgB3: TameLiteConfig = { ...DEFAULT_TAME_LITE_CONFIG, k0, kCap: k0, tauSec: 5.0, alpha: 0.0, spilloverMode: 'L0' };
        const cfgP1: TameLiteConfig = { ...DEFAULT_TAME_LITE_CONFIG, k0, kCap: k0, tauSec: 5.0, alpha: 0.1, spilloverMode: 'L0' };
        byKey[`B3_${k0}`].push(evalCfg(ds, cfgB3));
        byKey[`P1_${k0}`].push(evalCfg(ds, cfgP1));
      }
    }
    for (const k0 of testK0s) {
      const b3Avg = summarizeArr(byKey[`B3_${k0}`].map((x) => x.rmseAvg));
      const b3_4 = summarizeArr(byKey[`B3_${k0}`].map((x) => x.rmse4Skills));
      const p1Avg = summarizeArr(byKey[`P1_${k0}`].map((x) => x.rmseAvg));
      const p1_4 = summarizeArr(byKey[`P1_${k0}`].map((x) => x.rmse4Skills));
      const dAvg = summarizePaired(byKey[`P1_${k0}`].map((x) => x.rmseAvg), byKey[`B3_${k0}`].map((x) => x.rmseAvg));
      const d4 = summarizePaired(byKey[`P1_${k0}`].map((x) => x.rmse4Skills), byKey[`B3_${k0}`].map((x) => x.rmse4Skills));
      e26Out[sname][String(k0)] = {
        B3_rmseAvg: b3Avg,
        B3_rmse4Skills: b3_4,
        P1_rmseAvg: p1Avg,
        P1_rmse4Skills: p1_4,
        dP1_minus_B3_avg: dAvg,
        dP1_minus_B3_4Sk: d4,
      };
      csvLines.push([
        sname, k0, b3Avg.mean, b3_4.mean, p1Avg.mean, p1_4.mean,
        dAvg.mean, dAvg.ci95Low, dAvg.ci95High, d4.mean,
      ].join(','));
    }
    const summaryLine = testK0s
      .map((k0) => `K0=${k0}:B3=${e26Out[sname][String(k0)].B3_rmseAvg.mean.toFixed(2)}(4Sk=${e26Out[sname][String(k0)].B3_rmse4Skills.mean.toFixed(2)},P1-B3=${e26Out[sname][String(k0)].dP1_minus_B3_avg.mean.toFixed(2)})`)
      .join(' | ');
    console.log(`  [${sname}] ${summaryLine}`);
  }

  const outJson = {
    elapsedSec: Number(((Date.now() - t0) / 1000).toFixed(1)),
    kGrid,
    tauGrid,
    alphaGrid,
    b2ExpandedCalib: { best: bestB2, curve: b2Curve },
    eloRgExpandedCalibByAlpha: bestByAlpha,
    calibCurveAlpha0AtTau5: curveAlpha0,
    calibCurveAlpha01AtTau5: curveAlpha01,
    independentE26Sensitivity: e26Out,
  };
  fs.writeFileSync(path.join(RES_DIR, 'v7_k0_calibration_check.json'), JSON.stringify(outJson, null, 2));
  fs.writeFileSync(path.join(RES_DIR, 'E5_k0_sensitivity_v7.csv'), csvLines.join('\n'));
  console.log(`\nMC1 K0 check finished in ${outJson.elapsedSec}s`);
}

main();
