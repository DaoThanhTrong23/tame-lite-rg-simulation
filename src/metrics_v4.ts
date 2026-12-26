/**
 * Complete Metrics & Paired Statistical Inference for VN_V4 (hdaneditv3.docx Section 9)
 * - RMSE_avg, RMSE_4Skills (exact Eq. 8), per-skill RMSE
 * - Overall Bias + per-band Bias (A1..C1)
 * - Exact Accuracy, +-1 Band Accuracy, Majority Baseline (Exact & +-1), Macro-F1, Balanced Accuracy, wKappa
 * - Per-band Recall (A1..C1) & 5x5 Confusion Matrix
 * - RG detection metrics: Precision, Recall, F1, False Positive Rate (FPR)
 * - Efficiency: AvgQ, SD(Q), Early-Stop %, Insufficient-Coverage %, Mean K_eff, MaxJump
 * - Seed-level paired t-CI 95%, two-sided p-value, and Holm-Bonferroni correction.
 */

import { SKILLS, Skill, SkillVector } from './tame_lite.js';

export const BANDS = ['A1', 'A2', 'B1', 'B2', 'C1'] as const;
export type Band = (typeof BANDS)[number];
const N_BANDS = 5;

export function eloToBandIdx(elo: number): number {
  if (elo < 1000) return 0; // A1
  if (elo < 1200) return 1; // A2
  if (elo < 1400) return 2; // B1
  if (elo < 1600) return 3; // B2
  return 4; // C1 (internal operating bands A1-C1)
}

export interface SeedMetrics {
  rmseAvg: number;
  rmse4Skills: number;
  rmsePerSkill: Record<Skill, number>;
  biasAvg: number;
  biasByBand: number[]; // length 5 (A1..C1)
  exactAccPct: number;
  within1Pct: number;
  majorityExactPct: number;
  majorityWithin1Pct: number;
  macroF1: number;
  balancedAccPct: number;
  weightedKappa: number;
  recallByBand: number[]; // length 5 (%)
  confusionMatrix: number[][];
  classCounts: number[];
  avgQuestions: number;
  sdQuestions: number;
  earlyStopPct: number;
  insufficientCoveragePct: number;
  meanKEff: number;
  maxSingleJump: number;
  rgPrecision: number | null;
  rgRecall: number | null;
  rgF1: number | null;
  rgFpr: number;
}

export class V4MetricAccumulator {
  private n = 0;
  private sqErrAvg = 0;
  private sumErrAvg = 0;
  private sqErr4 = 0;
  private sqErrSkill: Record<Skill, number> = { Grammar: 0, Vocabulary: 0, Listening: 0, Reading: 0 };
  private sumBiasBand = [0, 0, 0, 0, 0];
  private exact = 0;
  private within1 = 0;
  private conf: number[][] = Array.from({ length: N_BANDS }, () => [0, 0, 0, 0, 0]);
  private trueCounts = [0, 0, 0, 0, 0];
  private qSum = 0;
  private qSqSum = 0;
  private esCount = 0;
  private insuffCount = 0;
  private kEffSum = 0;
  private kEffCnt = 0;
  private maxJump = 0;

  // RG detection confusion counts
  private rgTp = 0;
  private rgFp = 0;
  private rgFn = 0;
  private rgTn = 0;

  public addLearner(
    trueProf: SkillVector,
    predProf: SkillVector,
    questionsUsed: number,
    stoppedEarly: boolean = false,
    insufficientCoverage: boolean = false,
    kEffSum: number = 0,
    kEffCnt: number = 0,
    maxSingleJump: number = 0
  ): void {
    this.n++;
    const trueAvg = (trueProf.Grammar + trueProf.Vocabulary + trueProf.Reading + trueProf.Listening) / 4;
    const predAvg = (predProf.Grammar + predProf.Vocabulary + predProf.Reading + predProf.Listening) / 4;
    const errAvg = predAvg - trueAvg;

    this.sqErrAvg += errAvg * errAvg;
    this.sumErrAvg += errAvg;

    for (const sk of SKILLS) {
      const e = predProf[sk] - trueProf[sk];
      this.sqErrSkill[sk] += e * e;
      this.sqErr4 += e * e;
    }

    const tIdx = eloToBandIdx(trueAvg);
    const pIdx = eloToBandIdx(predAvg);
    this.trueCounts[tIdx]++;
    this.sumBiasBand[tIdx] += errAvg;
    this.conf[tIdx][pIdx]++;
    if (tIdx === pIdx) this.exact++;
    if (Math.abs(tIdx - pIdx) <= 1) this.within1++;

    this.qSum += questionsUsed;
    this.qSqSum += questionsUsed * questionsUsed;
    if (stoppedEarly) this.esCount++;
    if (insufficientCoverage) this.insuffCount++;
    this.kEffSum += kEffSum;
    this.kEffCnt += kEffCnt;
    if (maxSingleJump > this.maxJump) this.maxJump = maxSingleJump;
  }

  public addRgCheck(trueRg: boolean, predRg: boolean): void {
    if (trueRg && predRg) this.rgTp++;
    else if (!trueRg && predRg) this.rgFp++;
    else if (trueRg && !predRg) this.rgFn++;
    else this.rgTn++;
  }

  public finalize(): SeedMetrics {
    const n = this.n;
    const rmseAvg = Math.sqrt(this.sqErrAvg / n);
    const rmse4Skills = Math.sqrt(this.sqErr4 / (4 * n));
    const rmsePerSkill: Record<Skill, number> = {
      Grammar: Math.sqrt(this.sqErrSkill.Grammar / n),
      Vocabulary: Math.sqrt(this.sqErrSkill.Vocabulary / n),
      Listening: Math.sqrt(this.sqErrSkill.Listening / n),
      Reading: Math.sqrt(this.sqErrSkill.Reading / n),
    };
    const biasAvg = this.sumErrAvg / n;
    const biasByBand = this.sumBiasBand.map((s, idx) => (this.trueCounts[idx] > 0 ? s / this.trueCounts[idx] : 0));

    // Majority class index (B1 in normal distribution)
    let majIdx = 0;
    for (let i = 1; i < N_BANDS; i++) {
      if (this.trueCounts[i] > this.trueCounts[majIdx]) majIdx = i;
    }
    const majorityExactPct = (this.trueCounts[majIdx] / n) * 100;
    let majW1 = 0;
    for (let i = 0; i < N_BANDS; i++) {
      if (Math.abs(i - majIdx) <= 1) majW1 += this.trueCounts[i];
    }
    const majorityWithin1Pct = (majW1 / n) * 100;

    // Macro-F1, Balanced Accuracy, Per-Band Recall
    let f1Sum = 0;
    let recSum = 0;
    let active = 0;
    const recallByBand = [0, 0, 0, 0, 0];
    for (let c = 0; c < N_BANDS; c++) {
      if (this.trueCounts[c] === 0) continue;
      active++;
      const tp = this.conf[c][c];
      let predPos = 0;
      for (let r = 0; r < N_BANDS; r++) predPos += this.conf[r][c];
      const prec = predPos > 0 ? tp / predPos : 0;
      const rec = tp / this.trueCounts[c];
      recallByBand[c] = rec * 100;
      recSum += rec;
      f1Sum += prec + rec > 0 ? (2 * prec * rec) / (prec + rec) : 0;
    }
    const macroF1 = active > 0 ? f1Sum / active : 0;
    const balancedAccPct = active > 0 ? (recSum / active) * 100 : 0;

    // Quadratic weighted Cohen's kappa
    const predCounts = [0, 0, 0, 0, 0];
    for (let r = 0; r < N_BANDS; r++) {
      for (let c = 0; c < N_BANDS; c++) predCounts[c] += this.conf[r][c];
    }
    let obsW = 0;
    let expW = 0;
    for (let r = 0; r < N_BANDS; r++) {
      for (let c = 0; c < N_BANDS; c++) {
        const w = ((r - c) * (r - c)) / 16;
        obsW += w * (this.conf[r][c] / n);
        expW += w * ((this.trueCounts[r] / n) * (predCounts[c] / n));
      }
    }
    const weightedKappa = expW > 0 ? 1 - obsW / expW : 0;

    const avgQ = this.qSum / n;
    const varQ = Math.max(0, this.qSqSum / n - avgQ * avgQ);
    const sdQ = Math.sqrt(varQ);

    const hasPos = this.rgTp + this.rgFn > 0;
    const rgPrecision = hasPos && this.rgTp + this.rgFp > 0 ? this.rgTp / (this.rgTp + this.rgFp) : hasPos ? 0 : null;
    const rgRecall = hasPos ? this.rgTp / (this.rgTp + this.rgFn) : null;
    const rgF1 =
      rgPrecision !== null && rgRecall !== null && rgPrecision + rgRecall > 0
        ? (2 * rgPrecision * rgRecall) / (rgPrecision + rgRecall)
        : hasPos
          ? 0
          : null;
    const rgFpr = this.rgFp + this.rgTn > 0 ? this.rgFp / (this.rgFp + this.rgTn) : 0;

    return {
      rmseAvg,
      rmse4Skills,
      rmsePerSkill,
      biasAvg,
      biasByBand,
      exactAccPct: (this.exact / n) * 100,
      within1Pct: (this.within1 / n) * 100,
      majorityExactPct,
      majorityWithin1Pct,
      macroF1,
      balancedAccPct,
      weightedKappa,
      recallByBand,
      confusionMatrix: this.conf,
      classCounts: this.trueCounts,
      avgQuestions: avgQ,
      sdQuestions: sdQ,
      earlyStopPct: (this.esCount / n) * 100,
      insufficientCoveragePct: (this.insuffCount / n) * 100,
      meanKEff: this.kEffCnt > 0 ? this.kEffSum / this.kEffCnt : 0,
      maxSingleJump: this.maxJump,
      rgPrecision,
      rgRecall,
      rgF1,
      rgFpr,
    };
  }
}

export interface StatSummary {
  mean: number;
  sd: number;
  ci95Low: number;
  ci95High: number;
}

export interface PairedStat extends StatSummary {
  tStat: number;
  pValueRaw: number;
  pValueHolm?: number;
  relPct?: number;
}

/** Standard normal CDF approximation (Abramowitz & Stegun 7.1.26) for large df >= 49 two-sided p-value */
function normCdf(x: number): number {
  const t = 1 / (1 + 0.2316419 * Math.abs(x));
  const d = 0.3989422804014327 * Math.exp((-x * x) / 2);
  const p = d * t * (0.31938153 + t * (-0.356563782 + t * (1.781477937 + t * (-1.821255978 + t * 1.330274429))));
  return x >= 0 ? 1 - p : p;
}

export function summarizeArr(vals: number[]): StatSummary {
  const n = vals.length;
  const mean = vals.reduce((a, b) => a + b, 0) / n;
  const v = n > 1 ? vals.reduce((a, b) => a + (b - mean) * (b - mean), 0) / (n - 1) : 0;
  const sd = Math.sqrt(v);
  // t critical value (~1.972 for n=200, ~2.009 for n=50, 2.093 for n=20)
  const tCrit = n >= 150 ? 1.972 : n >= 45 ? 2.01 : 2.093;
  const hw = n > 1 ? tCrit * (sd / Math.sqrt(n)) : 0;
  return {
    mean: Number(mean.toFixed(4)),
    sd: Number(sd.toFixed(4)),
    ci95Low: Number((mean - hw).toFixed(4)),
    ci95High: Number((mean + hw).toFixed(4)),
  };
}

export function summarizePaired(aVals: number[], bVals: number[]): PairedStat {
  const n = aVals.length;
  const diffs = aVals.map((a, i) => a - bVals[i]);
  const st = summarizeArr(diffs);
  const se = n > 1 ? st.sd / Math.sqrt(n) : 0;
  const tStat = se > 1e-12 ? st.mean / se : 0;
  const pRaw = se > 1e-12 ? 2 * (1 - normCdf(Math.abs(tStat))) : 1.0;
  const meanB = bVals.reduce((a, b) => a + b, 0) / n;
  const relPct = Math.abs(meanB) > 1e-9 ? Number(((st.mean / meanB) * 100).toFixed(3)) : 0;
  return {
    ...st,
    tStat: Number(tStat.toFixed(3)),
    pValueRaw: Number(pRaw.toExponential(3)),
    relPct,
  };
}

export function applyHolmBonferroni(items: PairedStat[]): void {
  const m = items.length;
  const order = items.map((it, idx) => ({ idx, p: it.pValueRaw })).sort((a, b) => a.p - b.p);
  let maxPrev = 0;
  for (let rank = 0; rank < m; rank++) {
    const adj = Math.min(1.0, Math.max(maxPrev, order[rank].p * (m - rank)));
    maxPrev = adj;
    items[order[rank].idx].pValueHolm = Number(adj.toExponential(3));
  }
}
