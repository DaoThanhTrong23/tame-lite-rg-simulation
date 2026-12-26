/**
 * Fast Precomputed Psychometric IRT 3PL Baselines (V5 — Addressing MC1 & MC5):
 * - 1D IRT 3PL EAP (explicitly labeled 1D):
 *     * B5_Irt1DStrat / B5_Irt1DCAT: standard 3PL EAP (no RG handling)
 *     * B6_Irt1DRgStrat / B6_Irt1DRgCAT: 1D 3PL EAP with t < tau RG down-weighting
 *     * B6_Irt1DMixStrat: 1D 2-state RT-mixture IRT (Wise & DeMars 2006 style, p_RG(t) fitted strictly on calibration RT)
 * - 4D Between-Item IRT 3PL EAP (4xIRT 3PL — independent 3PL EAP per skill component):
 *     * B5_Irt4DStrat: 4xIRT 3PL on stratified items (no RG handling)
 *     * B6_Irt4DHardStrat: 4xIRT 3PL Effort-Moderated hard filter (w = 0 when t < tau, Wise & DeMars 2006)
 *     * B6_Irt4DSoftStrat: 4xIRT 3PL soft tempered likelihood (w = alpha when t < tau)
 *     * B6_Irt4DMixStrat: 4xIRT 3PL 2-state RT-mixture (p_RG(t) estimated strictly on calibration RT; zero test-time labels)
 *
 * Precomputes P, log(P), log(1-P), and Fisher information across 151 Elo grid points [600..2100 step 10],
 * prior N(1300, 300^2), slope ln(10)/400, c = 0.25.
 */

import { SKILLS, Skill, SkillVector } from './tame_lite.js';

export interface BankQuestion {
  id: string;
  cefr: string;
  skillCategory: Skill;
  difficultyElo: number;
}

export const GRID_MIN = 600;
export const GRID_MAX = 2100;
export const GRID_STEP = 10;
export const GRID_POINTS: number[] = [];
for (let x = GRID_MIN; x <= GRID_MAX; x += GRID_STEP) {
  GRID_POINTS.push(x);
}
export const N_GRID = GRID_POINTS.length;

export const PRIOR_MEAN = 1300;
export const PRIOR_SD = 300;
export const LOG_PRIOR = new Float64Array(N_GRID);
for (let i = 0; i < N_GRID; i++) {
  const z = (GRID_POINTS[i] - PRIOR_MEAN) / PRIOR_SD;
  LOG_PRIOR[i] = -0.5 * z * z;
}

export const C_GUESS = 0.25;
export const D_SCALE = Math.LN10 / 400;

export function prob3PL(thetaElo: number, bElo: number, c: number = C_GUESS, disc: number = 1.0): number {
  const pKnow = 1 / (1 + Math.pow(10, (disc * (bElo - thetaElo)) / 400));
  return c + (1 - c) * pKnow;
}

export function fisherInfo3PL(thetaElo: number, bElo: number, c: number = C_GUESS): number {
  const p = prob3PL(thetaElo, bElo, c);
  const q = 1 - p;
  if (p <= 1e-12 || q <= 1e-12) return 0;
  const num = D_SCALE * D_SCALE * (p - c) * (p - c) * q;
  const den = (1 - c) * (1 - c) * p;
  return num / den;
}

export interface PrecomputedBankTables {
  bank: BankQuestion[];
  idToIdx: Map<string, number>;
  probP: Float64Array[]; // [itemIdx][gridIdx]
  logP: Float64Array[];
  logQ: Float64Array[];
  fisher: Float64Array[];
}

export function buildIrtTables(bank: BankQuestion[]): PrecomputedBankTables {
  const idToIdx = new Map<string, number>();
  const probP: Float64Array[] = new Array(bank.length);
  const logP: Float64Array[] = new Array(bank.length);
  const logQ: Float64Array[] = new Array(bank.length);
  const fisher: Float64Array[] = new Array(bank.length);

  for (let idx = 0; idx < bank.length; idx++) {
    const q = bank[idx];
    idToIdx.set(q.id, idx);
    const pp = new Float64Array(N_GRID);
    const lp = new Float64Array(N_GRID);
    const lq = new Float64Array(N_GRID);
    const fi = new Float64Array(N_GRID);
    for (let g = 0; g < N_GRID; g++) {
      const p = prob3PL(GRID_POINTS[g], q.difficultyElo, C_GUESS);
      pp[g] = p;
      lp[g] = Math.log(Math.max(1e-12, p));
      lq[g] = Math.log(Math.max(1e-12, 1 - p));
      fi[g] = fisherInfo3PL(GRID_POINTS[g], q.difficultyElo, C_GUESS);
    }
    probP[idx] = pp;
    logP[idx] = lp;
    logQ[idx] = lq;
    fisher[idx] = fi;
  }

  return { bank, idToIdx, probP, logP, logQ, fisher };
}

/**
 * Unsupervised 2-component Gaussian mixture on log(RT_sec) fitted strictly on calibration data (EM).
 * Component 0 (lower mean) represents rapid-guessing RT; component 1 (higher mean) represents solution RT.
 * Used for 2-state mixture IRT (Wise & DeMars 2006 extension) without ever using true RG labels!
 */
export interface RtMixtureModel {
  piRg: number;
  muRg: number;
  sdRg: number;
  muSol: number;
  sdSol: number;
}

function normalPdf(x: number, mu: number, sd: number): number {
  const z = (x - mu) / sd;
  return Math.exp(-0.5 * z * z) / (sd * Math.sqrt(2 * Math.PI));
}

export function fitLogRtMixtureEM(rtSecSamples: number[], maxIter: number = 80): RtMixtureModel {
  const xs = rtSecSamples.filter((t) => Number.isFinite(t) && t > 0).map((t) => Math.log(t));
  const n = xs.length;
  if (n < 20) {
    return { piRg: 0.15, muRg: Math.log(2.6), sdRg: 0.35, muSol: Math.log(19.0), sdSol: 0.50 };
  }
  const sorted = [...xs].sort((a, b) => a - b);
  let piRg = 0.15;
  let muRg = sorted[Math.floor(0.10 * n)];
  let muSol = sorted[Math.floor(0.65 * n)];
  let sdRg = 0.40;
  let sdSol = 0.50;

  for (let it = 0; it < maxIter; it++) {
    let sumG = 0;
    let sumS = 0;
    let sumGx = 0;
    let sumSx = 0;
    const resp = new Float64Array(n);

    for (let i = 0; i < n; i++) {
      const x = xs[i];
      const p0 = piRg * normalPdf(x, muRg, sdRg);
      const p1 = (1 - piRg) * normalPdf(x, muSol, sdSol);
      const den = p0 + p1 + 1e-300;
      const g = p0 / den;
      resp[i] = g;
      sumG += g;
      sumS += 1 - g;
      sumGx += g * x;
      sumSx += (1 - g) * x;
    }

    const newPi = Math.max(0.01, Math.min(0.60, sumG / n));
    const newMuRg = sumG > 1e-6 ? sumGx / sumG : muRg;
    const newMuSol = sumS > 1e-6 ? sumSx / sumS : muSol;

    let varG = 0;
    let varS = 0;
    for (let i = 0; i < n; i++) {
      const x = xs[i];
      const g = resp[i];
      varG += g * (x - newMuRg) * (x - newMuRg);
      varS += (1 - g) * (x - newMuSol) * (x - newMuSol);
    }
    const newSdRg = Math.max(0.18, Math.min(1.0, Math.sqrt(varG / Math.max(1e-6, sumG))));
    const newSdSol = Math.max(0.22, Math.min(1.0, Math.sqrt(varS / Math.max(1e-6, sumS))));

    const diff = Math.abs(newMuRg - muRg) + Math.abs(newMuSol - muSol) + Math.abs(newPi - piRg);
    piRg = newPi;
    muRg = newMuRg;
    muSol = newMuSol;
    sdRg = newSdRg;
    sdSol = newSdSol;
    if (diff < 1e-5) break;
  }

  // Ensure component 0 is the faster (rapid-guessing) component
  if (muRg > muSol) {
    return { piRg: 1 - piRg, muRg: muSol, sdRg: sdSol, muSol: muRg, sdSol: sdRg };
  }
  return {
    piRg: Number(piRg.toFixed(4)),
    muRg: Number(muRg.toFixed(4)),
    sdRg: Number(sdRg.toFixed(4)),
    muSol: Number(muSol.toFixed(4)),
    sdSol: Number(sdSol.toFixed(4)),
  };
}

export function posteriorRgProb(timeTakenMs: number | null | undefined, mix: RtMixtureModel): number {
  if (timeTakenMs === null || timeTakenMs === undefined || !Number.isFinite(timeTakenMs) || timeTakenMs <= 0) {
    return 0.0; // Missing RT falls back to solution likelihood (no penalty)
  }
  const x = Math.log(timeTakenMs / 1000);
  const p0 = mix.piRg * normalPdf(x, mix.muRg, mix.sdRg);
  const p1 = (1 - mix.piRg) * normalPdf(x, mix.muSol, mix.sdSol);
  return p0 / (p0 + p1 + 1e-300);
}

/** 1D IRT 3PL EAP estimator */
export class FastIrtEap {
  private logPost: Float64Array;

  constructor() {
    this.logPost = new Float64Array(LOG_PRIOR);
  }

  public updateByIdx(tables: PrecomputedBankTables, itemIdx: number, isCorrect: boolean, weight: number = 1.0): void {
    if (weight === 0) return;
    const arr = isCorrect ? tables.logP[itemIdx] : tables.logQ[itemIdx];
    for (let i = 0; i < N_GRID; i++) {
      this.logPost[i] += weight * arr[i];
    }
  }

  /** Exact 2-state mixture likelihood: P(S=1|theta,t) = (1-p_rg)*P_3PL(theta) + p_rg*c */
  public updateMixtureByIdx(tables: PrecomputedBankTables, itemIdx: number, isCorrect: boolean, pRg: number): void {
    const pp = tables.probP[itemIdx];
    const oneMinus = 1 - pRg;
    const rgTerm = pRg * C_GUESS;
    for (let i = 0; i < N_GRID; i++) {
      const pMix = oneMinus * pp[i] + rgTerm;
      const lik = isCorrect ? pMix : 1 - pMix;
      this.logPost[i] += Math.log(Math.max(1e-12, lik));
    }
  }

  public updateDirect(bElo: number, isCorrect: boolean, weight: number = 1.0): void {
    if (weight === 0) return;
    for (let i = 0; i < N_GRID; i++) {
      const p = prob3PL(GRID_POINTS[i], bElo, C_GUESS);
      const lik = isCorrect ? p : 1 - p;
      this.logPost[i] += weight * Math.log(Math.max(1e-12, lik));
    }
  }

  public updateMixtureDirect(bElo: number, isCorrect: boolean, pRg: number): void {
    const oneMinus = 1 - pRg;
    const rgTerm = pRg * C_GUESS;
    for (let i = 0; i < N_GRID; i++) {
      const pMix = oneMinus * prob3PL(GRID_POINTS[i], bElo, C_GUESS) + rgTerm;
      const lik = isCorrect ? pMix : 1 - pMix;
      this.logPost[i] += Math.log(Math.max(1e-12, lik));
    }
  }

  public getMean(): number {
    let maxLog = -Infinity;
    for (let i = 0; i < N_GRID; i++) {
      if (this.logPost[i] > maxLog) maxLog = this.logPost[i];
    }
    let sumW = 0;
    let sumWX = 0;
    for (let i = 0; i < N_GRID; i++) {
      const w = Math.exp(this.logPost[i] - maxLog);
      sumW += w;
      sumWX += w * GRID_POINTS[i];
    }
    return sumWX / sumW;
  }
}

/**
 * 4D Between-Item IRT 3PL EAP (4xIRT 3PL — MC1 fix):
 * Maintains 4 independent 3PL EAP posteriors (Grammar, Vocabulary, Listening, Reading),
 * updating only the component k(j) that item j measures.
 */
export class FastIrt4DEap {
  private ests: Record<Skill, FastIrtEap>;

  constructor() {
    this.ests = {
      Grammar: new FastIrtEap(),
      Vocabulary: new FastIrtEap(),
      Listening: new FastIrtEap(),
      Reading: new FastIrtEap(),
    };
  }

  public updateByIdx(skill: Skill, tables: PrecomputedBankTables, itemIdx: number, isCorrect: boolean, weight: number = 1.0): void {
    this.ests[skill].updateByIdx(tables, itemIdx, isCorrect, weight);
  }

  public updateMixtureByIdx(skill: Skill, tables: PrecomputedBankTables, itemIdx: number, isCorrect: boolean, pRg: number): void {
    this.ests[skill].updateMixtureByIdx(tables, itemIdx, isCorrect, pRg);
  }

  public updateDirect(skill: Skill, bElo: number, isCorrect: boolean, weight: number = 1.0): void {
    this.ests[skill].updateDirect(bElo, isCorrect, weight);
  }

  public updateMixtureDirect(skill: Skill, bElo: number, isCorrect: boolean, pRg: number): void {
    this.ests[skill].updateMixtureDirect(bElo, isCorrect, pRg);
  }

  public getSkillVector(): SkillVector {
    return {
      Grammar: this.ests.Grammar.getMean(),
      Vocabulary: this.ests.Vocabulary.getMean(),
      Listening: this.ests.Listening.getMean(),
      Reading: this.ests.Reading.getMean(),
    };
  }
}

export function selectNextItemFisherFast(
  tables: PrecomputedBankTables,
  currentTheta: number,
  usedFlags: Uint8Array
): number {
  let gIdx = Math.round((currentTheta - GRID_MIN) / GRID_STEP);
  if (gIdx < 0) gIdx = 0;
  else if (gIdx >= N_GRID) gIdx = N_GRID - 1;

  let bestIdx = -1;
  let bestInfo = -1;
  const n = tables.bank.length;
  for (let i = 0; i < n; i++) {
    if (usedFlags[i]) continue;
    const info = tables.fisher[i][gIdx];
    if (info > bestInfo) {
      bestInfo = info;
      bestIdx = i;
    }
  }
  return bestIdx;
}
