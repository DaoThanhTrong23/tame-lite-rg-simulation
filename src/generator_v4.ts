/**
 * Controlled Anti-Leakage Data Generator for VN_V4 (hdaneditv3.docx Sections 6 & 8)
 * - Exact V3 DGP reproduction (Informative, Weak, Shuffled/Null, RG 20%)
 * - E2 RG rate (0..40%) x 3 RT overlap levels: Low (2.59s, 0.35), Medium (5.0s, 0.55), High (8.0s, 0.70)
 * - E3 Correlated 4D MVN (Cholesky) for rho in {0.0, 0.3, 0.7} + Spiky Profile unbalanced learners
 * - E5 Missing RT injection (0%, 10%, 30%)
 * - E6 Stress tests: noisy cold-start item difficulties, fast high-ability learners, varying item discrimination
 * - Deterministic per-(seed, learner, item) potential outcomes so CAT and Stratified share identical outcomes.
 */

import { BankQuestion, prob3PL } from './irt_rg.js';
import { SKILLS, Skill, SkillVector } from './tame_lite.js';

export type V3Condition = 'informative' | 'weak' | 'shuffled_null' | 'rapid_guessing';
export type OverlapLevel = 'low' | 'medium' | 'high';
export type ProfileStructure = 'v3_default' | 'rho_00' | 'rho_03' | 'rho_07' | 'spiky';

export interface GeneratorSpec {
  condition: V3Condition;
  rgRate?: number; // overrides condition default if set
  overlap?: OverlapLevel; // low: (2.59s, 0.35), medium: (5.0s, 0.55), high: (8.0s, 0.70)
  profileStructure?: ProfileStructure;
  missingRtRate?: number; // 0, 0.10, 0.30
  noisyItemSd?: number; // E6: cold-start item difficulty error SD (e.g., 120)
  fastHighAbilityShift?: number; // E6: extra tau shift for trueAvg >= 1400 (e.g., 0.55)
  varyingDiscSd?: number; // E6: log-normal SD for item discrimination a_j (e.g., 0.35)
}

export interface RTParams {
  beta0: number;
  betaDiff: number;
  sigmaTau: number;
  rhoAbilitySpeed: number;
  gammaMismatch: number;
  deltaIncorrect: number;
  sigmaEps: number;
  rapidGuessProb: number;
  rapidGuessLogMean: number;
  rapidGuessLogSd: number;
}

export const OVERLAP_PARAMS: Record<OverlapLevel, { medianSec: number; logMean: number; logSd: number }> = {
  low: { medianSec: 2.59, logMean: Math.log(2.59), logSd: 0.35 },
  medium: { medianSec: 5.0, logMean: Math.log(5.0), logSd: 0.55 },
  high: { medianSec: 8.0, logMean: Math.log(8.0), logSd: 0.70 },
};

export const V3_RT_PARAMS: Record<V3Condition, RTParams> = {
  informative: {
    beta0: 2.95,
    betaDiff: 0.18,
    sigmaTau: 0.28,
    rhoAbilitySpeed: 0.55,
    gammaMismatch: 0.35,
    deltaIncorrect: 0.22,
    sigmaEps: 0.35,
    rapidGuessProb: 0.0,
    rapidGuessLogMean: 0.95,
    rapidGuessLogSd: 0.35,
  },
  weak: {
    beta0: 2.95,
    betaDiff: 0.08,
    sigmaTau: 0.25,
    rhoAbilitySpeed: 0.15,
    gammaMismatch: 0.10,
    deltaIncorrect: 0.05,
    sigmaEps: 0.45,
    rapidGuessProb: 0.0,
    rapidGuessLogMean: 0.95,
    rapidGuessLogSd: 0.35,
  },
  shuffled_null: {
    beta0: 2.95,
    betaDiff: 0.18,
    sigmaTau: 0.28,
    rhoAbilitySpeed: 0.55,
    gammaMismatch: 0.35,
    deltaIncorrect: 0.22,
    sigmaEps: 0.35,
    rapidGuessProb: 0.0,
    rapidGuessLogMean: 0.95,
    rapidGuessLogSd: 0.35,
  },
  rapid_guessing: {
    beta0: 2.95,
    betaDiff: 0.18,
    sigmaTau: 0.28,
    rhoAbilitySpeed: 0.55,
    gammaMismatch: 0.35,
    deltaIncorrect: 0.22,
    sigmaEps: 0.35,
    rapidGuessProb: 0.20,
    rapidGuessLogMean: 0.95,
    rapidGuessLogSd: 0.35,
  },
};

export function createRng(seed: number): () => number {
  let s = seed >>> 0;
  return function () {
    let t = (s += 0x6d2b79f5);
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

export function randNormal(rng: () => number): number {
  let u = 0;
  let v = 0;
  while (u === 0) u = rng();
  while (v === 0) v = rng();
  return Math.sqrt(-2.0 * Math.log(u)) * Math.cos(2.0 * Math.PI * v);
}

export function shuffleArray<T>(arr: T[], rng: () => number): T[] {
  for (let i = arr.length - 1; i > 0; i--) {
    const j = Math.floor(rng() * (i + 1));
    const tmp = arr[i];
    arr[i] = arr[j];
    arr[j] = tmp;
  }
  return arr;
}

function sampleTruncatedNormal(rng: () => number, mean: number, sd: number, min: number, max: number): number {
  for (let tries = 0; tries < 25; tries++) {
    const val = mean + randNormal(rng) * sd;
    if (val >= min && val <= max) return val;
  }
  return Math.max(min, Math.min(max, mean + randNormal(rng) * sd));
}

/** Cholesky factor L of 4x4 equicorrelated matrix with off-diagonal rho */
function choleskyEquicorr4(rho: number): number[][] {
  const L: number[][] = Array.from({ length: 4 }, () => [0, 0, 0, 0]);
  for (let i = 0; i < 4; i++) {
    for (let j = 0; j <= i; j++) {
      let sum = 0;
      for (let k = 0; k < j; k++) sum += L[i][k] * L[j][k];
      if (i === j) {
        L[i][j] = Math.sqrt(Math.max(1e-12, 1.0 - sum));
      } else {
        L[i][j] = (rho - sum) / L[j][j];
      }
    }
  }
  return L;
}

export interface GeneratedInteraction {
  isCorrect: boolean;
  timeTakenMs: number | null; // null when missing RT is injected
  isRapidGuess: boolean; // ground truth G (NEVER passed to estimators except Oracle!)
}

export interface GeneratedLearner {
  id: number;
  trueProf: SkillVector;
  trueAvg: number;
  personSpeedTau: number;
  stratifiedItemIndices: number[];
  stratifiedInteractions: GeneratedInteraction[];
}

export interface GeneratedDataset {
  learners: GeneratedLearner[];
  /** Item difficulties visible to estimators (equals true bank unless E6 noisyItemSd > 0) */
  estBankDifficulties: number[];
  /** True item discriminations (1.0 unless E6 varyingDiscSd > 0) */
  trueItemDisc: number[];
  /** Realized mean pairwise Pearson correlation across the 4 components after clipping */
  realizedMeanCorr: number;
  /** Realized 4x4 Pearson correlation matrix */
  realizedCorrMatrix: number[][];
  /** Deterministic potential outcome evaluator for CAT (shares same (seed, i, itemIdx) RNG!) */
  evalPotentialOutcome: (learnerIdx: number, itemIdx: number) => GeneratedInteraction;
}

const LEVELS = ['A1', 'A2', 'B1', 'B2', 'C1'] as const;

export function sample15StratifiedIndices(bank: BankQuestion[], bankByCefrIdx: Record<string, number[]>, rng: () => number): number[] {
  const selected: number[] = [];
  const skillCounts: Record<Skill, number> = {
    Grammar: 0,
    Vocabulary: 0,
    Listening: 0,
    Reading: 0,
  };

  for (const lvl of LEVELS) {
    const pool = [...bankByCefrIdx[lvl]];
    shuffleArray(pool, rng);
    pool.sort((a, b) => skillCounts[bank[a].skillCategory] - skillCounts[bank[b].skillCategory]);
    for (let i = 0; i < 3; i++) {
      const idx = pool[i];
      selected.push(idx);
      skillCounts[bank[idx].skillCategory]++;
    }
  }
  return shuffleArray(selected, rng);
}

export function computePearsonCorrMatrix(profs: SkillVector[]): { matrix: number[][]; meanOffDiag: number } {
  const n = profs.length;
  const cols: number[][] = SKILLS.map((sk) => profs.map((p) => p[sk]));
  const means = cols.map((c) => c.reduce((a, b) => a + b, 0) / n);
  const sds = cols.map((c, idx) => {
    const m = means[idx];
    let s = 0;
    for (let i = 0; i < n; i++) s += (c[i] - m) * (c[i] - m);
    return Math.sqrt(s / n);
  });

  const mat: number[][] = Array.from({ length: 4 }, () => [0, 0, 0, 0]);
  let offSum = 0;
  let offCnt = 0;
  for (let a = 0; a < 4; a++) {
    for (let b = 0; b < 4; b++) {
      if (a === b) {
        mat[a][b] = 1.0;
      } else {
        let cov = 0;
        for (let i = 0; i < n; i++) cov += (cols[a][i] - means[a]) * (cols[b][i] - means[b]);
        const r = sds[a] > 0 && sds[b] > 0 ? cov / (n * sds[a] * sds[b]) : 0;
        mat[a][b] = r;
        if (b > a) {
          offSum += r;
          offCnt++;
        }
      }
    }
  }
  return { matrix: mat, meanOffDiag: offCnt > 0 ? offSum / offCnt : 0 };
}

export function generateV4Dataset(
  seed: number,
  nLearners: number,
  bank: BankQuestion[],
  bankByCefrIdx: Record<string, number[]>,
  spec: GeneratorSpec
): GeneratedDataset {
  const rng = createRng(seed);
  const baseRt = V3_RT_PARAMS[spec.condition];
  const ov = spec.overlap ? OVERLAP_PARAMS[spec.overlap] : null;
  const rtParams: RTParams = {
    ...baseRt,
    rapidGuessProb: spec.rgRate !== undefined ? spec.rgRate : baseRt.rapidGuessProb,
    rapidGuessLogMean: ov ? ov.logMean : baseRt.rapidGuessLogMean,
    rapidGuessLogSd: ov ? ov.logSd : baseRt.rapidGuessLogSd,
  };

  const profileStruct: ProfileStructure = spec.profileStructure ?? 'v3_default';
  const missingRtRate = spec.missingRtRate ?? 0;

  // Item-level perturbations for E6 stress tests
  const itemRng = createRng((seed * 2654435761) >>> 0);
  const estBankDifficulties = bank.map((q) => {
    if (spec.noisyItemSd && spec.noisyItemSd > 0) {
      return Math.max(600, Math.min(2400, q.difficultyElo + randNormal(itemRng) * spec.noisyItemSd));
    }
    return q.difficultyElo;
  });
  const trueItemDisc = bank.map(() => {
    if (spec.varyingDiscSd && spec.varyingDiscSd > 0) {
      const a = Math.exp(randNormal(itemRng) * spec.varyingDiscSd);
      return Math.max(0.45, Math.min(2.2, a));
    }
    return 1.0;
  });

  const chol =
    profileStruct === 'rho_00'
      ? choleskyEquicorr4(0.0)
      : profileStruct === 'rho_03'
        ? choleskyEquicorr4(0.3)
        : profileStruct === 'rho_07'
          ? choleskyEquicorr4(0.7)
          : null;

  const learners: GeneratedLearner[] = new Array(nLearners);
  const allTimes: (number | null)[] = [];

  for (let i = 0; i < nLearners; i++) {
    let trueProf: SkillVector;
    if (profileStruct === 'v3_default') {
      const base = sampleTruncatedNormal(rng, 1280, 265, 760, 1780);
      trueProf = {
        Grammar: Math.max(700, Math.min(1790, base + randNormal(rng) * 95)),
        Vocabulary: Math.max(700, Math.min(1790, base + randNormal(rng) * 95)),
        Reading: Math.max(700, Math.min(1790, base + randNormal(rng) * 95)),
        Listening: Math.max(700, Math.min(1790, base + randNormal(rng) * 95)),
      };
    } else if (profileStruct === 'spiky') {
      // Strongly unbalanced learner: 2 random components +220, 2 components -220
      const base = sampleTruncatedNormal(rng, 1280, 210, 860, 1700);
      const signs = shuffleArray([1, 1, -1, -1], rng);
      const vals = signs.map((sg) => Math.max(700, Math.min(1790, base + sg * 220 + randNormal(rng) * 40)));
      trueProf = {
        Grammar: vals[0],
        Vocabulary: vals[1],
        Listening: vals[2],
        Reading: vals[3],
      };
    } else {
      // MVN with Cholesky L for exact pre-clip correlation rho
      const z = [randNormal(rng), randNormal(rng), randNormal(rng), randNormal(rng)];
      const vals = [0, 0, 0, 0];
      for (let r = 0; r < 4; r++) {
        let v = 0;
        for (let c = 0; c <= r; c++) v += chol![r][c] * z[c];
        vals[r] = Math.max(700, Math.min(1790, 1280 + v * 265));
      }
      trueProf = {
        Grammar: vals[0],
        Vocabulary: vals[1],
        Listening: vals[2],
        Reading: vals[3],
      };
    }

    const trueAvg = (trueProf.Grammar + trueProf.Vocabulary + trueProf.Reading + trueProf.Listening) / 4;
    const zAbility = (trueAvg - 1280) / 250;
    const indep = randNormal(rng);
    const zSpeed = rtParams.rhoAbilitySpeed * zAbility + Math.sqrt(Math.max(0, 1 - rtParams.rhoAbilitySpeed ** 2)) * indep;
    let personSpeedTau = zSpeed * rtParams.sigmaTau;
    if (spec.fastHighAbilityShift && trueAvg >= 1400) {
      personSpeedTau += spec.fastHighAbilityShift;
    }

    const stratifiedItemIndices = sample15StratifiedIndices(bank, bankByCefrIdx, rng);

    learners[i] = {
      id: i,
      trueProf,
      trueAvg,
      personSpeedTau,
      stratifiedItemIndices,
      stratifiedInteractions: new Array(15),
    };
  }

  // Deterministic interaction generator by (seed, learnerIdx, itemIdx)
  const evalPotentialOutcome = (learnerIdx: number, itemIdx: number): GeneratedInteraction => {
    const l = learners[learnerIdx];
    const q = bank[itemIdx];
    // Deterministic hash seed unique to (seed, learnerIdx, itemIdx)
    const pairSeed = ((seed * 73856093) ^ ((learnerIdx + 1) * 19349663) ^ ((itemIdx + 1) * 83492791)) >>> 0;
    const prng = createRng(pairSeed);

    const isMissing = missingRtRate > 0 && prng() < missingRtRate;
    const isRg = rtParams.rapidGuessProb > 0 && prng() < rtParams.rapidGuessProb;

    if (isRg) {
      const isCorrect = prng() < 0.25;
      const logT = rtParams.rapidGuessLogMean + rtParams.rapidGuessLogSd * randNormal(prng);
      const timeTakenMs = isMissing ? null : Math.max(500, Math.round(Math.exp(logT) * 1000));
      return { isCorrect, timeTakenMs, isRapidGuess: true };
    }

    const trueSk = l.trueProf[q.skillCategory];
    const pCorrect = prob3PL(trueSk, q.difficultyElo, 0.25, trueItemDisc[itemIdx]);
    const isCorrect = prng() < pCorrect;

    const betaJ = rtParams.beta0 + rtParams.betaDiff * ((q.difficultyElo - 1400) / 400);
    const mismatch = Math.max(0, (q.difficultyElo - trueSk) / 400);
    const meanLogT =
      betaJ -
      l.personSpeedTau +
      rtParams.gammaMismatch * mismatch +
      (isCorrect ? 0 : rtParams.deltaIncorrect);
    const logT = meanLogT + rtParams.sigmaEps * randNormal(prng);
    const timeTakenMs = isMissing ? null : Math.max(500, Math.round(Math.exp(logT) * 1000));
    return { isCorrect, timeTakenMs, isRapidGuess: false };
  };

  // Populate stratified interactions
  for (let i = 0; i < nLearners; i++) {
    const l = learners[i];
    for (let j = 0; j < 15; j++) {
      const inter = evalPotentialOutcome(i, l.stratifiedItemIndices[j]);
      l.stratifiedInteractions[j] = inter;
      allTimes.push(inter.timeTakenMs);
    }
  }

  // For shuffled_null: permute all RTs across all learner-item pairs
  if (spec.condition === 'shuffled_null') {
    shuffleArray(allTimes, rng);
    let ptr = 0;
    for (let i = 0; i < nLearners; i++) {
      for (let j = 0; j < 15; j++) {
        learners[i].stratifiedInteractions[j] = {
          ...learners[i].stratifiedInteractions[j],
          timeTakenMs: allTimes[ptr++],
        };
      }
    }
  }

  const { matrix: realizedCorrMatrix, meanOffDiag: realizedMeanCorr } = computePearsonCorrMatrix(
    learners.map((l) => l.trueProf)
  );

  return {
    learners,
    estBankDifficulties,
    trueItemDisc,
    realizedMeanCorr,
    realizedCorrMatrix,
    evalPotentialOutcome,
  };
}
