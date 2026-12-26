/**
 * TAME-Lite Core Algorithm (VN_V4 Specification per hdaneditv3.docx Sections 3-5)
 * - Floating-point multidimensional Elo (no premature rounding)
 * - 3PL guessing-aware expected probability (c = 0.25 simulation assumption)
 * - Simple binary RT reliability weighting w(t) = alpha if t < tau else 1 (no amplification)
 * - Explicit missing-RT flag handling (w = 1 fallback or drop; never substitutes 8s)
 * - Symmetric capped update K_ij = min(K_cap, K_0 * w(t_ij))
 * - Three spillover levels: L0 (independent), L1 (bounded fixed lambda), L2 (calibration-estimated correlation)
 * - Coverage-guarded early stopping: n_k >= minPerSkill (2), totalValid >= minValid (8), max_k d_k <= delta
 */

export const SKILLS = ['Grammar', 'Vocabulary', 'Listening', 'Reading'] as const;
export type Skill = (typeof SKILLS)[number];

export interface SkillVector {
  Grammar: number;
  Vocabulary: number;
  Listening: number;
  Reading: number;
}

export type SpilloverMode = 'L0' | 'L1' | 'L2';
export type MissingRtPolicy = 'weight1' | 'drop';

export interface TameLiteConfig {
  initialElo: number;
  guessingC: number;
  k0: number;
  kCap: number;
  kQuestion: number;
  tauSec: number;
  alpha: number;
  missingRtPolicy: MissingRtPolicy;
  spilloverMode: SpilloverMode;
  spilloverLambda: number;
  /** 4x4 empirical correlation matrix (estimated strictly on calibration set) for L2 */
  corrMatrix?: number[][];
  useEarlyStop: boolean;
  minValidTotal: number;
  minValidPerSkill: number;
  esWindow: number;
  esDelta: number;
  updateItemDifficulty: boolean;
  itemClipMin: number;
  itemClipMax: number;
}

export const DEFAULT_TAME_LITE_CONFIG: TameLiteConfig = {
  initialElo: 1250,
  guessingC: 0.25,
  k0: 110,
  kCap: 180,
  kQuestion: 6,
  tauSec: 5.6,
  alpha: 0.2,
  missingRtPolicy: 'weight1',
  spilloverMode: 'L0',
  spilloverLambda: 0.0,
  useEarlyStop: false,
  minValidTotal: 8,
  minValidPerSkill: 2,
  esWindow: 3,
  esDelta: 10,
  updateItemDifficulty: false,
  itemClipMin: 600,
  itemClipMax: 2400,
};

export function createSkillVector(init: number = 1250): SkillVector {
  return { Grammar: init, Vocabulary: init, Listening: init, Reading: init };
}

export function expectedProb3PL(rUser: number, bItem: number, c: number): number {
  const pKnow = 1 / (1 + Math.pow(10, (bItem - rUser) / 400));
  return c + (1 - c) * pKnow;
}

export interface RtWeightResult {
  weight: number;
  isFlaggedRg: boolean;
  isMissingRt: boolean;
  dropped: boolean;
}

/**
 * Simple Option A binary RT reliability weight (Eq. 2):
 *   w(t) = alpha if t < tau; 1 if t >= tau.
 * Missing or invalid (null / NaN / <= 0) RT is flagged explicitly, never substituted with 8s.
 */
export function computeRtWeight(
  timeTakenMs: number | null | undefined,
  tauSec: number,
  alpha: number,
  missingPolicy: MissingRtPolicy = 'weight1'
): RtWeightResult {
  if (timeTakenMs === null || timeTakenMs === undefined || !Number.isFinite(timeTakenMs) || timeTakenMs <= 0) {
    if (missingPolicy === 'drop') {
      return { weight: 0, isFlaggedRg: false, isMissingRt: true, dropped: true };
    }
    return { weight: 1.0, isFlaggedRg: false, isMissingRt: true, dropped: false };
  }
  const tSec = timeTakenMs / 1000;
  if (tSec < tauSec) {
    return { weight: alpha, isFlaggedRg: true, isMissingRt: false, dropped: false };
  }
  return { weight: 1.0, isFlaggedRg: false, isMissingRt: false, dropped: false };
}

export interface StepLog {
  itemIndex: number;
  skill: Skill;
  itemDiff: number;
  isCorrect: boolean;
  timeTakenMs: number | null;
  prob: number;
  weight: number;
  kEff: number;
  delta: number;
  isFlaggedRg: boolean;
  isMissingRt: boolean;
}

export interface TameLiteSessionResult {
  proficiency: SkillVector;
  avgElo: number;
  questionsUsed: number;
  validCount: number;
  validPerSkill: Record<Skill, number>;
  stoppedEarly: boolean;
  stopReason: 'early_stop' | 'max_items';
  insufficientCoverage: boolean;
  flaggedRgCount: number;
  kEffSum: number;
  kEffCount: number;
  maxSingleJump: number;
}

export interface SessionItemInput {
  skill: Skill;
  difficultyElo: number;
  isCorrect: boolean;
  timeTakenMs: number | null;
}

export function runTameLiteSession(
  items: SessionItemInput[],
  cfg: TameLiteConfig
): TameLiteSessionResult {
  const r = createSkillVector(cfg.initialElo);
  const validPerSkill: Record<Skill, number> = {
    Grammar: 0,
    Vocabulary: 0,
    Listening: 0,
    Reading: 0,
  };
  const validHistory: Record<Skill, number[]> = {
    Grammar: [],
    Vocabulary: [],
    Listening: [],
    Reading: [],
  };

  let questionsUsed = 0;
  let validCount = 0;
  let flaggedRgCount = 0;
  let stoppedEarly = false;
  let kEffSum = 0;
  let kEffCount = 0;
  let maxSingleJump = 0;

  for (let j = 0; j < items.length; j++) {
    const it = items[j];
    questionsUsed++;

    const rtRes = computeRtWeight(it.timeTakenMs, cfg.tauSec, cfg.alpha, cfg.missingRtPolicy);
    if (rtRes.isFlaggedRg) flaggedRgCount++;

    const sk = it.skill;
    const S = it.isCorrect ? 1 : 0;
    const P = expectedProb3PL(r[sk], it.difficultyElo, cfg.guessingC);
    const kEff = rtRes.dropped ? 0 : Math.min(cfg.kCap, cfg.k0 * rtRes.weight);
    const delta = kEff * (S - P);

    if (!rtRes.dropped) {
      const oldPrimary = r[sk];
      const newPrimary = oldPrimary + delta;
      r[sk] = newPrimary;

      const absJump = Math.abs(delta);
      if (absJump > maxSingleJump) maxSingleJump = absJump;
      kEffSum += kEff;
      kEffCount++;

      // Spillover modes: L0 (none), L1 (bounded fixed lambda), L2 (empirical correlation matrix)
      if (cfg.spilloverMode === 'L1' && cfg.spilloverLambda > 0 && delta !== 0) {
        const spill = cfg.spilloverLambda * delta;
        for (const other of SKILLS) {
          if (other === sk) continue;
          if (delta > 0 && S === 1 && r[other] < newPrimary) {
            r[other] = Math.min(newPrimary, r[other] + spill);
          } else if (delta < 0 && S === 0 && r[other] > newPrimary) {
            r[other] = Math.max(newPrimary, r[other] + spill);
          }
        }
      } else if (cfg.spilloverMode === 'L2' && cfg.spilloverLambda > 0 && cfg.corrMatrix && delta !== 0) {
        const kIdx = SKILLS.indexOf(sk);
        for (let lIdx = 0; lIdx < SKILLS.length; lIdx++) {
          if (lIdx === kIdx) continue;
          const other = SKILLS[lIdx];
          const rhoHat = Math.max(-0.95, Math.min(0.95, cfg.corrMatrix[lIdx][kIdx]));
          const rawStep = cfg.spilloverLambda * rhoHat * delta;
          // Bound spillover step not to exceed |delta|
          const boundedStep = Math.max(-Math.abs(delta), Math.min(Math.abs(delta), rawStep));
          r[other] += boundedStep;
        }
      }
    }

    // Valid item check: exclude flagged rapid guesses and dropped missing-RT items from coverage & ES window
    if (!rtRes.isFlaggedRg && !rtRes.dropped) {
      validCount++;
      validPerSkill[sk]++;
      for (const s of SKILLS) {
        validHistory[s].push(r[s]);
      }
    }

    // Coverage-guarded early stopping (Section 5.2, Eq. 6)
    if (cfg.useEarlyStop && validCount >= cfg.minValidTotal) {
      const hasCoverage = SKILLS.every((s) => validPerSkill[s] >= cfg.minValidPerSkill);
      if (hasCoverage && validCount >= cfg.esWindow) {
        let maxDk = 0;
        for (const s of SKILLS) {
          const hist = validHistory[s];
          const start = hist.length - cfg.esWindow;
          let lo = Infinity;
          let hi = -Infinity;
          for (let h = start; h < hist.length; h++) {
            if (hist[h] < lo) lo = hist[h];
            if (hist[h] > hi) hi = hist[h];
          }
          const dk = hi - lo;
          if (dk > maxDk) maxDk = dk;
        }
        if (maxDk <= cfg.esDelta) {
          stoppedEarly = true;
          break;
        }
      }
    }
  }

  const minCovTarget = Math.max(2, cfg.minValidPerSkill);
  const insufficientCoverage = SKILLS.some((s) => validPerSkill[s] < minCovTarget);
  const avgElo = (r.Grammar + r.Vocabulary + r.Listening + r.Reading) / 4;

  return {
    proficiency: r,
    avgElo,
    questionsUsed,
    validCount,
    validPerSkill,
    stoppedEarly,
    stopReason: stoppedEarly ? 'early_stop' : 'max_items',
    insufficientCoverage,
    flaggedRgCount,
    kEffSum,
    kEffCount,
    maxSingleJump,
  };
}
