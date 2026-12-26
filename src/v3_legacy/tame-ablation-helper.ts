import {
  FAME_KT_CONFIG,
  updateAdvancedElo,
  applySkillSpillover,
  checkEarlyStop,
  createNewUserProficiency,
  getCEFRLevel,
  UserProficiency,
} from './fame-kt-core.js';

export {
  FAME_KT_CONFIG,
  updateAdvancedElo,
  applySkillSpillover,
  checkEarlyStop,
  createNewUserProficiency,
  getCEFRLevel,
};
export type { UserProficiency };

export type Skill = keyof UserProficiency;
export const SKILLS: Skill[] = ['Grammar', 'Vocabulary', 'Listening', 'Reading'];

export interface TameVariantOptions {
  useRT: boolean;
  /** When useRT=false, optional constant multiplier (e.g. empirical mean T_f for matchedK). Defaults to 1.0. */
  constantTimeFactor?: number;
  useGuessing: boolean;
  useAsymK: boolean;
  useEarlyStop: boolean;
  useSpillover?: boolean;
  /** Optional ceiling on kDynamic (Infinity = uncapped). */
  kCap?: number;
  /** Optional overrides for TIME_FACTOR thresholds/weights in sensitivity analysis. */
  timeConfig?: Partial<{
    ANTI_BOT_THRESHOLD_SEC: number;
    ANTI_BOT_FACTOR: number;
    OPTIMAL_TIME_MIN_SEC: number;
    OPTIMAL_TIME_MAX_SEC: number;
    OPTIMAL_FACTOR: number;
    NORMAL_FACTOR: number;
    SLOW_MIN_FACTOR: number;
    EXPECTED_TIME_MS: number;
  }>;
  /** Optional override for early-stopping variance threshold. */
  earlyStopVarianceThreshold?: number;
}

export const PROD_EQUIVALENT_OPTIONS: TameVariantOptions = {
  useRT: true,
  useGuessing: true,
  useAsymK: true,
  useEarlyStop: true,
  useSpillover: true,
  kCap: FAME_KT_CONFIG.ELO.K_CAP,
};

export function calculateTimeFactorVariant(
  timeTakenMs: number,
  overrides?: TameVariantOptions['timeConfig']
): number {
  const cfg = { ...FAME_KT_CONFIG.TIME_FACTOR, ...(overrides || {}) };
  const timeTakenSec = timeTakenMs / 1000;
  if (timeTakenSec < cfg.ANTI_BOT_THRESHOLD_SEC) return cfg.ANTI_BOT_FACTOR;
  if (timeTakenSec >= cfg.OPTIMAL_TIME_MIN_SEC && timeTakenSec <= cfg.OPTIMAL_TIME_MAX_SEC) {
    return cfg.OPTIMAL_FACTOR;
  }
  if (timeTakenSec > cfg.OPTIMAL_TIME_MAX_SEC && timeTakenSec <= cfg.EXPECTED_TIME_MS / 1000) {
    return cfg.NORMAL_FACTOR;
  }
  return Math.max(cfg.SLOW_MIN_FACTOR, cfg.EXPECTED_TIME_MS / timeTakenMs);
}

export function updateTameVariant(
  userElo: number,
  questionElo: number,
  isCorrect: boolean,
  timeTakenMs: number,
  options: TameVariantOptions,
  kBaseCustom: number = FAME_KT_CONFIG.ELO.K_DIAGNOSTIC
): { newUserElo: number; newQuestionElo: number; kDynamic: number; timeFactor: number } {
  const actualScore = isCorrect ? 1 : 0;
  const c = options.useGuessing ? FAME_KT_CONFIG.IRT.DEFAULT_GUESSING_PROBABILITY : 0;
  const probKnowledge = 1 / (1 + Math.pow(10, (questionElo - userElo) / 400));
  const expectedScore = c + (1 - c) * probKnowledge;

  const timeFactor = options.useRT
    ? calculateTimeFactorVariant(timeTakenMs, options.timeConfig)
    : options.constantTimeFactor ?? 1.0;

  let kBase = kBaseCustom || FAME_KT_CONFIG.ELO.K_BASE;
  if (options.useAsymK) {
    if (isCorrect) {
      if (questionElo > userElo) {
        kBase += (questionElo - userElo) / 4;
      }
    } else {
      if (questionElo < userElo) {
        kBase += (userElo - questionElo) / 4;
      } else if (questionElo > userElo + 200) {
        kBase = Math.max(24, kBase * 0.6);
      }
    }
  }

  let kDynamic = kBase * timeFactor;
  if (options.kCap !== undefined && Number.isFinite(options.kCap)) {
    kDynamic = Math.min(options.kCap, kDynamic);
  }

  const kQuestionBase = FAME_KT_CONFIG.ELO.K_QUESTION_BASE || 6;
  const kQuestionDynamic = kQuestionBase * timeFactor;
  const rawQuestionElo = Math.round(questionElo + kQuestionDynamic * (expectedScore - actualScore));
  const clampedQuestionElo = Math.max(
    FAME_KT_CONFIG.ELO.MIN_QUESTION_ELO,
    Math.min(FAME_KT_CONFIG.ELO.MAX_QUESTION_ELO, rawQuestionElo)
  );

  return {
    newUserElo: Math.round(userElo + kDynamic * (actualScore - expectedScore)),
    newQuestionElo: clampedQuestionElo,
    kDynamic,
    timeFactor,
  };
}

export function checkEarlyStopVariant(
  eloHistory: number[],
  options: TameVariantOptions,
  minQuestions: number = FAME_KT_CONFIG.EARLY_STOP.MIN_QUESTIONS
): boolean {
  if (!options.useEarlyStop) return false;
  if (eloHistory.length < minQuestions) return false;

  const recentElos = eloHistory.slice(-FAME_KT_CONFIG.EARLY_STOP.RECENT_QUESTIONS_COUNT);
  const variance = Math.max(...recentElos) - Math.min(...recentElos);

  const isStrictlyIncreasing = recentElos.every((val, i, arr) => i === 0 || val > arr[i - 1]);
  const isStrictlyDecreasing = recentElos.every((val, i, arr) => i === 0 || val < arr[i - 1]);
  if ((isStrictlyIncreasing || isStrictlyDecreasing) && variance >= 6) {
    return false;
  }

  const threshold =
    options.earlyStopVarianceThreshold ?? FAME_KT_CONFIG.EARLY_STOP.VARIANCE_THRESHOLD;
  return variance <= threshold;
}

/**
 * Mandatory equivalence test (Plan Step 8):
 * Helper with all switches ON must match production fame-kt.ts bit-for-bit on every step.
 * Throws and aborts the benchmark if any discrepancy is detected.
 */
export function assertHelperMatchesProduction(seed = 99999, nTrials = 200): void {
  let s = seed;
  const rng = () => {
    let t = (s += 0x6d2b79f5);
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };

  for (let trial = 0; trial < nTrials; trial++) {
    const prodProf = createNewUserProficiency();
    const helperProf = createNewUserProficiency();
    const prodHist: number[] = [];
    const helperHist: number[] = [];

    for (let step = 0; step < 15; step++) {
      const skill = SKILLS[Math.floor(rng() * 4)];
      const qElo = 900 + Math.round(rng() * 970);
      const isCorrect = rng() < 0.55;
      const timeTakenMs = Math.round(600 + rng() * 90000);

      const prodRes = updateAdvancedElo(
        prodProf[skill],
        qElo,
        isCorrect,
        timeTakenMs,
        FAME_KT_CONFIG.IRT.DEFAULT_GUESSING_PROBABILITY,
        FAME_KT_CONFIG.ELO.K_DIAGNOSTIC
      );
      const helperRes = updateTameVariant(
        helperProf[skill],
        qElo,
        isCorrect,
        timeTakenMs,
        PROD_EQUIVALENT_OPTIONS,
        FAME_KT_CONFIG.ELO.K_DIAGNOSTIC
      );

      if (
        prodRes.newUserElo !== helperRes.newUserElo ||
        prodRes.newQuestionElo !== helperRes.newQuestionElo
      ) {
        throw new Error(
          `Equivalence test FAILED at trial=${trial}, step=${step}: prod=${JSON.stringify(
            prodRes
          )} vs helper=${JSON.stringify(helperRes)}`
        );
      }

      const prevProd = prodProf[skill];
      const prevHelper = helperProf[skill];
      prodProf[skill] = prodRes.newUserElo;
      helperProf[skill] = helperRes.newUserElo;
      applySkillSpillover(prodProf, skill, prevProd, isCorrect);
      applySkillSpillover(helperProf, skill, prevHelper, isCorrect);

      const avgProd = Math.round(
        (prodProf.Grammar + prodProf.Vocabulary + prodProf.Reading + prodProf.Listening) / 4
      );
      const avgHelper = Math.round(
        (helperProf.Grammar + helperProf.Vocabulary + helperProf.Reading + helperProf.Listening) / 4
      );
      if (timeTakenMs >= FAME_KT_CONFIG.TIME_FACTOR.ANTI_BOT_THRESHOLD_SEC * 1000) {
        prodHist.push(avgProd);
        helperHist.push(avgHelper);
      }

      const prodStop = checkEarlyStop(prodHist, FAME_KT_CONFIG.EARLY_STOP.MIN_QUESTIONS);
      const helperStop = checkEarlyStopVariant(
        helperHist,
        PROD_EQUIVALENT_OPTIONS,
        FAME_KT_CONFIG.EARLY_STOP.MIN_QUESTIONS
      );

      if (prodStop !== helperStop) {
        throw new Error(
          `Early-stop equivalence test FAILED at trial=${trial}, step=${step}: prod=${prodStop} vs helper=${helperStop}`
        );
      }
    }
  }
}
