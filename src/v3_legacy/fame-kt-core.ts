/**
 * Self-contained TAME-A (FAME-KT) algorithm core & configuration (Option 1 / v88ec343 spec)
 * Used directly by the reproducible benchmark suite in BaiBao/fame-kt-benchmark.
 */

export const FAME_KT_CONFIG = {
  TIME_FACTOR: {
    ANTI_BOT_THRESHOLD_SEC: 5.6,
    ANTI_BOT_FACTOR: 0.2,
    OPTIMAL_TIME_MIN_SEC: 5.6,
    OPTIMAL_TIME_MAX_SEC: 37.3,
    OPTIMAL_FACTOR: 1.5,
    NORMAL_MAX_SEC: 45,
    NORMAL_FACTOR: 1.0,
    SLOW_MIN_FACTOR: 0.3,
    EXPECTED_TIME_MS: 45000,
  },
  IRT: {
    DEFAULT_GUESSING_PROBABILITY: 0.25,
  },
  ELO: {
    K_BASE: 40,
    K_DIAGNOSTIC: 110,
    INITIAL_USER_ELO: 1250,
    K_CAP: 180,
    DEFAULT_QUESTION_ELO: 1200,
    K_QUESTION_BASE: 6,
    MIN_QUESTION_ELO: 600,
    MAX_QUESTION_ELO: 2400,
    SKILL_SPILLOVER_RATIO: 0.25,
  },
  EARLY_STOP: {
    MIN_QUESTIONS: 8,
    RECENT_QUESTIONS_COUNT: 3,
    VARIANCE_THRESHOLD: 10,
  },
  CEFR_THRESHOLDS: {
    A1: 1000,
    A2: 1200,
    B1: 1400,
    B2: 1600,
    C1: 1800,
    C2: 2000,
  },
  RECOMMENDER: {
    WEAKEST_SKILL_BONUS: 20,
    CEFR_MATCH_BONUS: 15,
    TOPIC_INTEREST_BONUS: 10,
    SYNONYM_MATCH_BONUS: 5,
    MIN_SCORE_THRESHOLD: 10,
    RECOMMENDED_COURSES_LIMIT: 3,
  },
  TEST_SETTINGS: {
    PLACEMENT_QUESTIONS_COUNT: 15,
    DEFAULT_SIMULATED_TIME_MS: 8000,
  },
} as const;

export const CEFR_THRESHOLDS = FAME_KT_CONFIG.CEFR_THRESHOLDS;

export type UserProficiency = {
  Grammar: number;
  Vocabulary: number;
  Listening: number;
  Reading: number;
};

const ALL_SKILLS: (keyof UserProficiency)[] = ['Grammar', 'Vocabulary', 'Listening', 'Reading'];

export function createNewUserProficiency(): UserProficiency {
  const initElo = FAME_KT_CONFIG.ELO.INITIAL_USER_ELO;
  return { Grammar: initElo, Vocabulary: initElo, Listening: initElo, Reading: initElo };
}

export function getCEFRLevel(elo: number): string {
  if (elo < CEFR_THRESHOLDS.A1) return 'A1';
  if (elo < CEFR_THRESHOLDS.A2) return 'A2';
  if (elo < CEFR_THRESHOLDS.B1) return 'B1';
  if (elo < CEFR_THRESHOLDS.B2) return 'B2';
  if (elo < CEFR_THRESHOLDS.C1) return 'C1';
  return 'C2';
}

export function getExpectedScoreIRT(
  userElo: number,
  questionElo: number,
  c_guessing: number = FAME_KT_CONFIG.IRT.DEFAULT_GUESSING_PROBABILITY
): number {
  const probKnowledge = 1 / (1 + Math.pow(10, (questionElo - userElo) / 400));
  return c_guessing + (1 - c_guessing) * probKnowledge;
}

export function calculateTimeFactor(
  timeTakenMs: number,
  expectedTimeMs: number = FAME_KT_CONFIG.TIME_FACTOR.EXPECTED_TIME_MS
): number {
  const timeTakenSec = timeTakenMs / 1000;
  const {
    ANTI_BOT_THRESHOLD_SEC,
    ANTI_BOT_FACTOR,
    OPTIMAL_TIME_MIN_SEC,
    OPTIMAL_TIME_MAX_SEC,
    OPTIMAL_FACTOR,
    NORMAL_FACTOR,
    SLOW_MIN_FACTOR,
  } = FAME_KT_CONFIG.TIME_FACTOR;

  if (timeTakenSec < ANTI_BOT_THRESHOLD_SEC) return ANTI_BOT_FACTOR;
  if (timeTakenSec >= OPTIMAL_TIME_MIN_SEC && timeTakenSec <= OPTIMAL_TIME_MAX_SEC) {
    return OPTIMAL_FACTOR;
  }
  if (timeTakenSec > OPTIMAL_TIME_MAX_SEC && timeTakenSec <= expectedTimeMs / 1000) {
    return NORMAL_FACTOR;
  }
  return Math.max(SLOW_MIN_FACTOR, expectedTimeMs / timeTakenMs);
}

export function updateAdvancedElo(
  userElo: number,
  questionElo: number,
  isCorrect: boolean,
  timeTakenMs: number,
  c_guessing: number = FAME_KT_CONFIG.IRT.DEFAULT_GUESSING_PROBABILITY,
  kBaseCustom?: number
) {
  const actualScore = isCorrect ? 1 : 0;
  const expectedScore = getExpectedScoreIRT(userElo, questionElo, c_guessing);
  const timeFactor = calculateTimeFactor(timeTakenMs);

  let kBase = kBaseCustom || FAME_KT_CONFIG.ELO.K_BASE;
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

  const kDynamic = Math.min(FAME_KT_CONFIG.ELO.K_CAP, kBase * timeFactor);

  const kQuestionDynamic = FAME_KT_CONFIG.ELO.K_QUESTION_BASE * timeFactor;
  const rawQuestionElo = Math.round(questionElo + kQuestionDynamic * (expectedScore - actualScore));
  const clampedQuestionElo = Math.max(
    FAME_KT_CONFIG.ELO.MIN_QUESTION_ELO,
    Math.min(FAME_KT_CONFIG.ELO.MAX_QUESTION_ELO, rawQuestionElo)
  );

  return {
    newUserElo: Math.round(userElo + kDynamic * (actualScore - expectedScore)),
    newQuestionElo: clampedQuestionElo,
  };
}

/**
 * Bidirectional skill spillover (ratio = 0.25): pulls lagging skills upward on positive delta
 * and pulls higher skills downward on negative delta, without crossing the primary skill rating.
 */
export function applySkillSpillover(
  proficiency: UserProficiency,
  primarySkill: keyof UserProficiency,
  prevPrimaryElo: number,
  isCorrect: boolean
): void {
  const ratio = FAME_KT_CONFIG.ELO.SKILL_SPILLOVER_RATIO;
  const newPrimaryElo = proficiency[primarySkill];
  const delta = newPrimaryElo - prevPrimaryElo;
  if (delta === 0) return;

  const spill = Math.round(delta * ratio);
  if (spill === 0) return;

  for (const sk of ALL_SKILLS) {
    if (sk === primarySkill) continue;
    if (isCorrect && delta > 0 && proficiency[sk] < newPrimaryElo) {
      proficiency[sk] = Math.min(newPrimaryElo, proficiency[sk] + spill);
    } else if (!isCorrect && delta < 0 && proficiency[sk] > newPrimaryElo) {
      proficiency[sk] = Math.max(newPrimaryElo, proficiency[sk] + spill);
    }
  }
}

export function checkEarlyStop(
  eloHistory: number[],
  minQuestions: number = FAME_KT_CONFIG.EARLY_STOP.MIN_QUESTIONS
): boolean {
  if (eloHistory.length < minQuestions) return false;

  const recentElos = eloHistory.slice(-FAME_KT_CONFIG.EARLY_STOP.RECENT_QUESTIONS_COUNT);
  const variance = Math.max(...recentElos) - Math.min(...recentElos);

  const isStrictlyIncreasing = recentElos.every((val, i, arr) => i === 0 || val > arr[i - 1]);
  const isStrictlyDecreasing = recentElos.every((val, i, arr) => i === 0 || val < arr[i - 1]);
  if ((isStrictlyIncreasing || isStrictlyDecreasing) && variance >= 6) {
    return false;
  }

  return variance <= FAME_KT_CONFIG.EARLY_STOP.VARIANCE_THRESHOLD;
}
