# TAME-Lite: Reproducible Simulation Package

Self-contained simulation code, locked calibration configs, question bank schema, statistical tables, and figure/manuscript generation scripts for the paper:

> **Đánh giá độ vững của Elo đa chiều trước hành vi đoán nhanh trong đánh giá năng lực tiếng Anh đầu vào: Nghiên cứu mô phỏng**  
> *(Robustness of Multidimensional Elo to Rapid Guessing in English Placement Assessment: A Simulation Study)*

---

## 1. Repository Structure

| Path | Description |
| :--- | :--- |
| `data/questionBank_schema.json` | 100-item 4-component item bank metadata (`id`, `cefr`, `skillCategory`, `difficultyElo`; 25 items/skill, 20 items/band, 900–1870 Elo). |
| `configs/final_locked_v5.json` | Locked hyperparameters calibrated strictly on calibration seeds (`20001..20020`), unsupervised 2-state EM log-RT mixture parameters, and observable `L2_obs` correlation matrices (`20101..20120`). |
| `src/tame_lite.ts` | Symmetric floating-point between-item multidimensional Elo (`TAME-Lite`), binary RT weighting `w(t) ∈ {α, 1}`, explicit missing-RT policy (`weight1` vs `drop`), `L0/L1/L2_obs` spillover, and coverage-guarded vs unguarded early stopping. |
| `src/irt_rg.ts` | Precomputed 151-point EAP IRT 3PL baselines (`1D-IRT`, `1D-CAT`, `4×IRT 3PL` independent hard/soft/2-state EM mixture). |
| `src/generator_v4.ts` | Deterministic anti-leakage data generator with shared per-`(seed, learner, item)` potential outcomes across Stratified and CAT policies (`E1–E6`). |
| `src/metrics_v4.ts` | Evaluation metrics (`RMSE_avg`, `RMSE_4Skills`, per-skill `RMSE_k`, `Bias`, `Macro-F1`, `w-Kappa`, `RG Precision/Recall/FPR`), paired 95% CIs, and Holm-Bonferroni correction. |
| `src/v3_legacy/` | Self-contained legacy V3 reference (`B7: TAME-full V3` and `B7-noAsymK`) for ablation comparison. |
| `tests/unit_and_leakage_v5.ts` | 10 mandatory unit, mathematical identity, 4×IRT posterior, EM mixture, and disjoint-seed anti-leakage tests (`10/10 PASS`). |
| `experiments/run_v5_suite.ts` | Full calibration + independent benchmark suite `E1–E6` (`200` main seeds `50001..50200` + `50` extended seeds `60001..60050`). |
| `experiments/run_v6_alpha_sweep.ts` | Independent per-`α` calibration check + monotonic `α ∈ {0; 0.05; 0.10; 0.20; 0.40; 1.00}` sweep (`E5_alpha_sweep_v6.csv`). |
| `experiments/run_v7_k0_check.ts` | Expanded `K_0` calibration check (`K_0 ∈ {110..450}`) + `E26` sensitivity analysis (`E5_k0_sensitivity_v7.csv`, addressing `pbien_v6.docx` MC1). |
| `results/v5/` | Verified JSON/CSV tables (`E1_main_v5.csv`, `E1_paired_v5.csv`, `E1_paired_full_mc4.csv`, `E2_robustness_v5.csv`, `E3_correlation_v5.csv`, `E4_stopping_v5.csv`, `E5_sensitivity_v5.csv`, `E5_alpha_sweep_v6.csv`, `E5_k0_sensitivity_v7.csv`, `E6_stress_v5.csv`, `v5_full_results.json`, `v6_alpha_sweep.json`, `v7_k0_calibration_check.json`). |
| `figures/generate_v5_figures.py` | Publication-grade 300 DPI figure generator (`fig1`–`fig4`). |
| `manuscript/` | Automated HUIT Word `.docx` builders (`build_vn_v6.py`, `omml_helper.py`, `build_rebuttal_v6.py`) producing native Microsoft Word OMML equations (`<m:oMath>`). |

---

## 2. Disjoint Seed Partitions (Anti-Leakage Design)

| Partition | Seed Range | Learners / Seed | Role |
| :--- | :---: | :---: | :--- |
| Calibration (`K_0, τ, α, w, λ, EM`) | `20001..20020` (20) | 500 | Grid search & locking `configs/final_locked_v5.json` |
| Observable `L2_obs` Correlation | `20101..20120` (20) | 500 | Estimating `ρ̂_obs` strictly from observed `L0` Elo outputs |
| Main Test (`E1`) | `50001..50200` (200) | 1,000 | Confirmatory evaluation + paired 95% CIs + Holm-Bonferroni |
| Shared Extended Test (`E2–E6`) | `60001..60050` (50) | 1,000 | Overlap, correlation, stopping, sensitivity (`α`, `K_0`), stress |

---

## 3. Quick Reproduction

### Prerequisites
- **Node.js** `>= 20` (for TypeScript simulation benchmarks via `tsx`)
- **Python** `>= 3.10` (for figures & `.docx` manuscript scripts)

### Install Dependencies
```bash
npm install
pip install -r requirements.txt
```

### Run Verification & Benchmarks
```bash
# 1. Run all 10 unit & anti-leakage tests (expected: 10/10 PASS)
npm test

# 2. Run full V5 calibration + E1-E6 benchmark suite
npm run bench:v5

# 3. Run V6 alpha-sweep & independent per-alpha calibration check
npm run bench:alpha

# 4. Run V7 expanded K_0 (> 260) calibration & sensitivity check (MC1)
npm run bench:k0

# 5. Regenerate all 4 publication figures (300 DPI)
npm run figures
```

---

## 4. Key Verification Notes (`pbien_v6.docx` Code Audit)

- **MC1 (`K_0` upper-boundary check):** `experiments/run_v7_k0_check.ts` expands `K_0 ∈ {110..450}` on calibration seeds `20001..20020`. Under the `RMSE_avg` objective alone, the interior optimum is `K_0 = 360, τ = 5.0 s` across all `α ∈ {0..0.4}`, lowering `RG 20% RMSE_avg` from `167.57` (`K_0 = 260`) to `162.04` (`K_0 = 360`), **at the cost of severe per-skill `RMSE_4Skills` degradation (`228.13 → 254.73`) and worse high-overlap 40% error (`210.77 → 221.23`)**. Across `K_0 ∈ [220..400]`, the sign and small practical size of `P1 − B3` remain completely invariant (`+0.57` to `+0.78` at `RG 20%`; `−0.51` to `−0.63` at `Fast High-Ability Clean`).
- **MC4 (Full paired tests):** `results/v5/E1_paired_full_mc4.csv` exports all 40 contrasts (**24 confirmatory = 6 pairs × 4 conditions** + **16 exploratory = 4 pairs × 4 conditions**) with `tStat`, `df = 199`, exact `pRaw`, and `pHolm`.
- **MC5 (Exact E2 reduction range):** From `results/v5/E2_robustness_v5.csv`, `B2 − B3` spans `12.46–41.44` Elo specifically at **40% RG across the 3 overlap levels**, and `1.97–41.44` Elo across all positive RG rates (`10–40%`) and 3 overlap levels.
