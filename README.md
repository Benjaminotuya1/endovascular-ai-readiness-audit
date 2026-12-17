# Endovascular AI Before and After TRIPOD+AI (2019–2026)

Reproducible audit dataset, open-access PMC full-text verification records, and 2D prevalence-shift Decision Curve Analysis (DCA) code accompanying:

> **Endovascular Artificial Intelligence Before and After TRIPOD+AI (2019–2026): A Multi-Year Reporting Audit, Open-Access Full-Text Verification, and Prevalence-Shift Decision-Curve Sensitivity Analysis**  
> Benjamin Goodluck Otuya — Department of Human Physiology, Ahmadu Bello University, Zaria, Nigeria

## Verified Summary (N = 162 Primary Human Endovascular AI Studies)
- **Pre-TRIPOD+AI (2019–2023, n = 82) vs Post-TRIPOD+AI (2024–2026, n = 80):**
  - Abstract External Validation: **3.7% → 21.2%** (Holm-adjusted p = 0.004) — survives excluding JEVT, excluding LLM studies, and within all 3 vascular domains
  - Abstract Calibration: **4.9% → 21.2%** (Holm-adjusted p = 0.009)
  - Abstract DCA: **2.4% → 8.8%** (Holm-adjusted p = 0.290)
- **Open-Access PMC Full-Text Verification (n = 61):** Abstract screening under-counted external validation roughly **3.3×** (11.5% abstract vs 37.7% full text, κ = 0.35).
- **2D Prevalence-Shift DCA Sensitivity (fixed external AUC = 0.785):** 30% → 10% shift degrades Scaled Brier Score (BSS) from `+0.129` to `-0.372` and enters Net Harm (NB < 0) at `p_t >= 17.5%`.

## Repository Structure
- `scripts/run_007_v3_balanced_harvest_and_fulltext.py` — Quota-stratified EuropePMC/PubMed harvest (2019–2026 + LLM sub-cohort)
- `scripts/fetch_pmc_fulltext_batch.py` — NCBI PMC open-access full-text XML verification
- `scripts/run_007_v4_final_clean_and_stats.py` — Manual eligibility cleaning, Holm-adjusted Fisher tests, sensitivity stress-tests, BSS & 2D DCA grid
- `scripts/build_jevt_v4_sage_ready.py` — Reproducible SAGE submission builder
- `data/endovascular_ai_audit_162_studies.csv` — Clean study-level extraction table (Supplementary Table S1)
- `data/pmc_fulltext_verification_61_studies.csv` — Open-access PMC full-text audit table
- `data/single_source_of_truth_007_v4.json` — Single-source-of-truth statistics JSON
- `figures/` — 300-DPI publication figures (`Figure_1` to `Figure_3`)
