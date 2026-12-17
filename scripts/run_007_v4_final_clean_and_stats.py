"""
007 v4 — Final Manually-Cleaned Spotless Audit (N = 162 pure human endovascular/vascular AI studies),
         Holm-Bonferroni adjusted p-values, Pre/Post Stress-Test Sensitivity Table,
         Full-Text PMC XML Verification Gap, Equal-Weight ECRI Sensitivity,
         Scaled Brier Score (BSS), and 2D Parameter-Grid DCA Heatmap.
"""
import json, math, urllib.request
from pathlib import Path
import numpy as np
import pandas as pd
from scipy.stats import mannwhitneyu, fisher_exact, spearmanr, norm
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

BASE = Path(__file__).resolve().parent
FIG_DIR = BASE / "figures_v4"
FIG_DIR.mkdir(exist_ok=True)

MANUAL_EXCLUDE_IDS = {
    "EV004", "EV006", "EV009", "EV013", "EV031", "EV072", "EV076", "EV087",
    "EV088", "EV090", "EV091", "EV099", "EV113", "EV129", "EV141", "EV143",
    "EV151", "EV158", "EV175", "EV176", "EV180", "EV184",
}


def wilson_ci(k, n, z=1.96):
    if n == 0:
        return 0.0, 0.0, 0.0
    p = k / n
    den = 1 + z*z/n
    c = (p + z*z/(2*n)) / den
    h = (z * math.sqrt((p*(1-p) + z*z/(4*n)) / n)) / den
    return round(100*p, 1), round(100*max(0, c-h), 1), round(100*min(1, c+h), 1)


def holm_adjust(pvals):
    m = len(pvals)
    order = np.argsort(pvals)
    adj = np.zeros(m)
    prev = 0.0
    for rank, idx in enumerate(order):
        val = min(1.0, (m - rank) * pvals[idx])
        val = max(prev, val)
        adj[idx] = val
        prev = val
    return [round(float(x), 4) for x in adj]


def cohens_kappa(a, b):
    a, b = np.asarray(a, int), np.asarray(b, int)
    if len(a) == 0:
        return np.nan
    po = np.mean(a == b)
    pe = np.mean(a == 1) * np.mean(b == 1) + np.mean(a == 0) * np.mean(b == 0)
    if abs(1.0 - pe) < 1e-9:
        return 1.0 if po == 1.0 else 0.0
    return round(float((po - pe) / (1.0 - pe)), 3)


def simulate_dca(auc_ext, prev_dev, prev_dep, cal_slope, rng, N_sim=80000):
    delta_alpha = math.log((prev_dev / (1 - prev_dev)) / (prev_dep / (1 - prev_dep)))
    y = (rng.random(N_sim) < prev_dep).astype(int)
    d_ext = math.sqrt(2.0) * norm.ppf(auc_ext)
    s = rng.normal(loc=d_ext * y, scale=1.0, size=N_sim)
    prior_logit = math.log(prev_dep / (1 - prev_dep))
    logit_true = d_ext * s - 0.5 * d_ext * d_ext + prior_logit
    p_recal = 1.0 / (1.0 + np.exp(-np.clip(logit_true, -20, 20)))
    logit_uncal = delta_alpha + cal_slope * (logit_true - prior_logit) + prior_logit
    p_uncal = 1.0 / (1.0 + np.exp(-np.clip(logit_uncal, -20, 20)))

    pts = np.linspace(0.05, 0.45, 81)
    def nb(probs, pt):
        pred = (probs >= pt).astype(int)
        tp = np.sum((pred == 1) & (y == 1))
        fp = np.sum((pred == 1) & (y == 0))
        return float((tp / N_sim) - (fp / N_sim) * (pt / (1.0 - pt)))

    nb_recal = [nb(p_recal, pt) for pt in pts]
    nb_uncal = [nb(p_uncal, pt) for pt in pts]
    nb_all = [float(prev_dep - (1 - prev_dep) * (pt / (1 - pt))) for pt in pts]
    harm_pt = next((round(100*pt, 1) for pt, v in zip(pts, nb_uncal) if v < 0), None)

    brier_null = prev_dep * (1.0 - prev_dep)
    brier_recal = float(np.mean((p_recal - y) ** 2))
    brier_uncal = float(np.mean((p_uncal - y) ** 2))
    return {
        "pts": pts, "nb_recal": nb_recal, "nb_uncal": nb_uncal, "nb_all": nb_all,
        "delta_alpha": round(delta_alpha, 3), "harm_pt": harm_pt,
        "brier_recal": round(brier_recal, 4), "brier_uncal": round(brier_uncal, 4),
        "bss_recal": round(1.0 - brier_recal / brier_null, 3),
        "bss_uncal": round(1.0 - brier_uncal / brier_null, 3),
        "nb_recal_20": round(nb(p_recal, 0.20), 4), "nb_uncal_20": round(nb(p_uncal, 0.20), 4),
        "nb_recal_30": round(nb(p_recal, 0.30), 4), "nb_uncal_30": round(nb(p_uncal, 0.30), 4),
    }


def fetch_pubmed_meta(pmids):
    out = {}
    for i in range(0, len(pmids), 80):
        batch = pmids[i:i+80]
        url = f"https://eutils.ncbi.nlm.nih.gov/entrez/eutils/esummary.fcgi?db=pubmed&id={','.join(batch)}&retmode=json"
        req = urllib.request.Request(url, headers={"User-Agent": "JEVT-Meta/4.0"})
        with urllib.request.urlopen(req, timeout=30) as resp:
            out.update(json.loads(resp.read().decode("utf-8")).get("result", {}))
    return out


def main():
    df_raw = pd.read_csv(BASE / "007_v3_clean_audit_master.csv")
    ft_raw = pd.read_csv(BASE / "007_v3_fulltext_validation_subset.csv")
    flow = json.loads((BASE / "007_v3_harvest_flow.json").read_text(encoding="utf-8"))

    df = df_raw[~df_raw["ID"].isin(MANUAL_EXCLUDE_IDS)].copy().reset_index(drop=True)
    ft = ft_raw[~ft_raw["ID"].isin(MANUAL_EXCLUDE_IDS)].copy().reset_index(drop=True)
    df.to_csv(BASE / "007_v4_spotless_audit_master.csv", index=False)
    ft.to_csv(BASE / "007_v4_fulltext_subset.csv", index=False)

    flow["N_manual_audit_excluded"] = len(df_raw) - len(df)
    flow["N_primary"] = len(df)
    flow["N_fulltext_audited"] = len(ft)
    N = len(df)

    metrics_def = [
        ("External Validation", "Has_ExternalVal"),
        ("Calibration", "Has_Calibration"),
        ("Decision Curve Analysis", "Has_DCA"),
        ("Prospective Design", "Is_Prospective"),
        ("Multicenter / Registry", "Is_Multicenter"),
        ("Explainability (SHAP/Grad-CAM)", "Has_Explainability"),
        ("Open Code / GitHub", "Has_OpenCode"),
    ]

    pre = df[df["Year"] <= 2023]
    post = df[df["Year"] >= 2024]
    raw_p = []
    readiness = {}
    for lbl, col in metrics_def:
        k = int(df[col].sum())
        pct, lo, hi = wilson_ci(k, N)
        k_pre, n_pre = int(pre[col].sum()), len(pre)
        k_post, n_post = int(post[col].sum()), len(post)
        _, p_era = fisher_exact([[k_pre, n_pre - k_pre], [k_post, n_post - k_post]])
        raw_p.append(float(p_era))
        readiness[col] = {
            "label": lbl, "k": k, "N": N, "pct": pct, "ci_lo": lo, "ci_hi": hi,
            "pre_k": k_pre, "pre_n": n_pre, "pre_pct": round(100*k_pre/n_pre, 1),
            "post_k": k_post, "post_n": n_post, "post_pct": round(100*k_post/n_post, 1),
            "p_era": round(float(p_era), 4),
        }
    holm_ps = holm_adjust(raw_p)
    for (_, col), hp in zip(metrics_def, holm_ps):
        readiness[col]["p_holm"] = hp

    # Reviewer Stress-Test Sensitivity Table for Pre vs Post External Validation!
    def ev_cut(sub, name):
        s_pre, s_post = sub[sub["Year"] <= 2023], sub[sub["Year"] >= 2024]
        kp, np_ = int(s_pre["Has_ExternalVal"].sum()), len(s_pre)
        kq, nq = int(s_post["Has_ExternalVal"].sum()), len(s_post)
        _, pv = fisher_exact([[kp, np_ - kp], [kq, nq - kq]]) if np_ > 0 and nq > 0 else (1, 1.0)
        return {
            "subgroup": name,
            "pre_str": f"{round(100*kp/np_, 1) if np_ else 0:.1f}% ({kp}/{np_})",
            "post_str": f"{round(100*kq/nq, 1) if nq else 0:.1f}% ({kq}/{nq})",
            "p_val": round(float(pv), 4),
        }

    stress_tests = [
        ev_cut(df, f"All verified studies (N = {N})"),
        ev_cut(df[df["Is_JEVT"] == 0], f"Excluding all JEVT studies (n = {int((df['Is_JEVT']==0).sum())})"),
        ev_cut(df[df["Is_LLM_Study"] == 0], f"Excluding LLM/foundation studies (n = {int((df['Is_LLM_Study']==0).sum())})"),
        ev_cut(df[df["Domain"] == "Aortic / AAA / EVAR"], "Within Aortic / AAA / EVAR"),
        ev_cut(df[df["Domain"] == "Carotid / CAS / CEA"], "Within Carotid / CAS / CEA"),
        ev_cut(df[df["Domain"] == "PAD / CLTI / Peripheral"], "Within PAD / CLTI / Peripheral"),
    ]

    rho_w_eq, _ = spearmanr(df["ECRI_Weighted"], df["ECRI_EqualWeight"])
    _, p_ecri_era = mannwhitneyu(pre["ECRI_Weighted"], post["ECRI_Weighted"], alternative="two-sided")
    _, p_ecri_eq_era = mannwhitneyu(pre["ECRI_EqualWeight"], post["ECRI_EqualWeight"], alternative="two-sided")

    domains = {}
    for d, grp in df.groupby("Domain"):
        domains[d] = {
            "n": int(len(grp)),
            "ext_pct": round(100 * grp["Has_ExternalVal"].mean(), 1),
            "cal_pct": round(100 * grp["Has_Calibration"].mean(), 1),
            "dca_pct": round(100 * grp["Has_DCA"].mean(), 1),
            "open_pct": round(100 * grp["Has_OpenCode"].mean(), 1),
            "ecri_mean": round(float(grp["ECRI_Weighted"].mean()), 1),
        }

    llm_df = df[df["Is_LLM_Study"] == 1]
    llm_summary = {
        "n": int(len(llm_df)),
        "ext_k": int(llm_df["Has_ExternalVal"].sum()), "ext_pct": round(100 * llm_df["Has_ExternalVal"].mean(), 1) if len(llm_df) else 0.0,
        "cal_k": int(llm_df["Has_Calibration"].sum()), "cal_pct": round(100 * llm_df["Has_Calibration"].mean(), 1) if len(llm_df) else 0.0,
        "dca_k": int(llm_df["Has_DCA"].sum()), "dca_pct": round(100 * llm_df["Has_DCA"].mean(), 1) if len(llm_df) else 0.0,
        "open_k": int(llm_df["Has_OpenCode"].sum()), "open_pct": round(100 * llm_df["Has_OpenCode"].mean(), 1) if len(llm_df) else 0.0,
        "ecri_mean": round(float(llm_df["ECRI_Weighted"].mean()), 1) if len(llm_df) else 0.0,
    }

    ft_audit = {"n": int(len(ft)), "metrics": {}}
    kappas = []
    for lbl, col in metrics_def:
        a_col, f_col = f"Abs_{col}", f"FT_{col}"
        abs_k, ft_k = int(ft[a_col].sum()), int(ft[f_col].sum())
        abs_pct, ft_pct = round(100 * abs_k / len(ft), 1), round(100 * ft_k / len(ft), 1)
        kap = cohens_kappa(ft[a_col], ft[f_col])
        kappas.append(kap)
        ft_audit["metrics"][col] = {
            "label": lbl, "abs_k": abs_k, "ft_k": ft_k,
            "abs_pct": abs_pct, "ft_pct": ft_pct, "gap_pp": round(ft_pct - abs_pct, 1), "kappa": kap
        }
    ft_audit["kappa_min"] = min(kappas)
    ft_audit["kappa_max"] = max(kappas)

    int_v = df["Internal_AUC"].dropna().values
    ext_v = df["External_AUC"].dropna().values
    _, p_auc = mannwhitneyu(int_v, ext_v, alternative="two-sided")
    auc_ext_med = round(float(np.median(ext_v)), 3)

    # DCA Grid Figure 3
    rng = np.random.default_rng(2026)
    sc_30_10 = simulate_dca(auc_ext_med, 0.30, 0.10, 1.45, rng, N_sim=100000)
    sc_25_10 = simulate_dca(auc_ext_med, 0.25, 0.10, 1.35, rng, N_sim=80000)
    sc_20_10 = simulate_dca(auc_ext_med, 0.20, 0.10, 1.25, rng, N_sim=80000)
    ratios = np.array([1.5, 2.0, 2.5, 3.0, 3.5, 4.0])
    slopes = np.array([1.0, 1.2, 1.4, 1.6, 1.8, 2.0])
    harm_grid = np.zeros((len(slopes), len(ratios)))
    for i, sl in enumerate(slopes):
        for j, rr in enumerate(ratios):
            res = simulate_dca(auc_ext_med, min(0.60, 0.10 * rr), 0.10, sl, rng, N_sim=40000)
            harm_grid[i, j] = res["harm_pt"] if res["harm_pt"] is not None else 45.0

    # --- FIGURE 1 ---
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12.8, 5.0), dpi=300)
    lbls = [readiness[c]["label"] for _, c in metrics_def]
    pre_p = [readiness[c]["pre_pct"] for _, c in metrics_def]
    post_p = [readiness[c]["post_pct"] for _, c in metrics_def]
    y = np.arange(len(lbls)); h = 0.36
    ax1.barh(y - h/2, pre_p, height=h, color="#92c5de", edgecolor="#222222", lw=0.6, label=f"Pre-TRIPOD+AI (2019–2023, n={len(pre)})")
    ax1.barh(y + h/2, post_p, height=h, color="#2166ac", edgecolor="#222222", lw=0.6, label=f"Post-TRIPOD+AI (2024–2026, n={len(post)})")
    for i, (_, c) in enumerate(metrics_def):
        hp = readiness[c]["p_holm"]
        ptxt = "p_Holm<0.001*" if hp < 0.001 else (f"p_Holm={hp:.3f}*" if hp < 0.05 else f"p_Holm={hp:.2f}")
        ax1.text(max(pre_p[i], post_p[i]) + 1.0, i, ptxt, va="center", fontsize=7.5)
    ax1.set_yticks(y); ax1.set_yticklabels(lbls, fontsize=8.5); ax1.invert_yaxis(); ax1.set_xlim(0, 56)
    ax1.set_xlabel("Abstract-Level Reporting Proportion (%)", fontweight="bold")
    ax1.set_title(f"A. Abstract-Level Compliance Before vs. After 2024 (N = {N})", fontweight="bold", fontsize=10)
    ax1.legend(frameon=False, fontsize=7.8, loc="lower right")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    yrs = sorted(df["Year"].unique())
    ax2.plot(yrs, [100 * df[df["Year"] == yr]["Has_ExternalVal"].mean() for yr in yrs], "o-", color="#2166ac", lw=2.2, label="External Validation (%)")
    ax2.plot(yrs, [100 * df[df["Year"] == yr]["Has_Calibration"].mean() for yr in yrs], "s-", color="#d6604d", lw=2.2, label="Calibration (%)")
    ax2.plot(yrs, [100 * df[df["Year"] == yr]["Has_DCA"].mean() for yr in yrs], "^-", color="#1b7837", lw=2.2, label="Decision Curve Analysis (%)")
    ax2.axvline(2023.7, color="#333333", ls="--", lw=1.4, label="TRIPOD+AI Released (Apr 2024)")
    ax2.set_xlabel("Publication Year", fontweight="bold"); ax2.set_ylabel("Abstract-Level Reporting Rate (%)", fontweight="bold")
    ax2.set_title("B. Annual Reporting Trajectory (2019–2026)", fontweight="bold", fontsize=10)
    ax2.set_ylim(0, 55); ax2.set_xticks(yrs); ax2.legend(frameon=False, fontsize=8.0, loc="upper left")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    plt.tight_layout(); plt.savefig(FIG_DIR / "Figure_1_PrePost_TRIPOD_AI_Trends.png", dpi=300); plt.close()

    # --- FIGURE 2 ---
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12.6, 4.9), dpi=300)
    abs_ft = [ft_audit["metrics"][c]["abs_pct"] for _, c in metrics_def]
    full_ft = [ft_audit["metrics"][c]["ft_pct"] for _, c in metrics_def]
    ax1.barh(y - h/2, abs_ft, height=h, color="#f4a582", edgecolor="#222222", lw=0.6, label=f"Abstract Audit (n={len(ft)})")
    ax1.barh(y + h/2, full_ft, height=h, color="#b2182b", edgecolor="#222222", lw=0.6, label=f"Full-Text PMC XML Audit (n={len(ft)})")
    for i, (_, c) in enumerate(metrics_def):
        gap = ft_audit["metrics"][c]["gap_pp"]
        ax1.text(max(abs_ft[i], full_ft[i]) + 1.4, i, f"+{gap:.1f} pp", va="center", fontsize=7.8, fontweight="bold")
    ax1.set_yticks(y); ax1.set_yticklabels(lbls, fontsize=8.5); ax1.invert_yaxis(); ax1.set_xlim(0, 96)
    ax1.set_xlabel("Reporting Proportion in Open-Access Subset (%)", fontweight="bold")
    ax1.set_title(f"A. Abstract vs. Full-Text Verification Gap (n = {len(ft)} OA Studies)", fontweight="bold", fontsize=10)
    ax1.legend(frameon=False, fontsize=8.0, loc="lower right")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    bp = ax2.boxplot([int_v, ext_v], tick_labels=[f"Internal AUC\n(n={len(int_v)})", f"External AUC\n(n={len(ext_v)})"], patch_artist=True, widths=0.46)
    bp["boxes"][0].set_facecolor("#d6604d"); bp["boxes"][1].set_facecolor("#4393c3")
    rng_j = np.random.default_rng(42)
    for idx, vals in enumerate([int_v, ext_v], 1):
        ax2.scatter(np.full(len(vals), idx) + rng_j.normal(0, 0.04, len(vals)), vals, color="#222222", alpha=0.45, s=16, zorder=4)
    ax2.set_ylabel("Reported Discrimination (AUC / AUROC)", fontweight="bold")
    ax2.set_title(f"B. Internal vs. External Discrimination (p = {p_auc:.3f})", fontweight="bold", fontsize=10)
    ax2.set_ylim(0.55, 1.02); ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    plt.tight_layout(); plt.savefig(FIG_DIR / "Figure_2_FullTextGap_and_AUC.png", dpi=300); plt.close()

    # --- FIGURE 3 ---
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13.0, 5.2), dpi=300)
    pts = sc_30_10["pts"] * 100
    ax1.plot(pts, sc_30_10["nb_recal"], color="#2166ac", lw=2.5, label=f"Recalibrated AI (AUC {auc_ext_med:.2f}, BSS = {sc_30_10['bss_recal']:+.3f})")
    ax1.plot(pts, sc_30_10["nb_uncal"], color="#b2182b", lw=2.3, label=f"30%→10% Uncal. (slope 1.45, BSS = {sc_30_10['bss_uncal']:+.3f}, harm ≥ {sc_30_10['harm_pt']}%)")
    ax1.plot(pts, sc_25_10["nb_uncal"], color="#ef8a62", lw=2.0, ls="--", label=f"25%→10% Uncal. (slope 1.35, harm ≥ {sc_25_10['harm_pt']}%)")
    ax1.plot(pts, sc_20_10["nb_uncal"], color="#fddbc7", lw=2.0, ls="-.", label=f"20%→10% Uncal. (slope 1.25, harm ≥ {sc_20_10['harm_pt']}%)")
    ax1.plot(pts, sc_30_10["nb_all"], color="#777777", lw=1.2, ls=":", label="Treat All (10% prevalence)")
    ax1.axhline(0.0, color="#111111", lw=1.1, label="Treat None (NB = 0)")
    ax1.fill_between(pts, sc_30_10["nb_uncal"], 0.0, where=(np.array(sc_30_10["nb_uncal"]) < 0), color="#b2182b", alpha=0.14)
    ax1.set_xlabel("Clinical Decision Threshold Probability p_t (%)", fontweight="bold"); ax1.set_ylabel("Clinical Net Benefit (NB)", fontweight="bold")
    ax1.set_title("A. Illustrative DCA Under Prevalence Shift\n(Fixed External AUC, 10% Deployment Cohort)", fontweight="bold", fontsize=10)
    ax1.set_xlim(5, 45); ax1.set_ylim(-0.04, 0.085); ax1.legend(frameon=False, fontsize=7.4, loc="upper right")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    im = ax2.imshow(harm_grid, origin="lower", aspect="auto", cmap="RdYlBu", vmin=12, vmax=45)
    ax2.set_xticks(np.arange(len(ratios))); ax2.set_xticklabels([f"{r:.1f}×" for r in ratios])
    ax2.set_yticks(np.arange(len(slopes))); ax2.set_yticklabels([f"{s:.1f}" for s in slopes])
    for i in range(len(slopes)):
        for j in range(len(ratios)):
            val = harm_grid[i, j]
            ax2.text(j, i, f"{val:.0f}%" if val < 45 else ">45%", ha="center", va="center", fontsize=8.5, fontweight="bold", color="white" if val < 22 else "#111111")
    cbar = plt.colorbar(im, ax=ax2, fraction=0.046, pad=0.04); cbar.set_label("Critical Threshold p_t* Where NB < 0 (%)", fontweight="bold", fontsize=8.5)
    ax2.set_xlabel("Development-to-Deployment Prevalence Ratio (p_dev / p_dep)", fontweight="bold")
    ax2.set_ylabel("Single-Center Overfitting Calibration Slope", fontweight="bold")
    ax2.set_title("B. Parameter-Grid Sensitivity: Net-Harm Boundary p_t*\n(Lower p_t* = Earlier Entry Into Clinical Harm)", fontweight="bold", fontsize=10)
    plt.tight_layout(); plt.savefig(FIG_DIR / "Figure_3_DCA_PrevalenceShift_Grid.png", dpi=300); plt.close()

    thresh_tbl = []
    for pt_pct in [5, 10, 15, 20, 25, 30, 35, 40, 45]:
        idx = int(round((pt_pct - 5) / 0.5))
        thresh_tbl.append({
            "pt_pct": pt_pct, "nb_recal": round(sc_30_10["nb_recal"][idx], 4),
            "nb_uncal_30_10": round(sc_30_10["nb_uncal"][idx], 4),
            "nb_uncal_20_10": round(sc_20_10["nb_uncal"][idx], 4),
            "nb_all": round(sc_30_10["nb_all"][idx], 4),
        })

    # Verified PubMed refs (strict JEVT = 14!)
    jevt_df = df[df["Is_JEVT"] == 1]
    rep_df = pd.concat([
        jevt_df,
        df[(df["Domain"] == "Aortic / AAA / EVAR") & (df["Is_JEVT"] == 0)].head(16),
        df[(df["Domain"] == "Carotid / CAS / CEA") & (df["Is_JEVT"] == 0)].head(16),
        df[(df["Domain"] == "PAD / CLTI / Peripheral") & (df["Is_JEVT"] == 0)].head(16),
        df[df["Is_LLM_Study"] == 1].head(12),
    ]).drop_duplicates(subset=["PMID"])

    pm_meta = fetch_pubmed_meta([str(x) for x in rep_df["PMID"].tolist()])
    verified_refs = {}
    for _, row in rep_df.iterrows():
        p = str(row["PMID"])
        m = pm_meta.get(p, {})
        if not isinstance(m, dict) or not m.get("title"):
            continue
        auths = [a["name"] for a in m.get("authors", []) if "name" in a]
        a_str = (", ".join(auths[:6]) + ", et al") if len(auths) > 6 else ", ".join(auths)
        title = m.get("title", "").rstrip(".")
        jrn = m.get("source", row["Journal"])
        yr = str(row["Year"])
        vol, iss, pg = m.get("volume", ""), m.get("issue", ""), m.get("pages", "")
        loc = f";{vol}" if vol else ""
        if iss: loc += f"({iss})"
        if pg: loc += f":{pg}"
        doi = str(row["DOI"]) if pd.notna(row["DOI"]) and str(row["DOI"]).strip() else f"PMID:{p}"
        verified_refs[row["ID"]] = {
            "citation": f"{a_str}. {title}. {jrn}. {yr}{loc}. doi:{doi}" if not doi.startswith("PMID:") else f"{a_str}. {title}. {jrn}. {yr}{loc}. {doi}",
            "journal": jrn, "domain": row["Domain"], "ecri": int(row["ECRI_Weighted"]),
            "is_jevt": int(row["Is_JEVT"]) == 1, "is_llm": int(row["Is_LLM_Study"]) == 1, "year": int(row["Year"]),
        }

    ssot = {
        "flow": flow, "N_primary": N, "pre_n": int(len(pre)), "post_n": int(len(post)),
        "jevt_primary_count": int(len(jevt_df)),
        "readiness": readiness, "stress_tests": stress_tests,
        "ecri": {
            "median": round(float(df["ECRI_Weighted"].median()), 1),
            "iqr_lo": round(float(df["ECRI_Weighted"].quantile(0.25)), 1),
            "iqr_hi": round(float(df["ECRI_Weighted"].quantile(0.75)), 1),
            "mean": round(float(df["ECRI_Weighted"].mean()), 1),
            "zero_k": int((df["ECRI_Weighted"] == 0).sum()), "zero_pct": round(100 * (df["ECRI_Weighted"] == 0).mean(), 1),
            "ready_k": int((df["ECRI_Weighted"] >= 50).sum()), "ready_pct": round(100 * (df["ECRI_Weighted"] >= 50).mean(), 1),
            "p_era": round(float(p_ecri_era), 4), "eq_p_era": round(float(p_ecri_eq_era), 4),
            "spearman_weighted_vs_equal": round(float(rho_w_eq), 3),
        },
        "domains": domains, "llm_subcohort": llm_summary, "fulltext_audit": ft_audit,
        "auc": {
            "int_n": int(len(int_v)), "int_med": round(float(np.median(int_v)), 3),
            "int_q25": round(float(np.percentile(int_v, 25)), 3), "int_q75": round(float(np.percentile(int_v, 75)), 3),
            "ext_n": int(len(ext_v)), "ext_med": auc_ext_med,
            "ext_q25": round(float(np.percentile(ext_v, 25)), 3), "ext_q75": round(float(np.percentile(ext_v, 75)), 3),
            "mwu_p": round(float(p_auc), 4),
        },
        "dca_grid": {
            "primary_30_10": {k: v for k, v in sc_30_10.items() if k not in ("pts", "nb_recal", "nb_uncal", "nb_all")},
            "mild_25_10": {k: v for k, v in sc_25_10.items() if k not in ("pts", "nb_recal", "nb_uncal", "nb_all")},
            "mild_20_10": {k: v for k, v in sc_20_10.items() if k not in ("pts", "nb_recal", "nb_uncal", "nb_all")},
            "threshold_table": thresh_tbl,
            "grid_min_harm_pt": float(harm_grid.min()), "grid_max_harm_pt": float(harm_grid.max()),
        },
        "verified_refs_count": len(verified_refs), "verified_refs": verified_refs,
    }
    (BASE / "single_source_of_truth_007_v4.json").write_text(json.dumps(ssot, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"SUCCESS v4: N={N} | Pre={len(pre)} vs Post={len(post)} | Strict JEVT={len(jevt_df)} | LLM={len(llm_df)} | FullText OA={len(ft)}")
    print(f"  ExtVal: {readiness['Has_ExternalVal']['pre_pct']}% -> {readiness['Has_ExternalVal']['post_pct']}% (p={readiness['Has_ExternalVal']['p_era']}, p_Holm={readiness['Has_ExternalVal']['p_holm']})")
    print(f"  Calib:  {readiness['Has_Calibration']['pre_pct']}% -> {readiness['Has_Calibration']['post_pct']}% (p={readiness['Has_Calibration']['p_era']}, p_Holm={readiness['Has_Calibration']['p_holm']})")
    print(f"  FullText ExtVal: {ft_audit['metrics']['Has_ExternalVal']['abs_pct']}% abs vs {ft_audit['metrics']['Has_ExternalVal']['ft_pct']}% FT (kappa={ft_audit['metrics']['Has_ExternalVal']['kappa']})")
    print(f"  Stress tests:")
    for st in stress_tests:
        print(f"    {st['subgroup']}: Pre {st['pre_str']} -> Post {st['post_str']} (p={st['p_val']})")


if __name__ == "__main__":
    main()
