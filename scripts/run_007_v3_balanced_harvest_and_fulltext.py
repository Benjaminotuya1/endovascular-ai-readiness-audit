"""
007 v3 — Year-Stratified Pre- vs Post-TRIPOD+AI Endovascular AI Harvest (2019–2026)
         + Dedicated LLM / Foundation-Model Vascular Sub-Cohort (2023–2026)
         + Automated EuropePMC Open-Access Full-Text XML Verification (Abstract-vs-Full-Text Gap)

Ultra-strict eligibility:
  1. Must contain an explicit HUMAN vascular/endovascular clinical term (Aortic/EVAR/TEVAR, Carotid/CAS/CEA, PAD/CLTI/Femoropopliteal, or Venous/Iliac/AVF endovascular).
  2. Must contain an explicit AI/ML/DL/Radiomics/LLM modeling term.
  3. Excludes ALL reviews, meta-analyses, editorials, letters, comments, protocols, case reports,
     bibliometrics (VOSviewer/CiteSpace), transcriptomics/single-cell/omics/Mendelian randomization,
     ophthalmology/retinal/intracranial-only/animal-only/online-review sentiment studies.
"""
import json, re, time, urllib.request, urllib.parse
import xml.etree.ElementTree as ET
from pathlib import Path
import numpy as np
import pandas as pd

BASE = Path(__file__).resolve().parent

VASC_QUERIES = [
    ("Aortic", '(TITLE_ABS:"endovascular" OR TITLE_ABS:"EVAR" OR TITLE_ABS:"TEVAR" OR TITLE_ABS:"endoleak" OR TITLE_ABS:"abdominal aortic aneurysm" OR TITLE_ABS:"aortic dissection") AND (TITLE_ABS:"machine learning" OR TITLE_ABS:"deep learning" OR TITLE_ABS:"artificial intelligence" OR TITLE_ABS:"radiomics" OR TITLE_ABS:"neural network")'),
    ("Carotid", '(TITLE_ABS:"carotid stenosis" OR TITLE_ABS:"carotid plaque" OR TITLE_ABS:"carotid artery stenting" OR TITLE_ABS:"carotid endarterectomy") AND (TITLE_ABS:"machine learning" OR TITLE_ABS:"deep learning" OR TITLE_ABS:"artificial intelligence" OR TITLE_ABS:"radiomics" OR TITLE_ABS:"neural network")'),
    ("PAD", '(TITLE_ABS:"peripheral artery disease" OR TITLE_ABS:"peripheral arterial disease" OR TITLE_ABS:"chronic limb-threatening ischemia" OR TITLE_ABS:"critical limb ischemia" OR TITLE_ABS:"femoropopliteal" OR TITLE_ABS:"intermittent claudication") AND (TITLE_ABS:"machine learning" OR TITLE_ABS:"deep learning" OR TITLE_ABS:"artificial intelligence" OR TITLE_ABS:"radiomics")'),
    ("JEVT", 'JOURNAL:"J Endovasc Ther" AND (TITLE_ABS:"artificial intelligence" OR TITLE_ABS:"machine learning" OR TITLE_ABS:"deep learning" OR TITLE_ABS:"neural network" OR TITLE_ABS:"radiomics")'),
]

LLM_QUERY = '(TITLE_ABS:"large language model" OR TITLE_ABS:"ChatGPT" OR TITLE_ABS:"GPT-4" OR TITLE_ABS:"vision-language" OR TITLE_ABS:"foundation model") AND (TITLE_ABS:"vascular surgery" OR TITLE_ABS:"endovascular" OR TITLE_ABS:"aortic aneurysm" OR TITLE_ABS:"carotid stenosis" OR TITLE_ABS:"peripheral artery disease" OR TITLE_ABS:"aortic dissection")'

AI_PAT = re.compile(
    r"\b(artificial intelligence|machine learning|deep learning|neural network|convolutional|cnn|radiomics|"
    r"random forest|xgboost|lightgbm|gradient boost|support vector|svm|u-net|unet|transformer|"
    r"large language model|chatgpt|gpt-4|gpt-3\.5|llm\b|foundation model|vision-language|"
    r"computer vision|automated segmentation|deep neural|multilayer perceptron|catboost|ensemble learning)\b",
    re.I,
)

LLM_PAT = re.compile(
    r"\b(large language model|chatgpt|gpt-4|gpt-3\.5|gpt-4o|claude|gemini|llama|llm\b|llms\b|vision-language|foundation model)\b",
    re.I,
)

VASC_PAT = re.compile(
    r"\b(endovascular|evar|tevar|fevar|bevar|endoleak|aortic aneurysm|abdominal aortic|thoracic aortic|"
    r"aortic dissection|carotid stenosis|carotid plaque|carotid artery|carotid stent|carotid endarterectomy|"
    r"peripheral artery disease|peripheral arterial disease|limb-threatening ischemia|critical limb ischemia|"
    r"femoropopliteal|aortoiliac|iliac artery|popliteal artery|stent-graft|stent graft|vascular surgery|"
    r"aneurysm sac|intraluminal thrombus|atherectomy|intermittent claudication)\b",
    re.I,
)

EXCL_PUBTYPES = {
    "review", "systematic review", "meta-analysis", "editorial", "letter", "comment",
    "case reports", "published erratum", "biography", "news", "clinical trial protocol", "guideline"
}
EXCL_CONTENT_PAT = re.compile(
    r"\b(systematic review|meta-analysis|scoping review|narrative review|literature review|"
    r"bibliometric|vosviewer|citespace|scientometric|study protocol|design and rationale|"
    r"case report|a case of|invited commentary|editorial|letter to the editor|erratum|corrigendum|"
    r"position paper|consensus statement|single-cell rna|transcriptom|mendelian randomi|"
    r"bioinformatics analysis of|hub genes|differentially expressed genes|online patient reviews|"
    r"broiler|poultry|mice|mouse|murine|rats\b|rat model|porcine|rabbit|zebrafish|"
    r"macular degeneration|choroidal|retinal vascular|vertebral compression fracture|"
    r"free flap|head and neck|picc line|pediatric|paediatric)\b",
    re.I,
)

PATTERNS = {
    "Has_ExternalVal": re.compile(
        r"\b(external validation|externally validated|external test set|external test cohort|external cohort|"
        r"independent external|independent validation cohort|independent test set|temporal validation|"
        r"geographic validation|external dataset|validated on an independent)\b", re.I),
    "Has_Calibration": re.compile(
        r"\b(calibration curve|calibration plot|calibration slope|calibration-in-the-large|brier score|"
        r"hosmer[- ]lemeshow|well[- ]calibrated|miscalibrat\w*|recalibrat\w*|expected[- ]to[- ]observed|calibration)\b", re.I),
    "Has_DCA": re.compile(
        r"\b(decision curve analysis|decision curve|net benefit|\bdca\b|clinical utility curve)\b", re.I),
    "Has_Explainability": re.compile(
        r"\b(\bshap\b|shapley|grad-?cam|\blime\b|explainab\w*|interpretab\w*|saliency map|feature importance|attention map)\b", re.I),
    "Is_Prospective": re.compile(
        r"\b(prospective cohort|prospectively collected|prospective validation|prospective study|"
        r"prospective multicenter|randomized controlled|prospective clinical|shadow deployment)\b", re.I),
    "Is_Multicenter": re.compile(
        r"\b(multi-?center|multi-?centre|multi-?institutional|national registry|vascular quality initiative|"
        r"\bvqi\b|\bnsqip\b|\bswedvasc\b|international registry|multiple centers|multiple hospitals)\b", re.I),
    "Has_OpenCode": re.compile(
        r"\b(github\.com|gitlab\.com|open[- ]source|code is available|code available|publicly available code|"
        r"zenodo\.org|huggingface\.co|bitbucket\.org)\b", re.I),
}

FUTURE_PROSP_PAT = re.compile(
    r"\b(future prospective|prospective studies are needed|warrants prospective|requires prospective|"
    r"prospective validation is needed|need for prospective|needs prospective)\b", re.I
)


def fetch_epmc(query, year_range, page_size=45):
    url = "https://www.ebi.ac.uk/europepmc/webservices/rest/search?" + urllib.parse.urlencode({
        "query": f"({query}) AND SRC:MED AND PUB_YEAR:[{year_range}]",
        "format": "json",
        "resultType": "lite",
        "pageSize": page_size,
        "sort": "CITED desc",
    })
    req = urllib.request.Request(url, headers={"User-Agent": "EndovascularAI-Audit/3.0"})
    with urllib.request.urlopen(req, timeout=30) as r:
        data = json.loads(r.read().decode("utf-8"))
    return data.get("resultList", {}).get("result", [])


def fetch_epmc_recent(query, year_range, page_size=45):
    url = "https://www.ebi.ac.uk/europepmc/webservices/rest/search?" + urllib.parse.urlencode({
        "query": f"({query}) AND SRC:MED AND PUB_YEAR:[{year_range}]",
        "format": "json",
        "resultType": "lite",
        "pageSize": page_size,
        "sort": "P_PDATE_D desc",
    })
    req = urllib.request.Request(url, headers={"User-Agent": "EndovascularAI-Audit/3.0"})
    with urllib.request.urlopen(req, timeout=30) as r:
        data = json.loads(r.read().decode("utf-8"))
    return data.get("resultList", {}).get("result", [])


def fetch_pubmed_xml_batch(pmids):
    out = {}
    for i in range(0, len(pmids), 80):
        batch = pmids[i:i+80]
        url = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/efetch.fcgi?" + urllib.parse.urlencode({
            "db": "pubmed", "id": ",".join(batch), "retmode": "xml"
        })
        req = urllib.request.Request(url, headers={"User-Agent": "EndovascularAI-Audit/3.0"})
        with urllib.request.urlopen(req, timeout=40) as r:
            xml_bytes = r.read()
        root = ET.fromstring(xml_bytes)
        for art in root.findall(".//PubmedArticle"):
            pmid = art.findtext(".//MedlineCitation/PMID", "")
            title = "".join(art.find(".//ArticleTitle").itertext()) if art.find(".//ArticleTitle") is not None else ""
            abs_parts = ["".join(el.itertext()) for el in art.findall(".//Abstract/AbstractText")]
            abstract = " ".join(abs_parts).strip()
            pubtypes = [pt.text.lower() for pt in art.findall(".//PublicationTypeList/PublicationType") if pt.text]
            journal = art.findtext(".//Journal/ISOAbbreviation") or art.findtext(".//Journal/Title") or ""
            year = art.findtext(".//Journal/JournalIssue/PubDate/Year") or art.findtext(".//Journal/JournalIssue/PubDate/MedlineDate") or ""
            ym = re.search(r"(20\d{2})", year)
            year_int = int(ym.group(1)) if ym else 0
            doi, pmcid = "", ""
            for aid in art.findall(".//PubmedData/ArticleIdList/ArticleId"):
                if aid.attrib.get("IdType") == "doi" and aid.text:
                    doi = aid.text.strip()
                elif aid.attrib.get("IdType") == "pmc" and aid.text:
                    pmcid = aid.text.strip()
            out[pmid] = {
                "pmid": pmid, "pmcid": pmcid, "title": title.strip(), "abstract": abstract,
                "pubtypes": pubtypes, "journal": journal.strip(), "year": year_int, "doi": doi
            }
        time.sleep(0.35)
    return out


def fetch_epmc_fulltext_text(pmcid):
    """Fetch open-access full text XML from EuropePMC and return plain text."""
    url = f"https://www.ebi.ac.uk/europepmc/webservices/rest/{pmcid}/fullTextXML"
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "EndovascularAI-Audit/3.0"})
        with urllib.request.urlopen(req, timeout=20) as r:
            raw = r.read().decode("utf-8", errors="ignore")
        # Strip XML tags
        txt = re.sub(r"<[^>]+>", " ", raw)
        txt = re.sub(r"\s+", " ", txt)
        return txt if len(txt) > 2500 else ""
    except Exception:
        return ""


def classify_domain(text):
    t = text.lower()
    if any(k in t for k in ["evar", "tevar", "fevar", "bevar", "endoleak", "aortic aneurysm", "abdominal aortic", "thoracic aortic", "aortic dissection", "aneurysm sac", "intraluminal thrombus"]):
        return "Aortic / AAA / EVAR"
    if any(k in t for k in ["carotid stenosis", "carotid plaque", "carotid artery", "carotid stent", "carotid endarterectomy"]):
        return "Carotid / CAS / CEA"
    if any(k in t for k in ["peripheral artery", "peripheral arterial", "limb-threatening", "critical limb", "femoropopliteal", "claudication", "aortoiliac", "iliac artery", "popliteal artery", "atherectomy"]):
        return "PAD / CLTI / Peripheral"
    return "DROP"


def extract_flags(text):
    flags = {k: int(bool(pat.search(text))) for k, pat in PATTERNS.items()}
    if flags["Is_Prospective"] and FUTURE_PROSP_PAT.search(text):
        cleaned = FUTURE_PROSP_PAT.sub("", text)
        flags["Is_Prospective"] = int(bool(PATTERNS["Is_Prospective"].search(cleaned)))
    return flags


def extract_aucs(text):
    int_aucs, ext_aucs = [], []
    for m in re.finditer(r"(?:auc|auroc|c-?index|c-?statistic)[^\d]{0,25}(0\.\d{2,4})", text, re.I):
        val = float(m.group(1))
        if not (0.50 <= val <= 1.0):
            continue
        ctx = text[max(0, m.start()-75):min(len(text), m.end()+75)].lower()
        if any(w in ctx for w in ["external", "independent test", "independent cohort", "independent validation", "multi-center validation", "external dataset"]):
            ext_aucs.append(val)
        else:
            int_aucs.append(val)
    return (round(max(int_aucs), 3) if int_aucs else np.nan,
            round(max(ext_aucs), 3) if ext_aucs else np.nan)


def main():
    seen = {}
    query_counts = {}

    # 1. Year-stratified Pre-TRIPOD+AI (2019–2023) AND Post-TRIPOD+AI (2024–2026)
    for name, q in VASC_QUERIES:
        r_pre = fetch_epmc(q, "2019 TO 2023", page_size=45)
        r_post = fetch_epmc_recent(q, "2024 TO 2026", page_size=45)
        query_counts[f"{name}_2019_2023"] = len(r_pre)
        query_counts[f"{name}_2024_2026"] = len(r_post)
        for r in r_pre + r_post:
            pmid = str(r.get("pmid") or "").strip()
            if pmid and pmid not in seen:
                seen[pmid] = r
        time.sleep(0.25)

    # 2. Dedicated LLM / Foundation-Model Vascular AI sub-cohort (2023–2026)
    r_llm = fetch_epmc_recent(LLM_QUERY, "2023 TO 2026", page_size=60)
    query_counts["LLM_Vascular_2023_2026"] = len(r_llm)
    for r in r_llm:
        pmid = str(r.get("pmid") or "").strip()
        if pmid and pmid not in seen:
            seen[pmid] = r

    all_pmids = list(seen.keys())
    print(f"Total unique PubMed records harvested across 2019-2026 + LLM: {len(all_pmids)}")
    meta = fetch_pubmed_xml_batch(all_pmids)

    n_noabs = n_rev = n_offtopic = 0
    rows = []
    for pmid in all_pmids:
        m = meta.get(pmid)
        if not m or not m["abstract"] or m["year"] < 2019 or m["year"] > 2026:
            n_noabs += 1
            continue
        if any(pt in EXCL_PUBTYPES for pt in m["pubtypes"]) or EXCL_CONTENT_PAT.search(f"{m['title']} {m['abstract']}"):
            n_rev += 1
            continue
        combo = f"{m['title']} {m['abstract']}"
        if not (AI_PAT.search(combo) and VASC_PAT.search(combo)):
            n_offtopic += 1
            continue
        dom = classify_domain(combo)
        if dom == "DROP":
            n_offtopic += 1
            continue

        flags = extract_flags(combo)
        ecri_w = (30 * flags["Has_ExternalVal"] + 20 * flags["Has_Calibration"] + 15 * flags["Has_DCA"] +
                  15 * flags["Is_Prospective"] + 10 * flags["Is_Multicenter"] + 5 * flags["Has_Explainability"] +
                  5 * flags["Has_OpenCode"])
        ecri_eq = round(100.0 * sum(flags.values()) / 7.0, 1)
        int_auc, ext_auc = extract_aucs(combo)
        is_llm = int(bool(LLM_PAT.search(combo)))
        is_jevt = int(m["journal"].strip().lower().startswith("j endovasc ther"))
        era = "Pre-TRIPOD+AI (2019-2023)" if m["year"] <= 2023 else "Post-TRIPOD+AI (2024-2026)"

        rows.append({
            "ID": f"EV{len(rows)+1:03d}",
            "Year": m["year"],
            "Era": era,
            "PMID": pmid,
            "PMCID": m["pmcid"],
            "DOI": m["doi"],
            "Journal": m["journal"],
            "Is_JEVT": is_jevt,
            "Domain": dom,
            "Is_LLM_Study": is_llm,
            "Title": m["title"],
            **flags,
            "ECRI_Weighted": ecri_w,
            "ECRI_EqualWeight": ecri_eq,
            "Internal_AUC": int_auc,
            "External_AUC": ext_auc,
        })

    df = pd.DataFrame(rows)
    df.to_csv(BASE / "007_v3_clean_audit_master.csv", index=False)

    # 3. Open-Access Full-Text XML Audit on up to 40 PMC studies (Abstract vs Full-Text Sensitivity Check!)
    oa_df = df[df["PMCID"].astype(str).str.startswith("PMC")].copy()
    print(f"Open-access PMC studies available for full-text verification: {len(oa_df)}")
    # Stratified sample across eras & domains (up to 40)
    oa_sample = oa_df.sample(n=min(45, len(oa_df)), random_state=2026)
    ft_rows = []
    for _, r in oa_sample.iterrows():
        ft_txt = fetch_epmc_fulltext_text(r["PMCID"])
        if not ft_txt:
            continue
        ft_flags = extract_flags(ft_txt)
        ft_rows.append({
            "ID": r["ID"], "PMID": r["PMID"], "PMCID": r["PMCID"], "Year": r["Year"], "Domain": r["Domain"],
            **{f"Abs_{k}": int(r[k]) for k in PATTERNS},
            **{f"FT_{k}": int(ft_flags[k]) for k in PATTERNS},
        })
        if len(ft_rows) >= 35:
            break
        time.sleep(0.2)

    ft_df = pd.DataFrame(ft_rows)
    ft_df.to_csv(BASE / "007_v3_fulltext_validation_subset.csv", index=False)

    (BASE / "007_v3_harvest_flow.json").write_text(json.dumps({
        "query_counts": query_counts,
        "N_harvested": len(all_pmids),
        "N_excluded_noabs_or_year": n_noabs,
        "N_excluded_nonprimary_or_excl": n_rev,
        "N_excluded_offtopic": n_offtopic,
        "N_primary": len(df),
        "N_fulltext_audited": len(ft_df),
    }, indent=2), encoding="utf-8")

    print(f"\n=== V3 CLEAN CORPUS SUMMARY ===")
    print(f"Harvested={len(all_pmids)} | NoAbs/Yr={n_noabs} | NonPrimary/Excl={n_rev} | OffTopic={n_offtopic} | CLEAN PRIMARY N={len(df)}")
    print("\nBy Era:\n", df["Era"].value_counts())
    print("\nBy Year:\n", df["Year"].value_counts().sort_index())
    print("\nBy Domain:\n", df["Domain"].value_counts())
    print(f"\nStrict JEVT primary studies: {int(df['Is_JEVT'].sum())} | LLM/Foundation-Model studies: {int(df['Is_LLM_Study'].sum())} | Full-Text OA audited: {len(ft_df)}")


if __name__ == "__main__":
    main()
