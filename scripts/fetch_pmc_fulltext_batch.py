"""Fast NCBI PMC batch full-text XML audit for 007_v3_clean_audit_master.csv."""
import json, re, time, urllib.request, urllib.parse
import xml.etree.ElementTree as ET
from pathlib import Path
import pandas as pd

BASE = Path(__file__).resolve().parent
DF = pd.read_csv(BASE / "007_v3_clean_audit_master.csv")

PATTERNS = {
    "Has_ExternalVal": re.compile(
        r"\b(external validation|externally validated|external test set|external test cohort|external cohort|"
        r"independent external|independent validation cohort|independent test set|temporal validation|"
        r"geographic validation|external dataset|validated on an independent)\b", re.I),
    "Has_Calibration": re.compile(
        r"\b(calibration curve|calibration plot|calibration slope|calibration-in-the-large|brier score|"
        r"hosmer[- ]lemeshow|well[- ]calibrated|miscalibrat\w*|recalibrat\w*|expected[- ]to[- ]observed)\b", re.I),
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

oa = DF[DF["PMCID"].astype(str).str.startswith("PMC")].copy()
pmcids = [str(x).replace("PMC", "") for x in oa["PMCID"].tolist()]
print(f"Fetching NCBI PMC full-text XML in batches for {len(pmcids)} PMCIDs...")

ft_map = {}
for i in range(0, len(pmcids), 20):
    batch = pmcids[i:i+20]
    url = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/efetch.fcgi?" + urllib.parse.urlencode({
        "db": "pmc", "id": ",".join(batch), "retmode": "xml"
    })
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "EndovascularAI-Audit/3.0"})
        with urllib.request.urlopen(req, timeout=30) as r:
            xml_bytes = r.read()
        root = ET.fromstring(xml_bytes)
        for art in root.findall(".//article"):
            pmcid = ""
            for aid in art.findall(".//article-id"):
                if aid.attrib.get("pub-id-type") in ("pmc", "pmcid") and aid.text:
                    pmcid = "PMC" + aid.text.strip().replace("PMC", "")
            body = art.find(".//body")
            if pmcid and body is not None:
                body_txt = " ".join(body.itertext())
                if len(body_txt) > 2500:
                    ft_map[pmcid] = body_txt
    except Exception as e:
        print(f"Batch {i} note: {e}")
    time.sleep(0.35)

ft_rows = []
for _, r in oa.iterrows():
    pc = str(r["PMCID"])
    if pc not in ft_map:
        continue
    txt = ft_map[pc]
    flags = {k: int(bool(pat.search(txt))) for k, pat in PATTERNS.items()}
    if flags["Is_Prospective"] and FUTURE_PROSP_PAT.search(txt):
        cleaned = FUTURE_PROSP_PAT.sub("", txt)
        flags["Is_Prospective"] = int(bool(PATTERNS["Is_Prospective"].search(cleaned)))
    ft_rows.append({
        "ID": r["ID"], "PMID": r["PMID"], "PMCID": pc, "Year": r["Year"], "Domain": r["Domain"],
        **{f"Abs_{k}": int(r[k]) for k in PATTERNS},
        **{f"FT_{k}": int(flags[k]) for k in PATTERNS},
    })

ft_df = pd.DataFrame(ft_rows)
ft_df.to_csv(BASE / "007_v3_fulltext_validation_subset.csv", index=False)
flow = json.loads((BASE / "007_v3_harvest_flow.json").read_text(encoding="utf-8"))
flow["N_fulltext_audited"] = len(ft_df)
(BASE / "007_v3_harvest_flow.json").write_text(json.dumps(flow, indent=2), encoding="utf-8")
print(f"SUCCESS: Audited full-text PMC XML for n = {len(ft_df)} open-access primary studies!")
