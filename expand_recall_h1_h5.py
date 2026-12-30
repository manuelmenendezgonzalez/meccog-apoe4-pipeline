"""Citation Chaining & Expanded PubMed/OpenAlex/EuropePMC Recall Discovery for MecCog H1-H5.

Discovers candidate primary experimental papers across all 5 APOE4 endo-lysosomal
hypotheses using:
  1. Backward & Forward Citation Chaining (OpenAlex + Europe PMC) seeded from the
     official starting papers and the 16 curated papers.
  2. Expanded PubMed E-utilities Boolean queries (without the v1 [:12] cap).
  3. Scoring & ranking by citation-graph centrality + mechanism keyword specificity,
     filtering out pure reviews and retracted articles.
"""

from __future__ import annotations

import json
import re
import time
import urllib.parse
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any

import openpyxl
import requests

BASE_DIR = Path(r"c:\Users\usuario\Neurodiagnoses Ecosystem\proposals\MecCog_APOE4_Challenge_2026")
CACHE_ALL = BASE_DIR / "cache_all"
CACHE_ALL.mkdir(parents=True, exist_ok=True)
OUT_JSON = CACHE_ALL / "expanded_candidates_h1_h5.json"

USER_EMAIL = "administracion@fneurociencias.org"
SESSION = requests.Session()
SESSION.headers.update({"User-Agent": f"FdNIA-CoResearcher/2.0 (mailto:{USER_EMAIL})"})

HYPOTHESIS_CONFIG: dict[str, dict[str, Any]] = {
    "H1": {
        "seeds": ["29946028", "29567836", "30375977", "34617884", "41103078", "42182449"],
        "queries": [
            '(APOE4[Title/Abstract] OR "ApoE4"[Title/Abstract] OR "apolipoprotein E4"[Title/Abstract]) AND ("endosome pH"[Title/Abstract] OR "endosomal pH"[Title/Abstract] OR "endosomal acidification"[Title/Abstract] OR "lysosomal pH"[Title/Abstract] OR "NHE6"[Title/Abstract] OR "Slc9a6"[Title/Abstract] OR "V-ATPase"[Title/Abstract])',
            '(APOE4[Title/Abstract] OR "ApoE4"[Title/Abstract]) AND (endosom*[Title/Abstract] OR lysosom*[Title/Abstract]) AND (pH[Title/Abstract] OR acidif*[Title/Abstract] OR alkalin*[Title/Abstract])',
            '(APOE4[Title/Abstract] OR "ApoE4"[Title/Abstract]) AND (astrocyte*[Title/Abstract] OR microglia*[Title/Abstract] OR neuron*[Title/Abstract]) AND (pH[Title/Abstract] OR LysoSensor[Title/Abstract] OR LysoTracker[Title/Abstract] OR pHrodo[Title/Abstract])',
        ],
        "positive_kws": ["ph", "acidif", "alkalin", "nhe6", "slc9a6", "v-atpase", "lysosensor", "lysotracker", "phrodo", "endosom", "lysosom"],
    },
    "H2": {
        "seeds": ["31641056", "39901180", "38217595"],
        "queries": [
            '("APOE4"[Title/Abstract] OR "ApoE4"[Title/Abstract]) AND ("ARF6"[Title/Abstract] OR "ABCA1"[Title/Abstract] OR "Rab11"[Title/Abstract] OR "Rab4"[Title/Abstract] OR "Rab35"[Title/Abstract]) AND (recycl*[Title/Abstract] OR trafficking[Title/Abstract] OR endocyt*[Title/Abstract])',
            '("APOE4"[Title/Abstract] OR "ApoE4"[Title/Abstract]) AND (endosom*[Title/Abstract] AND recycl*[Title/Abstract]) AND (astrocyte*[Title/Abstract] OR neuron*[Title/Abstract] OR receptor*[Title/Abstract])',
            '("APOE4"[Title/Abstract] OR "ApoE4"[Title/Abstract]) AND ("receptor recycling"[Title/Abstract] OR "cell surface"[Title/Abstract]) AND (endosom*[Title/Abstract] OR ApoER2[Title/Abstract] OR LRP1[Title/Abstract] OR ABCA1[Title/Abstract])',
        ],
        "positive_kws": ["arf6", "abca1", "recycl", "traffick", "rab11", "rab4", "rab35", "surface", "endosom", "apoer2", "lrp1"],
    },
    "H3": {
        "seeds": ["39419029", "39532095", "41103078"],
        "queries": [
            '("APOE4"[Title/Abstract] OR "ApoE4"[Title/Abstract]) AND (aggregat*[Title/Abstract] OR fibril*[Title/Abstract] OR oligomer*[Title/Abstract] OR self-assembl*[Title/Abstract]) AND (lysosom*[Title/Abstract] OR endolysosom*[Title/Abstract] OR endosom*[Title/Abstract])',
            '("APOE4"[Title/Abstract] OR "ApoE4"[Title/Abstract]) AND ("apoe aggregation"[Title/Abstract] OR "apolipoprotein E aggregation"[Title/Abstract] OR "apoE aggregates"[Title/Abstract] OR "intracellular apoE"[Title/Abstract])',
            '("APOE4"[Title/Abstract] OR "ApoE4"[Title/Abstract]) AND (endosom*[Title/Abstract] OR lysosom*[Title/Abstract]) AND (accumulat*[Title/Abstract] OR retention[Title/Abstract] OR multivesicular[Title/Abstract] OR amyloid[Title/Abstract])',
        ],
        "positive_kws": ["aggregat", "fibril", "oligomer", "amyloid", "self-assembl", "accumulat", "lysosom", "endosom", "trapped", "lipofuscin"],
    },
    "H4": {
        "seeds": ["30375977", "33930462", "31796678", "38217595"],
        "queries": [
            '("APOE4"[Title/Abstract] OR "ApoE4"[Title/Abstract]) AND ("Apoer2"[Title/Abstract] OR "LRP8"[Title/Abstract] OR "LDLR"[Title/Abstract] OR "LRP1"[Title/Abstract] OR "SORLA"[Title/Abstract] OR "SORL1"[Title/Abstract] OR "VLDLR"[Title/Abstract]) AND (dissociat*[Title/Abstract] OR recycl*[Title/Abstract] OR affinity[Title/Abstract] OR bind*[Title/Abstract] OR trap*[Title/Abstract] OR retention[Title/Abstract])',
            '("APOE4"[Title/Abstract] OR "ApoE4"[Title/Abstract]) AND ("isoelectric"[Title/Abstract] OR "receptor recycling"[Title/Abstract] OR "receptor binding"[Title/Abstract] OR "SNX17"[Title/Abstract]) AND (endosom*[Title/Abstract] OR neuron*[Title/Abstract])',
        ],
        "positive_kws": ["apoer2", "lrp8", "lrp1", "ldlr", "sorl1", "sorla", "vldlr", "snx17", "affinity", "dissociat", "bind", "isoelectric", "retent", "recycl"],
    },
    "H5": {
        "seeds": ["37777962", "42182449", "42636814", "40675218"],
        "queries": [
            '("APOE4"[Title/Abstract] OR "ApoE4"[Title/Abstract]) AND ("cholesterol"[Title/Abstract] OR "cholesteryl"[Title/Abstract] OR "lipid"[Title/Abstract] OR "sphingolipid"[Title/Abstract] OR "ceramide"[Title/Abstract] OR "bis(monoacylglycero)phosphate"[Title/Abstract]) AND ("lysosom*"[Title/Abstract] OR "late endosome"[Title/Abstract] OR "endolysosom*"[Title/Abstract])',
            '("APOE4"[Title/Abstract] OR "ApoE4"[Title/Abstract]) AND ("lipid droplet"[Title/Abstract] OR "cholesterol accumulation"[Title/Abstract] OR "NPC1"[Title/Abstract]) AND ("lysosom*"[Title/Abstract] OR "autophag*"[Title/Abstract] OR "mitophag*"[Title/Abstract])',
        ],
        "positive_kws": ["cholesterol", "cholesteryl", "lipid", "sphingolipid", "ceramide", "bmp", "lysosom", "late endosome", "autophag", "mitophag", "cathepsin", "npc1"],
    },
}


def _get_json(url: str, timeout: int = 15) -> dict | None:
    try:
        r = SESSION.get(url, timeout=timeout)
        if r.status_code == 200:
            return r.json()
    except Exception:
        pass
    return None


def get_citation_neighbors(pmid: str) -> dict[str, set[str]]:
    """Return PMIDs citing or cited-by `pmid` via Europe PMC + OpenAlex."""
    citing_pmids: set[str] = set()
    ref_pmids: set[str] = set()

    # Europe PMC citations (forward) & references (backward)
    for page in (1, 2):
        cit = _get_json(
            f"https://www.ebi.ac.uk/europepmc/webservices/rest/MED/{pmid}/citations?page={page}&pageSize=100&format=json"
        )
        if cit:
            for item in cit.get("citationList", {}).get("citation", []):
                if item.get("id") and str(item["id"]).isdigit() and item.get("source") == "MED":
                    citing_pmids.add(str(item["id"]))
        refs = _get_json(
            f"https://www.ebi.ac.uk/europepmc/webservices/rest/MED/{pmid}/references?page={page}&pageSize=100&format=json"
        )
        if refs:
            for item in refs.get("referenceList", {}).get("reference", []):
                if item.get("id") and str(item["id"]).isdigit() and item.get("source") == "MED":
                    ref_pmids.add(str(item["id"]))

    return {"cited_by": citing_pmids, "references": ref_pmids}


def pubmed_search(query: str, retmax: int = 80) -> list[str]:
    url = (
        "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/esearch.fcgi?db=pubmed&term="
        + urllib.parse.quote(query)
        + f"&retmax={retmax}&retmode=json"
    )
    data = _get_json(url)
    if not data:
        return []
    return data.get("esearchresult", {}).get("idlist", [])


def fetch_pubmed_batch(pmids: list[str]) -> dict[str, dict[str, Any]]:
    """Fetch PubMed XML metadata in batches of 100."""
    out: dict[str, dict[str, Any]] = {}
    for i in range(0, len(pmids), 100):
        chunk = pmids[i : i + 100]
        url = (
            "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/efetch.fcgi?db=pubmed&id="
            + ",".join(chunk)
            + "&retmode=xml"
        )
        r = SESSION.get(url, timeout=30)
        if r.status_code != 200:
            continue
        root = ET.fromstring(r.content)
        for art in root.findall(".//PubmedArticle"):
            pmid = art.findtext("./MedlineCitation/PMID") or ""
            title_el = art.find("./MedlineCitation/Article/ArticleTitle")
            title = "".join(title_el.itertext()) if title_el is not None else ""
            journal = art.findtext("./MedlineCitation/Article/Journal/ISOAbbreviation") or ""
            year = (
                art.findtext("./MedlineCitation/Article/Journal/JournalIssue/PubDate/Year")
                or art.findtext("./MedlineCitation/Article/Journal/JournalIssue/PubDate/MedlineDate")
                or ""
            )
            pub_types = [
                pt.text
                for pt in art.findall("./MedlineCitation/Article/PublicationTypeList/PublicationType")
                if pt.text
            ]
            abs_parts = []
            for ab in art.findall("./MedlineCitation/Article/Abstract/AbstractText"):
                lbl = ab.attrib.get("Label", "")
                txt = "".join(ab.itertext()).strip()
                abs_parts.append(f"{lbl}: {txt}" if lbl else txt)
            abstract = "\n".join(abs_parts)
            aids = {
                a.attrib.get("IdType"): a.text
                for a in art.findall("./PubmedData/ArticleIdList/ArticleId")
            }
            out[pmid] = {
                "pmid": pmid,
                "pmcid": aids.get("pmc", "") or "",
                "doi": aids.get("doi", "") or "",
                "year": year,
                "journal": journal,
                "title": title,
                "pub_types": pub_types,
                "is_review": any("review" in pt.lower() for pt in pub_types),
                "retracted": any("retracted" in pt.lower() for pt in pub_types),
                "abstract": abstract,
            }
        time.sleep(0.35)
    return out


def score_candidate(paper: dict[str, Any], cfg: dict[str, Any], cite_hits: int) -> float:
    """Score relevance of a primary experimental paper to a hypothesis."""
    text = (paper["title"] + " " + paper["abstract"]).lower()
    if not text.strip():
        return -1.0
    if paper["retracted"]:
        return -10.0
    if paper["is_review"]:
        return -5.0

    # Must mention APOE4 / ApoE / apolipoprotein E
    has_apoe = any(k in text for k in ("apoe4", "apoe 4", "apoe ε4", "apoe-e4", "apolipoprotein e"))
    if not has_apoe:
        return 0.0

    score = 0.0
    # Citation graph connection to verified seeds
    score += min(cite_hits, 4) * 2.5

    # Mechanism keyword hits
    title_low = paper["title"].lower()
    for kw in cfg["positive_kws"]:
        if kw in title_low:
            score += 2.0
        elif kw in text:
            score += 1.0

    # Bonus for human brain cell models / astrocytes / microglia / neurons / iPSC
    if any(k in text for k in ("ipsc", "human astrocyte", "human microglia", "human neuron", "postmortem", "induced pluripotent")):
        score += 2.0
    if any(k in text for k in ("apoe3", "apoe 3", "isogenic")):
        score += 1.5
    if paper.get("pmcid"):
        score += 0.5
    return round(score, 2)


def main() -> None:
    all_candidate_pmids: set[str] = set()
    per_hyp_sources: dict[str, dict[str, Any]] = {}

    for hid, cfg in HYPOTHESIS_CONFIG.items():
        print(f"=== Discovering candidates for {hid} ===")
        cite_counts: dict[str, int] = {}
        query_hits: set[str] = set()

        for seed in cfg["seeds"]:
            all_candidate_pmids.add(seed)
            cite_counts[seed] = cite_counts.get(seed, 0) + 5
            nbrs = get_citation_neighbors(seed)
            for p in nbrs["cited_by"] | nbrs["references"]:
                cite_counts[p] = cite_counts.get(p, 0) + 1
                all_candidate_pmids.add(p)
            time.sleep(0.25)

        for q in cfg["queries"]:
            ids = pubmed_search(q, retmax=80)
            print(f"  Query returned {len(ids)} PMIDs")
            for p in ids:
                query_hits.add(p)
                all_candidate_pmids.add(p)
            time.sleep(0.35)

        per_hyp_sources[hid] = {
            "seeds": cfg["seeds"],
            "cite_counts": cite_counts,
            "query_hits": sorted(query_hits),
        }

    print(f"Fetching PubMed metadata for {len(all_candidate_pmids)} unique PMIDs...")
    meta_by_pmid = fetch_pubmed_batch(sorted(all_candidate_pmids))

    report: dict[str, Any] = {}
    for hid, cfg in HYPOTHESIS_CONFIG.items():
        src = per_hyp_sources[hid]
        pool = set(src["seeds"]) | set(src["query_hits"]) | {
            p for p, c in src["cite_counts"].items() if c >= 2
        }
        # Also include cite_counts == 1 if query_hit or mechanism match
        pool |= set(src["cite_counts"].keys())

        scored: list[dict[str, Any]] = []
        for pmid in pool:
            paper = meta_by_pmid.get(pmid)
            if not paper:
                continue
            c_hits = src["cite_counts"].get(pmid, 0)
            sc = score_candidate(paper, cfg, c_hits)
            if sc >= 3.5 or pmid in cfg["seeds"]:
                scored.append({
                    **paper,
                    "score": sc,
                    "cite_overlap": c_hits,
                    "in_seed": pmid in cfg["seeds"],
                    "in_pubmed_query": pmid in src["query_hits"],
                })

        scored.sort(key=lambda x: (x["in_seed"], x["score"], x["cite_overlap"]), reverse=True)
        report[hid] = {
            "total_pool": len(pool),
            "top_candidates": scored[:30],
        }
        print(f"[{hid}] pool={len(pool)} -> filtered top_candidates={len(report[hid]['top_candidates'])}")

    OUT_JSON.write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"Saved expanded candidates to {OUT_JSON}")


if __name__ == "__main__":
    main()
