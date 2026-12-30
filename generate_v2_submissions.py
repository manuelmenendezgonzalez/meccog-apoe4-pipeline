"""Generate and strictly validate MecCog Challenge v2 submissions for H1-H5.

Enforces:
1. Real PMID, DOI, and non-retraction verification from unified_pubmed_metadata.json and legacy caches.
2. Exact verbatim substring verification for every Finding quote against PubMed abstracts or multi-route fulltext_normalized.txt.
3. Official `resources/validate_submission.py --strict` pass for all 5 workbooks.
4. Pins the real public GitHub Method URL and 40-char Commit SHA in the Method sheet.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import subprocess
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

import openpyxl

BASE_DIR = Path(r"c:\Users\usuario\Neurodiagnoses Ecosystem\proposals\MecCog_APOE4_Challenge_2026")
RES_DIR = BASE_DIR / "resources"
CACHE_H1 = BASE_DIR / "cache_h1"
CACHE_ALL = BASE_DIR / "cache_all"
CACHE_FULLTEXT = BASE_DIR / "cache_fulltext"
TEMPLATE_PATH = RES_DIR / "submission_template.xlsx"
VALIDATOR_PATH = RES_DIR / "validate_submission.py"

HYPOTHESIS_STATEMENTS = {
    "H1": "In some types of non-Alzheimer's, non-aged human brain cells, for example astrocytes, APOE4 causes reduced endosome pH compared with APOE3.",
    "H2": "In some types of non-Alzheimer's, non-aged human brain cells, for example astrocytes, APOE4 causes impaired ARF6-related recycling of receptors between the cell surface and the endosome, compared with APOE3.",
    "H3": "In some types of non-Alzheimer's, non-aged human brain cells, APOE4 undergoes increased aggregation in the endo-lysosome compared with APOE3.",
    "H4": "In some types of non-Alzheimer's, non-aged human brain cells, APOE4 adheres more tightly to some recycling receptors than APOE3, impeding recycling.",
    "H5": "In some types of non-Alzheimer's, non-aged human brain cells, APOE4 disruption of lipid metabolism, compared with APOE3, results in impaired late endosome/lysosome function.",
}


def _norm_ws(text: str) -> str:
    return " ".join((text or "").split())


def load_all_papers() -> dict[str, dict]:
    """Load unified PubMed metadata, cached fulltext_normalized.txt, and legacy XML caches."""
    by_pmid: dict[str, dict] = {}

    unified_path = CACHE_ALL / "unified_pubmed_metadata.json"
    if unified_path.exists():
        raw_meta = json.loads(unified_path.read_text(encoding="utf-8"))
        for pmid, p in raw_meta.items():
            pmid_str = str(pmid)
            abs_norm = _norm_ws(p.get("abstract") or "")
            ft_path = CACHE_FULLTEXT / pmid_str / "fulltext_normalized.txt"
            ft_norm = _norm_ws(ft_path.read_text(encoding="utf-8")) if ft_path.exists() else ""
            by_pmid[pmid_str] = {
                **p,
                "pmid": pmid_str,
                "retracted": bool(p.get("retracted", False)),
                "abs_norm": abs_norm,
                "ft_norm": ft_norm,
                "has_oa_fulltext": bool(ft_norm),
            }

    def ingest_legacy(papers: list[dict], cache_dir: Path) -> None:
        for p in papers:
            pmid = str(p["pmid"])
            abs_norm = _norm_ws(p.get("abstract") or "")
            ft_norm = ""
            xml_path = p.get("fulltext_xml") or ""
            if not xml_path and p.get("pmcid"):
                cand = cache_dir / f"{p['pmcid']}.xml"
                if cand.exists():
                    xml_path = str(cand)
            if xml_path and os.path.exists(xml_path):
                tree = ET.parse(xml_path)
                ft_norm = _norm_ws("".join(tree.getroot().itertext()))
            existing = by_pmid.get(pmid)
            if not existing:
                by_pmid[pmid] = {
                    **p,
                    "pmid": pmid,
                    "retracted": bool(p.get("retracted", False)),
                    "abs_norm": abs_norm,
                    "ft_norm": ft_norm,
                    "has_oa_fulltext": bool(ft_norm),
                }
            else:
                if abs_norm and not existing["abs_norm"]:
                    existing["abs_norm"] = abs_norm
                if ft_norm and len(ft_norm) > len(existing["ft_norm"]):
                    existing["ft_norm"] = ft_norm
                    existing["has_oa_fulltext"] = True

    h1_meta = CACHE_H1 / "h1_papers_metadata.json"
    if h1_meta.exists():
        ingest_legacy(json.loads(h1_meta.read_text(encoding="utf-8"))["papers"], CACHE_H1)
    h25_meta = CACHE_ALL / "h2_h5_metadata.json"
    if h25_meta.exists():
        for blk in json.loads(h25_meta.read_text(encoding="utf-8")).values():
            ingest_legacy(blk["papers"], CACHE_ALL)

    return by_pmid


def verify_quote(paper: dict, quote: str) -> str:
    """Verify exact verbatim substring match (normalized whitespace) against cached source."""
    q_norm = _norm_ws(quote)
    if paper["ft_norm"] and q_norm in paper["ft_norm"]:
        return "full_text"
    if q_norm in paper["abs_norm"]:
        return "abstract"
    raise AssertionError(
        f"Quote not found verbatim in PMID {paper['pmid']} "
        f"(ft_len={len(paper['ft_norm'])}, abs_len={len(paper['abs_norm'])}): {q_norm!r}"
    )


def build_workbooks(method_url: str, commit_sha: str, model_version: str) -> dict:
    from curated_v2_data import get_curated_v2_data

    papers_by_pmid = load_all_papers()
    all_data = get_curated_v2_data()
    summary = {}

    for hid, curated in all_data.items():
        assert len(curated) <= 50, f"{hid}: exceeds MAX_PAPERS=50"
        wb = openpyxl.load_workbook(TEMPLATE_PATH)
        ws = wb["Submission"]
        if ws.max_row > 2:
            ws.delete_rows(3, ws.max_row - 2)
        ws.cell(2, 1).value = HYPOTHESIS_STATEMENTS[hid]

        seen_dois = set()
        row_idx = 3
        f_count = 0
        ft_papers = 0

        for idx, entry in enumerate(curated, 1):
            pmid = str(entry["pmid"])
            assert pmid in papers_by_pmid, f"{hid}: PMID {pmid} missing from metadata!"
            pm = papers_by_pmid[pmid]
            assert not pm["retracted"], f"{hid}: PMID {pmid} is RETRACTED!"
            assert pm["doi"] == entry["doi"], f"{hid}: DOI mismatch for {pmid}: {pm['doi']} vs {entry['doi']}"
            doi_low = entry["doi"].lower()
            assert doi_low not in seen_dois, f"{hid}: Duplicate DOI {entry['doi']}"
            seen_dois.add(doi_low)

            if pm["has_oa_fulltext"]:
                ft_papers += 1

            ws.cell(row_idx, 2).value = entry["doi"]
            ws.cell(row_idx, 3).value = entry["source_type"]
            ws.cell(row_idx, 4).value = int(pmid)
            ws.cell(row_idx, 5).value = f"P{idx}"
            row_idx += 1

            for fidx, f in enumerate(entry["findings"], 1):
                src_used = verify_quote(pm, f["quote"])
                if pm["has_oa_fulltext"]:
                    for pk in ("effect_prov", "p_prov", "sample_prov"):
                        assert f[pk] != "full_text_unavailable", (
                            f"{hid} P{idx}.F{fidx} ({pmid}): has full text on disk yet marked full_text_unavailable!"
                        )
                ws.cell(row_idx, 5).value = f"P{idx}.F{fidx}"
                ws.cell(row_idx, 6).value = f["desc"]
                ws.cell(row_idx, 7).value = f["quote"]
                ws.cell(row_idx, 8).value = f["summary"]
                ws.cell(row_idx, 9).value = f["relevance"]
                ws.cell(row_idx, 10).value = f["exp_system"]
                ws.cell(row_idx, 11).value = f["data_location"]
                ws.cell(row_idx, 12).value = f["effect_size"]
                ws.cell(row_idx, 13).value = f["effect_prov"]
                ws.cell(row_idx, 14).value = f["p_value"]
                ws.cell(row_idx, 15).value = f["p_prov"]
                ws.cell(row_idx, 16).value = f["sample_size"]
                ws.cell(row_idx, 17).value = f["sample_prov"]
                ws.cell(row_idx, 18).value = int(f["directness"])
                ws.cell(row_idx, 19).value = f["strength"]
                row_idx += 1
                f_count += 1

        ws_m = wb["Method"]
        method_values = {
            "Team": "FdNIA-CoResearcher",
            "Team leader": "Manuel Menendez-Gonzalez",
            "Team leader email": "administracion@fneurociencias.org",
            "Method URL": method_url,
            "Commit SHA": commit_sha,
            "Who did the work": "both",
            "Model and version": model_version,
        }
        for r in range(1, ws_m.max_row + 1):
            lbl = ws_m.cell(r, 1).value
            if lbl in method_values:
                ws_m.cell(r, 2).value = method_values[lbl]

        out_xlsx = BASE_DIR / f"submission_{hid}.xlsx"
        wb.save(out_xlsx)

        res = subprocess.run(
            [sys.executable, str(VALIDATOR_PATH), str(out_xlsx), "--strict"],
            capture_output=True,
            text=True,
        )
        assert res.returncode == 0, f"Validator failed for {hid}:\n{res.stdout}\n{res.stderr}"
        sha256 = hashlib.sha256(out_xlsx.read_bytes()).hexdigest()
        summary[hid] = {
            "file": str(out_xlsx),
            "papers": len(curated),
            "fulltext_papers": ft_papers,
            "findings": f_count,
            "sha256": sha256,
            "valid_strict": True,
        }
        print(
            f"[{hid}] VALID_STRICT | papers={len(curated)} (fulltext={ft_papers}) "
            f"findings={f_count} | {out_xlsx.name}"
        )

    manifest = {
        "method_url": method_url,
        "commit_sha": commit_sha,
        "team": "FdNIA-CoResearcher",
        "leader": "ManMenGon",
        "invitation_code": "8N3VGTT5",
        "submissions": summary,
    }
    (BASE_DIR / "all_submissions_manifest.json").write_text(
        json.dumps(manifest, indent=2),
        encoding="utf-8",
    )
    print("ALL 5 V2 SUBMISSIONS GENERATED & VALIDATED STRICTLY!")
    return manifest


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--method-url", required=True)
    ap.add_argument("--commit-sha", required=True)
    ap.add_argument(
        "--model-version",
        default="CoResearcher + Multi-Route OA Resolver + EdiTXT Verifier",
    )
    args = ap.parse_args()
    build_workbooks(args.method_url, args.commit_sha, args.model_version)


if __name__ == "__main__":
    main()
