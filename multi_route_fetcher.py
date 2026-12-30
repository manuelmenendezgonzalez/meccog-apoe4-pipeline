"""Multi-Route Full-Text, Figure, and Supplement Resolver for MecCog APOE4 Challenge.

Cascading retrieval architecture (no shadow libraries, no CAPTCHA bypass):
  1. Europe PMC REST fullTextXML
  2. NCBI PMC efetch XML (captures non-subset full-body deposits like Cell Stem Cell / Cell)
  3. PMC AWS S3 Open Access Bucket (pmc-oa-opendata): XML, PDF, figure images, supplements
  4. Europe PMC supplementaryFiles ZIP archive
  5. Unpaywall & OpenAlex OA PDF URLs
  6. PDF text & table extraction via pdfplumber / pypdf + supplement parsing (.xlsx/.csv/.pdf)

Every retrieved paper gets a normalized directory under `cache_fulltext/<pmid>/`
and a consolidated searchable text + provenance manifest.
"""

from __future__ import annotations

import io
import json
import os
import re
import time
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

import openpyxl
import pdfplumber
import requests

BASE_DIR = Path(r"c:\Users\usuario\Neurodiagnoses Ecosystem\proposals\MecCog_APOE4_Challenge_2026")
FULLTEXT_DIR = BASE_DIR / "cache_fulltext"
FULLTEXT_DIR.mkdir(parents=True, exist_ok=True)

USER_EMAIL = "administracion@fneurociencias.org"
HEADERS = {
    "User-Agent": f"FdNIA-CoResearcher/2.0 (mailto:{USER_EMAIL})",
    "Accept": "*/*",
}

SESSION = requests.Session()
SESSION.headers.update(HEADERS)

_MAIN_FIG_RE = re.compile(r"(?:figure|fig|gr|fx|f|g|i)[-_]?\d+[a-z]?\.(?:jpg|jpeg|png|gif|tif|tiff)$", re.I)


def _safe_get(url: str, timeout: int = 20) -> requests.Response | None:
    try:
        resp = SESSION.get(url, timeout=timeout, allow_redirects=True)
        if resp.status_code == 200:
            return resp
    except Exception:
        pass
    return None


def enrich_ids(pmid: str, pmcid: str = "", doi: str = "") -> tuple[str, str]:
    """Resolve missing PMCID or DOI via NCBI ID Converter & OpenAlex."""
    if not pmcid or not doi:
        url = (
            "https://pmc.ncbi.nlm.nih.gov/tools/idconv/api/v1/articles/"
            f"?ids={pmid}&idtype=pmid&format=json&tool=FdNIA-CoResearcher&email={USER_EMAIL}"
        )
        r = _safe_get(url, timeout=12)
        if r is not None:
            try:
                recs = r.json().get("records", [])
                if recs:
                    pmcid = pmcid or recs[0].get("pmcid", "") or ""
                    doi = doi or recs[0].get("doi", "") or ""
            except Exception:
                pass
    return pmcid, doi


def _extract_xml_text_and_sections(xml_bytes: bytes) -> dict[str, Any]:
    """Extract full normalized text, figure legends, and table text from JATS XML."""
    root = ET.fromstring(xml_bytes)
    full_norm = " ".join("".join(root.itertext()).split())

    figs = []
    for fig in root.findall(".//fig"):
        label = " ".join("".join(fig.find("label").itertext()).split()) if fig.find("label") is not None else ""
        cap = " ".join("".join(fig.find("caption").itertext()).split()) if fig.find("caption") is not None else ""
        if label or cap:
            figs.append(f"{label}: {cap}".strip(": "))

    tables = []
    for tw in root.findall(".//table-wrap"):
        label = " ".join("".join(tw.find("label").itertext()).split()) if tw.find("label") is not None else ""
        txt = " ".join("".join(tw.itertext()).split())
        if txt:
            tables.append(f"[{label}] {txt}" if label else txt)

    body_ps = []
    for p in root.findall(".//body//p"):
        t = " ".join("".join(p.itertext()).split())
        if t:
            body_ps.append(t)

    return {
        "full_norm": full_norm,
        "body_paragraphs": body_ps,
        "figure_legends": figs,
        "tables": tables,
    }


def _extract_pdf_text_and_tables(pdf_path: Path, max_pages: int = 35) -> dict[str, Any]:
    """Fast text extraction from a PDF using pypdf/pdfplumber without hanging on complex vector pages."""
    pages_text: list[str] = []
    try:
        import pypdf
        reader = pypdf.PdfReader(str(pdf_path))
        for idx, page in enumerate(reader.pages[:max_pages], start=1):
            txt = page.extract_text() or ""
            if txt.strip():
                pages_text.append(f"[Page {idx}] " + " ".join(txt.split()))
    except Exception:
        try:
            with pdfplumber.open(str(pdf_path)) as pdf:
                for idx, page in enumerate(pdf.pages[:max_pages], start=1):
                    txt = page.extract_text() or ""
                    if txt.strip():
                        pages_text.append(f"[Page {idx}] " + " ".join(txt.split()))
        except Exception as e:
            return {"full_norm": "", "pages": [], "tables": [], "error": str(e)}

    full_norm = " ".join(pages_text)
    return {"full_norm": full_norm, "pages": pages_text, "tables": []}


def _extract_supplement_text(supp_dir: Path) -> list[str]:
    """Extract searchable text from downloaded supplementary files (.pdf, .xlsx, .csv, .txt)."""
    extracted: list[str] = []
    if not supp_dir.exists():
        return extracted
    for fpath in sorted(supp_dir.rglob("*")):
        if not fpath.is_file() or fpath.stat().st_size > 15 * 1024 * 1024:
            continue
        ext = fpath.suffix.lower()
        try:
            if ext == ".pdf":
                pdf_info = _extract_pdf_text_and_tables(fpath)
                if pdf_info["full_norm"]:
                    extracted.append(f"[SUPP:{fpath.name}] {pdf_info['full_norm']}")
            elif ext in (".xlsx", ".xlsm"):
                wb = openpyxl.load_workbook(str(fpath), data_only=True, read_only=True)
                for sname in wb.sheetnames[:10]:
                    ws = wb[sname]
                    rows_txt = []
                    for i, row in enumerate(ws.iter_rows(values_only=True)):
                        if i > 200:
                            break
                        vals = [str(v) for v in row if v is not None]
                        if vals:
                            rows_txt.append(" | ".join(vals))
                    if rows_txt:
                        extracted.append(f"[SUPP:{fpath.name}#{sname}] " + " ; ".join(rows_txt))
            elif ext in (".csv", ".tsv", ".txt"):
                txt = fpath.read_text(encoding="utf-8", errors="ignore")[:200000]
                extracted.append(f"[SUPP:{fpath.name}] " + " ".join(txt.split()))
        except Exception:
            pass
    return extracted


def fetch_paper_multiroute(
    pmid: str,
    pmcid: str = "",
    doi: str = "",
    force: bool = False,
) -> dict[str, Any]:
    """Fetch full text, figures, and supplements for a PMID via cascading OA routes."""
    pmid = str(pmid).strip()
    pdir = FULLTEXT_DIR / pmid
    pdir.mkdir(parents=True, exist_ok=True)
    manifest_file = pdir / "fetch_manifest.json"

    if manifest_file.exists() and not force:
        try:
            cached = json.loads(manifest_file.read_text(encoding="utf-8"))
            if cached.get("has_fulltext"):
                return cached
        except Exception:
            pass

    pmcid, doi = enrich_ids(pmid, pmcid, doi)
    routes_tried: list[str] = []
    xml_path: Path | None = None
    pdf_path: Path | None = None
    figure_files: list[str] = []
    supp_dir = pdir / "supplements"

    # Check existing local XML caches in cache_h1 / cache_all first
    if pmcid:
        for legacy_dir in (BASE_DIR / "cache_h1", BASE_DIR / "cache_all"):
            cand = legacy_dir / f"{pmcid}.xml"
            if cand.exists() and cand.stat().st_size > 5000:
                target = pdir / f"{pmcid}.xml"
                if not target.exists():
                    target.write_bytes(cand.read_bytes())
                xml_path = target
                routes_tried.append("local_legacy_xml_cache:HIT")
                break

    # Route 1: Europe PMC REST fullTextXML
    if pmcid and not xml_path:
        r = _safe_get(f"https://www.ebi.ac.uk/europepmc/webservices/rest/{pmcid}/fullTextXML", timeout=20)
        if r is not None and b"<body" in r.content:
            xml_path = pdir / f"{pmcid}.xml"
            xml_path.write_bytes(r.content)
            routes_tried.append("europepmc_xml:HIT")
        else:
            routes_tried.append("europepmc_xml:MISS")

    # Route 2: NCBI PMC efetch XML (captures non-subset deposits like Cell, Cell Stem Cell)
    if pmcid and not xml_path:
        num = pmcid.replace("PMC", "")
        r = _safe_get(
            f"https://eutils.ncbi.nlm.nih.gov/entrez/eutils/efetch.fcgi?db=pmc&id={num}&retmode=xml&tool=FdNIA&email={USER_EMAIL}",
            timeout=25,
        )
        if r is not None and b"<body" in r.content:
            xml_path = pdir / f"{pmcid}.xml"
            xml_path.write_bytes(r.content)
            routes_tried.append("ncbi_pmc_efetch_xml:HIT")
        else:
            routes_tried.append("ncbi_pmc_efetch_xml:MISS")

    # Route 3: PMC AWS S3 Open Access Bucket (XML, PDF, high-res figures, supplements)
    if pmcid:
        s3_list = _safe_get(f"https://pmc-oa-opendata.s3.amazonaws.com/?prefix={pmcid}.", timeout=15)
        if s3_list is not None:
            try:
                s3_root = ET.fromstring(s3_list.content)
                ns = {"s3": "http://s3.amazonaws.com/doc/2006-03-01/"}
                keys = [k.text for k in s3_root.findall("s3:Contents/s3:Key", ns) if k.text]
                ver_re = re.compile(rf"^{re.escape(pmcid)}\.(\d+)/")
                vers = [int(m.group(1)) for k in keys if (m := ver_re.match(k))]
                if vers:
                    vprefix = f"{pmcid}.{max(vers)}/"
                    vkeys = [k for k in keys if k.startswith(vprefix)]
                    routes_tried.append(f"pmc_s3:HIT({len(vkeys)} files)")
                    for k in vkeys:
                        fname = k.split("/")[-1]
                        if k.endswith(".xml") and not xml_path:
                            rx = _safe_get(f"https://pmc-oa-opendata.s3.amazonaws.com/{k}", timeout=20)
                            if rx is not None and b"<body" in rx.content:
                                xml_path = pdir / f"{pmcid}.xml"
                                xml_path.write_bytes(rx.content)
                        elif k.endswith(".pdf") and (fname.startswith(pmcid) or fname == f"{max(vers)}.pdf") and not pdf_path:
                            rp = _safe_get(f"https://pmc-oa-opendata.s3.amazonaws.com/{k}", timeout=30)
                            if rp is not None and rp.content.startswith(b"%PDF"):
                                pdf_path = pdir / "main.pdf"
                                pdf_path.write_bytes(rp.content)
                        elif _MAIN_FIG_RE.search(fname):
                            fig_dir = pdir / "figures"
                            fig_dir.mkdir(exist_ok=True)
                            rf = _safe_get(f"https://pmc-oa-opendata.s3.amazonaws.com/{k}", timeout=20)
                            if rf is not None:
                                fp = fig_dir / fname
                                fp.write_bytes(rf.content)
                                figure_files.append(str(fp))
                        elif any(ext in fname.lower() for ext in (".xlsx", ".csv", ".tsv", ".pdf", ".docx", ".txt")) and not fname.startswith(pmcid) and not fname.endswith(".json"):
                            supp_dir.mkdir(exist_ok=True)
                            rs = _safe_get(f"https://pmc-oa-opendata.s3.amazonaws.com/{k}", timeout=25)
                            if rs is not None:
                                (supp_dir / fname).write_bytes(rs.content)
                else:
                    routes_tried.append("pmc_s3:EMPTY")
            except Exception as e:
                routes_tried.append(f"pmc_s3:ERR({e})")

    # Route 4: Europe PMC supplementaryFiles ZIP
    if pmcid:
        rsupp = _safe_get(f"https://www.ebi.ac.uk/europepmc/webservices/rest/{pmcid}/supplementaryFiles", timeout=25)
        if rsupp is not None and rsupp.content.startswith(b"PK\x03\x04"):
            supp_dir.mkdir(exist_ok=True)
            try:
                with zipfile.ZipFile(io.BytesIO(rsupp.content)) as zf:
                    zf.extractall(supp_dir)
                routes_tried.append(f"epmc_supp_zip:HIT({len(zf.namelist())})")
            except Exception as e:
                routes_tried.append(f"epmc_supp_zip:ERR({e})")
        else:
            routes_tried.append("epmc_supp_zip:MISS")

    # Route 5: Unpaywall & OpenAlex direct OA PDF
    candidate_pdf_urls: list[str] = []
    if doi and not pdf_path:
        ru = _safe_get(f"https://api.unpaywall.org/v2/{urllib.parse.quote(doi)}?email={USER_EMAIL}", timeout=15)
        if ru is not None:
            try:
                ujson = ru.json()
                for loc in ([ujson.get("best_oa_location")] + (ujson.get("oa_locations") or [])):
                    if loc and loc.get("url_for_pdf"):
                        candidate_pdf_urls.append(loc["url_for_pdf"])
            except Exception:
                pass

    oa_r = _safe_get(f"https://api.openalex.org/works/pmid:{pmid}", timeout=15)
    oa_info: dict[str, Any] = {}
    if oa_r is not None:
        try:
            oa_info = oa_r.json()
            for loc in ([oa_info.get("best_oa_location")] + (oa_info.get("locations") or [])):
                if loc and loc.get("pdf_url"):
                    candidate_pdf_urls.append(loc["pdf_url"])
        except Exception:
            pass

    for purl in dict.fromkeys(candidate_pdf_urls):
        if pdf_path:
            break
        rp = _safe_get(purl, timeout=25)
        if rp is not None and rp.content[:5] == b"%PDF-":
            pdf_path = pdir / "main.pdf"
            pdf_path.write_bytes(rp.content)
            routes_tried.append(f"oa_pdf:HIT({purl})")
        else:
            routes_tried.append(f"oa_pdf:MISS({purl})")

    # Parse extracted full texts
    xml_data = _extract_xml_text_and_sections(xml_path.read_bytes()) if xml_path and xml_path.exists() else {}
    pdf_data = _extract_pdf_text_and_tables(pdf_path) if pdf_path and pdf_path.exists() else {}
    supp_texts = _extract_supplement_text(supp_dir)

    combined_norm_parts = []
    if xml_data.get("full_norm"):
        combined_norm_parts.append(xml_data["full_norm"])
    if pdf_data.get("full_norm"):
        combined_norm_parts.append(pdf_data["full_norm"])
    if supp_texts:
        combined_norm_parts.extend(supp_texts)

    combined_norm = " ".join(combined_norm_parts)
    if combined_norm:
        (pdir / "fulltext_normalized.txt").write_text(combined_norm, encoding="utf-8")
    if xml_data.get("figure_legends"):
        (pdir / "figure_legends.txt").write_text("\n\n".join(xml_data["figure_legends"]), encoding="utf-8")
    if xml_data.get("tables") or pdf_data.get("tables"):
        all_tbls = (xml_data.get("tables") or []) + (pdf_data.get("tables") or [])
        (pdir / "tables_extracted.txt").write_text("\n\n".join(all_tbls), encoding="utf-8")
    if supp_texts:
        (pdir / "supplements_extracted.txt").write_text("\n\n".join(supp_texts), encoding="utf-8")

    manifest = {
        "pmid": pmid,
        "pmcid": pmcid,
        "doi": doi,
        "has_xml": bool(xml_path and xml_path.exists()),
        "has_pdf": bool(pdf_path and pdf_path.exists()),
        "has_fulltext": bool(combined_norm),
        "xml_path": str(xml_path) if xml_path else "",
        "pdf_path": str(pdf_path) if pdf_path else "",
        "figure_files": figure_files,
        "num_supplements_parsed": len(supp_texts),
        "fulltext_chars": len(combined_norm),
        "routes_tried": routes_tried,
        "openalex_cited_by_count": oa_info.get("cited_by_count"),
        "openalex_id": oa_info.get("id", ""),
    }
    manifest_file.write_text(json.dumps(manifest, indent=2, ensure_ascii=False), encoding="utf-8")
    return manifest


if __name__ == "__main__":
    test_targets = [
        ("29946028", "PMC6048470", "10.1073/pnas.1801612115"),
        ("42636814", "PMC13528747", "10.1016/j.stem.2026.08.001"),
        ("31641056", "PMC6880458", "10.1523/JNEUROSCI.1400-19.2019"),
        ("39419029", "", "10.1016/j.immuni.2024.09.014"),
        ("37777962", "", "10.1016/j.celrep.2023.113183"),
        ("39532095", "PMC11724755", "10.1016/j.cell.2024.10.027"),
        ("33930462", "PMC8164048", "10.1016/j.jbc.2021.100715"),
        ("29567836", "PMC5936830", "10.1074/jbc.RA118.002025"),
        ("31796678", "", "10.3233/JAD-190914"),
    ]
    for pmid, pmcid, doi in test_targets:
        res = fetch_paper_multiroute(pmid, pmcid, doi, force=True)
        print(
            f"PMID {pmid} | xml={res['has_xml']} pdf={res['has_pdf']} "
            f"chars={res['fulltext_chars']} figs={len(res['figure_files'])} "
            f"supps={res['num_supplements_parsed']} | routes={res['routes_tried']}"
        )
        time.sleep(0.4)
