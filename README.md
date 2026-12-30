# Method

MecCog Step 1 submission (v2 — Multi-Route Full-Text, Citation-Chaining Recall Expansion, and Panel-by-Panel Quantitative Curation).

- **Team:** FdNIA-CoResearcher (ManMenGon / Dr. Manuel Menéndez-González)
- **Hypothesis:** H1, H2, H3, H4, H5 (Mechanistic APOE4 endo-lysosomal & recycling cascade)
- **Submission date:** 2026-12-30

---

## 1. Who did the work

Hybrid human-directed multi-agent workflow (`both`):

- **Team leader (Dr. Manuel Menéndez-González, Fundación de Neurociencias / FINBA-HUCA / University of Oviedo):** Defined clinical/mechanistic boundaries, reviewed submission feedback from the Dec 2026 MecCog evaluation, approved the v2 upgrade strategy, and reviewed the final submission summary.
- **Orchestrator & Curation Agent (Antigravity / CoResearcher pipeline):** Designed and ran the multi-route OA retrieval cascade (`multi_route_fetcher.py`), citation-chaining recall expansion (`expand_recall_h1_h5.py`), multimodal inspection of figure panels and supplementary Excel source-data tables, panel-by-panel quantitative structuring (`curated_v2_data.py`), deterministic verbatim quote verification (`generate_v2_submissions.py`), and adversarial blind error-injection auditing (`blind_pruning_benchmark.py`).

## 2. Model and version

- **Orchestration & multimodal figure/text curation:** Antigravity IDE agent (`gemini-2.5-pro` / `gemini-2.5-flash` browser subagent, running on Windows local workstation + built-in webview browser).
- **Deterministic bibliographic & statistical verification:** Local Python 3.13 pipeline (`multi_route_fetcher.py`, `expand_recall_h1_h5.py`, `generate_v2_submissions.py`, `blind_pruning_benchmark.py`, and official `validate_submission.py --strict`).

## 3. How papers were found

Two-stage systematic discovery across PubMed, Europe PMC, and OpenAlex (`expand_recall_h1_h5.py`):

1. **Citation chaining from validated seeds:** Retrieved backward references and forward citations (`referencedBy` / `cites`) from the 11 committee-validated high-relevance v1 papers plus landmark mechanistic studies.
2. **Hypothesis-specific PubMed & Europe PMC Boolean queries:** Expanded queries covering endosomal/lysosomal pH and proton transporters (`NHE6`/`SLC9A6`, `V-ATPase`, `TRPML1`, `ApHID`, `LysoTracker`), `ARF6`/`Rab11`/`ABCA1`/`Caveolin-1`/`SNX17` receptor recycling (`ApoER2`, `LRP1`, `LDLR`, `IR`, `VEGFR`), `APOE4` endo-lysosomal aggregation (`MX04+`, `GnHCl`, `HaloTag`, `lipofuscin`, `pH 4.5`), SPR receptor binding affinities (`KD`), and lipid/cholesterol dysregulation (`cholesteryl esters`, `BODIPY`, `filipin`, `MβCD`/`2HβCD`, `LXR`) — screening 1,892 unique candidate PMIDs down to the highest-relevance primary experimental and computational studies. Generic amyloid/tau reviews without mechanistic endosomal/lysosomal measurements were excluded.

## 4. How full text was obtained

Cascading multi-route open-access retriever (`multi_route_fetcher.py`) with strict anti-hallucination and anti-CAPTCHA compliance (no shadow libraries, no bot-check bypassing):

1. Europe PMC REST `fullTextXML`
2. NCBI PMC `efetch` XML (`db=pmc`, capturing full-body deposits outside the Europe PMC OA XML subset such as *Cell* and *Cell Stem Cell*)
3. PMC AWS S3 Open Access Bucket (`pmc-oa-opendata`) for full-text XML/PDF, high-resolution figure images, and supplementary data files
4. Europe PMC `supplementaryFiles` ZIP archive
5. Unpaywall & OpenAlex direct OA PDF links (`pypdf` / `pdfplumber` extraction) and manual browser inspection of Europe PMC / publisher HTML pages for open-access articles not exposed via REST XML (e.g., *J Neurosci* `PMC6880458`, *Cell Reports* `37777962`)

Across 49 paper-hypothesis entries (30+ unique primary papers), 46 entries (>93%) resolved full text; only closed/publisher-gated papers (`20547867`, `31796678`, `15485881`) remain abstract-only and are explicitly flagged `full_text_unavailable` in quantitative fields rather than guessed or fabricated.

## 5. What a human checked

All quantitative entries, quotes, DOIs, and retraction flags were programmatically verified against cached PubMed XML abstracts, normalized full-text extractions, supplementary `.xlsx` sheets (`eLife` source data), and high-resolution figure panels before export, followed by `resources/validate_submission.py --strict` (0 errors, 0 suggestions) and adversarial `blind_pruning_benchmark.py`. The team leader reviewed the architecture, inclusion criteria (both supporting and contradicting primary studies in human non-aged/non-AD iPSC glia/neurons), and final metrics.

## 6. Anything else

- **Both supporting and contradicting evidence included:** Notably for H1, mouse astrocyte NHE6/endosomal hyperacidification (`29946028`) and NHE6-depletion rescue (`30375977`, `34617884`) are presented alongside direct contradicting/null measurements in non-aged human iPSC microglia (`42182449`, ApHID ratiometric pH) and human iPSC cortical neurons (`36825945`, FITC-dextran pH), plus aging-dependent deficits (`40675218`, 18 vs 25 DIV).
- **Provenance hygiene:** Every `Finding quote` is an exact verbatim substring of the cached paper text. Values read from figure axes or supplementary spreadsheets are explicitly marked `estimated_from_figure` (with `~`), `visual_only`, or `supplement_only`.

---

## Code and prompts

- `multi_route_fetcher.py` — 5-route OA XML/PDF/figure/supplement resolver and normalizer
- `expand_recall_h1_h5.py` — OpenAlex/Europe PMC/PubMed citation-chaining & Boolean candidate ranker
- `curated_v2_data.py` — Verified panel-by-panel evidence catalog for H1–H5
- `generate_v2_submissions.py` — Strict Excel generator, verbatim substring verifier, and validator runner
- `blind_pruning_benchmark.py` — Adversarial error-injection and pruning audit benchmark
