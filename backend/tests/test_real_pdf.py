"""
End-to-end pipeline test on any SEBI DRHP PDF.
Run:   python backend/tests/test_real_pdf.py path/to/drhp.pdf
"""
import sys, os, json, asyncio, logging, time
sys.path.insert(0, os.path.dirname(os.path.dirname(__file__)))  # add backend/ to path

logging.basicConfig(level=logging.INFO, format="%(asctime)s  %(levelname)s  %(message)s")
log = logging.getLogger("test")

from pathlib import Path
from app.ingest.pdf_mapper import map_drhp
from app.extract.gemini_extractor import extract_full_drhp
from app.verify.checks import verify_extraction
from app.analyse.metrics import compute_metrics, generate_headlines
from app.render.deck_builder import build_deck
from app.render.excel_export import export_databook
from app.config import EXPORT_DIR

PDF_PATH = Path(sys.argv[1] if len(sys.argv) > 1 else os.environ.get("DRHP_PDF_PATH", "sample_drhp.pdf"))

async def main():
    t0 = time.time()

    # ── Stage 1: Map ──
    log.info("Stage 1 — Mapping PDF ...")
    mapper, drhp_map = map_drhp(PDF_PATH)
    log.info("  %d pages, offset=%d, %d sections", drhp_map.total_pages, drhp_map.page_offset, len(drhp_map.sections))

    # ── Gather section texts ──
    section_texts = {}
    for name in ["INDUSTRY OVERVIEW", "OUR BUSINESS", "RISK FACTORS", "BASIS FOR OFFER PRICE", "THE OFFER"]:
        text = mapper.get_section_text(name, drhp_map)
        if text:
            section_texts[name] = text
            log.info("  %-30s %6d chars", name, len(text))

    # Financials — pick the SUMMARY OF RESTATED CONSOLIDATED FINANCIAL STATEMENTS
    for key in drhp_map.sections:
        if "RESTATED" in key and "SUMMARY" in key:
            text = mapper.get_section_text(key, drhp_map)
            if text:
                section_texts[key] = text
                log.info("  %-30s %6d chars (financials)", key, len(text))
            break
    # Also try the MD&A section which has better ratio data
    for key in drhp_map.sections:
        if "DISCUSSION AND ANALYSIS" in key:
            text = mapper.get_section_text(key, drhp_map)
            if text:
                section_texts["FINANCIALS_MDA"] = text
                log.info("  %-30s %6d chars (MDA)", key, len(text))
            break

    # ── Stage 2: Extract with Gemini ──
    log.info("Stage 2 — Extracting with Gemini (this takes ~2 min) ...")
    extraction = await extract_full_drhp(section_texts)

    # Set metadata from the PDF rather than hardcoding
    import re
    company_name = extraction.business.company_name
    if not company_name:
        for pi in range(min(3, drhp_map.total_pages)):
            pt = mapper.doc[pi].get_text()
            m = re.search(r'([A-Z][A-Za-z\s&]+(?:Limited|Ltd))', pt)
            if m and 5 < len(m.group(1).strip()) < 100:
                company_name = m.group(1).strip()
                break
    extraction.company_name = company_name or "Company Name"

    drhp_date = ""
    for pi in range(min(3, mapper.doc.page_count)):
        pt = mapper.doc[pi].get_text()
        m = re.search(r'(?:Dated|dated)[:\s]*(\w+\s+\d{1,2},?\s+\d{4})', pt)
        if m:
            drhp_date = m.group(1).strip()
            break
    extraction.drhp_date = drhp_date or "Date not detected"
    extraction.total_pages = drhp_map.total_pages
    extraction.page_offset = drhp_map.page_offset
    extraction.is_demo = False

    log.info("  Industry segments: %d", len(extraction.industry.segments))
    log.info("  Competitors: %d", len(extraction.industry.competitive_landscape))
    log.info("  Products: %d", len(extraction.business.products))
    log.info("  Plants: %d", len(extraction.business.plants))
    log.info("  Financial years: %d", len(extraction.financials.years))
    for fy in extraction.financials.years:
        rev = f"₹{fy.revenue.value:,.0f} Cr" if fy.revenue else "—"
        pat = f"₹{fy.pat.value:,.0f} Cr" if fy.pat else "—"
        log.info("    %s  Revenue=%s  PAT=%s", fy.period, rev, pat)
    log.info("  Peers: %d", len(extraction.peers.peers))
    log.info("  Risks: %d", len(extraction.risks.items))

    # ── Stage 3: Verify ──
    log.info("Stage 3 — Verifying quotes against PDF ...")
    extraction = verify_extraction(extraction, mapper)
    vs = extraction.verification_summary
    log.info("  Total values: %d, Passed: %d, Failed: %d, Flagged: %d",
             vs.get("total_values",0), vs.get("verified_pass",0),
             vs.get("verified_fail",0), vs.get("flagged",0))
    for af in vs.get("accounting_flags", []):
        log.warning("  Accounting: %s", af)

    # ── Stage 4: Analyse ──
    log.info("Stage 4 — Computing metrics ...")
    metrics = compute_metrics(extraction)
    headlines = generate_headlines(extraction, metrics)
    log.info("  Revenue CAGR: %.1f%%", metrics.get("revenue_cagr", 0))
    for k, v in headlines.items():
        log.info("  Headline %-15s: %s", k, v[:80])

    # ── Stage 5: Render ──
    log.info("Stage 5 — Building deck ...")
    pptx_path = EXPORT_DIR / "generated_investor_deck.pptx"
    build_deck(extraction, pptx_path)
    log.info("  PPTX saved: %s (%d KB)", pptx_path, pptx_path.stat().st_size // 1024)

    xlsx_path = EXPORT_DIR / "generated_databook.xlsx"
    export_databook(extraction, xlsx_path)
    log.info("  XLSX saved: %s (%d KB)", xlsx_path, xlsx_path.stat().st_size // 1024)

    # Save raw extraction JSON for debugging
    json_path = EXPORT_DIR / "generated_extraction.json"
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(extraction.model_dump(), f, indent=2, ensure_ascii=False, default=str)
    log.info("  JSON saved: %s", json_path)

    mapper.close()
    elapsed = time.time() - t0
    log.info("Done in %.1f seconds.", elapsed)


if __name__ == "__main__":
    asyncio.run(main())
