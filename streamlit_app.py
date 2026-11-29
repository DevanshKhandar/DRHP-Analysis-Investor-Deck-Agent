"""
DRHP-to-Deck Agent — Automated IPO Prospectus Analyser
Streamlit Web App

Upload a DRHP PDF → AI extracts data → Download an Investor Deck.
"""

import streamlit as st
import asyncio
import tempfile
import shutil
import logging
import time
import os
import sys
from pathlib import Path

# Add backend to path
sys.path.insert(0, str(Path(__file__).parent / "backend"))

from app.ingest.pdf_mapper import map_drhp, detect_company_name as _detect_company_name
from app.extract.gemini_extractor import extract_full_drhp
from app.verify.checks import verify_extraction
from app.analyse.metrics import compute_metrics, generate_headlines
from app.render.deck_builder import build_deck
from app.render.excel_export import export_databook

import re

# --- Page config ---
st.set_page_config(
    page_title="DRHP-to-Deck Agent — IPO Prospectus Analyser",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# --- Custom CSS ---
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
    
    .stApp {
        font-family: 'Inter', sans-serif;
    }
    
    .main-header {
        background: linear-gradient(135deg, #009688 0%, #00796B 100%);
        padding: 2.5rem 2rem;
        border-radius: 16px;
        margin-bottom: 2rem;
        color: white;
    }
    
    .main-header h1 {
        font-size: 2.4rem;
        font-weight: 800;
        margin: 0;
        letter-spacing: -0.02em;
    }
    
    .main-header p {
        font-size: 1.1rem;
        opacity: 0.9;
        margin-top: 0.5rem;
    }
    
    .metric-card {
        background: white;
        border: 1px solid #E8ECF0;
        border-radius: 12px;
        padding: 1.2rem 1.5rem;
        text-align: center;
        box-shadow: 0 1px 3px rgba(0,0,0,0.06);
    }
    
    .metric-card h3 {
        font-size: 1.8rem;
        font-weight: 700;
        color: #009688;
        margin: 0;
    }
    
    .metric-card p {
        font-size: 0.85rem;
        color: #666;
        margin: 0.3rem 0 0 0;
    }
    
    .stage-box {
        background: #F8FAFB;
        border-left: 4px solid #009688;
        padding: 1rem 1.5rem;
        border-radius: 0 8px 8px 0;
        margin-bottom: 0.8rem;
    }
    
    .success-box {
        background: linear-gradient(135deg, #E8F5E9 0%, #C8E6C9 100%);
        border: 1px solid #66BB6A;
        border-radius: 12px;
        padding: 1.5rem;
        text-align: center;
    }
    
    div[data-testid="stFileUploader"] {
        border: 2px dashed #009688;
        border-radius: 12px;
        padding: 1rem;
    }
</style>
""", unsafe_allow_html=True)

# --- Header ---
st.markdown("""
<div class="main-header">
    <h1>📊 DRHP-to-Deck Agent</h1>
    <p>AI-powered DRHP Analysis → Investor Deck in under 2 minutes</p>
</div>
""", unsafe_allow_html=True)


def detect_company_name(mapper, drhp_map):
    """Auto-detect company name from PDF cover page."""
    return _detect_company_name(mapper, drhp_map)


def detect_drhp_date(mapper):
    """Auto-detect DRHP filing date."""
    for pi in range(min(3, mapper.doc.page_count)):
        pt = mapper.doc[pi].get_text()
        m = re.search(r'(?:Dated|dated)[:\s]*(\w+\s+\d{1,2},?\s+\d{4})', pt)
        if m:
            return m.group(1).strip()
    return "Date not detected"


async def run_pipeline(pdf_path: Path, progress_bar, status_text):
    """Run the full DRHP extraction pipeline with progress updates."""

    # Stage 1: Map
    status_text.text("📄 Stage 1/5 — Mapping PDF sections...")
    progress_bar.progress(10)
    mapper, drhp_map = map_drhp(pdf_path)

    try:
        # Gather section texts
        section_texts = {}
        for name in ["INDUSTRY OVERVIEW", "OUR BUSINESS", "RISK FACTORS", "BASIS FOR OFFER PRICE", "THE OFFER"]:
            text = mapper.get_section_text(name, drhp_map)
            if text:
                section_texts[name] = text

        # Common SEBI naming variants in Indian IPO DRHPs
        if "BASIS FOR OFFER PRICE" not in section_texts:
            text = mapper.get_section_text("BASIS FOR ISSUE PRICE", drhp_map)
            if text:
                section_texts["BASIS FOR OFFER PRICE"] = text
        if "THE OFFER" not in section_texts:
            text = mapper.get_section_text("THE ISSUE", drhp_map)
            if text:
                section_texts["THE OFFER"] = text

        # Financials — try DRHP naming variants in priority order
        section_keys = list(drhp_map.sections)
        fin_patterns = [
            lambda k: "RESTATED" in k and "SUMMARY" in k,
            lambda k: "RESTATED" in k,
            lambda k: "SUMMARY OF FINANCIAL" in k,
            lambda k: "FINANCIAL INFORMATION" in k or "FINANCIAL STATEMENTS" in k,
            lambda k: "FINANCIAL" in k and "INDEBTEDNESS" not in k,
        ]
        for pat in fin_patterns:
            key = next((k for k in section_keys if pat(k)), None)
            if key:
                text = mapper.get_section_text(key, drhp_map)
                if text:
                    section_texts["FINANCIALS_PRIMARY"] = text
                    break

        # MD&A — used to enrich financials, or as the sole source if nothing else found
        mda_key = next(
            (k for k in section_keys
             if "DISCUSSION AND ANALYSIS" in k or "MD&A" in k or "MANAGEMENT'S DISCUSSION" in k),
            None,
        )
        if mda_key:
            text = mapper.get_section_text(mda_key, drhp_map)
            if text:
                section_texts["FINANCIALS_MDA"] = text

        progress_bar.progress(20)
        status_text.text(f"📄 Found {len(section_texts)} sections across {drhp_map.total_pages} pages")

        # Stage 2: Extract
        status_text.text("🤖 Stage 2/5 — AI extraction with Gemini (this takes ~60s)...")
        progress_bar.progress(30)
        extraction = await extract_full_drhp(section_texts)

        # Set metadata
        cover_name = detect_company_name(mapper, drhp_map)
        biz_name = " ".join((extraction.business.company_name or "").split())
        if (
            biz_name
            and cover_name != "Company Name"
            and not re.search(r"\b(?:limited|ltd\.?)$", biz_name, re.I)
            and cover_name.lower().startswith(biz_name.split()[0].lower())
            and re.search(r"\b(?:limited|ltd\.?)$", cover_name, re.I)
        ):
            extraction.company_name = cover_name
        else:
            extraction.company_name = biz_name or cover_name
        extraction.drhp_date = detect_drhp_date(mapper) or "Date not detected"
        extraction.total_pages = drhp_map.total_pages
        extraction.page_offset = drhp_map.page_offset
        progress_bar.progress(60)

        # Stage 3: Verify
        status_text.text("✅ Stage 3/5 — Verifying extracted data against PDF...")
        progress_bar.progress(70)
        extraction = verify_extraction(extraction, mapper)

        # Stage 4: Analyse
        status_text.text("📈 Stage 4/5 — Computing metrics & generating headlines...")
        progress_bar.progress(80)
        metrics = compute_metrics(extraction)
        headlines = generate_headlines(extraction, metrics)

        # Stage 5: Render
        status_text.text("🎨 Stage 5/5 — Building investor deck...")
        progress_bar.progress(90)

        output_dir = Path(tempfile.mkdtemp())
        safe_name = re.sub(r"[^A-Za-z0-9]+", "_", extraction.company_name or "").strip("_") or "DRHP"
        pptx_path = output_dir / f"{safe_name}_deck.pptx"
        xlsx_path = output_dir / f"{safe_name}_databook.xlsx"

        build_deck(extraction, pptx_path)
        export_databook(extraction, xlsx_path)
    finally:
        mapper.close()

    progress_bar.progress(100)
    status_text.text("✨ Done!")

    return extraction, metrics, headlines, pptx_path, xlsx_path


# --- Main UI ---
col1, col2 = st.columns([2, 1])

with col1:
    st.subheader("📁 Upload DRHP PDF")
    uploaded_file = st.file_uploader(
        "Drop your DRHP PDF here (up to 200MB)",
        type=["pdf"],
        help="Upload the Draft Red Herring Prospectus filed with SEBI",
    )

with col2:
    st.subheader("⚙️ Settings")
    server_key = ""
    try:
        server_key = st.secrets.get("GEMINI_API_KEY", "")
    except Exception:
        pass
    server_key = server_key or os.environ.get("GEMINI_API_KEY", "")
    # Clean up common copy-paste mistakes (spaces, newlines, extra quotes)
    server_key = str(server_key or "").strip().strip('"').strip("'").strip()
    if server_key:
        # Never send the owner's key to the browser
        api_key = server_key
        st.success("🔑 Gemini API key configured on server")
    else:
        api_key = st.text_input(
            "Gemini API Key",
            type="password",
            help="Get yours at https://aistudio.google.com/apikey",
        )

def friendly_error(e: Exception) -> tuple[str, str]:
    """Map raw exceptions to (title, plain-English advice)."""
    msg = str(e)
    low = msg.lower()
    if ("api key not valid" in low or "api_key_invalid" in low or "permission_denied" in low
            or "unauthenticated" in low or "access_token_type_unsupported" in low
            or "401" in msg or "403" in msg):
        k = os.environ.get("GEMINI_API_KEY", "").strip()
        hint = f" (Key in use starts with `{k[:4]}` and is {len(k)} characters long.)" if k else ""
        return ("🔑 The Gemini API key was rejected",
                "Google says this key is not valid. In Streamlit → App settings → Secrets, make sure the line is exactly "
                "`GEMINI_API_KEY = \"<your key>\"` — the full key copied from aistudio.google.com/apikey, "
                "no extra spaces, nothing cut off. If it still fails, create a fresh key in AI Studio and paste that."
                + hint)
    if "gemini_api_key not set" in low:
        return ("🔑 No Gemini API key configured",
                "Add GEMINI_API_KEY in Streamlit → App settings → Secrets, or enter it in the Settings box.")
    if "429" in msg or "resource_exhausted" in low or "quota" in low:
        return ("⏳ Gemini rate limit reached",
                "Too many requests in a short time on the free tier. Wait 1–2 minutes and click Generate again. "
                "If this keeps happening, enable billing on the API key's Google Cloud project.")
    if "503" in msg or "unavailable" in low or "overloaded" in low or "all models failed" in low:
        return ("☁️ Gemini servers are busy right now",
                "Google's AI service is temporarily overloaded (not a problem with your file). "
                "Please try again in a few minutes.")
    if "timeout" in low or "timed out" in low or isinstance(e, TimeoutError):
        return ("⌛ The AI took too long to respond",
                "This usually clears up on retry. Click Generate again.")
    if "password" in low or "encrypted" in low:
        return ("🔒 This PDF is password-protected",
                "Please upload an unlocked copy of the DRHP.")
    if "cannot open" in low or "not a pdf" in low or "filedataerror" in low or "broken" in low:
        return ("📄 The PDF couldn't be read",
                "The file may be corrupted or incomplete. Re-download the DRHP from SEBI/BSE/NSE and try again.")
    return ("❌ Something went wrong while generating the deck",
            "Please try again. If it keeps failing, share the technical details below with Devansh.")


def validate_drhp(pdf_bytes: bytes) -> tuple[bool, str]:
    """Cheap sanity check before spending ~60s and API quota."""
    import fitz  # PyMuPDF
    try:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    except Exception:
        return False, "📄 This file couldn't be opened as a PDF. It may be corrupted."
    try:
        if doc.needs_pass:
            return False, "🔒 This PDF is password-protected. Please upload an unlocked copy."
        if doc.page_count < 50:
            return False, (f"📄 This PDF has only {doc.page_count} pages. A DRHP is usually 300–600 pages — "
                           "please check you uploaded the full Draft Red Herring Prospectus.")
        head = " ".join(doc[i].get_text() for i in range(min(8, doc.page_count))).lower()
        if len(head.strip()) < 200:
            return False, ("🖼️ This PDF looks scanned (no selectable text). "
                           "Please upload the original text-based DRHP from SEBI/BSE/NSE.")
        markers = ("draft red herring prospectus", "red herring prospectus", "prospectus",
                   "book running lead manager", "securities and exchange board of india", "sebi")
        if not any(m in head for m in markers):
            return False, ("🤔 This doesn't look like a DRHP — the cover pages don't mention a prospectus, SEBI, "
                           "or book running lead managers. Please check the file.")
        return True, ""
    finally:
        doc.close()


if uploaded_file and api_key:
    # Set the API key
    os.environ["GEMINI_API_KEY"] = api_key

    import hashlib
    pdf_bytes = uploaded_file.getvalue()
    file_hash = hashlib.sha256(pdf_bytes).hexdigest()
    cache = st.session_state.setdefault("results_cache", {})

    if st.button("🚀 Generate Investor Deck", type="primary", use_container_width=True):
        if file_hash in cache and not cache[file_hash].get("skipped"):
            st.session_state["current"] = file_hash
            st.info("⚡ This DRHP was already processed in this session — showing saved results.")
        else:
            ok, reason = validate_drhp(pdf_bytes)
            if not ok:
                st.error(reason)
                st.stop()

            with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
                tmp.write(pdf_bytes)
                pdf_path = Path(tmp.name)

            progress_bar = st.progress(0)
            status_text = st.empty()

            try:
                t0 = time.time()
                extraction, metrics, headlines, pptx_path, xlsx_path = asyncio.run(
                    run_pipeline(pdf_path, progress_bar, status_text)
                )
                elapsed = time.time() - t0
                try:
                    # Store bytes (not paths) so results survive reruns / download clicks
                    cache[file_hash] = {
                        "company": extraction.company_name,
                        "pages": extraction.total_pages,
                        "elapsed": elapsed,
                        "metrics": metrics,
                        "headlines": headlines,
                        "years": [
                            (fy.period,
                             fy.revenue.value if fy.revenue else None,
                             fy.pat.value if fy.pat else None)
                            for fy in extraction.financials.years
                        ],
                        "n_products": len(extraction.business.products),
                        "n_plants": len(extraction.business.plants),
                        "skipped": list(extraction.skipped_sections),
                        "pptx_name": pptx_path.name,
                        "pptx": pptx_path.read_bytes(),
                        "xlsx_name": xlsx_path.name,
                        "xlsx": xlsx_path.read_bytes(),
                    }
                finally:
                    shutil.rmtree(pptx_path.parent, ignore_errors=True)
                st.session_state["current"] = file_hash
                progress_bar.empty()
                status_text.empty()
            except Exception as e:
                progress_bar.empty()
                status_text.empty()
                title, advice = friendly_error(e)
                st.error(f"**{title}**\n\n{advice}")
                with st.expander("Technical details"):
                    st.exception(e)
            finally:
                try:
                    os.unlink(pdf_path)
                except Exception:
                    pass

    # --- Render results (persists across reruns, e.g. after clicking a download) ---
    res = cache.get(st.session_state.get("current")) if st.session_state.get("current") == file_hash else None
    if res:
        st.markdown(f"""
        <div class="success-box">
            <h2 style="color: #2E7D32; margin: 0;">✅ Deck Generated Successfully!</h2>
            <p style="color: #555; margin: 0.5rem 0 0 0;">
                <strong>{res['company']}</strong> — {res['pages']} pages analysed in {res['elapsed']:.0f}s
            </p>
        </div>
        """, unsafe_allow_html=True)

        if res.get("skipped"):
            st.warning(
                f"⚠️ Partial extraction: Gemini was temporarily unavailable for "
                f"**{', '.join(res['skipped'])}**. The rest of the deck was generated — "
                f"click **Generate Investor Deck** again in a minute to retry those sections."
            )

        st.divider()
        st.subheader("📊 Extraction Summary")
        c1, c2, c3, c4, c5 = st.columns(5)
        metrics = res["metrics"]
        years = sorted(res["years"], key=lambda y: str(y[0] or ""))
        latest = years[-1] if years else None
        with c1:
            cg = metrics.get("revenue_cagr")
            st.metric("Revenue CAGR", f"{cg:.1f}%" if cg is not None else "—")
        with c2:
            st.metric("Latest Revenue", f"₹{latest[1]:,.0f} Cr" if latest and latest[1] is not None else "—")
        with c3:
            st.metric("Latest PAT", f"₹{latest[2]:,.0f} Cr" if latest and latest[2] is not None else "—")
        with c4:
            st.metric("Products", res["n_products"])
        with c5:
            st.metric("Plants", res["n_plants"])

        st.subheader("📋 Key Headlines")
        for key, value in res["headlines"].items():
            if key not in ("cover",):
                st.markdown(f"- **{key.replace('_', ' ').title()}**: {value}")

        st.divider()
        st.subheader("📥 Download")
        dl1, dl2 = st.columns(2)
        with dl1:
            st.download_button(
                "⬇️ Download PowerPoint Deck (.pptx)",
                res["pptx"],
                file_name=res["pptx_name"],
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                type="primary",
                use_container_width=True,
                key="dl_pptx",
            )
        with dl2:
            st.download_button(
                "⬇️ Download Data Book (.xlsx)",
                res["xlsx"],
                file_name=res["xlsx_name"],
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="dl_xlsx",
            )

elif uploaded_file and not api_key:
    st.warning("⚠️ Please enter your Gemini API Key to proceed.")

else:
    # Landing state
    st.divider()
    st.subheader("🔄 How it works")
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.markdown("### 1️⃣ Upload")
        st.markdown("Drop your DRHP PDF (up to 500 pages)")
    with c2:
        st.markdown("### 2️⃣ Extract")
        st.markdown("AI reads all sections — industry, financials, risks")
    with c3:
        st.markdown("### 3️⃣ Verify")
        st.markdown("Cross-checks every number against the PDF source")
    with c4:
        st.markdown("### 4️⃣ Download")
        st.markdown("Get an Investor Deck (PPTX) + Excel databook")

    st.divider()
    st.caption("Built with Gemini AI • Not investment advice • Verify all data independently")
