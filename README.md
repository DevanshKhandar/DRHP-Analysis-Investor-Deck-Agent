# 📊 DRHP-to-Deck Agent — Automated IPO Prospectus Analyser

> **AI-powered SEBI DRHP Analysis → Institutional Investor Deck (.pptx) + Auditable Excel Databook (.xlsx) in under 60 seconds**

Upload any SEBI-filed Draft Red Herring Prospectus (DRHP) PDF and get a professional, data-rich PowerPoint investor deck — fully automated, fully sourced.

![Python](https://img.shields.io/badge/Python-3.11+-blue?logo=python)
![Gemini](https://img.shields.io/badge/Gemini_AI-Powered-green?logo=google)
[![Live Demo](https://img.shields.io/badge/Live_Demo-Streamlit_App-FF4B4B?logo=streamlit)](https://drhp-analysis-investor-deck-agent.streamlit.app/)
![License](https://img.shields.io/badge/License-MIT-yellow)

🔗 **Live Interactive Web App:** [https://drhp-analysis-investor-deck-agent.streamlit.app/](https://drhp-analysis-investor-deck-agent.streamlit.app/)

---

## ✨ What It Does

| Input | Output |
|-------|--------|
| 📄 DRHP PDF (200-600 pages) | 📊 14-slide PPTX investor deck |
| | 📋 Excel databook with all extracted metrics |
| | ✅ Verification report (every number cross-checked) |

### 14 Slides Generated

1. **Cover** — Company name, key metrics, offer details
2. **Company Snapshot** — KPIs, strengths, overview
3. **Financial Performance** — Revenue & PAT bar chart (3-year)
4. **Industry Overview** — Market size, CAGR, growth drivers
5. **Market Segments** — Doughnut chart + breakdown
6. **Competition** — Horizontal bar chart of market shares
7. **Product Portfolio** — Revenue mix by product category
8. **Manufacturing** — Plant locations, capacity, utilisation
9. **Geography** — Revenue by region and channel
10. **Peer Comparison** — Styled table with valuation metrics
11. **Risk Analysis** — Severity-coded risk cards
12. **Growth Strategy** — Numbered strategy cards
13. **Offer Structure** — IPO details, BRLMs, exchanges
14. **Disclaimer** — Legal notice

---

## 🚀 Quick Start

### 1. Clone the repo

```bash
git clone https://github.com/DevanshKhandar/DRHP-Analysis-Investor-Deck-Agent.git
cd DRHP-Analysis-Investor-Deck-Agent
```

### 2. Install dependencies

```bash
pip install -r requirements.txt
```

### 3. Set your Gemini API key

```bash
# Create a .env file
echo GEMINI_API_KEY=your_api_key_here > .env
```

> Get your free API key at [Google AI Studio](https://aistudio.google.com/apikey)

### 4. Run the web app

```bash
streamlit run streamlit_app.py
```

Open `http://localhost:8501` → Upload DRHP → Download deck! 🎉

---

## 🏗️ Architecture

```
DRHP PDF
   │
   ▼
┌──────────────────────────────────────────────────────┐
│  Stage 1: PDF Mapper                                 │
│  PyMuPDF → TOC parsing → Section boundaries          │
│  Auto-detect page offset (consensus voting)          │
└──────────────────────┬───────────────────────────────┘
                       ▼
┌──────────────────────────────────────────────────────┐
│  Stage 2: Gemini Extractor                           │
│  6 structured prompts → Industry, Business,          │
│  Financials, Peers, Risks, Offer Details             │
│  Smart truncation (40K head + 20K tail)              │
│  Auto-retry on 503/429, model fallback chain         │
└──────────────────────┬───────────────────────────────┘
                       ▼
┌──────────────────────────────────────────────────────┐
│  Stage 3: Verifier                                   │
│  Numeric value matching across PDF pages             │
│  Fuzzy quote matching (thefuzz)                      │
│  Accounting sanity checks (EBITDA/PAT margins)       │
└──────────────────────┬───────────────────────────────┘
                       ▼
┌──────────────────────────────────────────────────────┐
│  Stage 4: Analyst                                    │
│  Revenue CAGR, YoY growth, margin trends             │
│  Dynamic headline generation per slide               │
└──────────────────────┬───────────────────────────────┘
                       ▼
┌──────────────────────────────────────────────────────┐
│  Stage 5: Deck Builder                               │
│  python-pptx → 14 native PPTX slides                 │
│  Doughnut charts, bar charts, styled tables          │
│  Crash guards on every slide                         │
│  Excel databook export (openpyxl)                    │
└──────────────────────────────────────────────────────┘
```

---

## 📁 Project Structure

```
drhp-deck-agent/
├── streamlit_app.py          # Web UI (Streamlit)
├── requirements.txt          # Python dependencies
├── .env.example              # API key template
├── .gitignore
│
└── backend/
    ├── app/
    │   ├── config.py          # Settings & defaults
    │   ├── main.py            # FastAPI endpoints (optional)
    │   │
    │   ├── ingest/
    │   │   └── pdf_mapper.py  # PDF → section map
    │   │
    │   ├── extract/
    │   │   ├── schemas.py     # Pydantic data models
    │   │   └── gemini_extractor.py  # Gemini API calls
    │   │
    │   ├── verify/
    │   │   └── checks.py      # Quote & accounting verification
    │   │
    │   ├── analyse/
    │   │   └── metrics.py     # CAGR, margins, headlines
    │   │
    │   └── render/
    │       ├── deck_builder.py    # PPTX generation
    │       └── excel_export.py    # XLSX export
    │
    └── tests/
        └── test_real_pdf.py   # End-to-end test
```

---

## 🔑 Key Features

- **Works with any DRHP** — Not hardcoded to any company
- **Auto-detects company name** from PDF cover page
- **Smart text truncation** — Handles 500+ page PDFs within API limits
- **Multi-model fallback** — Retries on API errors, falls back to alternative Gemini models
- **Crash-guarded slides** — Every slide wrapped in try/except; missing data shows placeholder
- **Consensus page offset** — Votes across multiple pages for accurate page number mapping
- **Numeric verification** — Cross-checks every extracted number against the original PDF
- **Indian number format** — Handles ₹ Cr, ₹ Lakh, comma-separated Indian numbers

---

## 🌐 Deploy on Streamlit Cloud (Free)

1. Push this repo to GitHub
2. Go to [share.streamlit.io](https://share.streamlit.io)
3. Click **"New app"**
4. Select this repo → `streamlit_app.py`
5. Add secret: `GEMINI_API_KEY = your_key_here` in **Advanced settings → Secrets**
6. Deploy → Get a shareable link! 🔗

---

## ⚠️ Disclaimer

This tool is for **educational and analytical purposes only**. It is **not investment advice**. All extracted data should be independently verified against the original DRHP filed with SEBI. The developers are not responsible for any investment decisions made based on the output of this tool.

---

## 📄 License

MIT License — see [LICENSE](LICENSE) for details.

---

Built with ❤️ using [Gemini AI](https://ai.google.dev/) • [python-pptx](https://python-pptx.readthedocs.io/) • [Streamlit](https://streamlit.io)
