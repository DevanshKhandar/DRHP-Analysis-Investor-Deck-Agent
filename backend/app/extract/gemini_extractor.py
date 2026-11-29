"""
Gemini Extractor — Stage 2 of the pipeline.

Sends section text to Gemini with a structured-output schema
and receives back populated data models.
"""

from __future__ import annotations
import json
import logging
from pathlib import Path

from google import genai

from app.config import GEMINI_API_KEY, DEFAULT_MODEL, DATA_DIR
from app.extract.schemas import (
    DRHPExtraction, IndustryData, BusinessData, Financials,
    PeerTable, RiskFlags, OfferDetails, MarketSegment,
)

logger = logging.getLogger(__name__)


def _get_client() -> genai.Client:
    """Create a Gemini API client."""
    # Read at call time so keys set at runtime (e.g. Streamlit UI / secrets) are honoured
    import os
    api_key = os.environ.get("GEMINI_API_KEY", "") or GEMINI_API_KEY
    # Strip whitespace/newlines and accidental wrapping quotes from pasted secrets
    api_key = (api_key or "").strip().strip('"').strip("'").strip()
    if not api_key:
        raise ValueError("GEMINI_API_KEY not set. Add it to your .env file or Streamlit secrets.")
    return genai.Client(api_key=api_key)


def load_demo_data() -> DRHPExtraction:
    """Load the illustrative Anmol Industries demo dataset."""
    demo_path = DATA_DIR / "anmol_demo.json"
    with open(demo_path, "r", encoding="utf-8") as f:
        data = json.load(f)
    return DRHPExtraction(**data)


INDUSTRY_PROMPT = """Extract market data from this INDUSTRY OVERVIEW section of a DRHP.
{company_context}
Return a JSON object with these fields:
{{
  "market_name": "Name of the overall market",
  "market_size": {{"value": 42000, "unit": "₹ Cr", "period": "FY2026", "source_page": 125}},
  "market_cagr": {{"value": 12.5, "unit": "%", "period": "FY2026-30", "source_page": 125}},
  "forecast_size": {{"value": 65000, "unit": "₹ Cr", "period": "FY2030", "source_page": 126}},
  "segments": [
    {{"name": "Biscuits", "size": {{"value": 18000, "unit": "₹ Cr"}}, "cagr": {{"value": 14.2, "unit": "%"}}, "share_pct": {{"value": 43, "unit": "%"}}}}
  ],
  "competitive_landscape": [
    {{"name": "Britannia", "market_share_pct": {{"value": 33, "unit": "%"}}, "revenue": {{"value": 15000, "unit": "₹ Cr"}}, "description": "Market leader in biscuits"}}
  ],
  "growth_drivers": [
    {{"value": "Rising per-capita consumption", "source_page": 130}}
  ],
  "source_report": "F&S Report"
}}

IMPORTANT:
- Focus on the company's CORE market / category (not unrelated sub-sectors)
- Extract only the TOP 8 market segments by size in that core market
- ONLY include segments that have actual numeric size and/or share_pct in the text (if segment sizes are given for each segment, also include or compute share_pct)
- Extract all named competitors in the company's core market with market share data
- Look for [PAGE xxx] markers to get source_page numbers
- All monetary values should use the unit from the DRHP (₹ Cr, ₹ Lakh, ₹ Million)

SECTION TEXT:
{section_text}"""


BUSINESS_PROMPT = """Extract company data from this OUR BUSINESS section of a DRHP.

Return a JSON object with these fields:
{{
  "company_name": "Company Name Limited",
  "incorporation_year": 1994,
  "headquarters": "City, State",
  "products": [
    {{"name": "Biscuits", "revenue_share_pct": {{"value": 45, "unit": "%"}}, "description": "Premium cream biscuits"}}
  ],
  "brands": [
    {{"name": "BrandName", "category": "Biscuits", "description": "Leading brand"}}
  ],
  "revenue_mix": [
    {{
      "dimension": "geography",
      "items": [
        {{"name": "East India", "revenue_share_pct": {{"value": 67.0, "unit": "%", "source_page": 170}}}},
        {{"name": "North India", "revenue_share_pct": {{"value": 25.0, "unit": "%", "source_page": 170}}}}
      ]
    }},
    {{
      "dimension": "channel",
      "items": [
        {{"name": "General Trade", "revenue_share_pct": {{"value": 85.0, "unit": "%", "source_page": 172}}}},
        {{"name": "Modern Trade & E-commerce", "revenue_share_pct": {{"value": 15.0, "unit": "%", "source_page": 172}}}}
      ]
    }}
  ],
  "plants": [
    {{"location": "Greater Noida, UP", "state": "Uttar Pradesh", "capacity": {{"value": 50000, "unit": "MT/year", "source_page": 175}}, "utilisation_pct": {{"value": 85, "unit": "%"}}}}
  ],
  "capacity_by_category": [
    {{"category": "Biscuits and Cookies", "capacity": {{"value": 360965, "unit": "MTPA", "source_page": 211}}, "utilisation_pct": {{"value": 57.63, "unit": "%", "source_page": 211}}}}
  ],
  "total_capacity": {{"value": 150000, "unit": "MT/year", "source_page": 175}},
  "strengths": [
    {{"value": "Strong distribution network across 25 states", "source_page": 180}}
  ],
  "strategies": [
    {{"value": "Expand into premium snack segment", "source_page": 185}}
  ],
  "distribution_reach": {{"value": "Pan-India network covering 5 lakh+ retail outlets", "source_page": 182}}
}}

IMPORTANT:
- Extract the company name, all products with revenue share, key brands, strengths, and growth strategies
- Extract revenue breakdown by geography (region/state/domestic vs export) AND by sales channel if present in the section
- Extract installed capacity and capacity utilisation (%) for each manufacturing plant if disclosed plant-by-plant (use null instead of 0 if not disclosed). If the DRHP instead discloses installed capacity and utilisation by product category (e.g. Biscuits & Cookies, Cakes, Rusk), put those entries in "capacity_by_category" for the latest fiscal year.
- Look for [PAGE xxx] markers to populate source_page

SECTION TEXT:
{section_text}"""


FINANCIALS_PROMPT = """Extract financial data from this section of a DRHP.

Return a JSON object with this EXACT structure:
{{
  "years": [
    {{
      "period": "FY2024",
      "revenue": {{"value": 14228.95, "unit": "₹ Lakh"}},
      "cogs": {{"value": 8700, "unit": "₹ Lakh"}},
      "gross_profit": {{"value": 5500, "unit": "₹ Lakh"}},
      "ebitda": {{"value": 1500, "unit": "₹ Lakh"}},
      "ebitda_margin_pct": {{"value": 10.5, "unit": "%"}},
      "pat": {{"value": 800, "unit": "₹ Lakh"}},
      "pat_margin_pct": {{"value": 5.6, "unit": "%"}},
      "total_assets": {{"value": 9439, "unit": "₹ Lakh"}},
      "net_worth": {{"value": 2225, "unit": "₹ Lakh"}},
      "roe_pct": {{"value": 25.3, "unit": "%"}},
      "roce_pct": {{"value": 20.1, "unit": "%"}},
      "eps": {{"value": 12.5, "unit": "₹"}}
    }}
  ]
}}

IMPORTANT:
- Each number must be a dict with "value" (number) and "unit" (string)
- Use the exact unit from the DRHP (₹ Lakh or ₹ Cr)
- Extract ALL available fiscal years
- "pat" = Profit After Tax / Net Profit / Restated Profit
- Look for the Statement of Profit and Loss and Balance Sheet tables

SECTION TEXT:
{section_text}"""


PEERS_PROMPT = """Extract the peer comparison table from this Basis for Offer Price section.

Return a JSON object with this EXACT structure:
{{
  "peers": [
    {{
      "name": "Britannia Industries Limited",
      "revenue": {{"value": 15000, "unit": "₹ Cr"}},
      "pat": {{"value": 2000, "unit": "₹ Cr"}},
      "roe_pct": {{"value": 25.3, "unit": "%"}},
      "roce_pct": {{"value": 30.1, "unit": "%"}},
      "pe_ratio": {{"value": 55.2, "unit": "x"}},
      "eps": {{"value": 85.5, "unit": "₹"}}
    }}
  ],
  "source_page": 112
}}

IMPORTANT: Each number must be a dict with "value" (number) and "unit" (string). Convert string numbers like "1,91,515.90" to plain numbers like 191515.90.

SECTION TEXT:
{section_text}"""


RISKS_PROMPT = """Extract the top 10 material risks from this Risk Factors section of a DRHP.

Return a JSON object with this EXACT structure:
{{
  "items": [
    {{
      "category": "Customer Concentration",
      "description": "Top 10 customers account for 65% of revenue, creating dependency risk",
      "severity": "high",
      "source_page": 20
    }}
  ]
}}

IMPORTANT:
- "description" field is REQUIRED (not "risk")
- Assign severity: "low", "medium", or "high"
- Focus on the most material risks (financial impact, likelihood)

SECTION TEXT:
{section_text}"""


OFFER_PROMPT = """Extract IPO offer details from this DRHP section.

Return a JSON object with this EXACT structure:
{{
  "issue_size": {{"value": 500, "unit": "₹ Cr"}},
  "offer_type": "Fresh Issue + OFS",
  "face_value": {{"value": 10, "unit": "₹"}},
  "price_band": "₹100 - ₹110",
  "listing_exchanges": ["BSE", "NSE"],
  "brlms": ["ICICI Securities", "Axis Capital"],
  "registrar": "Link Intime India Private Limited",
  "selling_shareholders": ["Promoter Name"]
}}

SECTION TEXT:
{section_text}"""


FALLBACK_MODELS = ["gemini-3.7-flash", "gemini-3.5-flash", "gemini-3.1-flash-lite"]

async def extract_section(
    section_name: str,
    section_text: str,
    model: str = DEFAULT_MODEL,
    company_context: str = "",
) -> dict:
    """
    Send a section to Gemini and get structured extraction.
    Returns the raw JSON dict from Gemini.
    Retries up to 3 times on 503/429 errors with exponential backoff,
    then falls back to alternative models.
    """
    import time as _time

    prompts = {
        "INDUSTRY OVERVIEW": INDUSTRY_PROMPT,
        "OUR BUSINESS": BUSINESS_PROMPT,
        "FINANCIALS": FINANCIALS_PROMPT,
        "PEERS": PEERS_PROMPT,
        "RISKS": RISKS_PROMPT,
        "OFFER": OFFER_PROMPT,
    }

    prompt_template = prompts.get(section_name)
    if not prompt_template:
        raise ValueError(f"Unknown section: {section_name}")

    # Smart truncation for large sections (180K covers full Industry/Business sections; cap Risks at 100K)
    MAX_CHARS = 100000 if section_name == "RISKS" else 180000
    if len(section_text) > MAX_CHARS:
        logger.warning("  ⚠ %s text is %d chars, truncating to %d", section_name, len(section_text), MAX_CHARS)
        head = int(MAX_CHARS * 0.6)
        tail = MAX_CHARS - head
        section_text = section_text[:head] + "\n\n[... middle portion omitted for length ...]\n\n" + section_text[-tail:]

    if section_name == "INDUSTRY OVERVIEW":
        prompt = prompt_template.format(section_text=section_text, company_context=company_context)
    else:
        prompt = prompt_template.format(section_text=section_text)

    models_to_try = [model] + [m for m in FALLBACK_MODELS if m != model]
    client = _get_client()

    for current_model in models_to_try:
        for attempt in range(3):
            try:
                logger.info("  → %s attempt %d/%d (model=%s)", section_name, attempt + 1, 3, current_model)
                import concurrent.futures
                executor = concurrent.futures.ThreadPoolExecutor(max_workers=1)
                try:
                    future = executor.submit(
                        client.models.generate_content,
                        model=current_model,
                        contents=prompt,
                        config={
                            "response_mime_type": "application/json",
                            "temperature": 0.1,
                        },
                    )
                    response = future.result(timeout=90)  # 90s timeout
                finally:
                    executor.shutdown(wait=False, cancel_futures=True)
                try:
                    result = json.loads(response.text)
                except (json.JSONDecodeError, TypeError):
                    logger.error("Gemini returned invalid/empty JSON for %s", section_name)
                    result = {"error": "Invalid JSON from Gemini", "raw": (response.text or "")[:500]}
                return result

            except (concurrent.futures.TimeoutError, TimeoutError) as e:
                logger.warning("  ⏳ %s: API call timed out after 90s — retrying ...", section_name)
                _time.sleep(5)
            except Exception as e:
                err_str = str(e)
                if "404" in err_str or "NOT_FOUND" in err_str:
                    logger.warning("  ⚠ Model %s not available, skipping to next ...", current_model)
                    break  # skip remaining attempts for this model
                elif "503" in err_str or "429" in err_str or "UNAVAILABLE" in err_str or "overloaded" in err_str.lower():
                    wait = 10 * (2 ** attempt)  # 10s, 20s, 40s
                    logger.warning("  ⏳ %s: %s — retrying in %ds ...", section_name, err_str[:120], wait)
                    _time.sleep(wait)
                else:
                    raise  # non-retryable error

        logger.warning("  ⚠ All retries failed for model %s on %s, trying next model ...", current_model, section_name)

    raise RuntimeError(f"All models failed for {section_name} after retries")


# ---------------------------------------------------------------------------
# Data normalisers — adapt Gemini's raw JSON to our Pydantic schemas
# ---------------------------------------------------------------------------

def _to_cited_value(val, unit="₹ Cr", period="", source_page=0) -> dict | None:
    """Convert a raw value to CitedValue dict format."""
    if val is None:
        return None
    if isinstance(val, dict):
        raw_v = val.get("value")
        if raw_v is None:
            return None
        try:
            if isinstance(raw_v, str):
                cleaned = raw_v.replace(",", "").replace("₹", "").replace("%", "").strip()
                if not cleaned:
                    return None
                num = float(cleaned)
            else:
                num = float(raw_v)
            try:
                sp = int(val.get("source_page") or source_page)
            except (ValueError, TypeError):
                sp = 0
            return {
                **val,
                "value": num,
                "unit": str(val.get("unit") or unit),
                "period": str(val.get("period") or period),
                "source_page": sp,
            }
        except (ValueError, TypeError):
            return None
    # Plain number or string number
    try:
        if isinstance(val, str):
            cleaned = val.replace(",", "").replace("₹", "").replace("%", "").strip()
            if not cleaned:
                return None
            val = float(cleaned)
        return {"value": float(val), "unit": unit, "period": period, "source_page": source_page}
    except (ValueError, TypeError):
        return None


def _normalise_industry(raw) -> dict:
    """Normalise industry data from Gemini's format."""
    if isinstance(raw, list):
        # List of segments or competitors
        segments = []
        for item in raw:
            if isinstance(item, dict):
                seg = {"name": item.get("name", item.get("segment", item.get("category", "Unknown")))}
                for size_key in ["size", "market_size", "value"]:
                    if size_key in item:
                        cv = _to_cited_value(item[size_key])
                        if cv:
                            seg["size"] = cv
                        break
                for cagr_key in ["cagr", "growth_rate", "market_cagr"]:
                    if cagr_key in item:
                        cv = _to_cited_value(item[cagr_key], unit="%")
                        if cv:
                            seg["cagr"] = cv
                        break
                for share_key in ["share_pct", "market_share", "share"]:
                    if share_key in item:
                        cv = _to_cited_value(item[share_key], unit="%")
                        if cv:
                            seg["share_pct"] = cv
                        break
                segments.append(seg)
        return {"segments": segments}
    if isinstance(raw, dict):
        # Normalise nested fields
        d = dict(raw)
        default_units = {"market_size": "₹ Cr", "market_cagr": "%", "forecast_size": "₹ Cr"}
        for key, def_unit in default_units.items():
            if key in d:
                cv = _to_cited_value(d[key], unit=def_unit)
                if cv:
                    d[key] = cv
                else:
                    del d[key]
        if "segments" in d and isinstance(d["segments"], list):
            d["segments"] = [
                _normalise_segment(s) if isinstance(s, dict) else {"name": str(s)}
                for s in d["segments"][:10]  # Cap at top 10
            ]
        if "competitive_landscape" in d and isinstance(d["competitive_landscape"], list):
            d["competitive_landscape"] = [
                _normalise_competitor(c) if isinstance(c, dict) else {"name": str(c)}
                for c in d["competitive_landscape"]
            ]
        # Handle growth_drivers that may be plain strings
        if "growth_drivers" in d and isinstance(d["growth_drivers"], list):
            normalised_drivers = []
            for gd in d["growth_drivers"]:
                if isinstance(gd, str):
                    normalised_drivers.append({"value": gd, "source_page": 0})
                elif isinstance(gd, dict):
                    normalised_drivers.append(gd)
            d["growth_drivers"] = normalised_drivers
        return d
    return {}


def _normalise_segment(s: dict) -> dict:
    """Normalise a market segment dict."""
    result = {"name": s.get("name", s.get("segment", s.get("category", "Unknown")))}
    for key in ["size", "market_size"]:
        if key in s and s[key] is not None:
            cv = _to_cited_value(s[key])
            if cv:
                result["size"] = cv
            break
    for key in ["cagr", "growth_rate"]:
        if key in s and s[key] is not None:
            cv = _to_cited_value(s[key], unit="%")
            if cv:
                result["cagr"] = cv
            break
    for key in ["share_pct", "market_share", "share"]:
        if key in s and s[key] is not None:
            cv = _to_cited_value(s[key], unit="%")
            if cv:
                result["share_pct"] = cv
            break
    return result


def _normalise_competitor(c: dict) -> dict:
    """Normalise a competitor dict."""
    result = {"name": c.get("name", c.get("company", "Unknown"))}
    if "description" in c:
        result["description"] = c["description"]
    for key in ["market_share_pct", "market_share", "share"]:
        if key in c and c[key] is not None:
            cv = _to_cited_value(c[key], unit="%")
            if cv and cv["value"] > 0:
                result["market_share_pct"] = cv
            break
    for key in ["revenue", "sales"]:
        if key in c and c[key] is not None:
            cv = _to_cited_value(c[key])
            if cv:
                result["revenue"] = cv
            break
    return result


def _normalise_text_list(items, text_keys=("value", "text", "strategy", "strength")) -> list[dict]:
    """Normalise a list of CitedText items or plain strings."""
    out = []
    if not isinstance(items, list):
        return out
    for it in items:
        if isinstance(it, str):
            val = it.strip()
            if val:
                out.append({"value": val, "source_page": 0})
        elif isinstance(it, dict):
            val = next((str(it[k]).strip() for k in text_keys if it.get(k)), "")
            if val:
                try:
                    sp = int(it.get("source_page") or 0)
                except (ValueError, TypeError):
                    sp = 0
                out.append({"value": val, "source_page": sp, "source_quote": str(it.get("source_quote") or "")})
    return out


def _normalise_mix_items(raw_items) -> list[dict]:
    """Normalise a list of geography/channel revenue-mix items."""
    out = []
    if not isinstance(raw_items, list):
        return out
    for it in raw_items:
        if not isinstance(it, dict):
            continue
        name = str(it.get("name") or it.get("region") or it.get("channel") or it.get("category") or "").strip()
        if not name:
            continue
        cv = None
        for key in ("revenue_share_pct", "share_pct", "share", "percentage", "value"):
            if key in it and it[key] is not None:
                cv = _to_cited_value(it[key], unit="%")
                if cv:
                    break
        if cv and cv["value"] > 0:
            out.append({"name": name, "revenue_share_pct": cv})
    return out


def _normalise_business(raw) -> dict:
    """Normalise business data from Gemini's format."""
    if isinstance(raw, list):
        return {"products": [{"name": str(item.get("name", item)) if isinstance(item, dict) else str(item)} for item in raw]}
    if not isinstance(raw, dict):
        return {}

    d = dict(raw)
    if "company" in d and "company_name" not in d:
        d["company_name"] = d.pop("company")
    d["company_name"] = " ".join(str(d.get("company_name") or "").split())

    # incorporation_year — Gemini often returns null or a string like "1994"
    if "incorporation_year" in d:
        iy = d["incorporation_year"]
        if iy is None:
            d.pop("incorporation_year", None)
        else:
            try:
                d["incorporation_year"] = int(str(iy).strip()[:4])
            except (ValueError, TypeError):
                d.pop("incorporation_year", None)

    for skey in ("headquarters", "registered_office", "corporate_office"):
        if skey in d and d[skey] is None:
            d.pop(skey, None)

    # Products
    if isinstance(d.get("products"), list):
        prods = []
        for p in d["products"]:
            if isinstance(p, str):
                if p.strip():
                    prods.append({"name": p.strip()})
            elif isinstance(p, dict):
                name = str(p.get("name") or "").strip()
                if not name:
                    continue
                prod = {"name": name, "description": str(p.get("description") or "")}
                for key in ("revenue_share_pct", "share_pct", "share", "percentage"):
                    if key in p and p[key] is not None:
                        cv = _to_cited_value(p[key], unit="%")
                        if cv and cv["value"] > 0:
                            prod["revenue_share_pct"] = cv
                        break
                prods.append(prod)
        d["products"] = prods

    # Brands
    if isinstance(d.get("brands"), list):
        brands = []
        for b in d["brands"]:
            if isinstance(b, str) and b.strip():
                brands.append({"name": b.strip()})
            elif isinstance(b, dict) and b.get("name"):
                brands.append({
                    "name": str(b["name"]).strip(),
                    "category": str(b.get("category") or ""),
                    "description": str(b.get("description") or ""),
                })
        d["brands"] = brands

    # Plants — drop 0/missing capacity and utilisation so renderer shows "—" instead of "0"
    if isinstance(d.get("plants"), list):
        plants = []
        for pl in d["plants"]:
            if not isinstance(pl, dict):
                continue
            loc = str(pl.get("location") or pl.get("name") or "").strip()
            if not loc:
                continue
            plant = {"location": loc, "state": str(pl.get("state") or "")}
            for cap_key in ("capacity", "installed_capacity"):
                if cap_key in pl and pl[cap_key] is not None:
                    cv = _to_cited_value(pl[cap_key], unit="MT/year")
                    if cv and cv["value"] > 0:
                        plant["capacity"] = cv
                    break
            for util_key in ("utilisation_pct", "utilisation", "utilization_pct", "utilization"):
                if util_key in pl and pl[util_key] is not None:
                    cv = _to_cited_value(pl[util_key], unit="%")
                    if cv and cv["value"] > 0:
                        plant["utilisation_pct"] = cv
                    break
            plants.append(plant)
        d["plants"] = plants

    # Category-wise capacity & utilisation (when plant-level breakdown isn't disclosed)
    raw_cats = d.pop("installed_capacity_by_category", None) or d.pop("category_capacity", None)
    if "capacity_by_category" not in d and raw_cats is not None:
        d["capacity_by_category"] = raw_cats
    if isinstance(d.get("capacity_by_category"), list):
        cats = []
        for cc in d["capacity_by_category"]:
            if not isinstance(cc, dict):
                continue
            cat_name = str(cc.get("category") or cc.get("name") or cc.get("product_category") or "").strip()
            if not cat_name:
                continue
            item = {"category": cat_name}
            for cap_key in ("capacity", "installed_capacity"):
                if cap_key in cc and cc[cap_key] is not None:
                    cv = _to_cited_value(cc[cap_key], unit="MT/year")
                    if cv and cv["value"] > 0:
                        item["capacity"] = cv
                    break
            for util_key in ("utilisation_pct", "utilisation", "utilization_pct", "utilization"):
                if util_key in cc and cc[util_key] is not None:
                    cv = _to_cited_value(cc[util_key], unit="%")
                    if cv and cv["value"] > 0:
                        item["utilisation_pct"] = cv
                    break
            if "capacity" in item or "utilisation_pct" in item:
                cats.append(item)
        d["capacity_by_category"] = cats

    # Total capacity (compute from plants or category capacities if missing or <= 0)
    tot_cap = _to_cited_value(d.get("total_capacity"), unit="MT/year") if d.get("total_capacity") is not None else None
    if tot_cap and tot_cap["value"] > 0:
        d["total_capacity"] = tot_cap
    else:
        d.pop("total_capacity", None)
        plant_caps = [pl["capacity"] for pl in d.get("plants", []) if isinstance(pl, dict) and pl.get("capacity")]
        cat_caps = [cc["capacity"] for cc in d.get("capacity_by_category", []) if isinstance(cc, dict) and cc.get("capacity")]
        src_caps = plant_caps or cat_caps
        if src_caps:
            d["total_capacity"] = {
                "value": round(sum(c["value"] for c in src_caps), 2),
                "unit": src_caps[0].get("unit", "MT/year"),
                "source_page": src_caps[0].get("source_page", 0),
            }

    # Revenue mix (geography & channel)
    dim_buckets: dict[str, list[dict]] = {}
    raw_mix = d.get("revenue_mix")
    if isinstance(raw_mix, list):
        for entry in raw_mix:
            if not isinstance(entry, dict):
                continue
            dim = str(entry.get("dimension") or "").strip().lower()
            if "geo" in dim or "region" in dim or "state" in dim:
                dim = "geography"
            elif "chan" in dim:
                dim = "channel"
            if not dim:
                continue
            items = _normalise_mix_items(entry.get("items"))
            if items:
                dim_buckets.setdefault(dim, []).extend(items)
    elif isinstance(raw_mix, dict):
        for k, v in raw_mix.items():
            dim = "geography" if "geo" in str(k).lower() else ("channel" if "chan" in str(k).lower() else str(k).lower())
            items = _normalise_mix_items(v)
            if items:
                dim_buckets.setdefault(dim, []).extend(items)

    for alias_key, dim in (
        ("geography_mix", "geography"),
        ("revenue_by_geography", "geography"),
        ("channel_mix", "channel"),
        ("revenue_by_channel", "channel"),
    ):
        raw_alias = d.pop(alias_key, None)
        if raw_alias and dim not in dim_buckets:
            items = _normalise_mix_items(raw_alias)
            if items:
                dim_buckets[dim] = items

    d["revenue_mix"] = [{"dimension": dim, "items": items} for dim, items in dim_buckets.items() if items]

    # Strengths, strategies, distribution_reach
    if "strengths" in d:
        d["strengths"] = _normalise_text_list(d["strengths"], ("value", "text", "strength"))
    if "strategies" in d:
        d["strategies"] = _normalise_text_list(d["strategies"], ("value", "text", "strategy"))
    if "distribution_reach" in d:
        dr = d["distribution_reach"]
        if isinstance(dr, str):
            if dr.strip():
                d["distribution_reach"] = {"value": dr.strip(), "source_page": 0}
            else:
                d.pop("distribution_reach", None)
        elif isinstance(dr, dict):
            val = str(dr.get("value") or dr.get("text") or "").strip()
            if val:
                try:
                    sp = int(dr.get("source_page") or 0)
                except (ValueError, TypeError):
                    sp = 0
                d["distribution_reach"] = {"value": val, "source_page": sp}
            else:
                d.pop("distribution_reach", None)
        elif dr is None:
            d.pop("distribution_reach", None)

    return d


def _normalise_financials(raw) -> dict:
    """Normalise financial years from Gemini's flat format to CitedValue format."""
    years_list = []
    
    if isinstance(raw, list):
        items = raw
    elif isinstance(raw, dict) and "years" in raw:
        items = raw["years"]
    else:
        return {"years": []}
    
    for fy in items:
        if not isinstance(fy, dict):
            continue
        year = {}
        # Period field — try multiple names
        year["period"] = fy.get("period", fy.get("fiscal_year", fy.get("year", "")))
        
        # Convert all numeric fields to CitedValue format
        fin_fields = ["revenue", "cogs", "gross_profit", "ebitda", "pat", 
                       "total_assets", "net_worth", "eps"]
        pct_fields = ["ebitda_margin_pct", "pat_margin_pct", "roe_pct", "roce_pct"]
        
        for field in fin_fields:
            aliases = [field, field.replace("_", " ")]
            for alias in aliases:
                if alias in fy:
                    cv = _to_cited_value(fy[alias], period=year["period"])
                    if cv:
                        year[field] = cv
                    break
        
        for field in pct_fields:
            aliases = [field, field.replace("_pct", ""), field.replace("_", " ")]
            for alias in aliases:
                if alias in fy:
                    cv = _to_cited_value(fy[alias], unit="%", period=year["period"])
                    if cv:
                        year[field] = cv
                    break
        
        # Also try common alternate field names
        alt_map = {
            "ebitda_margin": "ebitda_margin_pct",
            "pat_margin": "pat_margin_pct",
            "roe": "roe_pct",
            "roce": "roce_pct",
            "net_profit": "pat",
            "profit_after_tax": "pat",
            "total_revenue": "revenue",
        }
        for alt_name, schema_name in alt_map.items():
            if alt_name in fy and schema_name not in year:
                unit = "%" if schema_name.endswith("_pct") else "₹ Cr"
                cv = _to_cited_value(fy[alt_name], unit=unit, period=year["period"])
                if cv:
                    year[schema_name] = cv
        
        if year.get("period"):
            years_list.append(year)
    
    return {"years": years_list}


def _normalise_peers(raw) -> dict:
    """Normalise peer comparison data."""
    peers_list = []
    
    if isinstance(raw, list):
        items = raw
    elif isinstance(raw, dict) and "peers" in raw:
        items = raw["peers"]
    else:
        return {"peers": []}
    
    for peer in items:
        if not isinstance(peer, dict):
            continue
        p = {"name": peer.get("name", peer.get("company", "Unknown"))}
        
        for field in ["revenue", "pat", "market_cap", "eps"]:
            if field in peer:
                cv = _to_cited_value(peer[field])
                if cv:
                    p[field] = cv
        
        for field in ["roe_pct", "roce_pct", "pe_ratio"]:
            aliases = [field, field.replace("_pct", ""), field.replace("_", " ")]
            for alias in aliases:
                if alias in peer:
                    cv = _to_cited_value(peer[alias], unit="%" if "pct" in field else "x")
                    if cv:
                        p[field] = cv
                    break
        
        peers_list.append(p)
    
    return {"peers": peers_list}


def _normalise_risks(raw) -> dict:
    """Normalise risk flags — handle 'risk' vs 'description' field names."""
    items_list = []
    
    if isinstance(raw, list):
        items = raw
    elif isinstance(raw, dict) and "items" in raw:
        items = raw["items"]
    else:
        return {"items": []}
    
    for risk in items:
        if not isinstance(risk, dict):
            continue
        r = {
            "category": risk.get("category", risk.get("type", "General")),
            "description": risk.get("description", risk.get("risk", risk.get("detail", ""))),
            "severity": risk.get("severity", "medium"),
            "source_page": int(risk.get("source_page", 0)),
        }
        items_list.append(r)
    
    return {"items": items_list}


def _normalise_offer(raw) -> dict:
    """Normalise offer details from Gemini's response."""
    if isinstance(raw, list):
        raw = raw[0] if raw else {}
    if not isinstance(raw, dict):
        return {}
    
    d = {}
    # issue_size
    if "issue_size" in raw and raw["issue_size"] is not None:
        cv = _to_cited_value(raw["issue_size"])
        if cv:
            d["issue_size"] = cv
    # face_value
    if "face_value" in raw and raw["face_value"] is not None:
        cv = _to_cited_value(raw["face_value"], unit="₹")
        if cv:
            d["face_value"] = cv
    # Simple string fields
    for key in ["offer_type", "price_band", "registrar"]:
        if key in raw and raw[key]:
            d[key] = str(raw[key])
    # List fields
    for key in ["listing_exchanges", "brlms", "selling_shareholders"]:
        if key in raw and isinstance(raw[key], list):
            d[key] = [str(x) for x in raw[key]]
    
    return d


async def _safe_extract(
    extraction,
    section_name: str,
    section_text: str,
    model: str,
    company_context: str = "",
) -> dict:
    """Run extract_section, but if Gemini is unavailable for this one section,
    record it and continue so the user still gets a (partial) deck."""
    try:
        return await extract_section(section_name, section_text, model, company_context=company_context)
    except RuntimeError as e:  # all retries / fallback models exhausted
        logger.error("  ✗ Skipping %s: %s", section_name, e)
        extraction.skipped_sections.append(section_name)
        return {}


async def extract_full_drhp(
    section_texts: dict[str, str],
    model: str = DEFAULT_MODEL,
) -> DRHPExtraction:
    """
    Run extraction on all sections and assemble a DRHPExtraction.
    section_texts: dict mapping section name to its full text.
    """
    extraction = DRHPExtraction()
    extraction.extraction_status = "extracting"
    attempted = 0

    # Business first so Industry extraction can focus on the company's core market
    if "OUR BUSINESS" in section_texts:
        attempted += 1
        logger.info("Extracting Our Business...")
        raw = await _safe_extract(extraction, "OUR BUSINESS", section_texts["OUR BUSINESS"], model)
        if raw:
            try:
                normalised = _normalise_business(raw)
                extraction.business = BusinessData(**normalised)
                logger.info("  ✓ Business: %s, %d products, %d plants, %d mix dims",
                            extraction.business.company_name, len(extraction.business.products),
                            len(extraction.business.plants), len(extraction.business.revenue_mix))
            except Exception as e:
                logger.error("Failed to parse BusinessData: %s", e)

    # Industry (with target company context)
    if "INDUSTRY OVERVIEW" in section_texts:
        attempted += 1
        company_context = ""
        if extraction.business.company_name or extraction.business.products:
            ctx_parts = []
            if extraction.business.company_name:
                ctx_parts.append(extraction.business.company_name)
            if extraction.business.products:
                prod_names = ", ".join(p.name for p in extraction.business.products[:5] if p.name)
                if prod_names:
                    ctx_parts.append(f"key products: {prod_names}")
            company_context = (
                f"Target company context: {' — '.join(ctx_parts)}. "
                "Focus on the company's primary industry and core product category.\n\n"
            )
        logger.info("Extracting Industry Overview...")
        raw = await _safe_extract(
            extraction, "INDUSTRY OVERVIEW", section_texts["INDUSTRY OVERVIEW"], model,
            company_context=company_context,
        )
        if raw:
            try:
                normalised = _normalise_industry(raw)
                extraction.industry = IndustryData(**normalised)
                logger.info("  ✓ Industry: %d segments, %d competitors",
                            len(extraction.industry.segments), len(extraction.industry.competitive_landscape))
            except Exception as e:
                logger.error("Failed to parse IndustryData: %s", e)

    # Financials — primary statements, enriched with MD&A; MD&A alone as fallback
    fin_key = next(
        (k for k in section_texts
         if k != "FINANCIALS_MDA" and ("FINANCIALS_PRIMARY" == k or "RESTATED" in k or "FINANCIAL" in k)),
        None,
    )
    mda_text = section_texts.get("FINANCIALS_MDA", "")
    if fin_key or mda_text:
        attempted += 1
        logger.info("Extracting Financials (primary=%s, MD&A=%s)...", fin_key or "none", "yes" if mda_text else "no")
        if fin_key:
            fin_text = section_texts[fin_key]
            if mda_text:
                fin_text += "\n\n--- MD&A Section ---\n\n" + mda_text[:30000]
        else:
            logger.warning("  ⚠ No restated financials section found — using MD&A only")
            fin_text = mda_text
        raw = await _safe_extract(extraction, "FINANCIALS", fin_text, model)
        if raw:
            try:
                normalised = _normalise_financials(raw)
                extraction.financials = Financials(**normalised)
                logger.info("  ✓ Financials: %d years", len(extraction.financials.years))
                for fy in extraction.financials.years:
                    rev = f"₹{fy.revenue.value:,.0f} Cr" if fy.revenue else "—"
                    pat = f"₹{fy.pat.value:,.0f} Cr" if fy.pat else "—"
                    logger.info("    %s  Revenue=%s  PAT=%s", fy.period, rev, pat)
            except Exception as e:
                logger.error("Failed to parse Financials: %s", e)

    # Peers
    if "BASIS FOR OFFER PRICE" in section_texts:
        attempted += 1
        logger.info("Extracting Peer Comparison...")
        raw = await _safe_extract(extraction, "PEERS", section_texts["BASIS FOR OFFER PRICE"], model)
        if raw:
            try:
                normalised = _normalise_peers(raw)
                extraction.peers = PeerTable(**normalised)
                logger.info("  ✓ Peers: %d companies", len(extraction.peers.peers))
            except Exception as e:
                logger.error("Failed to parse PeerTable: %s", e)

    # Risks
    if "RISK FACTORS" in section_texts:
        attempted += 1
        logger.info("Extracting Risk Flags...")
        raw = await _safe_extract(extraction, "RISKS", section_texts["RISK FACTORS"], model)
        if raw:
            try:
                normalised = _normalise_risks(raw)
                extraction.risks = RiskFlags(**normalised)
                logger.info("  ✓ Risks: %d items", len(extraction.risks.items))
            except Exception as e:
                logger.error("Failed to parse RiskFlags: %s", e)

    # Offer Details
    offer_key = next((k for k in section_texts if "THE OFFER" in k or "OFFER" in k.split()), None)
    if offer_key:
        attempted += 1
        logger.info("Extracting Offer Details...")
        raw = await _safe_extract(extraction, "OFFER", section_texts[offer_key], model)
        if raw:
            try:
                normalised = _normalise_offer(raw)
                extraction.offer = OfferDetails(**normalised)
                logger.info("  ✓ Offer: %s, type=%s", 
                           f"₹{extraction.offer.issue_size.value:,.0f}" if extraction.offer.issue_size else "—",
                           extraction.offer.offer_type or "—")
            except Exception as e:
                logger.error("Failed to parse OfferDetails: %s", e)

    if attempted > 0 and len(extraction.skipped_sections) >= attempted:
        raise RuntimeError("All models failed: Gemini unavailable for every section (503/overloaded)")

    extraction.extraction_status = "done"
    return extraction

