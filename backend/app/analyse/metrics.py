"""
Analysis — Stage 4 of the pipeline.

Calculates derived metrics (CAGR, YoY growth, margins) and writes
one-line slide headlines using only verified figures.
"""

from __future__ import annotations
from app.extract.schemas import DRHPExtraction, CitedValue


def cagr(start: float | None, end: float | None, years: int) -> float | None:
    """Compound Annual Growth Rate. Returns None when mathematically undefined
    (missing data, zero/negative start or end, e.g. loss-making years)."""
    try:
        if start is None or end is None or years <= 0:
            return None
        if start <= 0 or end <= 0:
            return None  # CAGR undefined across zero / sign change
        return round(((end / start) ** (1 / years) - 1) * 100, 1)
    except (ZeroDivisionError, TypeError, ValueError, OverflowError):
        return None


def yoy_growth(old: float | None, new: float | None) -> float | None:
    """Year-over-year growth %. Uses abs(old) so loss-to-profit moves have a sensible sign."""
    try:
        if old is None or new is None or old == 0:
            return None
        return round(((new - old) / abs(old)) * 100, 1)
    except (ZeroDivisionError, TypeError):
        return None


def _sorted_years(extraction: DRHPExtraction):
    """Financial years oldest -> newest (FY2024, FY2025, FY2026 ...)."""
    return sorted(extraction.financials.years, key=lambda y: str(y.period or ""))


def compute_metrics(extraction: DRHPExtraction) -> dict:
    """
    Compute derived metrics from the extraction.
    Returns a dict of metric_name -> value.
    """
    metrics = {}
    years = _sorted_years(extraction)

    if len(years) >= 2:
        # Revenue CAGR — only set when defined
        first = years[0]
        last = years[-1]
        if first.revenue and last.revenue:
            val = cagr(first.revenue.value, last.revenue.value, len(years) - 1)
            if val is not None:
                metrics["revenue_cagr"] = val
        if first.pat and last.pat:
            val = cagr(first.pat.value, last.pat.value, len(years) - 1)
            if val is not None:
                metrics["pat_cagr"] = val

        # YoY growth rates
        for i in range(1, len(years)):
            prev = years[i - 1]
            curr = years[i]
            period = curr.period

            if prev.revenue and curr.revenue:
                val = yoy_growth(prev.revenue.value, curr.revenue.value)
                if val is not None:
                    metrics[f"revenue_yoy_{period}"] = val

            if prev.pat and curr.pat:
                val = yoy_growth(prev.pat.value, curr.pat.value)
                if val is not None:
                    metrics[f"pat_yoy_{period}"] = val

    # Total capacity utilisation (weighted average)
    plants = extraction.business.plants
    if plants:
        # Only weight plants that have BOTH capacity and utilisation
        pairs = [
            (p.capacity.value, p.utilisation_pct.value)
            for p in plants
            if p.capacity and p.utilisation_pct
            and p.capacity.value is not None and p.utilisation_pct.value is not None
        ]
        total_cap = sum(c for c, _ in pairs)
        if total_cap > 0:
            weighted_util = sum(c * u for c, u in pairs)
            metrics["avg_capacity_utilisation"] = round(weighted_util / total_cap, 1)

    return metrics


def generate_headlines(extraction: DRHPExtraction, metrics: dict) -> dict[str, str]:
    """
    Generate one-line slide headlines for each deck slide.
    Uses only verified figures.
    """
    headlines = {}
    biz = extraction.business
    fin = extraction.financials
    ind = extraction.industry

    # Cover
    headlines["cover"] = f"{biz.company_name} — DRHP Analysis"

    # Company snapshot
    if biz.total_capacity:
        headlines["snapshot"] = (
            f"{biz.company_name}: {len(biz.plants)} plants, "
            f"{biz.total_capacity.value:,.0f} MT/year capacity"
        )

    # Key highlights
    sorted_years = _sorted_years(extraction)
    latest_year = sorted_years[-1] if sorted_years else None
    rev_cagr = metrics.get("revenue_cagr")
    if latest_year and latest_year.revenue and latest_year.revenue.value is not None:
        cagr_txt = f" ({rev_cagr}% CAGR)" if rev_cagr is not None else ""
        headlines["highlights"] = (
            f"Revenue reached ₹{latest_year.revenue.value:,.0f} Cr in {latest_year.period}{cagr_txt}"
        )

    # Industry
    if ind.market_size and ind.market_cagr:
        headlines["industry"] = (
            f"₹{ind.market_size.value:,.0f} Cr market growing at "
            f"{ind.market_cagr.value}% CAGR"
        )

    # Market segments
    headlines["segments"] = "Market Segment Breakdown"

    # Competitive landscape
    if ind.competitive_landscape and biz.company_name:
        # Match on the first distinctive word of the company name (e.g. "Anmol")
        key = biz.company_name.split()[0].lower()
        company_share = next(
            (c for c in ind.competitive_landscape
             if c.name and key in c.name.lower()),
            None
        )
        if company_share and company_share.market_share_pct and company_share.market_share_pct.value is not None:
            ranked = sorted(
                [c for c in ind.competitive_landscape if c.market_share_pct and c.market_share_pct.value is not None],
                key=lambda c: c.market_share_pct.value, reverse=True,
            )
            rank = ranked.index(company_share) + 1
            suffix = {1: "st", 2: "nd", 3: "rd"}.get(rank if rank < 20 else rank % 10, "th")
            short = biz.company_name.split()[0]
            headlines["competition"] = (
                f"{short} holds {company_share.market_share_pct.value}% share — "
                f"{rank}{suffix} largest among listed players"
            )

    # Business overview
    headlines["business"] = f"Diversified Portfolio across {len(biz.products)} Categories"

    # Products
    if biz.products:
        top = max(biz.products, key=lambda p: p.revenue_share_pct.value if p.revenue_share_pct else 0)
        if top.revenue_share_pct:
            headlines["products"] = (
                f"{top.name} leads at {top.revenue_share_pct.value}% of revenue"
            )

    # Revenue mix
    headlines["revenue_mix"] = "Revenue Mix by Geography and Channel"

    # Manufacturing
    states = {p.state for p in biz.plants if getattr(p, "state", None)}
    headlines["manufacturing"] = (
        f"{len(biz.plants)} Facilities across {len(states)} States" if states
        else f"{len(biz.plants)} Manufacturing Facilities"
    )

    # Distribution
    headlines["distribution"] = "Pan-India Distribution Network"

    # Financials
    if latest_year:
        latest = latest_year
        if latest.revenue and latest.pat and latest.revenue.value is not None and latest.pat.value is not None:
            headlines["financials"] = (
                f"₹{latest.revenue.value:,.0f} Cr Revenue, "
                f"₹{latest.pat.value:,.0f} Cr PAT in {latest.period}"
            )

    # Peer comparison
    headlines["peers"] = "Peer Benchmarking — Valuation & Returns"

    # Strengths & strategies
    headlines["strengths"] = "Competitive Strengths and Growth Strategy"

    # Risks
    high_risks = [r for r in extraction.risks.items if r.severity == "high"]
    headlines["risks"] = f"{len(high_risks)} High-Severity Risks Identified"

    return headlines
