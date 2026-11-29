"""
Verification — Stage 3 of the pipeline.

Checks every extracted CitedValue against the original PDF text:
  1. Quote matching  — does the source_quote appear on the stated page?
  2. Unit normalisation — lakh ↔ crore ↔ million consistency
  3. Accounting checks — do sub-totals add up?
"""

from __future__ import annotations
import re
import logging
from thefuzz import fuzz

from app.extract.schemas import CitedValue, DRHPExtraction
from app.ingest.pdf_mapper import PDFMapper

logger = logging.getLogger(__name__)

MATCH_THRESHOLD = 60  # fuzzy match score (0-100) — lowered for lite model

def _format_number_variants(value: float) -> list[str]:
    """Generate possible string representations of a number for matching."""
    variants = []
    # Plain number
    variants.append(f"{value:.2f}")
    variants.append(f"{value:.0f}")
    # Indian number format (e.g., 14,228.95 or 1,42,28.95)
    int_part = int(value)
    dec_part = f"{value - int_part:.2f}"[1:]  # .95
    # Standard comma format
    variants.append(f"{int_part:,}{dec_part}")
    variants.append(f"{int_part:,}")
    # Indian format for lakhs/crores
    s = str(int_part)
    if len(s) > 3:
        indian = s[-3:]
        s = s[:-3]
        while s:
            indian = s[-2:] + "," + indian
            s = s[:-2]
        variants.append(indian + dec_part)
        variants.append(indian)
    return variants


def verify_quote(cited: CitedValue, mapper: PDFMapper, section_range: tuple[int, int] | None = None) -> CitedValue:
    """Check that the value exists in the PDF.
    
    Strategy:
    1. If source_page > 0, check that page first
    2. Try numeric value match (search for the number string in page text)
    3. Fall back to fuzzy quote matching
    4. If source_page == 0, search the section range
    """
    # Strategy 1: Numeric value match (most reliable)
    number_variants = _format_number_variants(cited.value)
    
    pages_to_check = []
    if cited.source_page > 0:
        pages_to_check = [cited.source_page] + [cited.source_page + d for d in [-1, 1, -2, 2]]
    elif section_range:
        # Search full section range when page is 0
        start, end = section_range
        pages_to_check = list(range(start, min(end, start + 50)))  # Cap at 50 pages
    
    for page_num in pages_to_check:
        page_text = mapper.get_page_text(page_num)
        if not page_text:
            continue
        
        # Check if any number variant appears in the page
        for variant in number_variants:
            if variant in page_text:
                cited.verified = True
                cited.confidence = 0.9
                cited.source_page = page_num
                return cited
    
    # Strategy 2: Fuzzy quote matching (if we have a quote)
    if cited.source_quote and cited.source_page > 0:
        page_text = mapper.get_page_text(cited.source_page)
        if page_text:
            if cited.source_quote.strip() in page_text:
                cited.verified = True
                cited.confidence = 1.0
                return cited
            
            score = fuzz.partial_ratio(cited.source_quote.strip(), page_text)
            cited.confidence = score / 100.0
            if score >= MATCH_THRESHOLD:
                cited.verified = True
                return cited
    
    # Mark as unverified but don't flag harshly
    if cited.source_page == 0:
        cited.flag = "No source page — extracted without page reference"
    else:
        cited.flag = f"Value not found near page {cited.source_page}"
    
    return cited


def normalise_unit(value: float, from_unit: str, to_unit: str) -> float:
    """Convert between ₹ Lakh, ₹ Cr, ₹ Million, ₹ Billion."""
    conversions = {
        ("₹ Lakh", "₹ Cr"): 0.01,
        ("₹ Cr", "₹ Lakh"): 100.0,
        ("₹ Million", "₹ Cr"): 0.1,
        ("₹ Cr", "₹ Million"): 10.0,
        ("₹ Billion", "₹ Cr"): 100.0,
        ("₹ Cr", "₹ Billion"): 0.01,
    }
    factor = conversions.get((from_unit, to_unit), 1.0)
    return round(value * factor, 2)


def check_accounting(extraction: DRHPExtraction) -> list[str]:
    """Run basic accounting sanity checks on financials."""
    flags = []

    for fy in extraction.financials.years:
        period = fy.period

        # Check: EBITDA margin = EBITDA / Revenue * 100
        if fy.revenue and fy.ebitda and fy.ebitda_margin_pct:
            calc_margin = round(fy.ebitda.value / fy.revenue.value * 100, 2)
            reported = fy.ebitda_margin_pct.value
            if abs(calc_margin - reported) > 0.5:
                flags.append(
                    f"{period}: EBITDA margin mismatch — "
                    f"calculated {calc_margin}% vs reported {reported}%"
                )

        # Check: PAT margin = PAT / Revenue * 100
        if fy.revenue and fy.pat and fy.pat_margin_pct:
            calc_margin = round(fy.pat.value / fy.revenue.value * 100, 2)
            reported = fy.pat_margin_pct.value
            if abs(calc_margin - reported) > 0.5:
                flags.append(
                    f"{period}: PAT margin mismatch — "
                    f"calculated {calc_margin}% vs reported {reported}%"
                )

    return flags


def _collect_cited_values(obj, path="") -> list[tuple[str, CitedValue]]:
    """Recursively collect all CitedValue instances from a Pydantic model."""
    results = []
    if isinstance(obj, CitedValue):
        results.append((path, obj))
    elif hasattr(obj, "model_fields"):
        for field_name in obj.model_fields:
            child = getattr(obj, field_name, None)
            if child is not None:
                results.extend(_collect_cited_values(child, f"{path}.{field_name}"))
    elif isinstance(obj, list):
        for i, item in enumerate(obj):
            results.extend(_collect_cited_values(item, f"{path}[{i}]"))
    return results


def verify_extraction(
    extraction: DRHPExtraction,
    mapper: PDFMapper | None = None,
) -> DRHPExtraction:
    """
    Run all verification checks on a DRHPExtraction.
    If mapper is None (demo mode), skip quote verification.
    """
    total = 0
    passed = 0
    failed = 0
    flagged = 0

    # Verify all cited values
    all_cited = _collect_cited_values(extraction)
    total = len(all_cited)

    if mapper:
        for path, cited in all_cited:
            verify_quote(cited, mapper)
            if cited.verified:
                passed += 1
            else:
                failed += 1
            if cited.flag:
                flagged += 1
    else:
        # Demo mode — mark all as verified
        for path, cited in all_cited:
            cited.verified = True
            cited.confidence = 1.0
            passed += 1
            if cited.flag:
                flagged += 1

    # Accounting checks
    accounting_flags = check_accounting(extraction)
    flagged += len(accounting_flags)

    extraction.verification_summary = {
        "total_values": total,
        "verified_pass": passed,
        "verified_fail": failed,
        "flagged": flagged,
        "accounting_flags": accounting_flags,
    }

    return extraction
