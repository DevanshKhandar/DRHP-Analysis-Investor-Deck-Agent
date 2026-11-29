"""
Pydantic data models for DRHP extraction.

Every extracted number is wrapped in a CitedValue that carries
the source page and the exact quote from the DRHP, so the output
is auditable.
"""

from __future__ import annotations
from typing import Optional
from pydantic import BaseModel, Field, model_validator


class _SafeModel(BaseModel):
    """Ignore None values for fields that have non-None defaults (e.g. Gemini
    returning null for incorporation_year, headquarters, or list fields)."""

    @model_validator(mode="before")
    @classmethod
    def _drop_null_defaults(cls, data):
        if isinstance(data, dict):
            return {
                k: v for k, v in data.items()
                if v is not None or (
                    k in cls.model_fields
                    and cls.model_fields[k].default is None
                    and cls.model_fields[k].default_factory is None
                )
            }
        return data


# ---------------------------------------------------------------------------
# Core cited-value wrapper
# ---------------------------------------------------------------------------

class CitedValue(_SafeModel):
    """A single data point extracted from the DRHP, with its source."""
    value: float
    unit: str = "₹ Cr"
    period: str = ""                        # e.g. "FY2026", "CY2025"
    source_page: int = 0                    # printed page number
    source_quote: str = ""                  # exact line from the DRHP
    verified: bool = False                  # set True after check passes
    confidence: float = 0.0                 # 0–1 score from the verifier
    flag: str = ""                          # non-empty if something looks wrong


class CitedText(_SafeModel):
    """A text value (not numeric) with its source."""
    value: str
    source_page: int = 0
    source_quote: str = ""


# ---------------------------------------------------------------------------
# Industry overview
# ---------------------------------------------------------------------------

class MarketSegment(_SafeModel):
    name: str                               # e.g. "Biscuits"
    size: Optional[CitedValue] = None
    share_pct: Optional[CitedValue] = None
    cagr: Optional[CitedValue] = None


class Competitor(_SafeModel):
    name: str
    market_share_pct: Optional[CitedValue] = None
    revenue: Optional[CitedValue] = None
    description: str = ""


class IndustryData(_SafeModel):
    market_name: str = ""
    market_size: Optional[CitedValue] = None
    market_cagr: Optional[CitedValue] = None
    forecast_size: Optional[CitedValue] = None
    segments: list[MarketSegment] = Field(default_factory=list)
    growth_drivers: list[CitedText] = Field(default_factory=list)
    competitive_landscape: list[Competitor] = Field(default_factory=list)
    source_report: str = ""                 # e.g. "F&S Report"


# ---------------------------------------------------------------------------
# Business overview
# ---------------------------------------------------------------------------

class Product(_SafeModel):
    name: str
    revenue_share_pct: Optional[CitedValue] = None
    description: str = ""


class Brand(_SafeModel):
    name: str
    category: str = ""
    description: str = ""


class Plant(_SafeModel):
    location: str                           # e.g. "Greater Noida, UP"
    state: str = ""
    capacity: Optional[CitedValue] = None   # e.g. MT/year
    utilisation_pct: Optional[CitedValue] = None


class CategoryCapacity(_SafeModel):
    category: str                           # e.g. "Biscuits and Cookies"
    capacity: Optional[CitedValue] = None   # e.g. MTPA
    utilisation_pct: Optional[CitedValue] = None


class RevenueMix(_SafeModel):
    """Revenue breakdown along one dimension."""
    dimension: str                          # "product", "geography", "channel"
    items: list[Product] = Field(default_factory=list)


class BusinessData(_SafeModel):
    company_name: str = ""
    incorporation_year: int = 0
    headquarters: str = ""
    registered_office: str = ""
    corporate_office: str = ""
    products: list[Product] = Field(default_factory=list)
    brands: list[Brand] = Field(default_factory=list)
    revenue_mix: list[RevenueMix] = Field(default_factory=list)
    plants: list[Plant] = Field(default_factory=list)
    capacity_by_category: list[CategoryCapacity] = Field(default_factory=list)
    total_capacity: Optional[CitedValue] = None
    distribution_reach: Optional[CitedText] = None
    operational_kpis: list[CitedValue] = Field(default_factory=list)
    strengths: list[CitedText] = Field(default_factory=list)
    strategies: list[CitedText] = Field(default_factory=list)


# ---------------------------------------------------------------------------
# Financials
# ---------------------------------------------------------------------------

class FiscalYear(_SafeModel):
    """Key financial figures for one fiscal year."""
    period: str                             # "FY2024"
    revenue: Optional[CitedValue] = None
    cogs: Optional[CitedValue] = None
    gross_profit: Optional[CitedValue] = None
    ebitda: Optional[CitedValue] = None
    ebitda_margin_pct: Optional[CitedValue] = None
    pat: Optional[CitedValue] = None
    pat_margin_pct: Optional[CitedValue] = None
    total_assets: Optional[CitedValue] = None
    net_worth: Optional[CitedValue] = None
    roe_pct: Optional[CitedValue] = None
    roce_pct: Optional[CitedValue] = None
    eps: Optional[CitedValue] = None


class Financials(_SafeModel):
    years: list[FiscalYear] = Field(default_factory=list)


# ---------------------------------------------------------------------------
# Peer comparison (from "Basis for Offer Price")
# ---------------------------------------------------------------------------

class PeerEntry(_SafeModel):
    name: str
    revenue: Optional[CitedValue] = None
    pat: Optional[CitedValue] = None
    roe_pct: Optional[CitedValue] = None
    roce_pct: Optional[CitedValue] = None
    pe_ratio: Optional[CitedValue] = None
    market_cap: Optional[CitedValue] = None
    eps: Optional[CitedValue] = None


class PeerTable(_SafeModel):
    source_page: int = 0
    peers: list[PeerEntry] = Field(default_factory=list)


# ---------------------------------------------------------------------------
# Risk flags (due-diligence scan)
# ---------------------------------------------------------------------------

class RiskFlag(_SafeModel):
    category: str                           # "Litigation", "Concentration", ...
    description: str
    severity: str = "medium"                # "low", "medium", "high"
    source_page: int = 0


class RiskFlags(_SafeModel):
    items: list[RiskFlag] = Field(default_factory=list)


# ---------------------------------------------------------------------------
# Offer details
# ---------------------------------------------------------------------------

class OfferDetails(_SafeModel):
    issue_size: Optional[CitedValue] = None
    offer_type: str = ""                    # "OFS", "Fresh Issue", "Mixed"
    face_value: Optional[CitedValue] = None
    price_band: str = ""
    listing_exchanges: list[str] = Field(default_factory=list)
    brlms: list[str] = Field(default_factory=list)
    registrar: str = ""
    selling_shareholders: list[str] = Field(default_factory=list)


# ---------------------------------------------------------------------------
# Top-level container
# ---------------------------------------------------------------------------

class DRHPExtraction(_SafeModel):
    """Complete extraction from one DRHP document."""

    # Metadata
    company_name: str = ""
    drhp_date: str = ""
    total_pages: int = 0
    page_offset: int = 0                    # printed_page + offset = pdf_index
    is_demo: bool = False                   # True if loaded from demo JSON

    # Sections
    industry: IndustryData = Field(default_factory=IndustryData)
    business: BusinessData = Field(default_factory=BusinessData)
    financials: Financials = Field(default_factory=Financials)
    peers: PeerTable = Field(default_factory=PeerTable)
    risks: RiskFlags = Field(default_factory=RiskFlags)
    offer: OfferDetails = Field(default_factory=OfferDetails)

    # Pipeline status
    extraction_status: str = "pending"      # pending | extracting | verifying | done | error
    verification_summary: dict = Field(default_factory=dict)
    skipped_sections: list[str] = Field(default_factory=list)  # sections Gemini failed on
