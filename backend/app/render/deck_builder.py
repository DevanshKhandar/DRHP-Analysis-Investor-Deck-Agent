"""
Deck Builder — Stage 6 of the pipeline.  (v2 — redesigned)

Generates an editable PowerPoint deck using python-pptx with:
  - Doughnut & clustered-bar charts (no pie overlap)
  - Source footnotes on every slide
  - 16:9 widescreen
  - Modern vibrant palette on white backgrounds
"""

from __future__ import annotations
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.chart.data import CategoryChartData

from app.extract.schemas import DRHPExtraction
from app.analyse.metrics import compute_metrics, generate_headlines

# --- Modern vibrant palette ---
TEAL        = RGBColor(0x00, 0x96, 0x88)   # primary accent
TEAL_DARK   = RGBColor(0x00, 0x79, 0x6B)
CORAL       = RGBColor(0xFF, 0x6B, 0x6B)   # warm accent
AMBER       = RGBColor(0xFF, 0xB7, 0x40)   # highlight
PURPLE      = RGBColor(0x7C, 0x4D, 0xFF)   # contrast
SLATE       = RGBColor(0x2D, 0x3A, 0x4A)   # dark text
SKY_BLUE    = RGBColor(0x4F, 0xC3, 0xF7)
SOFT_GREEN  = RGBColor(0x66, 0xBB, 0x6A)
WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
OFF_WHITE   = RGBColor(0xFA, 0xFA, 0xFA)
LIGHT_GRAY  = RGBColor(0xF0, 0xF2, 0xF5)
MID_GRAY    = RGBColor(0x9E, 0x9E, 0x9E)
DARK_GRAY   = RGBColor(0x61, 0x61, 0x61)

CHART_COLORS = [TEAL, CORAL, AMBER, PURPLE, SKY_BLUE, SOFT_GREEN]

SLIDE_WIDTH  = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _clean_one_line(text: str | None) -> str:
    """Collapse newlines/tabs/multi-spaces to a single space."""
    return " ".join((text or "").split())


def _fmt_cap_unit(unit: str | None, *, header: bool = False) -> str:
    """Format capacity unit cleanly (' MT/yr' or ' <unit>'; header='MT/yr' or '<unit>')."""
    u = (unit or "").strip()
    if not u or u.lower() in ("mt", "mtpa", "mt/year", "mt/yr"):
        u = "MT/yr"
    return u if header else f" {u}"


def _fmt_page(page: int | None) -> str:
    """Format printed page suffix, omitting unknown/zero page numbers."""
    try:
        p = int(page or 0)
        return f", p.{p}" if p > 0 else ""
    except (ValueError, TypeError):
        return ""


def _style_card_tf(tf, margin_left: float = 0.22, margin_right: float = 0.15):
    """Configure clean text-frame margins & vertical centering on cards."""
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(margin_left)
    tf.margin_right = Inches(margin_right)
    tf.margin_top = Inches(0.05)
    tf.margin_bottom = Inches(0.05)


def _add_footnote(slide, text: str):
    """Small source note at the bottom."""
    txBox = slide.shapes.add_textbox(Inches(0.6), Inches(7.0), Inches(12), Inches(0.35))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(8)
    p.font.color.rgb = MID_GRAY
    p.font.italic = True


def _add_title_bar(slide, title: str, subtitle: str = ""):
    """White background slide with a colored left accent strip and large title."""
    # Thin teal accent strip on the left
    strip = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(0.15), SLIDE_HEIGHT)
    strip.fill.solid()
    strip.fill.fore_color.rgb = TEAL
    strip.line.fill.background()

    # Title
    txBox = slide.shapes.add_textbox(Inches(0.6), Inches(0.3), Inches(12), Inches(0.6))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(28)
    p.font.color.rgb = SLATE
    p.font.bold = True

    # Thin line separator
    line = slide.shapes.add_shape(1, Inches(0.6), Inches(1.05), Inches(12), Inches(0.02))
    line.fill.solid()
    line.fill.fore_color.rgb = TEAL
    line.line.fill.background()

    if subtitle:
        txBox2 = slide.shapes.add_textbox(Inches(0.6), Inches(1.15), Inches(12), Inches(0.35))
        tf2 = txBox2.text_frame
        p2 = tf2.paragraphs[0]
        p2.text = subtitle
        p2.font.size = Pt(13)
        p2.font.color.rgb = DARK_GRAY


def _add_kpi_card(slide, left, top, width, height, label, value, unit="", accent=TEAL):
    """Rounded-corner KPI card with colored top border."""
    # Card background
    shape = slide.shapes.add_shape(1, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = WHITE
    shape.line.color.rgb = LIGHT_GRAY
    shape.line.width = Pt(1)
    shape.shadow.inherit = False

    # Colored top accent line
    accent_bar = slide.shapes.add_shape(1, left, top, width, Inches(0.06))
    accent_bar.fill.solid()
    accent_bar.fill.fore_color.rgb = accent
    accent_bar.line.fill.background()

    tf = shape.text_frame
    tf.word_wrap = True
    tf.paragraphs[0].alignment = PP_ALIGN.CENTER

    # Value — big and bold
    p = tf.paragraphs[0]
    p.space_before = Pt(16)
    p.text = f"{value}{unit}"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = SLATE

    # Label — smaller below
    p2 = tf.add_paragraph()
    p2.text = label
    p2.font.size = Pt(11)
    p2.font.color.rgb = DARK_GRAY
    p2.alignment = PP_ALIGN.CENTER
    p2.space_before = Pt(4)


def _style_doughnut(chart, colors=None):
    """Style a doughnut/pie chart: legend at bottom, no inside labels, no chart title."""
    colors = colors or CHART_COLORS
    chart.has_title = False
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False
    chart.legend.font.size = Pt(11)
    chart.legend.font.color.rgb = SLATE

    plot = chart.plots[0]
    # Data labels outside
    plot.has_data_labels = True
    data_labels = plot.data_labels
    data_labels.font.size = Pt(10)
    data_labels.font.color.rgb = SLATE
    data_labels.font.bold = True
    data_labels.number_format = "0.0%"
    data_labels.number_format_is_linked = False
    data_labels.show_percentage = True
    data_labels.show_category_name = False
    data_labels.show_value = False

    # Color each slice (muted slate-grey for 7th+ "Others" slice)
    pts = plot.series[0].points
    for i in range(len(pts)):
        pt = pts[i]
        pt.format.fill.solid()
        color = colors[i] if i < len(colors) else RGBColor(0x90, 0xA4, 0xAE)
        pt.format.fill.fore_color.rgb = color


# ---------------------------------------------------------------------------
# Individual slides
# ---------------------------------------------------------------------------

def _slide_cover(prs: Presentation, extraction: DRHPExtraction, headlines: dict, metrics: dict | None = None):
    """Slide 1: Cover — dark slide with decorative shapes, offer pills and a KPI strip."""
    metrics = metrics or {}
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    def _rect(shape_type, x, y, w, h, color):
        s = slide.shapes.add_shape(shape_type, x, y, w, h)
        s.fill.solid()
        s.fill.fore_color.rgb = color
        s.line.fill.background()
        s.shadow.inherit = False
        return s

    # Background
    _rect(1, Inches(0), Inches(0), SLIDE_WIDTH, SLIDE_HEIGHT, SLATE)

    # Decorative circles (top-right), subtle tonal layering
    _rect(9, Inches(8.6), Inches(-2.4), Inches(6.5), Inches(6.5), RGBColor(0x34, 0x44, 0x56))
    _rect(9, Inches(10.2), Inches(-1.0), Inches(4.2), Inches(4.2), RGBColor(0x3B, 0x4D, 0x61))
    _rect(9, Inches(11.7), Inches(1.0), Inches(1.1), Inches(1.1), TEAL)
    _rect(9, Inches(11.1), Inches(2.45), Inches(0.4), Inches(0.4), AMBER)
    _rect(9, Inches(12.5), Inches(2.5), Inches(0.28), Inches(0.28), CORAL)

    # Accent strips
    _rect(1, Inches(0), Inches(0), SLIDE_WIDTH, Inches(0.08), TEAL)
    _rect(1, Inches(0.9), Inches(0.95), Inches(0.12), Inches(2.05), TEAL)

    # Eyebrow label
    eb = slide.shapes.add_textbox(Inches(1.2), Inches(0.55), Inches(8), Inches(0.4))
    ep = eb.text_frame.paragraphs[0]
    ep.text = "IPO RESEARCH  •  DRHP DEEP-DIVE"
    ep.font.size = Pt(13)
    ep.font.bold = True
    ep.font.color.rgb = AMBER

    # Company name — large
    txBox = slide.shapes.add_textbox(Inches(1.2), Inches(0.95), Inches(9.5), Inches(2.4))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    comp_title = _clean_one_line(extraction.company_name or extraction.business.company_name)
    p.text = comp_title
    if len(comp_title) > 45:
        p.font.size = Pt(30)
    elif len(comp_title) > 28:
        p.font.size = Pt(38)
    else:
        p.font.size = Pt(46)
    p.font.color.rgb = WHITE
    p.font.bold = True

    p2 = tf.add_paragraph()
    p2.text = "DRHP Analysis — Industry & Business Overview"
    p2.font.size = Pt(22)
    p2.font.color.rgb = RGBColor(0x4D, 0xD0, 0xC4)  # light teal, readable on slate
    p2.space_before = Pt(8)

    p3 = tf.add_paragraph()
    p3.text = f"DRHP dated {extraction.drhp_date}" if extraction.drhp_date else ""
    p3.font.size = Pt(15)
    p3.font.color.rgb = RGBColor(0xCF, 0xD8, 0xDC)
    p3.space_before = Pt(10)

    # Offer "pills"
    offer = extraction.offer
    pills = []
    if offer.offer_type:
        pills.append(offer.offer_type)
    if offer.listing_exchanges:
        pills.append("Listing: " + " & ".join(offer.listing_exchanges))
    if offer.brlms:
        pills.append("BRLM: " + offer.brlms[0] + (" +" + str(len(offer.brlms) - 1) if len(offer.brlms) > 1 else ""))
    px = Inches(1.2)
    pill_y = Inches(3.65 if len(comp_title) > 26 else 3.45)
    for text in pills[:3]:
        w = Inches(min(4.2, 0.6 + 0.11 * len(text)))
        pill = slide.shapes.add_shape(5, px, pill_y, w, Inches(0.45))  # rounded rect
        pill.fill.solid()
        pill.fill.fore_color.rgb = RGBColor(0x3B, 0x4D, 0x61)
        pill.line.color.rgb = TEAL
        pill.line.width = Pt(1.25)
        pill.shadow.inherit = False
        ptf = pill.text_frame
        ptf.word_wrap = False
        pp = ptf.paragraphs[0]
        pp.text = text
        pp.alignment = PP_ALIGN.CENTER
        pp.font.size = Pt(12)
        pp.font.bold = True
        pp.font.color.rgb = WHITE
        px += w + Inches(0.2)

    # KPI strip
    fin = sorted(extraction.financials.years, key=lambda y: str(y.period or ""))
    kpis = []
    if fin:
        latest = fin[-1]
        if latest.revenue and latest.revenue.value is not None:
            kpis.append((f"₹{latest.revenue.value:,.0f} Cr", f"Revenue ({latest.period})", TEAL))
        if latest.pat and latest.pat.value is not None:
            kpis.append((f"₹{latest.pat.value:,.0f} Cr", f"PAT ({latest.period})", CORAL))
        if latest.ebitda_margin_pct and latest.ebitda_margin_pct.value is not None:
            kpis.append((f"{latest.ebitda_margin_pct.value:.1f}%", "EBITDA Margin", AMBER))
    if metrics.get("revenue_cagr") is not None:
        kpis.append((f"{metrics['revenue_cagr']:.1f}%", "Revenue CAGR", SOFT_GREEN))
    if offer.issue_size and offer.issue_size.value is not None:
        kpis.append((f"₹{offer.issue_size.value:,.0f} Cr", "Issue Size", PURPLE))
    elif extraction.business.total_capacity and extraction.business.total_capacity.value is not None:
        cap_lbl = f"Capacity ({_fmt_cap_unit(extraction.business.total_capacity.unit, header=True)})"
        kpis.append((f"{extraction.business.total_capacity.value:,.0f}", cap_lbl, PURPLE))
    kpis = kpis[:5]

    if kpis:
        strip_left = Inches(0.9)
        strip_w = Inches(11.55)
        gap = Inches(0.25)
        n = len(kpis)
        card_w = int((strip_w - gap * (n - 1)) / n)
        card_h = Inches(1.75)
        top = Inches(4.55)
        for i, (val, label, accent) in enumerate(kpis):
            x = strip_left + i * (card_w + gap)
            card = _rect(1, x, top, card_w, card_h, RGBColor(0x3B, 0x4D, 0x61))
            _rect(1, x, top, card_w, Inches(0.07), accent)
            ctf = card.text_frame
            ctf.word_wrap = True
            ctf.vertical_anchor = MSO_ANCHOR.MIDDLE
            cp = ctf.paragraphs[0]
            cp.text = val
            cp.alignment = PP_ALIGN.CENTER
            cp.font.size = Pt(28)
            cp.font.bold = True
            cp.font.color.rgb = WHITE
            cp2 = ctf.add_paragraph()
            cp2.text = label
            cp2.alignment = PP_ALIGN.CENTER
            cp2.font.size = Pt(13)
            cp2.font.color.rgb = RGBColor(0xCF, 0xD8, 0xDC)
            cp2.space_before = Pt(4)

    # Bottom tag
    tag = "ILLUSTRATIVE DATA — For demonstration only" if extraction.is_demo else "All figures sourced from DRHP filed with SEBI"
    _add_footnote(slide, tag)
    # Override footnote color for dark bg
    for shape in slide.shapes:
        if shape.has_text_frame:
            for para in shape.text_frame.paragraphs:
                if para.font.italic:
                    para.font.color.rgb = RGBColor(0xB0, 0xBE, 0xC5)
                    para.font.size = Pt(10)


def _slide_snapshot(prs, extraction, headlines, metrics):
    """Slide 2: Company Snapshot — 4 KPI cards + strengths."""
    fin = sorted(extraction.financials.years, key=lambda y: str(y.period or ""))
    biz = extraction.business

    kpis = []
    accents = [TEAL, CORAL, AMBER, PURPLE]
    if fin:
        latest = fin[-1]
        if latest.revenue and latest.revenue.value is not None:
            kpis.append(("Revenue", f"₹{latest.revenue.value:,.0f}", " Cr"))
        if latest.pat and latest.pat.value is not None:
            kpis.append(("PAT", f"₹{latest.pat.value:,.0f}", " Cr"))
        if latest.ebitda_margin_pct and latest.ebitda_margin_pct.value is not None:
            kpis.append(("EBITDA Margin", f"{latest.ebitda_margin_pct.value:.1f}", "%"))
    if biz.total_capacity and biz.total_capacity.value is not None and biz.total_capacity.value > 0:
        kpis.append(("Total Capacity", f"{biz.total_capacity.value:,.0f}", _fmt_cap_unit(biz.total_capacity.unit)))

    if not kpis and not biz.strengths:
        return

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_title_bar(slide, "Company Snapshot", headlines.get("snapshot", ""))

    # Layout: 4 cards across the top
    card_w = Inches(2.8)
    card_h = Inches(1.5)
    start_x = Inches(0.6)
    gap = Inches(0.35)
    top_y = Inches(1.6)

    for i, (label, val, unit) in enumerate(kpis[:4]):
        x = start_x + i * (card_w + gap)
        _add_kpi_card(slide, x, top_y, card_w, card_h, label, val, unit, accents[i % len(accents)])

    # Strengths section below
    if biz.strengths:
        txBox = slide.shapes.add_textbox(Inches(0.6), Inches(3.6), Inches(12), Inches(3.0))
        tf = txBox.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = "Key Strengths"
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = SLATE

        for idx, s in enumerate(biz.strengths[:5]):
            p2 = tf.add_paragraph()
            p2.text = f"▸  {s.value}"
            p2.font.size = Pt(12)
            p2.font.color.rgb = RGBColor(0x44, 0x44, 0x44)
            p2.space_after = Pt(6)
            p2.space_before = Pt(2)

    sp = fin[-1].revenue.source_page if (fin and fin[-1].revenue) else 0
    _add_footnote(slide, f"Source: DRHP{_fmt_page(sp)}")


def _slide_financials_chart(prs, extraction, headlines, metrics):
    """Slide 3: Revenue & PAT clustered bar chart + KPI cards."""
    years = sorted(extraction.financials.years, key=lambda y: str(y.period or ""))
    if not years:
        return

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_title_bar(slide, "Financial Summary", headlines.get("financials", ""))

    chart_data = CategoryChartData()
    chart_data.categories = [fy.period for fy in years]
    chart_data.add_series("Revenue", [fy.revenue.value if fy.revenue and fy.revenue.value is not None else 0 for fy in years])
    chart_data.add_series("EBITDA", [fy.ebitda.value if fy.ebitda and fy.ebitda.value is not None else 0 for fy in years])
    chart_data.add_series("PAT", [fy.pat.value if fy.pat and fy.pat.value is not None else 0 for fy in years])

    chart_frame = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(0.6), Inches(1.6), Inches(7.5), Inches(5.0),
        chart_data,
    )
    chart = chart_frame.chart
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False
    chart.legend.font.size = Pt(11)
    chart.legend.font.color.rgb = SLATE

    bar_colors = [TEAL, CORAL, AMBER]
    for i, color in enumerate(bar_colors):
        if i < len(chart.series):
            chart.series[i].format.fill.solid()
            chart.series[i].format.fill.fore_color.rgb = color

    chart.value_axis.has_title = True
    chart.value_axis.axis_title.text_frame.paragraphs[0].text = "₹ Crore"
    chart.value_axis.axis_title.text_frame.paragraphs[0].font.size = Pt(10)
    chart.value_axis.axis_title.text_frame.paragraphs[0].font.color.rgb = DARK_GRAY
    chart.category_axis.tick_labels.font.size = Pt(11)
    chart.value_axis.tick_labels.font.size = Pt(10)

    # KPI cards on the right
    kpi_x = Inches(8.8)
    card_w = Inches(3.5)
    card_h = Inches(1.3)
    rev_cagr = metrics.get("revenue_cagr")
    kpi_items = []
    if rev_cagr is not None:
        span = len(years) - 1
        kpi_items.append((f"Revenue CAGR ({span}yr)", f"{rev_cagr:.1f}", "%", TEAL))
    latest = years[-1]
    if latest.ebitda_margin_pct and latest.ebitda_margin_pct.value is not None:
        kpi_items.append(("EBITDA Margin", f"{latest.ebitda_margin_pct.value:.1f}", "%", CORAL))
    if latest.roe_pct and latest.roe_pct.value is not None:
        kpi_items.append(("Return on Equity", f"{latest.roe_pct.value:.1f}", "%", PURPLE))

    for i, (label, val, unit, accent) in enumerate(kpi_items):
        _add_kpi_card(slide, kpi_x, Inches(1.8) + i * Inches(1.6), card_w, card_h, label, val, unit, accent)

    sp = years[-1].revenue.source_page if years[-1].revenue else (years[0].revenue.source_page if years[0].revenue else 0)
    _add_footnote(slide, f"Source: DRHP Restated Financial Statements{_fmt_page(sp)}")


def _slide_industry_market(prs, extraction, headlines):
    """Slide 4: Industry size, CAGR, growth drivers."""
    ind = extraction.industry
    if not (ind.market_size or ind.market_cagr or ind.forecast_size or ind.growth_drivers):
        return

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_title_bar(slide, "Industry Overview", headlines.get("industry", ""))

    # 3 KPI cards across the top
    if ind.market_size and ind.market_size.value is not None:
        per = (ind.market_size.period or "").strip()
        lbl = f"Market Size ({per})" if per else "Market Size"
        _add_kpi_card(slide, Inches(0.6), Inches(1.6), Inches(3.5), Inches(1.5),
                      lbl, f"₹{ind.market_size.value:,.0f}", " Cr", TEAL)
    if ind.market_cagr and ind.market_cagr.value is not None:
        per = (ind.market_cagr.period or "").strip()
        lbl = f"CAGR ({per})" if per else "Market CAGR"
        _add_kpi_card(slide, Inches(4.5), Inches(1.6), Inches(3.5), Inches(1.5),
                      lbl, f"{ind.market_cagr.value:.1f}", "%", CORAL)
    if ind.forecast_size and ind.forecast_size.value is not None:
        per = (ind.forecast_size.period or "").strip()
        lbl = f"Forecast ({per})" if per else "Forecast Size"
        _add_kpi_card(slide, Inches(8.4), Inches(1.6), Inches(3.5), Inches(1.5),
                      lbl, f"₹{ind.forecast_size.value:,.0f}", " Cr", AMBER)

    # Growth drivers
    if ind.growth_drivers:
        txBox = slide.shapes.add_textbox(Inches(0.6), Inches(3.6), Inches(12), Inches(3.0))
        tf = txBox.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = "Key Growth Drivers"
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = SLATE

        for d in ind.growth_drivers[:5]:
            p2 = tf.add_paragraph()
            p2.text = f"▸  {d.value}"
            p2.font.size = Pt(12)
            p2.font.color.rgb = RGBColor(0x44, 0x44, 0x44)
            p2.space_after = Pt(6)

    src = ind.source_report or "DRHP Industry Overview"
    sp = ind.market_size.source_page if ind.market_size else 0
    _add_footnote(slide, f"Source: {src}{_fmt_page(sp)}")


def _group_top_slices(entries: list[tuple[str, float]], max_display: int = 6) -> list[tuple[str, float]]:
    """Keep top max_display slices by value and aggregate remainder into 'Others'."""
    if len(entries) <= max_display:
        return entries
    top = list(entries[:max_display])
    rest = sum(v for _, v in entries[max_display:])
    if rest > 0:
        top.append(("Others", round(rest, 2)))
    return top


def _slide_segments_chart(prs, extraction, headlines):
    """Slide 5: Market segments — doughnut chart + detail list (or card grid if no numeric share/size)."""
    segments = extraction.industry.segments
    if not segments:
        return

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_title_bar(slide, "Market Segments", headlines.get("segments", ""))

    has_share = any(s.share_pct and s.share_pct.value > 0 for s in segments)
    total_size = sum(s.size.value for s in segments if s.size and s.size.value > 0)

    if has_share or total_size > 0:
        if has_share:
            valued = [(s.name, s.share_pct.value, s) for s in segments if s.share_pct and s.share_pct.value > 0]
        else:
            valued = [(s.name, round(s.size.value / total_size * 100, 1), s) for s in segments if s.size and s.size.value > 0]

        MAX_DISPLAY = 6
        if len(valued) > MAX_DISPLAY:
            from app.extract.schemas import MarketSegment, CitedValue
            others_share = sum(v for _, v, _ in valued[MAX_DISPLAY:])
            others_size = sum(s.size.value for _, _, s in valued[MAX_DISPLAY:] if s.size and s.size.value > 0)
            others = MarketSegment(name="Others")
            if others_share > 0:
                others.share_pct = CitedValue(value=round(others_share, 2), unit="%")
            if others_size > 0:
                others.size = CitedValue(value=round(others_size, 2), unit="₹ Cr")
            display = valued[:MAX_DISPLAY] + [("Others", round(others_share, 2), others)]
        else:
            display = valued

        chart_data = CategoryChartData()
        chart_data.categories = [name for name, _, _ in display]
        chart_data.add_series("Share", [val for _, val, _ in display])

        chart_frame = slide.shapes.add_chart(
            XL_CHART_TYPE.DOUGHNUT,
            Inches(0.4), Inches(1.4), Inches(6.5), Inches(5.5),
            chart_data,
        )
        _style_doughnut(chart_frame.chart)

        top_y = 1.6
        step = min(0.9, 5.1 / max(len(display), 1))
        card_h = step - 0.12
        for i, (name, share_val, seg) in enumerate(display[:7]):
            y = Inches(top_y + i * step)
            card = slide.shapes.add_shape(1, Inches(7.5), y, Inches(5.2), Inches(card_h))
            card.fill.solid()
            card.fill.fore_color.rgb = WHITE
            card.line.color.rgb = LIGHT_GRAY
            card.line.width = Pt(0.5)
            card.shadow.inherit = False

            dot = slide.shapes.add_shape(1, Inches(7.7), y + Inches((card_h - 0.15) / 2), Inches(0.15), Inches(0.15))
            dot.fill.solid()
            dot.fill.fore_color.rgb = CHART_COLORS[i % len(CHART_COLORS)]
            dot.line.fill.background()
            dot.shadow.inherit = False

            tf = card.text_frame
            _style_card_tf(tf, margin_left=0.45, margin_right=0.15)
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            parts = []
            if seg.size and seg.size.value > 0:
                parts.append(f"₹{seg.size.value:,.0f} Cr")
            if share_val > 0:
                parts.append(f"{share_val:.1f}%")
            if seg.cagr and seg.cagr.value > 0:
                parts.append(f"{seg.cagr.value:.1f}% CAGR")
            p.text = f"{name}  —  {'  |  '.join(parts)}" if parts else name
            p.font.size = Pt(11)
            p.font.color.rgb = SLATE
    else:
        # No numeric share or size available — clean 2-column segment cards (no 0.0% chart)
        shown = segments[:8]
        nrows = max((len(shown) + 1) // 2, 1)
        step_y = min(1.25, 5.0 / nrows)
        card_h = min(1.05, step_y - 0.18)
        for i, seg in enumerate(shown):
            col = i % 2
            row = i // 2
            x = Inches(0.6 + col * 6.2)
            y = Inches(1.7 + row * step_y)
            card = slide.shapes.add_shape(1, x, y, Inches(5.8), Inches(card_h))
            card.fill.solid()
            card.fill.fore_color.rgb = WHITE
            card.line.color.rgb = LIGHT_GRAY
            card.line.width = Pt(0.5)
            card.shadow.inherit = False

            bar = slide.shapes.add_shape(1, x, y, Inches(0.08), Inches(card_h))
            bar.fill.solid()
            bar.fill.fore_color.rgb = CHART_COLORS[i % len(CHART_COLORS)]
            bar.line.fill.background()
            bar.shadow.inherit = False

            tf = card.text_frame
            _style_card_tf(tf, margin_left=0.25, margin_right=0.15)
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            p.text = seg.name
            p.font.size = Pt(14)
            p.font.bold = True
            p.font.color.rgb = SLATE

            p2 = tf.add_paragraph()
            p2.alignment = PP_ALIGN.LEFT
            p2.text = f"CAGR: {seg.cagr.value:.1f}%" if (seg.cagr and seg.cagr.value > 0) else "Key market segment"
            p2.font.size = Pt(11)
            p2.font.color.rgb = DARK_GRAY
            p2.space_before = Pt(3)

    _add_footnote(slide, f"Source: {extraction.industry.source_report or 'DRHP Industry Overview'}")


def _slide_competition(prs, extraction, headlines):
    """Slide 6: Competitive landscape — horizontal bar chart or competitor cards."""
    competitors = extraction.industry.competitive_landscape[:6]
    if not competitors:
        return

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_title_bar(slide, "Competitive Landscape", headlines.get("competition", ""))

    company_full = (extraction.company_name or extraction.business.company_name or "").strip()
    company_key = company_full.split()[0].lower() if company_full else ""

    def _is_target(name: str) -> bool:
        return bool(company_key and name and company_key in name.lower())

    chart_comps = [c for c in competitors if c.market_share_pct and c.market_share_pct.value > 0]
    if chart_comps:
        chart_data = CategoryChartData()
        chart_data.categories = [c.name for c in chart_comps]
        chart_data.add_series(
            "Market Share (%)",
            [c.market_share_pct.value for c in chart_comps],
        )

        chart_frame = slide.shapes.add_chart(
            XL_CHART_TYPE.BAR_CLUSTERED,
            Inches(0.6), Inches(1.5), Inches(7.0), Inches(5.4),
            chart_data,
        )
        chart = chart_frame.chart
        chart.has_legend = False
        chart.has_title = False

        # Light gridlines instead of heavy black ones
        chart.value_axis.has_major_gridlines = True
        chart.value_axis.major_gridlines.format.line.color.rgb = RGBColor(0xE3, 0xE7, 0xEB)
        chart.value_axis.format.line.fill.background()
        chart.value_axis.tick_labels.font.size = Pt(11)
        chart.value_axis.tick_labels.font.color.rgb = DARK_GRAY
        chart.category_axis.format.line.color.rgb = RGBColor(0xCF, 0xD8, 0xDC)
        chart.plots[0].gap_width = 60

        # Data labels
        plot = chart.plots[0]
        plot.has_data_labels = True
        plot.data_labels.font.size = Pt(13)
        plot.data_labels.font.color.rgb = SLATE
        plot.data_labels.font.bold = True
        plot.data_labels.number_format = '0.0"%"'
        plot.data_labels.number_format_is_linked = False
        plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END

        series = chart.series[0]
        for i, comp in enumerate(chart_comps):
            pt = series.points[i]
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = CORAL if _is_target(comp.name) else TEAL

        chart.value_axis.has_title = True
        chart.value_axis.axis_title.text_frame.paragraphs[0].text = "Market Share (%)"
        chart.value_axis.axis_title.text_frame.paragraphs[0].font.size = Pt(11)
        chart.value_axis.axis_title.text_frame.paragraphs[0].font.color.rgb = DARK_GRAY
        chart.category_axis.tick_labels.font.size = Pt(13)
        chart.category_axis.tick_labels.font.color.rgb = SLATE

        # Descriptions on the right
        txBox = slide.shapes.add_textbox(Inches(7.9), Inches(1.6), Inches(5.0), Inches(5.3))
        tf = txBox.text_frame
        tf.word_wrap = True
        first = True
        for comp in competitors:
            if comp.description:
                p = tf.paragraphs[0] if first else tf.add_paragraph()
                first = False
                p.text = f"{comp.name}"
                p.font.size = Pt(15)
                p.font.bold = True
                p.font.color.rgb = CORAL if _is_target(comp.name) else SLATE
                p2 = tf.add_paragraph()
                p2.text = comp.description
                p2.font.size = Pt(13)
                p2.font.color.rgb = RGBColor(0x45, 0x50, 0x5C)
                p2.space_after = Pt(10)
    else:
        nrows = max((len(competitors) + 1) // 2, 1)
        step_y = min(1.6, 5.0 / nrows)
        card_h = min(1.35, step_y - 0.18)
        for i, comp in enumerate(competitors):
            col = i % 2
            row = i // 2
            x = Inches(0.6 + col * 6.2)
            y = Inches(1.7 + row * step_y)
            card = slide.shapes.add_shape(1, x, y, Inches(5.8), Inches(card_h))
            card.fill.solid()
            card.fill.fore_color.rgb = WHITE
            card.line.color.rgb = LIGHT_GRAY
            card.line.width = Pt(0.5)
            card.shadow.inherit = False

            bar = slide.shapes.add_shape(1, x, y, Inches(0.08), Inches(card_h))
            bar.fill.solid()
            bar.fill.fore_color.rgb = CORAL if _is_target(comp.name) else TEAL
            bar.line.fill.background()
            bar.shadow.inherit = False

            tf = card.text_frame
            _style_card_tf(tf, margin_left=0.25, margin_right=0.15)
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            p.text = comp.name
            p.font.size = Pt(14)
            p.font.bold = True
            p.font.color.rgb = CORAL if _is_target(comp.name) else SLATE
            if comp.description:
                p2 = tf.add_paragraph()
                p2.alignment = PP_ALIGN.LEFT
                p2.text = comp.description[:140]
                p2.font.size = Pt(11)
                p2.font.color.rgb = DARK_GRAY
                p2.space_before = Pt(3)

    src = extraction.industry.source_report or "DRHP Industry Overview"
    sp = next((c.market_share_pct.source_page for c in competitors if c.market_share_pct and c.market_share_pct.source_page), 0)
    _add_footnote(slide, f"Source: {src}{_fmt_page(sp)}")


def _slide_products(prs, extraction, headlines):
    """Slide 7: Product portfolio — doughnut (or list) + brands / breakdown cards."""
    products = extraction.business.products
    brands = extraction.business.brands[:6]
    if not products and not brands:
        return

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_title_bar(slide, "Product Portfolio", headlines.get("products", ""))

    desc_by_name = {p.name: (p.description or "").strip() for p in products}
    pos_products = sorted(
        [(p.name, p.revenue_share_pct.value) for p in products if p.revenue_share_pct and p.revenue_share_pct.value > 0],
        key=lambda x: x[1],
        reverse=True,
    )
    slices: list[tuple[str, float]] = []
    if pos_products:
        slices = _group_top_slices(pos_products, 6)
        chart_data = CategoryChartData()
        chart_data.categories = [n for n, _ in slices]
        chart_data.add_series("Revenue Share", [v for _, v in slices])

        chart_frame = slide.shapes.add_chart(
            XL_CHART_TYPE.DOUGHNUT,
            Inches(0.4), Inches(1.4), Inches(6.5), Inches(5.5),
            chart_data,
        )
        _style_doughnut(chart_frame.chart)
    elif products:
        txBox = slide.shapes.add_textbox(Inches(0.6), Inches(1.6), Inches(6.3), Inches(0.4))
        p = txBox.text_frame.paragraphs[0]
        p.text = "Key Products & Categories"
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = SLATE

        shown_prods = products[:6]
        step = min(0.85, 4.6 / max(len(shown_prods), 1))
        card_h = step - 0.12
        for i, prod in enumerate(shown_prods):
            y = Inches(2.15 + i * step)
            card = slide.shapes.add_shape(1, Inches(0.6), y, Inches(6.3), Inches(card_h))
            card.fill.solid()
            card.fill.fore_color.rgb = WHITE
            card.line.color.rgb = LIGHT_GRAY
            card.line.width = Pt(0.5)
            card.shadow.inherit = False

            bar = slide.shapes.add_shape(1, Inches(0.6), y, Inches(0.08), Inches(card_h))
            bar.fill.solid()
            bar.fill.fore_color.rgb = CHART_COLORS[i % len(CHART_COLORS)]
            bar.line.fill.background()
            bar.shadow.inherit = False

            tf = card.text_frame
            _style_card_tf(tf, margin_left=0.22, margin_right=0.12)
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            p.text = prod.name
            p.font.size = Pt(13)
            p.font.bold = True
            p.font.color.rgb = SLATE

    # Right panel: Key Brands (consumer cos) or Product & Revenue Breakdown (B2B/CDMO cos)
    if brands:
        txBox = slide.shapes.add_textbox(Inches(7.5), Inches(1.6), Inches(5.2), Inches(0.4))
        tf = txBox.text_frame
        p = tf.paragraphs[0]
        p.text = "Key Brands"
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = SLATE

        avail = 4.6
        step = min(0.95, avail / len(brands))
        card_h = step - 0.12
        for i, b in enumerate(brands):
            y = Inches(2.15 + i * step)
            card = slide.shapes.add_shape(1, Inches(7.5), y, Inches(5.2), Inches(card_h))
            card.fill.solid()
            card.fill.fore_color.rgb = WHITE
            card.line.color.rgb = LIGHT_GRAY
            card.line.width = Pt(0.5)
            card.shadow.inherit = False

            bar = slide.shapes.add_shape(1, Inches(7.5), y, Inches(0.08), Inches(card_h))
            bar.fill.solid()
            bar.fill.fore_color.rgb = CHART_COLORS[i % len(CHART_COLORS)]
            bar.line.fill.background()
            bar.shadow.inherit = False

            tf = card.text_frame
            _style_card_tf(tf, margin_left=0.22, margin_right=0.12)
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            p.text = b.name
            p.font.size = Pt(13 if step >= 0.8 else 12)
            p.font.bold = True
            p.font.color.rgb = SLATE
            if b.category:
                p2 = tf.add_paragraph()
                p2.alignment = PP_ALIGN.LEFT
                p2.text = b.category
                p2.font.size = Pt(10)
                p2.font.color.rgb = DARK_GRAY
    elif slices:
        txBox = slide.shapes.add_textbox(Inches(7.5), Inches(1.6), Inches(5.2), Inches(0.4))
        tf = txBox.text_frame
        p = tf.paragraphs[0]
        p.text = "Product & Revenue Breakdown"
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = SLATE

        avail = 4.65
        step = min(0.85, avail / len(slices))
        card_h = step - 0.10
        for i, (name, share) in enumerate(slices):
            y = Inches(2.15 + i * step)
            color = CHART_COLORS[i] if i < len(CHART_COLORS) else RGBColor(0x90, 0xA4, 0xAE)
            card = slide.shapes.add_shape(1, Inches(7.5), y, Inches(5.2), Inches(card_h))
            card.fill.solid()
            card.fill.fore_color.rgb = WHITE
            card.line.color.rgb = LIGHT_GRAY
            card.line.width = Pt(0.5)
            card.shadow.inherit = False

            bar = slide.shapes.add_shape(1, Inches(7.5), y, Inches(0.08), Inches(card_h))
            bar.fill.solid()
            bar.fill.fore_color.rgb = color
            bar.line.fill.background()
            bar.shadow.inherit = False

            tf = card.text_frame
            _style_card_tf(tf, margin_left=0.22, margin_right=0.14)
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            fsize = Pt(12 if step >= 0.72 else 11)
            r1 = p.add_run()
            r1.text = f"{name}  "
            r1.font.size = fsize
            r1.font.bold = True
            r1.font.color.rgb = SLATE

            r2 = p.add_run()
            r2.text = f"—  {share:.1f}%"
            r2.font.size = fsize
            r2.font.bold = True
            r2.font.color.rgb = TEAL_DARK

            desc = desc_by_name.get(name, "")
            if desc and step >= 0.68:
                p2 = tf.add_paragraph()
                p2.alignment = PP_ALIGN.LEFT
                p2.text = desc[:85] + ("..." if len(desc) > 85 else "")
                p2.font.size = Pt(9.5)
                p2.font.color.rgb = DARK_GRAY

    sp = next((p.revenue_share_pct.source_page for p in products if p.revenue_share_pct and p.revenue_share_pct.source_page), 0)
    _add_footnote(slide, f"Source: DRHP{_fmt_page(sp)}")


def _slide_manufacturing(prs, extraction, headlines):
    """Slide 8: Manufacturing facilities + plant-wise or category-wise capacity."""
    plants = extraction.business.plants[:8]
    cat_caps = extraction.business.capacity_by_category[:6]
    if not plants and not cat_caps:
        return

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_title_bar(slide, "Manufacturing Footprint", headlines.get("manufacturing", ""))

    has_plant_cap = any(p.capacity and p.capacity.value > 0 for p in plants)
    has_plant_util = any(p.utilisation_pct and p.utilisation_pct.value > 0 for p in plants)

    def _build_table(x: float, y: float, col_widths: list[float], headers: list[str], data_rows: list[list[str]], max_h: float, left_cols: int = 1) -> float:
        nrows = len(data_rows) + 1
        ncols = len(headers)
        row_h = min(0.48, max_h / nrows)
        tbl_shape = slide.shapes.add_table(
            nrows, ncols,
            Inches(x), Inches(y), Inches(sum(col_widths)), Inches(row_h * nrows),
        )
        tbl = tbl_shape.table
        for r in range(nrows):
            tbl.rows[r].height = Inches(row_h)
        for j, w in enumerate(col_widths):
            tbl.columns[j].width = Inches(w)

        for j, h in enumerate(headers):
            c = tbl.cell(0, j)
            c.text = h
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            c.fill.solid()
            c.fill.fore_color.rgb = TEAL
            p = c.text_frame.paragraphs[0]
            p.font.size = Pt(11 if sum(col_widths) < 8 else 12)
            p.font.bold = True
            p.font.color.rgb = WHITE
            p.alignment = PP_ALIGN.LEFT if j < left_cols else PP_ALIGN.CENTER

        for i, vals in enumerate(data_rows, 1):
            for j, val in enumerate(vals):
                c = tbl.cell(i, j)
                c.text = val
                c.vertical_anchor = MSO_ANCHOR.MIDDLE
                p = c.text_frame.paragraphs[0]
                p.font.size = Pt(10.5 if sum(col_widths) < 8 else 11)
                p.font.color.rgb = SLATE
                p.alignment = PP_ALIGN.LEFT if j < left_cols else PP_ALIGN.CENTER
                if i % 2 == 0:
                    c.fill.solid()
                    c.fill.fore_color.rgb = LIGHT_GRAY

        return y + row_h * nrows

    raw_cap_unit = (
        next((c.capacity.unit for c in cat_caps if c.capacity and c.capacity.unit), None)
        or next((p.capacity.unit for p in plants if p.capacity and p.capacity.unit), None)
        or (extraction.business.total_capacity.unit if extraction.business.total_capacity else "")
    )
    cap_unit_hdr = _fmt_cap_unit(raw_cap_unit, header=True)
    cap_unit_kpi = _fmt_cap_unit(raw_cap_unit)

    if has_plant_cap or has_plant_util:
        # Mode 1: Plant-wise capacity / utilisation disclosed
        headers = ["Location", "State"]
        widths = [4.5, 4.0] if not (has_plant_cap and has_plant_util) else [3.8, 3.0]
        if has_plant_cap:
            headers.append(f"Capacity ({cap_unit_hdr})")
            widths.append(3.5 if not has_plant_util else 2.7)
        if has_plant_util:
            headers.append("Utilisation (%)")
            widths.append(3.5 if not has_plant_cap else 2.5)

        data_rows = []
        for plant in plants:
            row = [plant.location, plant.state or "—"]
            if has_plant_cap:
                row.append(f"{plant.capacity.value:,.0f}" if plant.capacity and plant.capacity.value > 0 else "—")
            if has_plant_util:
                row.append(f"{plant.utilisation_pct.value:.1f}%" if plant.utilisation_pct and plant.utilisation_pct.value > 0 else "—")
            data_rows.append(row)

        table_bottom = _build_table(0.6, 1.6, widths, headers, data_rows, max_h=3.5, left_cols=2)
    elif cat_caps:
        # Mode 2: Category-wise capacity & utilisation (e.g. Anmol / Cotec)
        table_bottom = 1.95
        if plants:
            tb_l = slide.shapes.add_textbox(Inches(0.6), Inches(1.55), Inches(5.4), Inches(0.35))
            pl_h = tb_l.text_frame.paragraphs[0]
            pl_h.text = "Manufacturing Facilities"
            pl_h.font.size = Pt(14)
            pl_h.font.bold = True
            pl_h.font.color.rgb = SLATE
            plant_rows = [[p.location, p.state or "—"] for p in plants]
            table_bottom = max(
                table_bottom,
                _build_table(0.6, 1.95, [3.2, 2.2], ["Location", "State"], plant_rows, max_h=3.3, left_cols=2),
            )

        rx, rw = (6.3, 6.4) if plants else (0.6, 12.0)
        tb_r = slide.shapes.add_textbox(Inches(rx), Inches(1.55), Inches(rw), Inches(0.35))
        cr_h = tb_r.text_frame.paragraphs[0]
        cr_h.text = "Installed Capacity by Category"
        cr_h.font.size = Pt(14)
        cr_h.font.bold = True
        cr_h.font.color.rgb = SLATE

        has_cat_util = any(c.utilisation_pct and c.utilisation_pct.value > 0 for c in cat_caps)
        if has_cat_util:
            c_headers = ["Product Category", f"Capacity ({cap_unit_hdr})", "Utilisation (%)"]
            c_widths = [2.6, 2.0, 1.8] if plants else [5.0, 3.5, 3.5]
        else:
            c_headers = ["Product Category", f"Capacity ({cap_unit_hdr})"]
            c_widths = [3.6, 2.8] if plants else [7.0, 5.0]

        cat_rows = []
        for c in cat_caps:
            r = [
                c.category,
                f"{c.capacity.value:,.0f}" if c.capacity and c.capacity.value > 0 else "—",
            ]
            if has_cat_util:
                r.append(f"{c.utilisation_pct.value:.1f}%" if c.utilisation_pct and c.utilisation_pct.value > 0 else "—")
            cat_rows.append(r)

        table_bottom = max(
            table_bottom,
            _build_table(rx, 1.95, c_widths, c_headers, cat_rows, max_h=3.0, left_cols=1),
        )
    else:
        # Mode 3: Locations-only DRHP — clean 2-column table (no empty "—" columns)
        plant_rows = [[p.location, p.state or "—"] for p in plants]
        table_bottom = _build_table(0.6, 1.6, [6.5, 5.5], ["Location", "State"], plant_rows, max_h=3.6, left_cols=2)

    # Total capacity & capacity utilisation KPI cards below
    total_cap_val = 0.0
    if extraction.business.total_capacity and extraction.business.total_capacity.value > 0:
        total_cap_val = extraction.business.total_capacity.value
    elif cat_caps:
        total_cap_val = sum(c.capacity.value for c in cat_caps if c.capacity and c.capacity.value > 0)
    elif plants:
        total_cap_val = sum(p.capacity.value for p in plants if p.capacity and p.capacity.value > 0)

    avg_util = 0.0
    plant_pairs = [(p.capacity.value, p.utilisation_pct.value) for p in plants if p.capacity and p.capacity.value > 0 and p.utilisation_pct and p.utilisation_pct.value > 0]
    cat_pairs = [(c.capacity.value, c.utilisation_pct.value) for c in cat_caps if c.capacity and c.capacity.value > 0 and c.utilisation_pct and c.utilisation_pct.value > 0]
    if plant_pairs:
        tot_w = sum(c for c, _ in plant_pairs)
        avg_util = sum(c * u for c, u in plant_pairs) / tot_w if tot_w > 0 else 0.0
    elif cat_pairs:
        tot_w = sum(c for c, _ in cat_pairs)
        avg_util = sum(c * u for c, u in cat_pairs) / tot_w if tot_w > 0 else 0.0
    else:
        utils = [
            p.utilisation_pct.value for p in plants if p.utilisation_pct and p.utilisation_pct.value > 0
        ] + [
            c.utilisation_pct.value for c in cat_caps if c.utilisation_pct and c.utilisation_pct.value > 0
        ]
        if utils:
            avg_util = sum(utils) / len(utils)

    card_top = min(Inches(table_bottom + 0.28), Inches(5.55))
    card_x = Inches(0.6)
    if total_cap_val > 0:
        _add_kpi_card(
            slide, card_x, card_top,
            Inches(4.0), Inches(1.25),
            "Total Installed Capacity",
            f"{total_cap_val:,.0f}", cap_unit_kpi, TEAL,
        )
        card_x = Inches(5.0)
    if avg_util > 0:
        _add_kpi_card(
            slide, card_x, card_top,
            Inches(4.0), Inches(1.25),
            "Avg. Capacity Utilisation",
            f"{avg_util:.1f}", "%", AMBER,
        )

    sp = next(
        (p for p in (
            [c.capacity.source_page for c in cat_caps if c.capacity and c.capacity.source_page]
            + [c.utilisation_pct.source_page for c in cat_caps if c.utilisation_pct and c.utilisation_pct.source_page]
            + [pl.capacity.source_page for pl in plants if pl.capacity and pl.capacity.source_page]
            + [extraction.business.total_capacity.source_page if extraction.business.total_capacity else 0]
        ) if p and p > 0),
        0,
    )
    _add_footnote(slide, f"Source: DRHP{_fmt_page(sp)}")


def _slide_geography(prs, extraction, headlines):
    """Slide 9: Revenue mix by geography, sales channel, and distribution reach."""
    geo_mix = next((m for m in extraction.business.revenue_mix if "geo" in (m.dimension or "").lower()), None)
    ch_mix = next((m for m in extraction.business.revenue_mix if "chan" in (m.dimension or "").lower()), None)
    geo_items = [it for it in (geo_mix.items if geo_mix else []) if it.revenue_share_pct and it.revenue_share_pct.value > 0]
    ch_items = [it for it in (ch_mix.items if ch_mix else []) if it.revenue_share_pct and it.revenue_share_pct.value > 0]
    dist = extraction.business.distribution_reach
    dist_text = dist.value.strip() if (dist and dist.value) else ""

    if not geo_items and not ch_items and not dist_text:
        return

    if geo_items and ch_items:
        subtitle = "By Geography and Channel"
    elif geo_items and dist_text:
        subtitle = "By Geography & Distribution Reach"
    elif geo_items:
        subtitle = "Revenue Breakdown by Geography"
    elif ch_items:
        subtitle = "Revenue Breakdown by Sales Channel"
    else:
        subtitle = "Distribution Network & Reach"

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_title_bar(slide, "Revenue Mix", subtitle)

    def _add_side_cards(heading: str, rows: list[tuple[str, str]]):
        txBox = slide.shapes.add_textbox(Inches(7.5), Inches(1.6), Inches(5.2), Inches(0.4))
        p = txBox.text_frame.paragraphs[0]
        p.text = heading
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = SLATE

        shown = rows[:5]
        step = min(1.0, 4.6 / max(len(shown), 1))
        card_h = step - 0.14
        for i, (title_txt, sub_txt) in enumerate(shown):
            y = Inches(2.15 + i * step)
            card = slide.shapes.add_shape(1, Inches(7.5), y, Inches(5.2), Inches(card_h))
            card.fill.solid()
            card.fill.fore_color.rgb = WHITE
            card.line.color.rgb = LIGHT_GRAY
            card.line.width = Pt(0.5)
            card.shadow.inherit = False

            bar = slide.shapes.add_shape(1, Inches(7.5), y, Inches(0.08), Inches(card_h))
            bar.fill.solid()
            bar.fill.fore_color.rgb = CHART_COLORS[i % len(CHART_COLORS)]
            bar.line.fill.background()
            bar.shadow.inherit = False

            tf2 = card.text_frame
            _style_card_tf(tf2, margin_left=0.22, margin_right=0.15)
            p2 = tf2.paragraphs[0]
            p2.alignment = PP_ALIGN.LEFT
            p2.text = f"{title_txt}  —  {sub_txt}" if sub_txt else title_txt
            p2.font.size = Pt(12 if sub_txt else 11)
            p2.font.color.rgb = SLATE

    if geo_items:
        slices = _group_top_slices([(it.name, it.revenue_share_pct.value) for it in geo_items], 6)
        chart_data = CategoryChartData()
        chart_data.categories = [n for n, _ in slices]
        chart_data.add_series("Share", [v for _, v in slices])

        chart_frame = slide.shapes.add_chart(
            XL_CHART_TYPE.DOUGHNUT,
            Inches(0.4), Inches(1.4), Inches(6.5), Inches(5.5),
            chart_data,
        )
        _style_doughnut(chart_frame.chart)

        if ch_items:
            _add_side_cards("By Sales Channel", [(it.name, f"{it.revenue_share_pct.value:.1f}%") for it in ch_items])
        else:
            side_rows = [(n, f"{v:.1f}%") for n, v in slices]
            if dist_text:
                side_rows = side_rows[:4] + [("Distribution", dist_text[:110])]
            _add_side_cards("Regional Split", side_rows)
    elif ch_items:
        slices = _group_top_slices([(it.name, it.revenue_share_pct.value) for it in ch_items], 6)
        chart_data = CategoryChartData()
        chart_data.categories = [n for n, _ in slices]
        chart_data.add_series("Share", [v for _, v in slices])

        chart_frame = slide.shapes.add_chart(
            XL_CHART_TYPE.DOUGHNUT,
            Inches(0.4), Inches(1.4), Inches(6.5), Inches(5.5),
            chart_data,
        )
        _style_doughnut(chart_frame.chart)

        side_rows = [(n, f"{v:.1f}%") for n, v in slices]
        if dist_text:
            side_rows = side_rows[:4] + [("Distribution", dist_text[:110])]
        _add_side_cards("Channel Split", side_rows)
    else:
        # Distribution reach only
        card = slide.shapes.add_shape(1, Inches(0.6), Inches(1.8), Inches(12.0), Inches(2.5))
        card.fill.solid()
        card.fill.fore_color.rgb = WHITE
        card.line.color.rgb = LIGHT_GRAY
        card.line.width = Pt(0.5)
        card.shadow.inherit = False

        bar = slide.shapes.add_shape(1, Inches(0.6), Inches(1.8), Inches(0.10), Inches(2.5))
        bar.fill.solid()
        bar.fill.fore_color.rgb = TEAL
        bar.line.fill.background()
        bar.shadow.inherit = False

        tf2 = card.text_frame
        _style_card_tf(tf2, margin_left=0.35, margin_right=0.25)
        p = tf2.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        p.text = "Distribution Network & Market Reach"
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = TEAL_DARK

        p2 = tf2.add_paragraph()
        p2.alignment = PP_ALIGN.LEFT
        p2.text = dist_text
        p2.font.size = Pt(14)
        p2.font.color.rgb = SLATE
        p2.space_before = Pt(8)

    sp = dist.source_page if dist else 0
    _add_footnote(slide, f"Source: DRHP Our Business section{_fmt_page(sp)}")


def _slide_peers(prs, extraction, headlines):
    """Slide 10: Peer comparison — styled table."""
    peers = extraction.peers.peers[:6]
    if not peers:
        return

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_title_bar(slide, "Peer Benchmarking", headlines.get("peers", ""))

    # Build rows: peers + target company
    total_rows = len(peers) + 2  # header + peers + target company
    cols = 5
    row_h = min(0.70, 3.85 / total_rows)
    tbl_shape = slide.shapes.add_table(
        total_rows, cols,
        Inches(0.6), Inches(1.7), Inches(12.1), Inches(row_h * total_rows),
    )
    table = tbl_shape.table
    # Explicit widths so the table fits within the 13.33" slide (0.6" + 12.1")
    col_widths = [Inches(4.1), Inches(2.0), Inches(2.0), Inches(2.0), Inches(2.0)]
    for j, w in enumerate(col_widths):
        table.columns[j].width = w
    for r in range(total_rows):
        table.rows[r].height = Inches(row_h)

    def _fmt(cell, size, color, bold=False, align=PP_ALIGN.CENTER):
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.15)
        p = cell.text_frame.paragraphs[0]
        p.font.size = Pt(size)
        p.font.bold = bold
        p.font.color.rgb = color
        p.alignment = align

    headers = ["Company", "Revenue (₹ Cr)", "PAT (₹ Cr)", "RoE (%)", "P/E (x)"]
    for j, h in enumerate(headers):
        cell = table.cell(0, j)
        cell.text = h
        cell.fill.solid()
        cell.fill.fore_color.rgb = TEAL
        _fmt(cell, 15, WHITE, True, PP_ALIGN.CENTER if j > 0 else PP_ALIGN.LEFT)

    for i, peer in enumerate(peers, 1):
        p_name = _clean_one_line(peer.name)
        table.cell(i, 0).text = p_name if len(p_name) <= 48 else p_name[:45].rstrip() + "..."
        table.cell(i, 1).text = f"{peer.revenue.value:,.0f}" if peer.revenue and peer.revenue.value is not None else "—"
        table.cell(i, 2).text = f"{peer.pat.value:,.0f}" if peer.pat and peer.pat.value is not None else "—"
        table.cell(i, 3).text = f"{peer.roe_pct.value:.1f}" if peer.roe_pct and peer.roe_pct.value is not None else "—"
        table.cell(i, 4).text = f"{peer.pe_ratio.value:.1f}" if peer.pe_ratio and peer.pe_ratio.value is not None else "—"
        for j in range(cols):
            cell = table.cell(i, j)
            cell.fill.solid()
            cell.fill.fore_color.rgb = WHITE if i % 2 else LIGHT_GRAY
            _fmt(cell, 14, SLATE, j == 0, PP_ALIGN.CENTER if j > 0 else PP_ALIGN.LEFT)

    # Target company row (highlighted)
    target_row = total_rows - 1
    fin = sorted(extraction.financials.years, key=lambda y: str(y.period or ""))
    company_name = _clean_one_line(extraction.company_name or extraction.business.company_name) or "Target Company"
    table.cell(target_row, 0).text = company_name if len(company_name) <= 48 else company_name[:45].rstrip() + "..."
    if fin:
        latest = fin[-1]
        table.cell(target_row, 1).text = f"{latest.revenue.value:,.0f}" if latest.revenue and latest.revenue.value is not None else "—"
        table.cell(target_row, 2).text = f"{latest.pat.value:,.0f}" if latest.pat and latest.pat.value is not None else "—"
        table.cell(target_row, 3).text = f"{latest.roe_pct.value:.1f}" if latest.roe_pct and latest.roe_pct.value is not None else "—"
        table.cell(target_row, 4).text = "Pre-IPO"

    for j in range(cols):
        cell = table.cell(target_row, j)
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor(0xE0, 0xF7, 0xFA)  # light teal highlight
        _fmt(cell, 14, TEAL_DARK, True, PP_ALIGN.CENTER if j > 0 else PP_ALIGN.LEFT)

    # Insight cards below the table
    peer_roes = [p.roe_pct.value for p in peers if p.roe_pct and p.roe_pct.value is not None]
    peer_pes = [p.pe_ratio.value for p in peers if p.pe_ratio and p.pe_ratio.value is not None]
    insights = []
    if peer_roes:
        insights.append(("Peer Avg. RoE", f"{sum(peer_roes) / len(peer_roes):.1f}", "%", PURPLE))
    short_name = company_name.split()[0] if company_name != "Target Company" else "Company"
    if fin and fin[-1].roe_pct and fin[-1].roe_pct.value is not None:
        insights.append((f"{short_name} RoE", f"{fin[-1].roe_pct.value:.1f}", "%", CORAL))
    if peer_pes:
        insights.append(("Peer Avg. P/E", f"{sum(peer_pes) / len(peer_pes):.1f}", "x", AMBER))
    card_top = min(Inches(1.7 + row_h * total_rows + 0.35), Inches(5.95))
    card_w = Inches(3.8)
    for i, (label, val, unit, accent) in enumerate(insights):
        _add_kpi_card(slide, Inches(0.6) + i * (card_w + Inches(0.35)), card_top,
                      card_w, Inches(1.1), label, val, unit, accent)

    _add_footnote(slide, f"Source: DRHP Basis for Offer Price{_fmt_page(extraction.peers.source_page)}")


def _slide_risks(prs, extraction, headlines):
    """Slide 11: Risk flags — colored severity cards."""
    risks = extraction.risks.items
    if not risks:
        return

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_title_bar(slide, "Key Risks", headlines.get("risks", ""))

    severity_order = {"high": 0, "medium": 1, "low": 2}
    severity_colors = {"high": CORAL, "medium": AMBER, "low": TEAL}
    risks_sorted = sorted(risks, key=lambda r: severity_order.get(r.severity, 3))

    top_y = Inches(1.6)
    for i, risk in enumerate(risks_sorted[:6]):
        color = severity_colors.get(risk.severity, MID_GRAY)
        y = top_y + i * Inches(0.9)
        card = slide.shapes.add_shape(1, Inches(0.6), y, Inches(12), Inches(0.75))
        card.fill.solid()
        card.fill.fore_color.rgb = WHITE
        card.line.color.rgb = LIGHT_GRAY
        card.line.width = Pt(0.5)
        card.shadow.inherit = False

        # Severity color bar on left
        bar = slide.shapes.add_shape(1, Inches(0.6), y, Inches(0.08), Inches(0.75))
        bar.fill.solid()
        bar.fill.fore_color.rgb = color
        bar.line.fill.background()
        bar.shadow.inherit = False

        tf = card.text_frame
        _style_card_tf(tf, margin_left=0.22, margin_right=0.15)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        severity_label = (risk.severity or "medium").upper()
        desc = (risk.description or "").strip()
        if len(desc) > 195:
            desc = desc[:192].rstrip() + "..."
        p.text = f"[{severity_label}]  {risk.category}  —  {desc}"
        p.font.size = Pt(11)
        p.font.color.rgb = SLATE

    _add_footnote(slide, "Source: DRHP Risk Factors section")


def _slide_strategies(prs, extraction, headlines):
    """Slide 12: Growth strategy — numbered cards with clean circle/text separation."""
    strategies = extraction.business.strategies[:5]
    if not strategies:
        return

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_title_bar(slide, "Growth Strategy", headlines.get("strengths", ""))

    avail = 5.1
    step = min(1.15, avail / len(strategies))
    card_h = step - 0.15
    top_y = 1.6

    for i, s in enumerate(strategies):
        y = Inches(top_y + i * step)
        card = slide.shapes.add_shape(1, Inches(0.6), y, Inches(12.0), Inches(card_h))
        card.fill.solid()
        card.fill.fore_color.rgb = WHITE
        card.line.color.rgb = LIGHT_GRAY
        card.line.width = Pt(0.5)
        card.shadow.inherit = False

        # Number circle (centered vertically inside the card)
        num = slide.shapes.add_shape(
            9,  # oval
            Inches(0.85), y + Inches((card_h - 0.5) / 2),
            Inches(0.5), Inches(0.5),
        )
        num.fill.solid()
        num.fill.fore_color.rgb = CHART_COLORS[i % len(CHART_COLORS)]
        num.line.fill.background()
        num.shadow.inherit = False
        ntf = num.text_frame
        ntf.vertical_anchor = MSO_ANCHOR.MIDDLE
        ntf.margin_left = 0
        ntf.margin_right = 0
        ntf.margin_top = 0
        ntf.margin_bottom = 0
        np = ntf.paragraphs[0]
        np.text = str(i + 1)
        np.font.size = Pt(16)
        np.font.bold = True
        np.font.color.rgb = WHITE
        np.alignment = PP_ALIGN.CENTER

        # Dedicated textbox strictly to the right of the number circle (zero overlap)
        tb = slide.shapes.add_textbox(Inches(1.55), y + Inches(0.06), Inches(10.85), Inches(card_h - 0.12))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = 0
        tf.margin_right = 0
        tf.margin_top = 0
        tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        p.text = s.value
        p.font.size = Pt(13)
        p.font.color.rgb = SLATE

        if s.source_page and s.source_page > 0:
            p2 = tf.add_paragraph()
            p2.alignment = PP_ALIGN.LEFT
            p2.text = f"Source: DRHP p.{s.source_page}"
            p2.font.size = Pt(9)
            p2.font.color.rgb = MID_GRAY
            p2.font.italic = True
            p2.space_before = Pt(3)


def _slide_offer(prs, extraction, headlines):
    """Slide 13: Offer structure — card-based layout."""
    offer = extraction.offer

    def _clean(val: str) -> str:
        s = (val or "").strip()
        return "" if s.lower() in ("", "not disclosed", "n/a", "na", "none", "-") else s

    details = []
    if _clean(offer.offer_type):
        details.append(("Offer Type", _clean(offer.offer_type), TEAL))
    if offer.issue_size and offer.issue_size.value > 0:
        details.append(("Issue Size", f"₹{offer.issue_size.value:,.0f} Cr", CORAL))
    if offer.face_value and offer.face_value.value > 0:
        details.append(("Face Value", f"₹{offer.face_value.value:.0f}", AMBER))
    if offer.listing_exchanges:
        ex_str = _clean(", ".join(x for x in offer.listing_exchanges if _clean(x)))
        if ex_str:
            details.append(("Listing", ex_str, PURPLE))
    if offer.brlms:
        brlm_str = _clean(", ".join(x for x in offer.brlms if _clean(x)))
        if brlm_str:
            details.append(("BRLMs", brlm_str, TEAL))
    if _clean(offer.registrar):
        details.append(("Registrar", _clean(offer.registrar), SKY_BLUE))
    if offer.selling_shareholders:
        sh_str = _clean(", ".join(x for x in offer.selling_shareholders if _clean(x)))
        if sh_str:
            details.append(("Selling Shareholders", sh_str, CORAL))

    if not details:
        return

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_title_bar(slide, "Offer Structure", "")

    # 2-column card layout (max 8 cards -> 4 rows)
    col_w = Inches(5.8)
    card_h = Inches(0.85)
    gap_x = Inches(0.4)
    top_y = Inches(1.6)

    for i, (label, val, accent) in enumerate(details[:8]):
        col = i % 2
        row = i // 2
        x = Inches(0.6) + col * (col_w + gap_x)
        y = top_y + row * Inches(1.0)

        card = slide.shapes.add_shape(1, x, y, col_w, card_h)
        card.fill.solid()
        card.fill.fore_color.rgb = WHITE
        card.line.color.rgb = LIGHT_GRAY
        card.line.width = Pt(0.5)
        card.shadow.inherit = False

        # Accent bar
        bar = slide.shapes.add_shape(1, x, y, Inches(0.08), card_h)
        bar.fill.solid()
        bar.fill.fore_color.rgb = accent
        bar.line.fill.background()
        bar.shadow.inherit = False

        tf = card.text_frame
        _style_card_tf(tf, margin_left=0.22, margin_right=0.15)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT

        run1 = p.add_run()
        run1.text = f"{label}:  "
        run1.font.size = Pt(11)
        run1.font.bold = True
        run1.font.color.rgb = DARK_GRAY

        run2 = p.add_run()
        run2.text = val
        run2.font.size = Pt(12)
        run2.font.color.rgb = SLATE

    sp = offer.issue_size.source_page if offer.issue_size else 0
    _add_footnote(slide, f"Source: DRHP The Offer{_fmt_page(sp)}")


def _slide_disclaimer(prs, extraction):
    """Slide 14: Disclaimer — dark closing slide."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    bg = slide.shapes.add_shape(1, Inches(0), Inches(0), SLIDE_WIDTH, SLIDE_HEIGHT)
    bg.fill.solid()
    bg.fill.fore_color.rgb = SLATE
    bg.line.fill.background()

    # Teal accent strip
    strip = slide.shapes.add_shape(1, Inches(0), Inches(0), SLIDE_WIDTH, Inches(0.08))
    strip.fill.solid()
    strip.fill.fore_color.rgb = TEAL
    strip.line.fill.background()

    txBox = slide.shapes.add_textbox(Inches(1.5), Inches(2.0), Inches(10), Inches(3.5))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "Disclaimer"
    p.font.size = Pt(32)
    p.font.color.rgb = TEAL
    p.font.bold = True

    p2 = tf.add_paragraph()
    if extraction.is_demo:
        p2.text = (
            "This presentation contains ILLUSTRATIVE data for demonstration purposes only. "
            "All figures are approximate and clearly marked as such. "
            "This is not investment advice. Please refer to the actual DRHP filed with SEBI "
            "for authoritative information."
        )
    else:
        p2.text = (
            "This presentation has been generated from the Draft Red Herring Prospectus filed with SEBI. "
            "All figures are sourced with page references. "
            "This is not investment advice. Users should independently verify all data points."
        )
    p2.font.size = Pt(14)
    p2.font.color.rgb = RGBColor(0xCC, 0xCC, 0xCC)
    p2.space_before = Pt(24)


# ---------------------------------------------------------------------------
# Main builder
# ---------------------------------------------------------------------------

def build_deck(extraction: DRHPExtraction, output_path: Path) -> Path:
    """Build the full PowerPoint deck with crash guards on every slide."""
    import logging
    logger = logging.getLogger(__name__)

    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT

    metrics = compute_metrics(extraction)
    headlines = generate_headlines(extraction, metrics)

    slide_builders = [
        ("Cover", lambda: _slide_cover(prs, extraction, headlines, metrics)),
        ("Snapshot", lambda: _slide_snapshot(prs, extraction, headlines, metrics)),
        ("Financials", lambda: _slide_financials_chart(prs, extraction, headlines, metrics)),
        ("Industry", lambda: _slide_industry_market(prs, extraction, headlines)),
        ("Segments", lambda: _slide_segments_chart(prs, extraction, headlines)),
        ("Competition", lambda: _slide_competition(prs, extraction, headlines)),
        ("Products", lambda: _slide_products(prs, extraction, headlines)),
        ("Manufacturing", lambda: _slide_manufacturing(prs, extraction, headlines)),
        ("Geography", lambda: _slide_geography(prs, extraction, headlines)),
        ("Peers", lambda: _slide_peers(prs, extraction, headlines)),
        ("Risks", lambda: _slide_risks(prs, extraction, headlines)),
        ("Strategies", lambda: _slide_strategies(prs, extraction, headlines)),
        ("Offer", lambda: _slide_offer(prs, extraction, headlines)),
        ("Disclaimer", lambda: _slide_disclaimer(prs, extraction)),
    ]

    for name, builder in slide_builders:
        try:
            builder()
        except Exception as e:
            logger.error("  ⚠ Slide '%s' failed: %s — adding placeholder", name, e)
            # Add a placeholder slide with error message
            slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
            _add_title_bar(slide, f"{name} — Data Unavailable",
                          f"This slide could not be rendered: {str(e)[:100]}")

    prs.save(str(output_path))
    return output_path

