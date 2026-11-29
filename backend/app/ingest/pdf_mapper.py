"""
PDF Mapper — Stage 1 of the DRHP-to-Deck pipeline.

Reads a DRHP PDF with PyMuPDF, finds the page offset between printed
and PDF page numbers, locates section boundaries, and extracts text
for each section.
"""

from __future__ import annotations
import re
from dataclasses import dataclass, field
from pathlib import Path
import fitz  # PyMuPDF


# ---------------------------------------------------------------------------
# Section definitions
# ---------------------------------------------------------------------------

KNOWN_SECTIONS = [
    "RISK FACTORS",
    "THE OFFER",
    "SUMMARY OF RESTATED CONSOLIDATED FINANCIAL STATEMENTS",
    "SUMMARY OF CONTINGENT LIABILITIES",
    "SUMMARY OF RELATED PARTY TRANSACTIONS",
    "GENERAL INFORMATION",
    "CAPITAL STRUCTURE",
    "OBJECTS OF THE OFFER",
    "BASIS FOR OFFER PRICE",
    "STATEMENT OF POSSIBLE SPECIAL TAX BENEFITS",
    "INDUSTRY OVERVIEW",
    "OUR BUSINESS",
    "KEY REGULATIONS AND POLICIES",
    "HISTORY AND CERTAIN CORPORATE MATTERS",
    "OUR MANAGEMENT",
    "FINANCIAL INFORMATION",
]


@dataclass
class SectionRange:
    """A located section in the DRHP."""
    name: str
    printed_start: int              # first printed page
    printed_end: int                # last printed page (exclusive)
    pdf_start: int = 0              # first PDF page index (0-based)
    pdf_end: int = 0                # last PDF page index (exclusive)


@dataclass
class DRHPMap:
    """The result of mapping a DRHP PDF."""
    filepath: str
    total_pages: int
    page_offset: int                # pdf_index = printed_page + offset - 1
    sections: dict[str, SectionRange] = field(default_factory=dict)


# ---------------------------------------------------------------------------
# Mapper
# ---------------------------------------------------------------------------

class PDFMapper:
    """Reads a DRHP PDF and builds a section map."""

    def __init__(self, pdf_path: str | Path):
        self.pdf_path = str(pdf_path)
        self.doc: fitz.Document = fitz.open(self.pdf_path)
        self.total_pages: int = len(self.doc)
        self._page_offset: int | None = None

    def close(self):
        self.doc.close()

    # ----- Page offset detection -----

    def detect_page_offset(self) -> int:
        """
        Find the offset between printed page numbers and PDF page indices.
        Uses consensus voting across multiple pages for reliability.
        """
        if self._page_offset is not None:
            return self._page_offset

        candidates = []

        # Strategy 1: Look for standalone page numbers on pages 3-25
        for pdf_idx in range(3, min(30, self.total_pages)):
            text = self.doc[pdf_idx].get_text().strip()
            lines = [l.strip() for l in text.split('\n') if l.strip()]
            if not lines:
                continue

            for candidate_line in [lines[0], lines[-1]]:
                match = re.match(r'^(\d{1,3})$', candidate_line)
                if match:
                    printed = int(match.group(1))
                    if 1 <= printed <= 300:  # sanity check
                        offset = pdf_idx - printed + 1
                        if 0 <= offset <= 20:  # reasonable offset range
                            candidates.append(offset)

        # Strategy 2: Cross-validate with TOC
        toc_entries = self._parse_toc_from_text()
        if toc_entries:
            for section_name, printed_page in list(toc_entries.items())[:5]:
                # Search for this section heading in nearby PDF pages
                for pdf_idx in range(max(0, printed_page - 2), min(self.total_pages, printed_page + 15)):
                    page_text = self.doc[pdf_idx].get_text().upper()
                    if section_name in page_text:
                        offset = pdf_idx - printed_page + 1
                        if 0 <= offset <= 20:
                            candidates.append(offset)
                        break

        if candidates:
            # Use most common offset (consensus)
            from collections import Counter
            most_common = Counter(candidates).most_common(1)[0][0]
            self._page_offset = most_common
        else:
            # Fallback
            self._page_offset = 4

        return self._page_offset

    def printed_to_pdf(self, printed_page: int) -> int:
        """Convert a printed page number to a PDF page index (0-based)."""
        offset = self.detect_page_offset()
        return printed_page + offset - 1

    def pdf_to_printed(self, pdf_index: int) -> int:
        """Convert a PDF page index (0-based) to a printed page number."""
        offset = self.detect_page_offset()
        return pdf_index - offset + 1

    # ----- Section finding -----

    def _parse_toc_from_text(self) -> dict[str, int]:
        """
        Parse the Table of Contents page(s) to find section -> printed page.

        Returns a dict: section_name -> printed_page.
        """
        sections_found: dict[str, int] = {}

        # TOC is usually within the first 8 pages
        toc_text = ""
        for i in range(min(8, self.total_pages)):
            page_text = self.doc[i].get_text()
            if "TABLE OF CONTENTS" in page_text.upper() or sections_found:
                toc_text += page_text + "\n"

        # Pattern: SECTION_NAME followed by dots and a page number
        # e.g. "INDUSTRY OVERVIEW ................... 121"
        pattern = re.compile(
            r'([A-Z][A-Z\s,&\-\'()]+?)\s*\.{2,}\s*(\d{1,3})',
            re.MULTILINE
        )

        for match in pattern.finditer(toc_text):
            name = match.group(1).strip()
            page = int(match.group(2))
            # Normalize
            name_upper = name.upper().strip()
            sections_found[name_upper] = page

        return sections_found

    def build_section_map(self) -> DRHPMap:
        """Build a complete section map from the DRHP."""
        offset = self.detect_page_offset()
        toc_entries = self._parse_toc_from_text()

        # Sort by page number
        sorted_entries = sorted(toc_entries.items(), key=lambda x: x[1])

        sections: dict[str, SectionRange] = {}
        for i, (name, start_page) in enumerate(sorted_entries):
            # End page = start of next section (or end of doc)
            if i + 1 < len(sorted_entries):
                end_page = sorted_entries[i + 1][1]
            else:
                end_page = self.pdf_to_printed(self.total_pages)

            pdf_start = self.printed_to_pdf(start_page)
            pdf_end = self.printed_to_pdf(end_page)

            sections[name] = SectionRange(
                name=name,
                printed_start=start_page,
                printed_end=end_page,
                pdf_start=max(0, pdf_start),
                pdf_end=min(self.total_pages, pdf_end),
            )

        return DRHPMap(
            filepath=self.pdf_path,
            total_pages=self.total_pages,
            page_offset=offset,
            sections=sections,
        )

    # ----- Text extraction -----

    def get_section_text(self, section_name: str, drhp_map: DRHPMap) -> str:
        """Extract full text for a section."""
        # Try exact match first, then partial match
        key = section_name.upper().strip()
        sec = drhp_map.sections.get(key)

        if sec is None:
            # Partial match
            for k, v in drhp_map.sections.items():
                if key in k or k in key:
                    sec = v
                    break

        if sec is None:
            return ""

        pages_text = []
        for pdf_idx in range(sec.pdf_start, sec.pdf_end):
            if 0 <= pdf_idx < self.total_pages:
                page = self.doc[pdf_idx]
                printed_num = self.pdf_to_printed(pdf_idx)
                text = page.get_text()
                pages_text.append(f"[PAGE {printed_num}]\n{text}")

        return "\n\n".join(pages_text)

    def get_page_text(self, printed_page: int) -> str:
        """Get text of a single page by its printed page number."""
        pdf_idx = self.printed_to_pdf(printed_page)
        if 0 <= pdf_idx < self.total_pages:
            return self.doc[pdf_idx].get_text()
        return ""

    def get_page_text_by_index(self, pdf_index: int) -> str:
        """Get text of a single page by its raw PDF page index (0-based)."""
        if 0 <= pdf_index < self.total_pages:
            return self.doc[pdf_index].get_text()
        return ""

    def get_pages_text(self, start_printed: int, end_printed: int) -> str:
        """Get text from a range of printed pages (inclusive)."""
        pages = []
        for p in range(start_printed, end_printed + 1):
            pdf_idx = self.printed_to_pdf(p)
            if 0 <= pdf_idx < self.total_pages:
                text = self.doc[pdf_idx].get_text()
                pages.append(f"[PAGE {p}]\n{text}")
        return "\n\n".join(pages)


# ---------------------------------------------------------------------------
# Convenience function
# ---------------------------------------------------------------------------

def map_drhp(pdf_path: str | Path) -> tuple[PDFMapper, DRHPMap]:
    """Open a DRHP PDF and return the mapper and its section map."""
    mapper = PDFMapper(pdf_path)
    drhp_map = mapper.build_section_map()
    return mapper, drhp_map


_COMPANY_BLACKLIST = (
    "bse limited", "national stock exchange", "nse", "sebi",
    "securities and exchange board", "book running", "lead manager",
    "registrar", "link intime", "kfin", "bigshare", "mufg",
    "book building", "book built", "depository", "cdsl", "nsdl",
    "icici", "axis capital", "kotak", "motilal", "iifl", "sbi capital",
    "jm financial", "hdfc bank", "yes securities", "dam capital",
    "nuvama", "jefferies", "citigroup", "morgan stanley",
    "goldman sachs", "avendus",
    "draft red herring", "red herring prospectus",
)

_MINOR_WORDS = {"of", "and", "the", "in", "for"}


def _clean_company_title(name: str) -> str:
    """Collapse whitespace and convert ALL-CAPS legal names cleanly."""
    collapsed = " ".join((name or "").split())
    if not collapsed or not collapsed.isupper():
        return collapsed
    words = collapsed.split(" ")
    out = []
    for idx, w in enumerate(words):
        low = w.lower()
        if idx > 0 and low in _MINOR_WORDS:
            out.append(low)
        elif len(w) <= 2:
            out.append(w)
        else:
            out.append(w.capitalize())
    return " ".join(out)


def _is_valid_issuer_name(candidate: str) -> bool:
    low = candidate.lower()
    if any(bad in low for bad in _COMPANY_BLACKLIST):
        return False
    if "private limited" in low:
        return False
    return 6 <= len(candidate) <= 95


def detect_company_name(mapper: PDFMapper, drhp_map: DRHPMap | None = None) -> str:
    """Detect issuer legal name from DRHP cover pages line by line (never cross-line)."""
    page_limit = min(4, mapper.total_pages)
    exact_pat = re.compile(r"^[A-Z][A-Za-z0-9 &.,'-]{3,85}\b(?:LIMITED|Limited|LTD\.?|Ltd\.?)$")
    inline_pat = re.compile(r"([A-Z][A-Za-z0-9 \t&.'-]{3,85}\b(?:Limited|LIMITED|Ltd\.?|LTD\.?))")

    # Pass 1: Standalone full line ending with Limited / Ltd (preferred cover heading)
    for pi in range(page_limit):
        for raw_line in mapper.doc[pi].get_text().splitlines():
            line = " ".join(raw_line.split())
            if exact_pat.match(line) and _is_valid_issuer_name(line):
                return _clean_company_title(line)

    # Pass 2: Single-line match (spaces/tabs only, never newlines)
    for pi in range(page_limit):
        for raw_line in mapper.doc[pi].get_text().splitlines():
            line = " ".join(raw_line.split())
            for m in inline_pat.finditer(line):
                cand = " ".join(m.group(1).split())
                if _is_valid_issuer_name(cand):
                    return _clean_company_title(cand)

    return "Company Name"
