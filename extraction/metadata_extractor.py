import re
import fitz
from pathlib import Path


def extract_paper_metadata(pdf_path: Path) -> dict:
    """Extract basic bibliographic metadata from PDF properties and page 1 text."""
    doc = fitz.open(pdf_path)
    try:
        meta = doc.metadata or {}
        first_page_text = doc[0].get_text("text") if len(doc) > 0 else ""

        # Attempt DOI extraction from page 1
        doi_match = re.search(r"\b10\.\d{4,9}/[-._;()/:A-Za-z0-9]+\b", first_page_text)
        doi = doi_match.group(0).rstrip(".") if doi_match else None

        # Attempt year extraction from filename (e.g., Cederberg_2022) or metadata
        year_match = re.search(r"(19|20)\d{2}", pdf_path.stem) or re.search(
            r"(19|20)\d{2}", meta.get("creationDate", "")
        )
        year = int(year_match.group(0)) if year_match else None

        return {
            "paper_id": pdf_path.stem,
            "title": meta.get("title") or None,
            "authors": meta.get("author") or None,
            "year": year,
            "doi": doi,
            "page_count": len(doc),
            "page_1_header_text": first_page_text[:1500],
        }
    finally:
        doc.close()