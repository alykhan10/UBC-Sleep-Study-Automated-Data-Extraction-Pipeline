import html
import re
import unicodedata
from pathlib import Path
import fitz
import requests

DOI_RE = re.compile(r"\b(10\.\d{4,9}/[-._;()/:A-Za-z0-9]+)\b")
HTML_TAG_RE = re.compile(r"<[^>]+>")


def _clean_text(text: str) -> str:
    text = html.unescape(HTML_TAG_RE.sub("", text))
    text = unicodedata.normalize("NFKC", text)
    return re.sub(r"\s+", " ", text).strip()


def _extract_doi_from_pdf(doc: fitz.Document) -> str:
    """Find the paper's DOI from PDF metadata or the first two pages."""
    pdf_meta = doc.metadata or {}
    for val in pdf_meta.values():
        if isinstance(val, str):
            m = DOI_RE.search(val)
            if m:
                return m.group(1).rstrip(".,;)")

    for page_idx in range(min(2, len(doc))):
        text = unicodedata.normalize("NFKC", doc[page_idx].get_text("text"))
        # Rejoin DOIs broken across line wraps (e.g., '10.1038/\ns41467-024-46019-y')
        text_joined = re.sub(r"(10\.\d{4,9}/)\s+", r"\1", text)
        m = DOI_RE.search(text_joined)
        if m:
            return m.group(1).rstrip(".,;)")

    return ""


def _fetch_crossref_metadata(doi: str, timeout: float = 10.0) -> dict:
    """Query the public Crossref REST API for canonical title, authors, and publication year."""
    url = f"https://api.crossref.org/works/{doi}"
    headers = {
        "User-Agent": "SleepStudiesExtractor/1.0 (mailto:researcher@example.org)"
    }
    resp = requests.get(url, headers=headers, timeout=timeout)
    resp.raise_for_status()
    msg = resp.json().get("message", {})

    titles = msg.get("title") or []
    title = _clean_text(titles[0]) if titles else ""

    author_list: list[str] = []
    for author in msg.get("author") or []:
        given = _clean_text(author.get("given", ""))
        family = _clean_text(author.get("family", ""))
        name = _clean_text(author.get("name", ""))
        full_name = f"{given} {family}".strip() if (given or family) else name
        if full_name:
            author_list.append(full_name)
    authors = ", ".join(author_list)

    year: int | str = ""
    for date_key in ("published", "published-print", "published-online", "issued"):
        date_parts = (msg.get(date_key) or {}).get("date-parts")
        if date_parts and date_parts[0] and date_parts[0][0]:
            year = int(date_parts[0][0])
            break

    return {
        "title": title,
        "authors": authors,
        "year": year,
    }


def extract_paper_metadata(pdf_path: Path) -> dict:
    """Extract paper_id, title, authors, year, doi, and page_count using PDF DOI + Crossref API."""
    doc = fitz.open(pdf_path)
    try:
        page_count = len(doc)
        doi = _extract_doi_from_pdf(doc)
    finally:
        doc.close()

    title = ""
    authors = ""
    year: int | str = ""

    if doi:
        try:
            cr = _fetch_crossref_metadata(doi)
            title = cr["title"]
            authors = cr["authors"]
            year = cr["year"]
        except Exception:
            pass

    return {
        "paper_id": pdf_path.stem,
        "title": title,
        "authors": authors,
        "year": year,
        "doi": doi,
        "page_count": page_count,
    }