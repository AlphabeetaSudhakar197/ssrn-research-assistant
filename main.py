import os
from typing import Any, Dict, Optional
from io import BytesIO

import requests
from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse
from pydantic import BaseModel, Field
from openpyxl import Workbook
from docx import Document

APP_NAME = "SSRN Research Assistant"
APIFY_TOKEN = os.getenv("APIFY_API_TOKEN", "")
SERPAPI_KEY = os.getenv("SERPAPI_API_KEY", "")
APIFY_ACTOR = os.getenv("APIFY_ACTOR_ID", "dadhalfdev~ssrn-scraper")

app = FastAPI(title=APP_NAME, version="0.3.0")
app.add_middleware(CORSMiddleware, allow_origins=["*"], allow_credentials=False,
                   allow_methods=["*"], allow_headers=["*"])

class SearchRequest(BaseModel):
    query: str = Field(..., min_length=2)
    year_from: Optional[int] = None
    year_to: Optional[int] = None
    limit: int = Field(10, ge=1, le=50)

def normalize_paper(p: Dict[str, Any], source: str) -> Dict[str, Any]:
    authors = p.get("authors") or p.get("author") or p.get("creator") or ""
    if isinstance(authors, list):
        authors = ", ".join(str(x.get("name", x)) if isinstance(x, dict) else str(x) for x in authors)
    year = p.get("year") or p.get("published") or p.get("publication_year")
    if isinstance(year, str) and len(year) >= 4:
        year = year[:4]
    try:
        year = int(year) if year else None
    except (TypeError, ValueError):
        year = None
    return {
        "title": str(p.get("title") or p.get("name") or p.get("paper_title") or ""),
        "authors": str(authors),
        "year": year,
        "abstract": str(p.get("abstract") or p.get("description") or p.get("summary") or ""),
        "doi": p.get("doi") or "",
        "url": p.get("url") or p.get("link") or p.get("paper_url") or "",
        "source": source
    }

@app.get("/")
def root():
    return {"status": "ok", "service": APP_NAME, "version": "0.3.0"}

@app.get("/health")
def health():
    return {"status": "healthy", "apify_configured": bool(APIFY_TOKEN),
            "serpapi_configured": bool(SERPAPI_KEY)}

def search_scholar(query: str, limit: int, year_from=None, year_to=None):
    if not SERPAPI_KEY:
        return []
    params = {"engine": "google_scholar", "q": query, "api_key": SERPAPI_KEY,
              "hl": "en", "num": min(limit, 20)}
    if year_from: params["as_ylo"] = year_from
    if year_to: params["as_yhi"] = year_to
    r = requests.get("https://serpapi.com/search.json", params=params, timeout=45)
    r.raise_for_status()
    return [normalize_paper(x, "Google Scholar") for x in r.json().get("organic_results", [])]

def search_crossref(query: str, limit: int):
    r = requests.get("https://api.crossref.org/works", params={"query": query, "rows": limit},
        headers={"User-Agent": "SSRNResearchAssistant/0.3 (academic research)"}, timeout=45)
    r.raise_for_status()
    out = []
    for x in r.json().get("message", {}).get("items", []):
        title = (x.get("title") or [""])[0]
        authors = [" ".join(filter(None, [a.get("given"), a.get("family")])) for a in x.get("author", [])]
        pub = x.get("published-print") or x.get("published-online") or {}
        parts = pub.get("date-parts", [[None]])
        year = parts[0][0] if parts and parts[0] else None
        out.append(normalize_paper({"title": title, "authors": authors, "year": year,
            "abstract": x.get("abstract", ""), "doi": x.get("DOI", ""), "url": x.get("URL", "")}, "Crossref"))
    return out

def search_openalex(query: str, limit: int):
    r = requests.get("https://api.openalex.org/works",
                     params={"search": query, "per-page": limit}, timeout=45)
    r.raise_for_status()
    out = []
    for x in r.json().get("results", []):
        authors = [a.get("author", {}).get("display_name", "") for a in x.get("authorships", [])]
        location = x.get("primary_location") or {}
        out.append(normalize_paper({"title": x.get("title"), "authors": authors,
            "year": x.get("publication_year"), "doi": x.get("doi") or "",
            "url": location.get("landing_page_url") or x.get("id", "")}, "OpenAlex"))
    return out

def search_ssrn(query: str, limit: int):
    if not APIFY_TOKEN:
        return []
    # Verified from the user's Apify Input form: Input URL, Keyword, Subject/network, Maximum results.
    # The API field names are input_url, query, subject, max_results.
    # Omit subject to retain the actor's default "All subjects".
    actor_input = {"input_url": "", "query": query, "max_results": min(limit, 50)}
    endpoint = f"https://api.apify.com/v2/acts/{APIFY_ACTOR}/run-sync-get-dataset-items"
    r = requests.post(endpoint, params={"token": APIFY_TOKEN, "format": "json", "clean": "true"},
                      json=actor_input, timeout=180)
    r.raise_for_status()
    items = r.json()
    if isinstance(items, dict):
        items = items.get("items", [])
    return [normalize_paper(x, "SSRN (Apify)") for x in items[:limit] if isinstance(x, dict)]

@app.post("/search")
def search(req: SearchRequest):
    papers, errors = [], []
    sources = [
        ("Google Scholar", lambda: search_scholar(req.query, req.limit, req.year_from, req.year_to)),
        ("Crossref", lambda: search_crossref(req.query, req.limit)),
        ("OpenAlex", lambda: search_openalex(req.query, req.limit)),
        ("SSRN", lambda: search_ssrn(req.query, req.limit)),
    ]
    for name, fn in sources:
        try:
            papers.extend(fn())
        except Exception as e:
            errors.append({"source": name, "error": str(e)[:300]})
    seen, unique = set(), []
    for p in papers:
        key = (p.get("doi") or p.get("title", "").strip().lower())
        if key and key not in seen:
            seen.add(key)
            unique.append(p)
    return {"query": req.query, "count": len(unique), "papers": unique[:req.limit * 4],
            "source_errors": errors}

@app.post("/export/excel")
def export_excel(payload: Dict[str, Any]):
    wb = Workbook()
    ws = wb.active
    ws.title = "Literature Matrix"
    ws.append(["Title", "Authors", "Year", "Abstract", "DOI", "URL", "Source"])
    for p in payload.get("papers", []):
        ws.append([p.get(k, "") for k in ["title", "authors", "year", "abstract", "doi", "url", "source"]])
    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    return StreamingResponse(bio, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="literature-review-matrix.xlsx"'})

@app.post("/export/word")
def export_word(payload: Dict[str, Any]):
    doc = Document()
    doc.add_heading("Literature Review Matrix", 0)
    doc.add_paragraph("Generated by SSRN Research Assistant")
    for i, p in enumerate(payload.get("papers", []), 1):
        doc.add_heading(f"{i}. {p.get('title') or 'Untitled paper'}", level=2)
        doc.add_paragraph(f"Authors: {p.get('authors', '')}")
        doc.add_paragraph(f"Year: {p.get('year', '')} | Source: {p.get('source', '')}")
        if p.get("doi"): doc.add_paragraph(f"DOI: {p['doi']}")
        if p.get("url"): doc.add_paragraph(f"URL: {p['url']}")
        if p.get("abstract"): doc.add_paragraph(f"Abstract: {p['abstract']}")
    bio = BytesIO()
    doc.save(bio)
    bio.seek(0)
    return StreamingResponse(bio, media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": 'attachment; filename="literature-review.docx"'})
