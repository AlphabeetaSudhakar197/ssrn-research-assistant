import os, json, time
from typing import Any, Dict, List, Optional
import requests
from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel, Field
from openpyxl import Workbook
from docx import Document
from fastapi.responses import StreamingResponse
from io import BytesIO

APP_NAME = "SSRN Research Assistant"
APIFY_TOKEN = os.getenv("APIFY_API_TOKEN", "")
SERPAPI_KEY = os.getenv("SERPAPI_API_KEY", "")
APIFY_ACTOR = os.getenv("APIFY_ACTOR_ID", "dadhalfdev~ssrn-scraper")
# Actor input is deliberately configurable: the actor's exact input schema must be verified.
APIFY_ACTOR_INPUT = os.getenv("APIFY_ACTOR_INPUT_JSON", "{}")

app = FastAPI(title=APP_NAME, version="0.1.0")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"], allow_credentials=False,
    allow_methods=["*"], allow_headers=["*"]
)

class SearchRequest(BaseModel):
    query: str = Field(..., min_length=2)
    year_from: Optional[int] = None
    year_to: Optional[int] = None
    limit: int = Field(10, ge=1, le=50)

def safe_int(value):
    try:
        return int(value)
    except Exception:
        return None

def normalize_paper(p: Dict[str, Any], source: str) -> Dict[str, Any]:
    title = p.get("title") or p.get("name") or p.get("paper_title") or ""
    authors = p.get("authors") or p.get("author") or p.get("creator") or ""
    if isinstance(authors, list):
        authors = ", ".join(str(x.get("name", x)) if isinstance(x, dict) else str(x) for x in authors)
    abstract = p.get("abstract") or p.get("description") or p.get("summary") or ""
    year = p.get("year") or p.get("published") or p.get("publication_year")
    if isinstance(year, str) and len(year) >= 4:
        year = year[:4]
    return {
        "title": str(title),
        "authors": str(authors),
        "year": safe_int(year),
        "abstract": str(abstract),
        "doi": p.get("doi") or "",
        "url": p.get("url") or p.get("link") or p.get("paper_url") or "",
        "source": source
    }

@app.get("/")
def root():
    return {"status": "ok", "service": APP_NAME, "version": "0.1.0"}

@app.get("/health")
def health():
    return {
        "status": "healthy",
        "apify_configured": bool(APIFY_TOKEN),
        "serpapi_configured": bool(SERPAPI_KEY)
    }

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
    r = requests.get("https://api.crossref.org/works",
        params={"query": query, "rows": limit},
        headers={"User-Agent": "SSRNResearchAssistant/0.1 (academic research)"},
        timeout=45)
    r.raise_for_status()
    out = []
    for x in r.json().get("message", {}).get("items", []):
        title = (x.get("title") or [""])[0]
        authors = [(" ".join(filter(None, [a.get("given"), a.get("family")]))) for a in x.get("author", [])]
        out.append(normalize_paper({
            "title": title, "authors": authors,
            "year": (x.get("published-print") or x.get("published-online") or {}).get("date-parts", [[None]])[0][0],
            "abstract": x.get("abstract", ""), "doi": x.get("DOI", ""),
            "url": x.get("URL", "")
        }, "Crossref"))
    return out

def search_openalex(query: str, limit: int):
    r = requests.get("https://api.openalex.org/works",
        params={"search": query, "per-page": limit}, timeout=45)
    r.raise_for_status()
    out = []
    for x in r.json().get("results", []):
        authors = [a.get("author", {}).get("display_name", "") for a in x.get("authorships", [])]
        out.append(normalize_paper({
            "title": x.get("title"), "authors": authors,
            "year": x.get("publication_year"),
            "abstract": "", "doi": x.get("doi") or "",
            "url": (x.get("primary_location") or {}).get("landing_page_url") or x.get("id", "")
        }, "OpenAlex"))
    return out

def search_ssrn(query: str, limit: int):
    if not APIFY_TOKEN:
        return []
    try:
        actor_input = json.loads(APIFY_ACTOR_INPUT)
    except Exception:
        raise HTTPException(500, "APIFY_ACTOR_INPUT_JSON is not valid JSON.")
    # Do not guess actor-specific field names. Configure this JSON after checking the actor's input schema.
    if not actor_input:
        raise HTTPException(400,
            "SSRN actor is not configured yet. Check the Apify actor's Input schema, then set APIFY_ACTOR_INPUT_JSON with its required search fields.")
    url = f"https://api.apify.com/v2/acts/{APIFY_ACTOR}/run-sync-get-dataset-items"
    r = requests.post(url, params={"token": APIFY_TOKEN, "format": "json", "clean": "true"},
                      json=actor_input, timeout=120)
    r.raise_for_status()
    data = r.json()
    if isinstance(data, dict):
        data = data.get("items", [])
    return [normalize_paper(x, "SSRN (Apify)") for x in data[:limit] if isinstance(x, dict)]

@app.post("/search")
def search(req: SearchRequest):
    papers, errors = [], []
    for name, fn in [
        ("Google Scholar", lambda: search_scholar(req.query, req.limit, req.year_from, req.year_to)),
        ("Crossref", lambda: search_crossref(req.query, req.limit)),
        ("OpenAlex", lambda: search_openalex(req.query, req.limit)),
        ("SSRN", lambda: search_ssrn(req.query, req.limit))
    ]:
        try:
            papers.extend(fn())
        except HTTPException:
            raise
        except Exception as e:
            errors.append({"source": name, "error": str(e)[:300]})
    # Deduplicate on DOI, otherwise normalized title.
    seen, unique = set(), []
    for p in papers:
        key = (p.get("doi") or p.get("title", "").strip().lower())
        if key and key not in seen:
            seen.add(key); unique.append(p)
    return {"query": req.query, "count": len(unique), "papers": unique[:req.limit * 4], "source_errors": errors}

@app.post("/export/excel")
def export_excel(payload: Dict[str, Any]):
    papers = payload.get("papers", [])
    wb = Workbook()
    ws = wb.active
    ws.title = "Literature Matrix"
    headers = ["Title", "Authors", "Year", "Abstract", "DOI", "URL", "Source"]
    ws.append(headers)
    for p in papers:
        ws.append([p.get(k, "") for k in ["title","authors","year","abstract","doi","url","source"]])
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = min(55, max(14, max(len(str(c.value or "")) for c in col) + 2))
    bio = BytesIO(); wb.save(bio); bio.seek(0)
    return StreamingResponse(bio, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="literature-review-matrix.xlsx"'})

@app.post("/export/word")
def export_word(payload: Dict[str, Any]):
    papers = payload.get("papers", [])
    doc = Document()
    doc.add_heading("Literature Review Matrix", 0)
    doc.add_paragraph("Generated by SSRN Research Assistant")
    for i, p in enumerate(papers, 1):
        doc.add_heading(f"{i}. {p.get('title') or 'Untitled paper'}", level=2)
        doc.add_paragraph(f"Authors: {p.get('authors','')}")
        doc.add_paragraph(f"Year: {p.get('year','')} | Source: {p.get('source','')}")
        if p.get("doi"): doc.add_paragraph(f"DOI: {p['doi']}")
        if p.get("url"): doc.add_paragraph(f"URL: {p['url']}")
        if p.get("abstract"): doc.add_paragraph(f"Abstract: {p['abstract']}")
    bio = BytesIO(); doc.save(bio); bio.seek(0)
    return StreamingResponse(bio, media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": 'attachment; filename="literature-review.docx"'})
