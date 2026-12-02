# SSRN Research Assistant — backend starter

This is the first deployable backend foundation. It provides:
- Google Scholar search through SerpAPI
- Crossref and OpenAlex metadata search
- An Apify/SSRN integration hook
- Excel and Word literature-matrix exports

## Deploy on Render
1. Push these files to a **private** GitHub repository.
2. In Render, choose **New + → Web Service**, connect GitHub, and select this repository.
3. Render can detect `render.yaml`; use the settings in that file.
4. Add `APIFY_API_TOKEN` and `SERPAPI_API_KEY` in Render Environment.
5. Deploy.

## Important SSRN setup note
The Apify actor's exact input fields must be checked in its Apify **Input** tab. Do not guess them. Once verified, put the valid JSON object into the Render environment variable `APIFY_ACTOR_INPUT_JSON`. Until then, the SSRN endpoint returns a clear configuration message rather than silently sending incorrect input.

## API
- `GET /health`
- `POST /search` with JSON such as `{"query":"IPO underpricing India","year_from":2015,"year_to":2026,"limit":10}`
- `POST /export/excel` with `{"papers":[...]}`
- `POST /export/word` with `{"papers":[...]}`

This is a backend foundation, not yet a complete conversational AI interface. Research-gap analysis and AI-generated synthesis will be added after the search pipeline is verified.
