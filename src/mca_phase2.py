from __future__ import annotations

import argparse
import base64
import json
import os
import re
import time
from copy import copy

from dotenv import load_dotenv
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List
from urllib.parse import urlparse

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook, load_workbook

from mca_phase1 import (
    build_activity_mapping,
    build_header_index,
    copy_sheet_values,
    detect_data_sheet,
    detect_mapping_sheet,
    normalize_header,
    populate_classification,
)


SEARCH_ENDPOINT = "https://www.bing.com/search"
GROQ_ENDPOINT = "https://api.groq.com/openai/v1/chat/completions"
DEFAULT_MODEL = "llama-3.1-8b-instant"
ENRICHMENT_COLUMNS = [
    "Website Source",
    "Website Confidence",
    "CEO Source",
    "CEO Confidence",
    "Email Source",
    "Email Confidence",
    "LinkedIn Source",
    "LinkedIn Confidence",
    "Zauba Source",
    "Zauba Confidence",
    "Overall Confidence",
    "Needs Manual Review",
    "Review Notes",
]
DIRECTORY_DOMAINS = {
    "zaubacorp.com",
    "www.zaubacorp.com",
    "tofler.in",
    "www.tofler.in",
    "thecompanycheck.com",
    "www.thecompanycheck.com",
    "compfilings.com",
    "www.compfilings.com",
    "tracxn.com",
    "www.tracxn.com",
    "rocketreach.co",
    "www.rocketreach.co",
    "signalhire.com",
    "www.signalhire.com",
    "falconebiz.com",
    "www.falconebiz.com",
    "indiafilings.com",
    "www.indiafilings.com",
}
COMPANY_STOPWORDS = {
    "private",
    "limited",
    "ltd",
    "opc",
    "one",
    "person",
    "company",
    "co",
    "llp",
    "india",
}


@dataclass
class SearchResult:
    query: str
    title: str
    url: str
    snippet: str


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Phase 2 MCA AI enrichment pipeline.")
    parser.add_argument("--input", required=True, help="Path to the source MCA Excel workbook.")
    parser.add_argument("--output-dir", default="output", help="Directory where output files should be written.")
    parser.add_argument("--limit", type=int, default=5, help="Number of company rows to enrich in this run.")
    parser.add_argument("--start-row", type=int, default=2, help="Worksheet row to start enrichment from.")
    parser.add_argument(
        "--review-threshold",
        type=float,
        default=0.75,
        help="Rows below this confidence will be copied to the manual review sheet.",
    )
    parser.add_argument("--model", default=DEFAULT_MODEL, help="Groq model to use for enrichment.")
    parser.add_argument(
        "--api-key",
        default=None,
        help="Groq API key. If provided, this overrides the environment variable.",
    )
    parser.add_argument(
        "--api-key-env",
        default="GROQ_API_KEY",
        help="Environment variable containing the Groq API key.",
    )
    parser.add_argument(
        "--request-delay",
        type=float,
        default=1.0,
        help="Delay in seconds between company enrichments to keep public lookups polite.",
    )
    parser.add_argument(
        "--refresh-cache",
        action="store_true",
        help="Ignore cached search/model results and fetch fresh enrichment data.",
    )
    return parser.parse_args()


def sanitize_key(value: str) -> str:
    return re.sub(r"[^a-zA-Z0-9]+", "_", value).strip("_").lower()


def load_json_cache(path: Path) -> Dict[str, object]:
    if not path.exists():
        return {}
    return json.loads(path.read_text(encoding="utf-8"))


def save_json_cache(path: Path, payload: Dict[str, object]) -> None:
    path.write_text(json.dumps(payload, indent=2, ensure_ascii=True), encoding="utf-8")


def fetch_search_results(query: str, limit: int = 5) -> List[SearchResult]:
    headers = {"User-Agent": "Mozilla/5.0"}
    response = requests.get(SEARCH_ENDPOINT, params={"q": query}, headers=headers, timeout=20)
    response.raise_for_status()

    soup = BeautifulSoup(response.text, "html.parser")
    results: List[SearchResult] = []
    for node in soup.select("li.b_algo"):
        title_node = node.select_one("h2 a")
        link_node = node.select_one("h2 a")
        snippet_node = node.select_one(".b_caption p")
        if not title_node or not link_node:
            continue

        link = normalize_search_url(link_node.get("href") or "")
        title = " ".join(title_node.get_text(" ", strip=True).split())
        snippet = " ".join(snippet_node.get_text(" ", strip=True).split()) if snippet_node else ""
        if not link or not title:
            continue

        results.append(SearchResult(query=query, title=title, url=link, snippet=snippet))
        if len(results) >= limit:
            break
    return results


def gather_company_results(company_name: str) -> List[SearchResult]:
    queries = [
        f'"{company_name}"',
        f'"{company_name}" linkedin',
        f'"{company_name}" zauba',
    ]
    gathered: List[SearchResult] = []
    for query in queries:
        gathered.extend(fetch_search_results(query))
    return gathered

def extract_domain(url: str) -> str:
    if not url:
        return ""
    parsed = urlparse(url if "://" in url else f"https://{url}")
    return parsed.netloc.lower()


def is_directory_domain(url: str) -> bool:
    domain = extract_domain(url)
    return domain in DIRECTORY_DOMAINS


def normalize_search_url(url: str) -> str:
    parsed = urlparse(url)
    if parsed.netloc.lower() != "www.bing.com":
        return url

    encoded = parsed.query.split("u=", 1)[1].split("&", 1)[0] if "u=" in parsed.query else ""
    if encoded.startswith("a1"):
        encoded = encoded[2:]
    if not encoded:
        return url

    padding = "=" * (-len(encoded) % 4)
    try:
        decoded = base64.b64decode(encoded + padding).decode("utf-8")
    except Exception:
        return url
    return decoded if decoded.startswith("http") else url


def build_prompt_payload(company_context: Dict[str, str], search_results: List[SearchResult]) -> str:
    result_lines = []
    for index, result in enumerate(search_results, start=1):
        result_lines.append(
            f"{index}. query={result.query}\n"
            f"   title={result.title}\n"
            f"   url={result.url}\n"
            f"   snippet={result.snippet}"
        )

    return (
        "You are enriching public company data from web search results.\n"
        "Use only the provided search results. Do not invent facts.\n"
        "Return valid JSON with this exact structure:\n"
        "{"
        '"website":{"value":"","source_url":"","confidence":0.0},'
        '"linkedin":{"value":"","source_url":"","confidence":0.0},'
        '"ceo":{"value":"","source_url":"","confidence":0.0},'
        '"email":{"value":"","source_url":"","confidence":0.0},'
        '"zauba":{"value":"","source_url":"","confidence":0.0},'
        '"overall_confidence":0.0,'
        '"review_notes":""'
        "}\n"
        "Confidence must be between 0 and 1.\n"
        "Prefer the official company site for website.\n"
        "For LinkedIn, prefer the company page URL.\n"
        "Do not treat listing or registry sites such as Zauba, Tofler, The Company Check, Compfilings, Tracxn, "
        "RocketReach, or SignalHire as the official company website.\n"
        "If only directory or registry pages are available, leave website blank with low confidence.\n"
        "For email, only return a value if it is directly visible in the search result text.\n"
        "For CEO, only return a specific person name if supported by the search results.\n"
        "If uncertain, leave the value empty and use low confidence.\n\n"
        f"Company context:\n{json.dumps(company_context, indent=2)}\n\n"
        f"Search results:\n{chr(10).join(result_lines)}"
    )


def fetch_page_text(url: str) -> str:
    try:
        response = requests.get(
            url,
            headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"},
            timeout=20,
        )
        response.raise_for_status()
    except requests.RequestException:
        return ""

    content_type = response.headers.get("Content-Type", "")
    if "html" not in content_type.lower():
        return ""

    soup = BeautifulSoup(response.text, "html.parser")
    for element in soup(["script", "style", "noscript"]):
        element.decompose()
    return " ".join(soup.stripped_strings)


def extract_emails(text: str) -> List[str]:
    return sorted(set(re.findall(r"[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+", text)))


def extract_ceo_name(text: str) -> str:
    patterns = [
        r"(?:Chief Executive Officer|CEO|Managing Director|MD|Managing Director of|Director)\s*[:\-–]\s*([A-Z][A-Za-z .,&'\-]{2,80})",
        r"(?:is|was)\s+(?:the\s+)?(?:Chief Executive Officer|CEO|Managing Director|MD)\s+(?:of\s+)?([A-Z][A-Za-z .,&'\-]{2,80})",
    ]
    for pattern in patterns:
        match = re.search(pattern, text, flags=re.IGNORECASE)
        if match:
            candidate = match.group(1).strip()
            if 2 <= len(candidate.split()) <= 4:
                return candidate
    return ""


def build_scraping_candidates(company_name: str, search_results: List[SearchResult]) -> Dict[str, object]:
    website_candidate = {"value": "", "source_url": "", "confidence": 0.0}
    linkedin_candidate = {"value": "", "source_url": "", "confidence": 0.0}
    email_candidate = {"value": "", "source_url": "", "confidence": 0.0}
    ceo_candidate = {"value": "", "source_url": "", "confidence": 0.0}

    for result in search_results:
        url = result.url
        if "linkedin.com" in url and not linkedin_candidate["value"]:
            if looks_company_consistent(company_name, result.title, result.snippet, url):
                linkedin_candidate = {"value": url, "source_url": url, "confidence": 0.7}
            continue

        if is_directory_domain(url):
            continue

        if not website_candidate["value"] and looks_company_consistent(company_name, result.title, result.snippet, url):
            website_candidate = {"value": url, "source_url": url, "confidence": 0.7}

    pages_to_scrape = []
    if website_candidate["value"]:
        pages_to_scrape.append(website_candidate["value"])

    for result in search_results:
        if len(pages_to_scrape) >= 4:
            break
        if is_directory_domain(result.url) or "linkedin.com" in result.url:
            continue
        if result.url not in pages_to_scrape:
            pages_to_scrape.append(result.url)

    for page_url in pages_to_scrape:
        page_text = fetch_page_text(page_url)
        if not page_text:
            continue

        if not email_candidate["value"]:
            emails = extract_emails(page_text)
            if emails:
                email_candidate = {"value": emails[0], "source_url": page_url, "confidence": 0.8}

        if not ceo_candidate["value"]:
            ceo_name = extract_ceo_name(page_text)
            if ceo_name:
                ceo_candidate = {"value": ceo_name, "source_url": page_url, "confidence": 0.75}

        if website_candidate["value"] and linkedin_candidate["value"] and email_candidate["value"] and ceo_candidate["value"]:
            break

    if not website_candidate["value"]:
        for result in search_results:
            if "linkedin.com" in result.url or is_directory_domain(result.url):
                continue
            website_candidate = {"value": result.url, "source_url": result.url, "confidence": 0.3}
            break

    return {
        "website": website_candidate,
        "linkedin": linkedin_candidate,
        "email": email_candidate,
        "ceo": ceo_candidate,
        "zauba": {"value": "", "source_url": "", "confidence": 0.0},
        "overall_confidence": 0.0,
        "review_notes": "Scraped company data candidates were collected from public search results.",
    }


def merge_scraped_enrichment(ai_enrichment: Dict[str, object], scraped: Dict[str, object]) -> Dict[str, object]:
    merged = dict(ai_enrichment)
    for field in ["website", "linkedin", "ceo", "email"]:
        scraped_values = scraped.get(field, {}) or {}
        if scraped_values.get("value"):
            merged[field] = scraped_values
    if scraped.get("review_notes"):
        merged["review_notes"] = append_note(merged.get("review_notes"), scraped["review_notes"])
    return merged


def call_groq(api_key: str, model: str, prompt: str) -> Dict[str, object]:
    payload = {
        "model": model,
        "temperature": 0.2,
        "response_format": {"type": "json_object"},
        "messages": [
            {"role": "system", "content": "You return precise JSON only."},
            {"role": "user", "content": prompt},
        ],
    }
    max_attempts = 4
    backoff_seconds = 2.0
    for attempt in range(1, max_attempts + 1):
        response = requests.post(
            GROQ_ENDPOINT,
            headers={
                "Authorization": f"Bearer {api_key}",
                "Content-Type": "application/json",
            },
            json=payload,
            timeout=60,
        )

        if response.status_code == 429:
            if attempt == max_attempts:
                response.raise_for_status()
            wait = backoff_seconds * (2 ** (attempt - 1))
            time.sleep(wait)
            continue

        response.raise_for_status()
        message = response.json()["choices"][0]["message"]["content"]
        return json.loads(message)

    raise RuntimeError("Groq API request failed after retrying due to rate limiting.")


def coerce_confidence(value: object) -> float:
    try:
        numeric = float(value)
    except (TypeError, ValueError):
        return 0.0
    return max(0.0, min(1.0, numeric))


def append_note(existing_note: object, new_note: str) -> str:
    base = str(existing_note).strip() if existing_note else ""
    if not base:
        return new_note
    if new_note in base:
        return base
    return f"{base} {new_note}"


def company_tokens(company_name: str) -> List[str]:
    tokens = re.findall(r"[a-z0-9]+", company_name.lower())
    filtered: List[str] = []
    for token in tokens:
        if token in COMPANY_STOPWORDS:
            continue
        if len(token) >= 4 or any(char.isdigit() for char in token):
            filtered.append(token)
    return filtered


def looks_company_consistent(company_name: str, *texts: str) -> bool:
    tokens = company_tokens(company_name)
    if not tokens:
        return True
    haystack = " ".join(texts).lower()
    return any(token in haystack for token in tokens)


def sanitize_enrichment(enrichment: Dict[str, object], company_name: str) -> Dict[str, object]:
    website = dict(enrichment.get("website", {}) or {})
    linkedin = dict(enrichment.get("linkedin", {}) or {})
    email = dict(enrichment.get("email", {}) or {})
    zauba = dict(enrichment.get("zauba", {}) or {})

    if is_directory_domain(str(website.get("value", ""))) or is_directory_domain(str(website.get("source_url", ""))):
        website["value"] = ""
        website["source_url"] = ""
        website["confidence"] = min(coerce_confidence(website.get("confidence")), 0.2)
        enrichment["review_notes"] = append_note(
            enrichment.get("review_notes"),
            "Directory or registry page was rejected as an official website.",
        )

    linkedin_value = str(linkedin.get("value", ""))
    linkedin_source = str(linkedin.get("source_url", ""))
    if linkedin_value and "linkedin.com" not in extract_domain(linkedin_value) and "linkedin.com" not in extract_domain(linkedin_source):
        linkedin["value"] = ""
        linkedin["source_url"] = ""
        linkedin["confidence"] = 0.0
        enrichment["review_notes"] = append_note(
            enrichment.get("review_notes"),
            "LinkedIn result was rejected because it was not a linkedin.com page.",
        )

    if linkedin.get("value") and not looks_company_consistent(company_name, str(linkedin.get("value", "")), str(linkedin.get("source_url", ""))):
        linkedin["value"] = ""
        linkedin["source_url"] = ""
        linkedin["confidence"] = 0.0
        enrichment["review_notes"] = append_note(
            enrichment.get("review_notes"),
            "LinkedIn result did not match the company name closely enough.",
        )

    email_value = str(email.get("value", ""))
    if email_value and "@" not in email_value:
        email["value"] = ""
        email["source_url"] = ""
        email["confidence"] = 0.0

    if zauba.get("value") and not looks_company_consistent(company_name, str(zauba.get("value", "")), str(zauba.get("source_url", ""))):
        zauba["value"] = ""
        zauba["source_url"] = ""
        zauba["confidence"] = 0.0
        enrichment["review_notes"] = append_note(
            enrichment.get("review_notes"),
            "Registry result did not match the company name closely enough.",
        )

    enrichment["website"] = website
    enrichment["linkedin"] = linkedin
    enrichment["email"] = email
    enrichment["zauba"] = zauba
    field_confidences = [
        coerce_confidence(website.get("confidence")),
        coerce_confidence(linkedin.get("confidence")),
        coerce_confidence((enrichment.get("ceo", {}) or {}).get("confidence")),
        coerce_confidence(email.get("confidence")),
        coerce_confidence(zauba.get("confidence")),
    ]
    enrichment["overall_confidence"] = sum(field_confidences) / len(field_confidences) if field_confidences else 0.0
    return enrichment


def ensure_enrichment_headers(ws) -> Dict[str, int]:
    headers = [cell.value for cell in ws[1]]
    existing_index = build_header_index(headers)
    next_col = ws.max_column + 1
    for header in ENRICHMENT_COLUMNS:
        normalized = normalize_header(header)
        if normalized not in existing_index:
            ws.cell(row=1, column=next_col, value=header)
            existing_index[normalized] = next_col - 1
            next_col += 1
    return existing_index


def write_enrichment(ws, row_num: int, header_index: Dict[str, int], enrichment: Dict[str, object], threshold: float) -> bool:
    website = enrichment.get("website", {})
    linkedin = enrichment.get("linkedin", {})
    ceo = enrichment.get("ceo", {})
    email = enrichment.get("email", {})
    zauba = enrichment.get("zauba", {})

    field_map = {
        "company website": website.get("value", ""),
        "linkedin": linkedin.get("value", ""),
        "company ceo": ceo.get("value", ""),
        "email id": email.get("value", ""),
    }
    for header, value in field_map.items():
        ws.cell(row=row_num, column=header_index[header] + 1, value=value)

    metadata_pairs = {
        "website source": website.get("source_url", ""),
        "website confidence": coerce_confidence(website.get("confidence")),
        "ceo source": ceo.get("source_url", ""),
        "ceo confidence": coerce_confidence(ceo.get("confidence")),
        "email source": email.get("source_url", ""),
        "email confidence": coerce_confidence(email.get("confidence")),
        "linkedin source": linkedin.get("source_url", ""),
        "linkedin confidence": coerce_confidence(linkedin.get("confidence")),
        "zauba source": zauba.get("source_url", ""),
        "zauba confidence": coerce_confidence(zauba.get("confidence")),
    }
    for header, value in metadata_pairs.items():
        ws.cell(row=row_num, column=header_index[header] + 1, value=value)

    overall_confidence = coerce_confidence(enrichment.get("overall_confidence"))
    needs_review = overall_confidence < threshold
    ws.cell(row=row_num, column=header_index["overall confidence"] + 1, value=overall_confidence)
    ws.cell(row=row_num, column=header_index["needs manual review"] + 1, value="Yes" if needs_review else "No")
    ws.cell(row=row_num, column=header_index["review notes"] + 1, value=enrichment.get("review_notes", ""))
    return needs_review


def create_manual_review_sheet(workbook: Workbook, data_ws, flagged_rows: List[int]) -> None:
    if "Manual Review" in workbook.sheetnames:
        del workbook["Manual Review"]
    review_ws = workbook.create_sheet(title="Manual Review")

    for col_num in range(1, data_ws.max_column + 1):
        review_ws.cell(row=1, column=col_num, value=data_ws.cell(row=1, column=col_num).value)

    output_row = 2
    for row_num in flagged_rows:
        for col_num in range(1, data_ws.max_column + 1):
            source_cell = data_ws.cell(row=row_num, column=col_num)
            target_cell = review_ws.cell(row=output_row, column=col_num, value=source_cell.value)
            if source_cell.has_style:
                target_cell._style = copy(source_cell._style)
        output_row += 1


def build_company_context(ws, row_num: int, header_index: Dict[str, int]) -> Dict[str, str]:
    context = {}
    for header in ["class", "company name", "company type", "activity code", "company domain", "company sector"]:
        value = ws.cell(row=row_num, column=header_index[header] + 1).value
        context[header] = "" if value is None else str(value).strip()
    return context


def cache_key_for_company(company_context: Dict[str, str]) -> str:
    return sanitize_key(
        "_".join(
            [
                company_context.get("company name", ""),
                company_context.get("company type", ""),
                company_context.get("activity code", ""),
            ]
        )
    )


def enrich_rows(
    ws,
    api_key: str,
    model: str,
    start_row: int,
    limit: int,
    threshold: float,
    delay_seconds: float,
    output_dir: Path,
    refresh_cache: bool,
) -> Dict[str, object]:
    header_index = ensure_enrichment_headers(ws)
    search_cache_path = output_dir / "search_cache.json"
    enrichment_cache_path = output_dir / "enrichment_cache.json"
    search_cache = load_json_cache(search_cache_path)
    enrichment_cache = load_json_cache(enrichment_cache_path)
    flagged_rows: List[int] = []
    processed = 0

    for row_num in range(start_row, ws.max_row + 1):
        if processed >= limit:
            break

        company_context = build_company_context(ws, row_num, header_index)
        company_name = company_context["company name"]
        if not company_name:
            continue

        cache_key = cache_key_for_company(company_context)
        raw_results = None if refresh_cache else search_cache.get(cache_key)
        if raw_results is None:
            results = gather_company_results(company_name)
            raw_results = [result.__dict__ for result in results]
            search_cache[cache_key] = raw_results
            save_json_cache(search_cache_path, search_cache)
        else:
            results = [SearchResult(**item) for item in raw_results]  # type: ignore[arg-type]

        if refresh_cache or cache_key not in enrichment_cache:
            if not results:
                enrichment_cache[cache_key] = {
                    "website": {"value": "", "source_url": "", "confidence": 0.0},
                    "linkedin": {"value": "", "source_url": "", "confidence": 0.0},
                    "ceo": {"value": "", "source_url": "", "confidence": 0.0},
                    "email": {"value": "", "source_url": "", "confidence": 0.0},
                    "zauba": {"value": "", "source_url": "", "confidence": 0.0},
                    "overall_confidence": 0.0,
                    "review_notes": "No public search results were retrieved for this company.",
                }
            else:
                prompt = build_prompt_payload(company_context, results)
                ai_enrichment = call_groq(api_key, model, prompt)
                scraped_enrichment = build_scraping_candidates(company_context["company name"], results)
                enriched_data = merge_scraped_enrichment(ai_enrichment, scraped_enrichment)
                enrichment_cache[cache_key] = enriched_data
            enrichment_cache[cache_key] = sanitize_enrichment(enrichment_cache[cache_key], company_name)
            save_json_cache(enrichment_cache_path, enrichment_cache)

        needs_review = write_enrichment(ws, row_num, header_index, enrichment_cache[cache_key], threshold)
        if needs_review:
            flagged_rows.append(row_num)

        processed += 1
        time.sleep(delay_seconds)

    return {
        "processed_rows": processed,
        "flagged_rows": flagged_rows,
        "search_cache_path": str(search_cache_path),
        "enrichment_cache_path": str(enrichment_cache_path),
    }


def main() -> None:
    load_dotenv()
    args = parse_args()
    api_key = args.api_key or os.environ.get(args.api_key_env)
    if not api_key:
        raise ValueError(
            "Missing Groq API key. Provide one with --api-key or set the environment variable "
            f"{args.api_key_env}."
        )

    input_path = Path(args.input).expanduser().resolve()
    output_dir = Path(args.output_dir).expanduser().resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    workbook = load_workbook(input_path)
    mapping_sheet_name = detect_mapping_sheet(workbook)
    data_sheet_name = detect_data_sheet(workbook)

    mapping = build_activity_mapping(workbook[mapping_sheet_name])

    enriched_wb = Workbook()
    enriched_ws = enriched_wb.active
    enriched_ws.title = data_sheet_name
    copy_sheet_values(workbook[data_sheet_name], enriched_ws)
    populate_classification(enriched_ws, mapping)

    result = enrich_rows(
        ws=enriched_ws,
        api_key=api_key,
        model=args.model,
        start_row=args.start_row,
        limit=args.limit,
        threshold=args.review_threshold,
        delay_seconds=args.request_delay,
        output_dir=output_dir,
        refresh_cache=args.refresh_cache,
    )
    create_manual_review_sheet(enriched_wb, enriched_ws, result["flagged_rows"])

    enriched_path = output_dir / "mca_enriched_phase2.xlsx"
    metadata_path = output_dir / "phase2_metadata.json"
    enriched_wb.save(enriched_path)

    metadata = {
        "input_file": str(input_path),
        "mapping_sheet": mapping_sheet_name,
        "data_sheet": data_sheet_name,
        "model": args.model,
        "start_row": args.start_row,
        "limit": args.limit,
        "review_threshold": args.review_threshold,
        "processed_rows": result["processed_rows"],
        "flagged_rows": len(result["flagged_rows"]),
        "output_files": {
            "enriched_workbook": str(enriched_path),
            "search_cache": result["search_cache_path"],
            "enrichment_cache": result["enrichment_cache_path"],
        },
    }
    metadata_path.write_text(json.dumps(metadata, indent=2), encoding="utf-8")
    print(json.dumps(metadata, indent=2))


if __name__ == "__main__":
    main()
