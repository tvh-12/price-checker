"""Pluggable multi-source web price search & LLM structured JSON extractor."""

from __future__ import annotations

import json
import logging
import re
from abc import ABC, abstractmethod
from typing import Any, Dict, List, Literal, Optional
from urllib.parse import urlparse

import requests
from pydantic import BaseModel, Field

from .config import Config
from .excel_parser import parse_vnd_amount

logger = logging.getLogger(__name__)


class ExtractedQuote(BaseModel):
    """Structured price quote extracted from a web search result."""

    source_url: str = ""
    source_name: str = ""
    matched_product_name: str = ""
    matched_model: str = ""
    price_raw: str = ""
    currency: Literal["VND", "USD", "EUR"] = "VND"
    price_vnd: Optional[float] = None
    vat_included: Literal["true", "false", "unknown"] = "unknown"
    match_confidence: int = Field(default=50, ge=0, le=100)
    notes: str = ""


class ExtractedQuoteBatch(BaseModel):
    quotes: List[ExtractedQuote] = Field(default_factory=list)


class SearchAdapter(ABC):
    """Abstract adapter for web search APIs."""

    @abstractmethod
    def search(self, query: str, max_results: int) -> List[Dict[str, str]]:
        """Return list of `{title, url, snippet}` dictionaries."""


class TavilySearchAdapter(SearchAdapter):
    def __init__(self, api_key: str, timeout: int = 30) -> None:
        self.api_key = api_key
        self.timeout = timeout

    def search(self, query: str, max_results: int) -> List[Dict[str, str]]:
        resp = requests.post(
            "https://api.tavily.com/search",
            json={
                "api_key": self.api_key,
                "query": query,
                "max_results": max_results,
                "search_depth": "advanced",
            },
            timeout=self.timeout,
        )
        resp.raise_for_status()
        data = resp.json()
        return [
            {
                "title": r.get("title", ""),
                "url": r.get("url", ""),
                "snippet": r.get("content", ""),
            }
            for r in data.get("results", [])
        ]


class SerpAPISearchAdapter(SearchAdapter):
    def __init__(self, api_key: str, timeout: int = 30) -> None:
        self.api_key = api_key
        self.timeout = timeout

    def search(self, query: str, max_results: int) -> List[Dict[str, str]]:
        resp = requests.get(
            "https://serpapi.com/search.json",
            params={
                "api_key": self.api_key,
                "engine": "google",
                "q": query,
                "hl": "vi",
                "gl": "vn",
                "num": max_results,
            },
            timeout=self.timeout,
        )
        resp.raise_for_status()
        data = resp.json()
        return [
            {
                "title": r.get("title", ""),
                "url": r.get("link", ""),
                "snippet": r.get("snippet", ""),
            }
            for r in data.get("organic_results", [])[:max_results]
        ]


class GoogleCSESearchAdapter(SearchAdapter):
    def __init__(self, api_key: str, cse_id: str, timeout: int = 30) -> None:
        self.api_key = api_key
        self.cse_id = cse_id
        self.timeout = timeout

    def search(self, query: str, max_results: int) -> List[Dict[str, str]]:
        resp = requests.get(
            "https://www.googleapis.com/customsearch/v1",
            params={
                "key": self.api_key,
                "cx": self.cse_id,
                "q": query,
                "num": min(max_results, 10),
            },
            timeout=self.timeout,
        )
        resp.raise_for_status()
        data = resp.json()
        return [
            {
                "title": r.get("title", ""),
                "url": r.get("link", ""),
                "snippet": r.get("snippet", ""),
            }
            for r in data.get("items", [])
        ]


def get_search_adapter(config: Config) -> Optional[SearchAdapter]:
    provider = config.resolved_search_provider()
    if provider == "tavily" and config.tavily_api_key:
        return TavilySearchAdapter(config.tavily_api_key, config.request_timeout_sec)
    if provider == "serpapi" and config.serpapi_key:
        return SerpAPISearchAdapter(config.serpapi_key, config.request_timeout_sec)
    if provider == "google_cse" and config.google_cse_api_key and config.google_cse_id:
        return GoogleCSESearchAdapter(
            config.google_cse_api_key, config.google_cse_id, config.request_timeout_sec
        )
    return None


def _domain_name(url: str) -> str:
    try:
        return urlparse(url).netloc.replace("www.", "")
    except Exception:
        return ""


def _fallback_regex_extract(
    search_results: List[Dict[str, str]],
    config: Config,
    query: str,
) -> List[Dict[str, Any]]:
    """Lightweight regex price extractor used when Gemini API key is unavailable."""
    price_patterns = [
        ("VND", re.compile(r"(\d{1,3}(?:[.,]\d{3})+\s*(?:vnđ|vnd|đồng|đ))", re.I)),
        ("USD", re.compile(r"(\$\s*\d+(?:[.,]\d+)?|\d+(?:[.,]\d+)?\s*USD)", re.I)),
        ("EUR", re.compile(r"(€\s*\d+(?:[.,]\d+)?|\d+(?:[.,]\d+)?\s*EUR)", re.I)),
    ]
    quotes: List[Dict[str, Any]] = []
    for r in search_results:
        text = f"{r.get('title', '')} {r.get('snippet', '')}"
        for currency, pat in price_patterns:
            m = pat.search(text)
            if not m:
                continue
            raw_price = m.group(1).strip()
            amount = parse_vnd_amount(raw_price)
            if not amount or amount <= 0:
                continue
            price_vnd = round(amount * config.currency_rate(currency), 0)
            vat = "true" if "đã gồm vat" in text.lower() or "bao gồm vat" in text.lower() else (
                "false" if "chưa vat" in text.lower() or "chưa gồm vat" in text.lower() else "unknown"
            )
            quotes.append(
                {
                    "query_used": query,
                    "source_url": r.get("url", ""),
                    "source_name": _domain_name(r.get("url", "")),
                    "matched_product_name": r.get("title", ""),
                    "matched_model": "",
                    "price_raw": raw_price,
                    "currency": currency,
                    "price_vnd": price_vnd,
                    "vat_included": vat,
                    "match_confidence": 55,
                    "notes": "Trích xuất tự động bằng regex (không có GEMINI_API_KEY)",
                }
            )
            break
    return quotes


def _extract_with_gemini(
    item: Dict[str, Any],
    search_results: List[Dict[str, str]],
    config: Config,
    query: str,
) -> List[Dict[str, Any]]:
    from google import genai
    from google.genai import types

    client = genai.Client(api_key=config.gemini_api_key)
    prompt = (
        "Hãy trích xuất giá bán sản phẩm từ danh sách kết quả tìm kiếm web dưới đây để đối chiếu "
        "với mặt hàng trúng thầu. Bỏ qua các trang không có giá rõ ràng.\n"
        f"Tỷ giá tham khảo: 1 USD = {config.usd_to_vnd_rate} VND, 1 EUR = {config.eur_to_vnd_rate} VND.\n"
        "Trả về JSON đúng schema gồm: source_url, source_name, matched_product_name, matched_model, "
        "price_raw, currency (VND/USD/EUR), price_vnd, vat_included (true/false/unknown), "
        "match_confidence (0-100), notes.\n\n"
        f"Mặt hàng cần đối chiếu:\n{json.dumps(item, ensure_ascii=False)}\n\n"
        f"Kết quả tìm kiếm:\n{json.dumps(search_results, ensure_ascii=False)}"
    )
    resp = client.models.generate_content(
        model=config.gemini_model,
        contents=prompt,
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            response_schema=ExtractedQuoteBatch,
            temperature=0.0,
        ),
    )
    batch = ExtractedQuoteBatch.model_validate_json(resp.text)
    out: List[Dict[str, Any]] = []
    for q in batch.quotes:
        price_vnd = q.price_vnd
        if (price_vnd is None or price_vnd <= 0) and q.price_raw:
            parsed = parse_vnd_amount(q.price_raw)
            if parsed is not None:
                price_vnd = round(parsed * config.currency_rate(q.currency), 0)
        if price_vnd is None or price_vnd <= 0:
            continue
        row = q.model_dump()
        row["price_vnd"] = float(price_vnd)
        row["source_name"] = row["source_name"] or _domain_name(row["source_url"])
        row["query_used"] = query
        out.append(row)
    return out


def _generate_mock_quotes(item: Dict[str, Any], queries: List[str], config: Config) -> List[Dict[str, Any]]:
    """Deterministic mock market quotes demonstrating OK, HIGH_PRICE_ALERT, and LOW_CONFIDENCE."""
    name = item.get("ten_hang_hoa", "")
    model = item.get("ky_ma_hieu", "") or "N/A"
    unit_price = item.get("don_gia_vnd") or 5000000.0
    q_used = queries[0] if queries else name

    # Case 1: Custom / service item -> single low-confidence quote
    if item.get("can_manual_review"):
        return [
            {
                "query_used": q_used,
                "source_url": "https://example.vn/dich-vu-tham-khao",
                "source_name": "example.vn",
                "matched_product_name": f"{name} (tham khảo tương đương)",
                "matched_model": "",
                "price_raw": f"{int(unit_price * 0.92):,}".replace(",", ".") + " đ",
                "currency": "VND",
                "price_vnd": round(unit_price * 0.92, 0),
                "vat_included": "unknown",
                "match_confidence": 45,
                "notes": "Hàng gia công/dịch vụ đặc thù, chưa gồm lắp đặt/vận chuyển",
            }
        ]

    # Case 2: Arduino Kit -> simulate HIGH_PRICE_ALERT (market noticeably lower)
    if "arduino" in name.lower() or "k000007" in model.lower():
        usd_price = 68.0
        return [
            {
                "query_used": q_used,
                "source_url": "https://store.arduino.cc/products/arduino-starter-kit-multi-language",
                "source_name": "store.arduino.cc",
                "matched_product_name": "Arduino Starter Kit K000007",
                "matched_model": "K000007",
                "price_raw": f"${usd_price:.2f}",
                "currency": "USD",
                "price_vnd": round(usd_price * config.usd_to_vnd_rate, 0),
                "vat_included": "false",
                "match_confidence": 95,
                "notes": "Hàng nhập khẩu chưa gồm thuế/vận chuyển",
            },
            {
                "query_used": q_used,
                "source_url": "https://hshop.vn/products/arduino-starter-kit",
                "source_name": "hshop.vn",
                "matched_product_name": "Bộ Arduino Starter Kit chính hãng",
                "matched_model": "K000007",
                "price_raw": "1.950.000 đ",
                "currency": "VND",
                "price_vnd": 1950000.0,
                "vat_included": "true",
                "match_confidence": 88,
                "notes": "Giá bán lẻ tại Việt Nam",
            },
            {
                "query_used": q_used,
                "source_url": "https://tiki.vn/arduino-starter-kit-k000007",
                "source_name": "tiki.vn",
                "matched_product_name": "Arduino Starter Kit K000007",
                "matched_model": "K000007",
                "price_raw": "2.050.000 đ",
                "currency": "VND",
                "price_vnd": 2050000.0,
                "vat_included": "true",
                "match_confidence": 82,
                "notes": "Sàn TMĐT, giao nhanh",
            },
        ]

    # Case 3: Standard OK range (~5–10% variance)
    return [
        {
            "query_used": q_used,
            "source_url": "https://thietbigiaoduc-a.vn/bo-thi-nghiem-stem",
            "source_name": "thietbigiaoduc-a.vn",
            "matched_product_name": f"{name} ({model})",
            "matched_model": model,
            "price_raw": f"{int(unit_price * 0.94):,}".replace(",", ".") + " đ",
            "currency": "VND",
            "price_vnd": round(unit_price * 0.94, 0),
            "vat_included": "true",
            "match_confidence": 85,
            "notes": "Nhà phân phối thiết bị giáo dục",
        },
        {
            "query_used": q_used,
            "source_url": "https://thietbigiaoduc-b.vn/stem-lab-kit",
            "source_name": "thietbigiaoduc-b.vn",
            "matched_product_name": f"{name}",
            "matched_model": model,
            "price_raw": f"{int(unit_price * 0.98):,}".replace(",", ".") + " đ",
            "currency": "VND",
            "price_vnd": round(unit_price * 0.98, 0),
            "vat_included": "true",
            "match_confidence": 80,
            "notes": "Bao gồm VAT, chưa gồm phí lắp đặt",
        },
    ]


def search_market_prices(
    item: Dict[str, Any],
    queries: List[str],
    config: Config,
) -> List[Dict[str, Any]]:
    """Search multiple web sources and extract structured price quotes for a bid item."""
    if config.mock:
        return _generate_mock_quotes(item, queries, config)

    adapter = get_search_adapter(config)
    if adapter is None:
        logger.warning(
            "No search API key configured (TAVILY_API_KEY / SERPAPI_KEY / GOOGLE_CSE_*). "
            "Set API keys in .env or run with --mock."
        )
        return []

    collected: List[Dict[str, Any]] = []
    seen_urls = set()

    for query in queries:
        try:
            raw_results = adapter.search(query, max_results=config.search_max_results)
        except Exception as exc:
            logger.warning("Search failed for query %r: %s", query, exc)
            continue

        deduped = [r for r in raw_results if r.get("url") and r["url"] not in seen_urls]
        if not deduped:
            continue

        if config.gemini_api_key:
            try:
                quotes = _extract_with_gemini(item, deduped, config, query)
            except Exception as exc:
                logger.warning("Gemini extraction failed (%s); falling back to regex.", exc)
                quotes = _fallback_regex_extract(deduped, config, query)
        else:
            quotes = _fallback_regex_extract(deduped, config, query)

        for q in quotes:
            url = q.get("source_url", "")
            if url and url in seen_urls:
                continue
            if url:
                seen_urls.add(url)
            collected.append(q)

    return collected
