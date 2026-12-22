"""Query normalization & smart search query generation (Gemini API + rule fallback)."""

from __future__ import annotations

import json
import logging
import re
from typing import Any, Dict, List, Optional

from pydantic import BaseModel, Field

from .config import Config
from .excel_parser import clean_text, is_missing_or_custom

logger = logging.getLogger(__name__)


class QueryPlan(BaseModel):
    """Structured query plan for a single bid item."""

    brands: List[str] = Field(default_factory=list)
    models: List[str] = Field(default_factory=list)
    queries: List[str] = Field(default_factory=list)
    can_manual_review: bool = False
    reason: str = ""


def _split_multi(text: str) -> List[str]:
    """Split semicolon/newline-delimited values cleanly."""
    if not text or is_missing_or_custom(text):
        return []
    parts = re.split(r"[;\n|]+", text)
    seen = set()
    cleaned: List[str] = []
    for p in parts:
        val = clean_text(p)
        if not val or is_missing_or_custom(val):
            continue
        key = val.lower()
        if key not in seen:
            seen.add(key)
            cleaned.append(val)
    return cleaned


def _build_queries_rule_based(item: Dict[str, Any]) -> QueryPlan:
    """Deterministic fallback query builder when Gemini API is disabled/unavailable."""
    name = clean_text(item.get("ten_hang_hoa", ""))
    brands = _split_multi(item.get("hang_san_xuat", "")) or _split_multi(item.get("nhan_hieu", ""))
    models = _split_multi(item.get("ky_ma_hieu", ""))
    cau_hinh = clean_text(item.get("cau_hinh", ""))
    item_type = item.get("item_type", "goods")

    can_manual = bool(item.get("can_manual_review")) or item_type == "service"
    reason = ""
    if item_type == "service":
        reason = "Dịch vụ liên quan - cần rà soát báo giá thực tế"
    elif not brands and not models:
        can_manual = True
        raw_model = clean_text(item.get("ky_ma_hieu_raw", ""))
        if raw_model and is_missing_or_custom(raw_model):
            reason = f"Không có mã/hãng chuẩn ({raw_model})"
        else:
            reason = "Thiếu hãng sản xuất và ký mã hiệu"

    queries: List[str] = []
    # Priority 1: Brand + Model pairs
    if brands and models:
        if len(brands) == 1:
            for model in models[:2]:
                queries.append(f"{brands[0]} {model} giá")
        else:
            for idx, model in enumerate(models[:2]):
                b = brands[idx] if idx < len(brands) else brands[0]
                queries.append(f"{b} {model} giá")
    elif models:
        for model in models[:2]:
            queries.append(f"{model} giá bán")

    # Priority 2: Product Name + Brand
    if brands and name:
        short_name = name[:70].strip()
        queries.append(f"{short_name} {brands[0]} giá")

    # Priority 3: Generic name + key spec
    if len(queries) < 2 and name:
        short_name = name[:70].strip()
        if cau_hinh and not can_manual:
            spec_hint = " ".join(cau_hinh.split()[:6])
            queries.append(f"{short_name} {spec_hint} giá")
        else:
            queries.append(f"{short_name} giá thị trường")

    # Deduplicate and cap at 3
    uniq: List[str] = []
    seen = set()
    for q in queries:
        qn = clean_text(q)
        if qn and qn.lower() not in seen:
            seen.add(qn.lower())
            uniq.append(qn)
        if len(uniq) >= 3:
            break

    return QueryPlan(
        brands=brands,
        models=models,
        queries=uniq or ([f"{name} giá"] if name else []),
        can_manual_review=can_manual,
        reason=reason,
    )


def build_search_queries(item: Dict[str, Any], config: Config) -> QueryPlan:
    """Generate 2–3 optimized market search queries for a bid item.

    Uses Gemini API (Structured JSON) when configured and not in `--mock` mode,
    otherwise falls back gracefully to deterministic rules.
    """
    rule_plan = _build_queries_rule_based(item)
    if config.mock or not config.gemini_api_key:
        return rule_plan

    try:
        from google import genai
        from google.genai import types

        client = genai.Client(api_key=config.gemini_api_key)
        prompt = (
            "Bạn là chuyên gia thẩm định giá đấu thầu Việt Nam. Hãy phân tích mặt hàng sau, "
            "tách các hãng/model bị gộp bởi dấu ';', xác định có cần review thủ công không "
            "(ví dụ: 'Không có', 'Đặt hàng gia công theo yêu cầu', dịch vụ liên quan), "
            "và tạo 2-3 truy vấn tìm kiếm giá thị trường tối ưu (ưu tiên 'Hãng + Model', "
            "sau đó 'Tên sản phẩm + Hãng').\n\n"
            f"Dữ liệu mặt hàng:\n{json.dumps(item, ensure_ascii=False, indent=2)}"
        )
        resp = client.models.generate_content(
            model=config.gemini_model,
            contents=prompt,
            config=types.GenerateContentConfig(
                response_mime_type="application/json",
                response_schema=QueryPlan,
                temperature=0.1,
            ),
        )
        plan = QueryPlan.model_validate_json(resp.text)
        # Preserve manual-review flag if rule engine detected missing/custom data
        if rule_plan.can_manual_review:
            plan.can_manual_review = True
            plan.reason = plan.reason or rule_plan.reason
        if not plan.queries:
            return rule_plan
        plan.queries = plan.queries[:3]
        return plan
    except Exception as exc:
        logger.warning("Gemini query builder failed (%s); using rule-based fallback.", exc)
        return rule_plan
