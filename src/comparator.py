"""Price comparison and alert flagging logic."""

from __future__ import annotations

import statistics
from typing import Any, Dict, List, Optional

from .config import Config

STATUS_OK = "OK"
STATUS_HIGH_ALERT = "HIGH_PRICE_ALERT"
STATUS_LOW_CONF = "LOW_CONFIDENCE"


def compare_item_prices(
    pkg: Dict[str, Any],
    item: Dict[str, Any],
    quotes: List[Dict[str, Any]],
    queries: List[str],
    config: Config,
    can_manual_review: bool = False,
    review_reason: str = "",
) -> Dict[str, Any]:
    """Compare winning unit price against extracted market quotes and assign alert flag."""
    bid_unit_price: Optional[float] = item.get("don_gia_vnd")

    valid_quotes = [
        q for q in quotes if q.get("price_vnd") is not None and float(q["price_vnd"]) > 0
    ]
    high_conf_quotes = [
        q for q in valid_quotes if int(q.get("match_confidence", 0) or 0) >= config.min_match_confidence
    ]
    pool = high_conf_quotes if high_conf_quotes else valid_quotes

    prices = [float(q["price_vnd"]) for q in pool]
    num_sources = len(valid_quotes)
    min_price = min(prices) if prices else None
    median_price = float(statistics.median(prices)) if prices else None
    max_conf = max((int(q.get("match_confidence", 0) or 0) for q in valid_quotes), default=0)
    avg_conf = (
        round(sum(int(q.get("match_confidence", 0) or 0) for q in valid_quotes) / num_sources, 1)
        if num_sources > 0
        else 0.0
    )

    diff_vs_median_pct: Optional[float] = None
    diff_vs_min_pct: Optional[float] = None
    if bid_unit_price and median_price and median_price > 0:
        diff_vs_median_pct = round(((bid_unit_price - median_price) / median_price) * 100.0, 2)
    if bid_unit_price and min_price and min_price > 0:
        diff_vs_min_pct = round(((bid_unit_price - min_price) / min_price) * 100.0, 2)

    # Best reference URL (lowest valid quote in pool)
    ref_quote = min(pool, key=lambda q: float(q["price_vnd"])) if pool else None
    ref_url = ref_quote.get("source_url", "") if ref_quote else ""
    ref_source = ref_quote.get("source_name", "") if ref_quote else ""

    notes_parts: List[str] = []
    if review_reason:
        notes_parts.append(review_reason)

    # Status classification
    is_custom_or_manual = bool(can_manual_review or item.get("can_manual_review"))
    if (
        is_custom_or_manual
        or num_sources < config.min_valid_sources
        or max_conf < config.min_match_confidence
        or bid_unit_price is None
        or median_price is None
    ):
        status = STATUS_LOW_CONF
        if num_sources < config.min_valid_sources:
            notes_parts.append(f"Ít nguồn hợp lệ ({num_sources}/{config.min_valid_sources})")
        if num_sources > 0 and max_conf < config.min_match_confidence:
            notes_parts.append(f"Độ khớp thấp (max {max_conf}%)")
        if is_custom_or_manual and "gia công" not in " ".join(notes_parts).lower() and not review_reason:
            notes_parts.append("Cần kiểm tra thủ công")
        if bid_unit_price is None:
            notes_parts.append("Thiếu đơn giá trúng thầu")
    elif diff_vs_median_pct is not None and diff_vs_median_pct > config.alert_threshold_pct:
        status = STATUS_HIGH_ALERT
        notes_parts.append(
            f"Cao hơn trung vị thị trường {diff_vs_median_pct:.1f}% (ngưỡng {config.alert_threshold_pct:.1f}%)"
        )
    else:
        status = STATUS_OK

    return {
        "ma_tbmt": pkg.get("ma_tbmt", ""),
        "ten_goi_thau": pkg.get("ten_goi_thau", ""),
        "item_type": item.get("item_type", "goods"),
        "stt": item.get("stt", ""),
        "ten_hang_hoa": item.get("ten_hang_hoa", ""),
        "ky_ma_hieu": item.get("ky_ma_hieu_raw") or item.get("ky_ma_hieu", ""),
        "hang_san_xuat": item.get("hang_san_xuat_raw") or item.get("hang_san_xuat", ""),
        "xuat_xu": item.get("xuat_xu", ""),
        "don_vi_tinh": item.get("don_vi_tinh", ""),
        "so_luong": item.get("so_luong"),
        "don_gia_trung_thau_vnd": bid_unit_price,
        "thanh_tien_vnd": item.get("thanh_tien_vnd"),
        "min_market_price_vnd": round(min_price, 0) if min_price is not None else None,
        "median_market_price_vnd": round(median_price, 0) if median_price is not None else None,
        "num_sources": num_sources,
        "avg_match_confidence": avg_conf,
        "diff_vs_median_pct": diff_vs_median_pct,
        "diff_vs_min_pct": diff_vs_min_pct,
        "status": status,
        "can_manual_review": is_custom_or_manual,
        "reference_source": ref_source,
        "reference_url": ref_url,
        "queries_used": " | ".join(queries),
        "notes": "; ".join(notes_parts),
    }
