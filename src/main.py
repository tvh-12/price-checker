"""CLI entry point for muasamcong-price-checker."""

from __future__ import annotations

import argparse
import logging
import sys
from pathlib import Path
from typing import Any, Dict, List

from .comparator import STATUS_HIGH_ALERT, STATUS_LOW_CONF, STATUS_OK, compare_item_prices
from .config import load_config
from .db import Database
from .excel_parser import parse_excel_file
from .price_search import search_market_prices
from .query_builder import build_search_queries
from .reporter import export_reports
from .scraper_muasamcong import MockBidProvider, MuasamcongPlaywrightScraper

logger = logging.getLogger(__name__)


def _parse_args(argv: List[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        prog="muasamcong-price-checker",
        description=(
            "Thu thập giá trúng thầu trên muasamcong.mof.gov.vn và so sánh với "
            "giá thị trường đa nguồn trên Internet."
        ),
    )
    parser.add_argument("--keyword", type=str, default="", help="Từ khóa tìm kiếm trên muasamcong")
    parser.add_argument("--limit", type=int, default=5, help="Số gói thầu tối đa cần thu thập")
    parser.add_argument(
        "--input-excel",
        type=str,
        default=None,
        help="Chạy riêng từ file Excel (.xlsx) có sẵn, bỏ qua bước Playwright",
    )
    parser.add_argument(
        "--threshold",
        type=float,
        default=None,
        help="Ngưỡng %% chênh lệch cảnh báo HIGH_PRICE_ALERT (mặc định từ .env hoặc 20)",
    )
    parser.add_argument(
        "--mock",
        action="store_true",
        help="Chạy chế độ mock (không cần trình duyệt thật hay API key)",
    )
    mode_group = parser.add_mutually_exclusive_group()
    mode_group.add_argument("--headed", action="store_true", help="Mở trình duyệt có giao diện")
    mode_group.add_argument("--headless", action="store_true", help="Chạy trình duyệt ẩn (mặc định)")
    parser.add_argument(
        "--force",
        action="store_true",
        help="Quét lại kể cả các mã TBMT đã lưu trong SQLite",
    )
    parser.add_argument("--output-dir", type=str, default=None, help="Thư mục xuất báo cáo")
    parser.add_argument("--verbose", action="store_true", help="Hiển thị log DEBUG")
    return parser.parse_args(argv)


def _setup_logging(verbose: bool) -> None:
    level = logging.DEBUG if verbose else logging.INFO
    logging.basicConfig(
        level=level,
        format="%(asctime)s | %(levelname)-7s | %(name)s | %(message)s",
        datefmt="%H:%M:%S",
    )


def run_pipeline(args: argparse.Namespace) -> int:
    headless = False if args.headed else True
    overrides: Dict[str, Any] = {
        "keyword": args.keyword,
        "limit": max(1, args.limit),
        "headless": headless,
        "mock": args.mock,
        "force": args.force,
    }
    if args.input_excel:
        overrides["input_excel"] = args.input_excel
    if args.threshold is not None:
        overrides["alert_threshold_pct"] = args.threshold
    if args.output_dir:
        overrides["output_dir"] = args.output_dir

    cfg = load_config(**overrides)
    cfg.ensure_dirs()

    if not cfg.input_excel and not cfg.keyword:
        logger.error("Vui lòng cung cấp --keyword hoặc --input-excel.")
        return 2

    label = cfg.keyword or (cfg.input_excel.stem if cfg.input_excel else "report")
    logger.info(
        "Starting muasamcong-price-checker | target=%r | limit=%d | threshold=%.1f%% | mock=%s | search=%s",
        label,
        cfg.limit,
        cfg.alert_threshold_pct,
        cfg.mock,
        cfg.resolved_search_provider(),
    )

    with Database(cfg.db_path) as db:
        packages: List[Dict[str, Any]] = []

        if cfg.input_excel:
            logger.info("Parsing input Excel file: %s", cfg.input_excel)
            meta, items = parse_excel_file(cfg.input_excel)
            ma_tbmt = meta.get("ma_tbmt") or cfg.input_excel.stem
            packages.append(
                {
                    "ma_tbmt": ma_tbmt,
                    "ten_goi_thau": meta.get("ten_goi_thau") or cfg.input_excel.name,
                    "chu_dau_tu": "",
                    "nha_thau_trung_thau": "",
                    "gia_trung_thau_vnd": sum(
                        float(i["thanh_tien_vnd"]) for i in items if i.get("thanh_tien_vnd") is not None
                    )
                    or None,
                    "ngay_phe_duyet": "",
                    "detail_url": "",
                    "status": "Từ file Excel",
                    "source_type": f"local_excel_{meta.get('table_type', 'goods')}",
                    "items": items,
                }
            )
            logger.info("Parsed %d items (table_type=%s)", len(items), meta.get("table_type"))
        else:
            provider = MockBidProvider() if cfg.mock else MuasamcongPlaywrightScraper(cfg)
            packages = provider.collect(
                keyword=cfg.keyword,
                limit=cfg.limit,
                db=db,
                force=cfg.force,
            )

        if not packages:
            logger.info("Không có gói thầu mới nào cần xử lý.")
            return 0

        comparisons: List[Dict[str, Any]] = []
        web_sources: List[Dict[str, Any]] = []

        for pkg in packages:
            tbmt = pkg.get("ma_tbmt", "")
            items = pkg.get("items", [])
            db.upsert_package(pkg, keyword=label)
            item_ids = db.replace_bid_items(tbmt, items)

            for idx, item in enumerate(items):
                bid_item_id = item_ids[idx] if idx < len(item_ids) else None
                plan = build_search_queries(item, cfg)
                quotes = search_market_prices(item, plan.queries, cfg)
                db.save_market_prices(bid_item_id, tbmt, quotes)

                cmp_row = compare_item_prices(
                    pkg=pkg,
                    item=item,
                    quotes=quotes,
                    queries=plan.queries,
                    config=cfg,
                    can_manual_review=plan.can_manual_review,
                    review_reason=plan.reason,
                )
                comparisons.append(cmp_row)

                for q in quotes:
                    web_sources.append(
                        {
                            "ma_tbmt": tbmt,
                            "stt": item.get("stt", ""),
                            "bid_item_name": item.get("ten_hang_hoa", ""),
                            **q,
                        }
                    )

        paths = export_reports(
            keyword=label,
            packages=packages,
            comparisons=comparisons,
            web_sources=web_sources,
            output_dir=cfg.output_dir,
        )

    n_ok = sum(1 for c in comparisons if c["status"] == STATUS_OK)
    n_high = sum(1 for c in comparisons if c["status"] == STATUS_HIGH_ALERT)
    n_low = sum(1 for c in comparisons if c["status"] == STATUS_LOW_CONF)

    logger.info(
        "Done! Packages=%d | Items=%d (OK=%d, HIGH_PRICE_ALERT=%d, LOW_CONFIDENCE=%d)",
        len(packages),
        len(comparisons),
        n_ok,
        n_high,
        n_low,
    )
    logger.info("Excel report : %s", paths["xlsx"])
    logger.info("JSON report  : %s", paths["json"])
    logger.info("CSV report   : %s", paths["csv"])
    return 0


def main(argv: List[str] | None = None) -> int:
    args = _parse_args(argv)
    _setup_logging(args.verbose)
    return run_pipeline(args)


if __name__ == "__main__":
    sys.exit(main())
