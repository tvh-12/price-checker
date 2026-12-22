"""SQLite persistence layer for deduplication and price history."""

from __future__ import annotations

import logging
import sqlite3
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional

logger = logging.getLogger(__name__)


def _utc_now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


class Database:
    """Simple SQLite store tracking processed TBMT packages, items, and market quotes."""

    def __init__(self, db_path: Path) -> None:
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.conn = sqlite3.connect(str(self.db_path))
        self.conn.row_factory = sqlite3.Row
        self._init_schema()

    def _init_schema(self) -> None:
        cur = self.conn.cursor()
        cur.executescript(
            """
            CREATE TABLE IF NOT EXISTS packages (
                ma_tbmt TEXT PRIMARY KEY,
                keyword TEXT,
                ten_goi_thau TEXT,
                chu_dau_tu TEXT,
                nha_thau_trung_thau TEXT,
                gia_trung_thau_vnd REAL,
                ngay_phe_duyet TEXT,
                detail_url TEXT,
                status TEXT,
                source_type TEXT,
                created_at TEXT,
                updated_at TEXT
            );

            CREATE TABLE IF NOT EXISTS bid_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                ma_tbmt TEXT NOT NULL,
                item_type TEXT,
                stt TEXT,
                ten_hang_hoa TEXT,
                ky_ma_hieu TEXT,
                nhan_hieu TEXT,
                nam_san_xuat TEXT,
                xuat_xu TEXT,
                hang_san_xuat TEXT,
                cau_hinh TEXT,
                don_vi_tinh TEXT,
                so_luong REAL,
                don_gia_vnd REAL,
                thanh_tien_vnd REAL,
                dia_diem TEXT,
                ngay_hoan_thanh TEXT,
                tien_do TEXT,
                can_manual_review INTEGER DEFAULT 0,
                created_at TEXT,
                FOREIGN KEY (ma_tbmt) REFERENCES packages(ma_tbmt)
            );

            CREATE TABLE IF NOT EXISTS market_prices (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                bid_item_id INTEGER,
                ma_tbmt TEXT,
                query_used TEXT,
                source_url TEXT,
                source_name TEXT,
                matched_product_name TEXT,
                matched_model TEXT,
                price_raw TEXT,
                currency TEXT,
                price_vnd REAL,
                vat_included TEXT,
                match_confidence INTEGER,
                notes TEXT,
                checked_at TEXT,
                FOREIGN KEY (bid_item_id) REFERENCES bid_items(id)
            );

            CREATE INDEX IF NOT EXISTS idx_bid_items_tbmt ON bid_items(ma_tbmt);
            CREATE INDEX IF NOT EXISTS idx_market_prices_item ON market_prices(bid_item_id);
            """
        )
        self.conn.commit()

    def close(self) -> None:
        self.conn.close()

    def __enter__(self) -> "Database":
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        self.close()

    def is_package_processed(self, ma_tbmt: str) -> bool:
        """Return True if `ma_tbmt` already exists in packages table."""
        if not ma_tbmt:
            return False
        row = self.conn.execute(
            "SELECT 1 FROM packages WHERE ma_tbmt = ? LIMIT 1",
            (ma_tbmt.strip(),),
        ).fetchone()
        return row is not None

    def upsert_package(self, pkg: Dict[str, Any], keyword: str = "") -> None:
        """Insert or update a bid package record."""
        now = _utc_now()
        self.conn.execute(
            """
            INSERT INTO packages (
                ma_tbmt, keyword, ten_goi_thau, chu_dau_tu, nha_thau_trung_thau,
                gia_trung_thau_vnd, ngay_phe_duyet, detail_url, status,
                source_type, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(ma_tbmt) DO UPDATE SET
                keyword = excluded.keyword,
                ten_goi_thau = excluded.ten_goi_thau,
                chu_dau_tu = excluded.chu_dau_tu,
                nha_thau_trung_thau = excluded.nha_thau_trung_thau,
                gia_trung_thau_vnd = excluded.gia_trung_thau_vnd,
                ngay_phe_duyet = excluded.ngay_phe_duyet,
                detail_url = excluded.detail_url,
                status = excluded.status,
                source_type = excluded.source_type,
                updated_at = excluded.updated_at
            """,
            (
                pkg.get("ma_tbmt", ""),
                keyword or pkg.get("keyword", ""),
                pkg.get("ten_goi_thau", ""),
                pkg.get("chu_dau_tu", ""),
                pkg.get("nha_thau_trung_thau", ""),
                pkg.get("gia_trung_thau_vnd"),
                pkg.get("ngay_phe_duyet", ""),
                pkg.get("detail_url", ""),
                pkg.get("status", "Có nhà thầu trúng thầu"),
                pkg.get("source_type", ""),
                now,
                now,
            ),
        )
        self.conn.commit()

    def replace_bid_items(self, ma_tbmt: str, items: List[Dict[str, Any]]) -> List[int]:
        """Replace stored bid items for a package and return their new IDs."""
        now = _utc_now()
        cur = self.conn.cursor()
        cur.execute("DELETE FROM bid_items WHERE ma_tbmt = ?", (ma_tbmt,))
        ids: List[int] = []
        for item in items:
            cur.execute(
                """
                INSERT INTO bid_items (
                    ma_tbmt, item_type, stt, ten_hang_hoa, ky_ma_hieu, nhan_hieu,
                    nam_san_xuat, xuat_xu, hang_san_xuat, cau_hinh, don_vi_tinh,
                    so_luong, don_gia_vnd, thanh_tien_vnd, dia_diem, ngay_hoan_thanh,
                    tien_do, can_manual_review, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    ma_tbmt,
                    item.get("item_type", "goods"),
                    str(item.get("stt", "")),
                    item.get("ten_hang_hoa", ""),
                    item.get("ky_ma_hieu", ""),
                    item.get("nhan_hieu", ""),
                    str(item.get("nam_san_xuat", "")),
                    item.get("xuat_xu", ""),
                    item.get("hang_san_xuat", ""),
                    item.get("cau_hinh", ""),
                    item.get("don_vi_tinh", ""),
                    item.get("so_luong"),
                    item.get("don_gia_vnd"),
                    item.get("thanh_tien_vnd"),
                    item.get("dia_diem", ""),
                    item.get("ngay_hoan_thanh", ""),
                    item.get("tien_do", ""),
                    1 if item.get("can_manual_review") else 0,
                    now,
                ),
            )
            ids.append(int(cur.lastrowid))
        self.conn.commit()
        return ids

    def save_market_prices(
        self,
        bid_item_id: Optional[int],
        ma_tbmt: str,
        quotes: List[Dict[str, Any]],
    ) -> None:
        """Persist extracted web price quotes for a bid item."""
        if not quotes:
            return
        now = _utc_now()
        self.conn.executemany(
            """
            INSERT INTO market_prices (
                bid_item_id, ma_tbmt, query_used, source_url, source_name,
                matched_product_name, matched_model, price_raw, currency,
                price_vnd, vat_included, match_confidence, notes, checked_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            [
                (
                    bid_item_id,
                    ma_tbmt,
                    q.get("query_used", ""),
                    q.get("source_url", ""),
                    q.get("source_name", ""),
                    q.get("matched_product_name", ""),
                    q.get("matched_model", ""),
                    str(q.get("price_raw", "")),
                    q.get("currency", "VND"),
                    q.get("price_vnd"),
                    str(q.get("vat_included", "unknown")).lower(),
                    int(q.get("match_confidence", 0) or 0),
                    q.get("notes", ""),
                    now,
                )
                for q in quotes
            ],
        )
        self.conn.commit()
