"""Report exporter generating styled Excel (.xlsx), JSON, and CSV outputs."""

from __future__ import annotations

import csv
import json
import re
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List

import openpyxl
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .comparator import STATUS_HIGH_ALERT, STATUS_LOW_CONF, STATUS_OK

HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
BODY_FONT = Font(name="Calibri", size=10)
LINK_FONT = Font(name="Calibri", size=10, color="0563C1", underline="single")

RED_FILL = PatternFill(start_color="FDE2E1", end_color="FDE2E1", fill_type="solid")
RED_FONT = Font(name="Calibri", size=10, bold=True, color="9C0006")
YELLOW_FILL = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")
YELLOW_FONT = Font(name="Calibri", size=10, bold=True, color="856404")
GREEN_FILL = PatternFill(start_color="E2F0D9", end_color="E2F0D9", fill_type="solid")
GREEN_FONT = Font(name="Calibri", size=10, bold=True, color="274E13")

THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)


def _safe_slug(text: str) -> str:
    slug = re.sub(r"[^0-9A-Za-zÀ-ỹ_-]+", "_", (text or "report").strip())
    return slug.strip("_")[:40] or "report"


def _style_header_row(ws, num_cols: int) -> None:
    ws.row_dimensions[1].height = 28
    for col in range(1, num_cols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(num_cols)}1"


def _auto_fit_columns(ws, max_width: int = 48) -> None:
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        longest = 10
        for cell in col:
            val = cell.value
            if val is None:
                continue
            length = len(str(val))
            if length > longest:
                longest = length
        ws.column_dimensions[col_letter].width = min(max(longest + 3, 12), max_width)


def export_reports(
    keyword: str,
    packages: List[Dict[str, Any]],
    comparisons: List[Dict[str, Any]],
    web_sources: List[Dict[str, Any]],
    output_dir: Path,
) -> Dict[str, Path]:
    """Export Excel (3 sheets), JSON, and CSV reports and return created file paths."""
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    stem = f"{_safe_slug(keyword)}_{ts}"

    xlsx_path = output_dir / f"{stem}.xlsx"
    json_path = output_dir / f"{stem}.json"
    csv_path = output_dir / f"{stem}.csv"

    wb = openpyxl.Workbook()

    # === Sheet 1: Tổng quan gói thầu ===
    ws_pkg = wb.active
    ws_pkg.title = "Tổng quan gói thầu"
    pkg_headers = [
        "Mã TBMT",
        "Tên gói thầu",
        "Chủ đầu tư",
        "Nhà thầu trúng thầu",
        "Giá trúng thầu (VND)",
        "Ngày phê duyệt KQLCNT",
        "Nguồn dữ liệu",
        "Số mặt hàng",
        "Số cảnh báo HIGH",
        "Số mục LOW_CONF",
        "URL chi tiết",
    ]
    ws_pkg.append(pkg_headers)
    _style_header_row(ws_pkg, len(pkg_headers))

    for pkg in packages:
        tbmt = pkg.get("ma_tbmt", "")
        pkg_rows = [c for c in comparisons if c.get("ma_tbmt") == tbmt]
        n_high = sum(1 for c in pkg_rows if c.get("status") == STATUS_HIGH_ALERT)
        n_low = sum(1 for c in pkg_rows if c.get("status") == STATUS_LOW_CONF)
        row_idx = ws_pkg.max_row + 1
        values = [
            tbmt,
            pkg.get("ten_goi_thau", ""),
            pkg.get("chu_dau_tu", ""),
            pkg.get("nha_thau_trung_thau", ""),
            pkg.get("gia_trung_thau_vnd"),
            pkg.get("ngay_phe_duyet", ""),
            pkg.get("source_type", ""),
            len(pkg_rows),
            n_high,
            n_low,
            pkg.get("detail_url", ""),
        ]
        ws_pkg.append(values)
        for col in range(1, len(pkg_headers) + 1):
            c = ws_pkg.cell(row=row_idx, column=col)
            c.font = BODY_FONT
            c.border = THIN_BORDER
            c.alignment = Alignment(vertical="center", wrap_text=(col in (2, 3, 4)))
        ws_pkg.cell(row=row_idx, column=5).number_format = "#,##0"
        url_cell = ws_pkg.cell(row=row_idx, column=11)
        if pkg.get("detail_url"):
            url_cell.hyperlink = pkg["detail_url"]
            url_cell.font = LINK_FONT
    _auto_fit_columns(ws_pkg)

    # === Sheet 2: Chi tiết so sánh giá ===
    ws_cmp = wb.create_sheet("Chi tiết so sánh giá")
    cmp_headers = [
        "Mã TBMT",
        "STT",
        "Loại",
        "Tên hàng hóa / dịch vụ",
        "Ký mã hiệu",
        "Hãng sản xuất",
        "ĐVT",
        "SL",
        "Đơn giá trúng thầu (VND)",
        "Thành tiền (VND)",
        "Giá TT min (VND)",
        "Giá TT trung vị (VND)",
        "Số nguồn",
        "Độ khớp TB (%)",
        "Chênh vs Trung vị (%)",
        "Chênh vs Min (%)",
        "Trạng thái",
        "Nguồn tham khảo",
        "Ghi chú",
    ]
    ws_cmp.append(cmp_headers)
    _style_header_row(ws_cmp, len(cmp_headers))

    for row in comparisons:
        row_idx = ws_cmp.max_row + 1
        status = row.get("status", STATUS_LOW_CONF)
        ws_cmp.append(
            [
                row.get("ma_tbmt", ""),
                row.get("stt", ""),
                row.get("item_type", ""),
                row.get("ten_hang_hoa", ""),
                row.get("ky_ma_hieu", ""),
                row.get("hang_san_xuat", ""),
                row.get("don_vi_tinh", ""),
                row.get("so_luong"),
                row.get("don_gia_trung_thau_vnd"),
                row.get("thanh_tien_vnd"),
                row.get("min_market_price_vnd"),
                row.get("median_market_price_vnd"),
                row.get("num_sources", 0),
                row.get("avg_match_confidence", 0),
                row.get("diff_vs_median_pct"),
                row.get("diff_vs_min_pct"),
                status,
                row.get("reference_source") or row.get("reference_url", ""),
                row.get("notes", ""),
            ]
        )

        row_fill = None
        if status == STATUS_HIGH_ALERT:
            row_fill = RED_FILL
        elif status == STATUS_LOW_CONF:
            row_fill = YELLOW_FILL

        for col in range(1, len(cmp_headers) + 1):
            c = ws_cmp.cell(row=row_idx, column=col)
            c.font = BODY_FONT
            c.border = THIN_BORDER
            c.alignment = Alignment(vertical="center", wrap_text=(col in (4, 19)))
            if row_fill is not None:
                c.fill = row_fill

        for money_col in (9, 10, 11, 12):
            ws_cmp.cell(row=row_idx, column=money_col).number_format = "#,##0"
        for pct_col in (15, 16):
            ws_cmp.cell(row=row_idx, column=pct_col).number_format = '0.0"%"'

        status_cell = ws_cmp.cell(row=row_idx, column=17)
        if status == STATUS_HIGH_ALERT:
            status_cell.fill = RED_FILL
            status_cell.font = RED_FONT
        elif status == STATUS_LOW_CONF:
            status_cell.fill = YELLOW_FILL
            status_cell.font = YELLOW_FONT
        else:
            status_cell.fill = GREEN_FILL
            status_cell.font = GREEN_FONT

        ref_url = row.get("reference_url", "")
        if ref_url:
            rc = ws_cmp.cell(row=row_idx, column=18)
            rc.hyperlink = ref_url
            rc.font = LINK_FONT

    # Conditional Formatting rules (dynamic for Excel editing)
    last_cmp_row = max(2, ws_cmp.max_row)
    cf_range = f"A2:{get_column_letter(len(cmp_headers))}{last_cmp_row}"
    ws_cmp.conditional_formatting.add(
        cf_range,
        FormulaRule(formula=['$Q2="HIGH_PRICE_ALERT"'], fill=RED_FILL),
    )
    ws_cmp.conditional_formatting.add(
        cf_range,
        FormulaRule(formula=['$Q2="LOW_CONFIDENCE"'], fill=YELLOW_FILL),
    )
    _auto_fit_columns(ws_cmp)

    # === Sheet 3: Dữ liệu nguồn web ===
    ws_web = wb.create_sheet("Dữ liệu nguồn web")
    web_headers = [
        "Mã TBMT",
        "STT hàng",
        "Tên hàng trúng thầu",
        "Truy vấn",
        "Nguồn",
        "Sản phẩm khớp",
        "Model khớp",
        "Giá gốc",
        "Tiền tệ",
        "Giá quy đổi (VND)",
        "VAT",
        "Độ khớp (%)",
        "Ghi chú",
        "URL nguồn",
    ]
    ws_web.append(web_headers)
    _style_header_row(ws_web, len(web_headers))

    for src in web_sources:
        row_idx = ws_web.max_row + 1
        ws_web.append(
            [
                src.get("ma_tbmt", ""),
                src.get("stt", ""),
                src.get("bid_item_name", ""),
                src.get("query_used", ""),
                src.get("source_name", ""),
                src.get("matched_product_name", ""),
                src.get("matched_model", ""),
                src.get("price_raw", ""),
                src.get("currency", "VND"),
                src.get("price_vnd"),
                src.get("vat_included", "unknown"),
                src.get("match_confidence", 0),
                src.get("notes", ""),
                src.get("source_url", ""),
            ]
        )
        for col in range(1, len(web_headers) + 1):
            c = ws_web.cell(row=row_idx, column=col)
            c.font = BODY_FONT
            c.border = THIN_BORDER
            c.alignment = Alignment(vertical="center", wrap_text=(col in (3, 6, 13)))
        ws_web.cell(row=row_idx, column=10).number_format = "#,##0"
        u_cell = ws_web.cell(row=row_idx, column=14)
        if src.get("source_url"):
            u_cell.hyperlink = src["source_url"]
            u_cell.font = LINK_FONT
    _auto_fit_columns(ws_web)

    wb.save(str(xlsx_path))

    # === JSON Export ===
    payload = {
        "keyword": keyword,
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "packages": packages,
        "comparisons": comparisons,
        "web_sources": web_sources,
    }
    json_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    # === CSV Export ===
    if comparisons:
        fieldnames = list(comparisons[0].keys())
        with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()
            writer.writerows(comparisons)
    else:
        csv_path.write_text("", encoding="utf-8-sig")

    return {"xlsx": xlsx_path, "json": json_path, "csv": csv_path}
