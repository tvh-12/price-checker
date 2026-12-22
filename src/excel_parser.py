"""Parser for muasamcong Excel exports (goods & related services) and HTML table rows."""

from __future__ import annotations

import logging
import re
import unicodedata
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import openpyxl

logger = logging.getLogger(__name__)

MISSING_TOKENS = {
    "",
    "-",
    "--",
    "n/a",
    "na",
    "none",
    "null",
    "khong co",
    "không có",
    "khong ap dung",
    "không áp dụng",
    "chua co",
    "chưa có",
    "dat hang gia cong theo yeu cau",
    "đặt hàng gia công theo yêu cầu",
    "gia cong theo yeu cau",
    "gia công theo yêu cầu",
}

TOTAL_ROW_KEYWORDS = (
    "tong cong",
    "tong gia tri",
    "tong so",
    "tong thanh tien",
    "cong truoc thue",
    "cong sau thue",
)


def strip_accents(text: str) -> str:
    """Lowercase text and remove Vietnamese diacritics for robust header matching."""
    if not text:
        return ""
    text = text.replace("Đ", "D").replace("đ", "d")
    normalized = unicodedata.normalize("NFD", text)
    without_marks = "".join(ch for ch in normalized if unicodedata.category(ch) != "Mn")
    return re.sub(r"\s+", " ", without_marks.lower()).strip()


def clean_text(value: Any) -> str:
    """Convert cell value to trimmed string without trailing `.0` for integer floats."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    text = str(value).strip()
    return re.sub(r"\s+", " ", text)


def is_missing_or_custom(value: Any) -> bool:
    """Return True if value is empty, 'Không có', or custom-manufactured."""
    text = clean_text(value)
    if not text:
        return True
    norm = strip_accents(text)
    if norm in MISSING_TOKENS:
        return True
    if "khong co" in norm or "gia cong theo yeu cau" in norm or "san xuat theo yeu cau" in norm:
        return True
    return False


def parse_vnd_amount(value: Any) -> Optional[float]:
    """Parse Vietnamese currency/number strings into float.

    Examples:
        "5.300.000" -> 5300000.0
        "5.300.000,50" -> 5300000.5
        "5,300,000 VND" -> 5300000.0
        "12.500 đ" -> 12500.0
        "Không có" / "" / None -> None
    """
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)

    text = clean_text(value)
    if not text or is_missing_or_custom(text):
        return None

    # Strip currency symbols/words while preserving digits, dot, comma, minus.
    cleaned = re.sub(r"(?i)(vnđ|vnd|đồng|dong|usd|eur|đ|\$|\€)", "", text)
    cleaned = re.sub(r"\s+", "", cleaned)
    if not cleaned:
        return None

    # Extract first numeric-looking token
    m = re.search(r"-?\d[\d.,]*", cleaned)
    if not m:
        return None
    num = m.group(0)

    has_dot = "." in num
    has_comma = "," in num

    if has_dot and has_comma:
        # Decide decimal separator by the rightmost separator
        if num.rfind(",") > num.rfind("."):
            # Vietnamese/EU style: 1.234.567,89
            num = num.replace(".", "").replace(",", ".")
        else:
            # US style: 1,234,567.89
            num = num.replace(",", "")
    elif has_dot:
        parts = num.split(".")
        # Multiple dots -> thousands separators (e.g. 5.300.000)
        if len(parts) > 2:
            num = "".join(parts)
        elif len(parts) == 2:
            # Single dot followed by exactly 3 digits -> thousands separator in VN context
            if len(parts[1]) == 3 and parts[0].lstrip("-").isdigit():
                num = "".join(parts)
            # Otherwise decimal point (e.g. 12.5)
    elif has_comma:
        parts = num.split(",")
        if len(parts) > 2:
            num = "".join(parts)
        elif len(parts) == 2:
            if len(parts[1]) == 3 and parts[0].lstrip("-").isdigit():
                num = "".join(parts)
            else:
                num = ".".join(parts)

    try:
        return float(num)
    except ValueError:
        logger.debug("Could not parse numeric amount from %r (normalized %r)", value, num)
        return None


def _is_total_row(row_values: Sequence[Any]) -> bool:
    joined = " ".join(strip_accents(clean_text(v)) for v in row_values[:4] if v is not None)
    if not joined:
        return False
    if joined in {"cong", "tong"}:
        return True
    return any(kw in joined for kw in TOTAL_ROW_KEYWORDS)


def _detect_column_map(headers: Sequence[str]) -> Tuple[str, Dict[str, int]]:
    """Map normalized header strings to canonical field names and detect table type."""
    norm_headers = [strip_accents(h) for h in headers]

    def find_col(patterns: Sequence[str], exclude: Sequence[str] = ()) -> Optional[int]:
        for idx, h in enumerate(norm_headers):
            if not h:
                continue
            if any(ex in h for ex in exclude):
                continue
            if any(pat in h for pat in patterns):
                return idx
        return None

    is_service = any(
        "mo ta dich vu" in h or "dich vu lien quan" in h or "thoi gian giao hang" in h
        for h in norm_headers
    ) and not any("ky ma hieu" in h or "hang san xuat" in h for h in norm_headers)

    col_map: Dict[str, int] = {}
    mappings: Dict[str, Tuple[Sequence[str], Sequence[str]]] = {
        "stt": (("stt", "so tt", "so thu tu"), ()),
        "ten_hang_hoa": (
            (
                "danh muc hang hoa",
                "ten hang hoa",
                "mo ta dich vu",
                "ten dich vu",
                "hang hoa",
                "noi dung",
            ),
            ("ma ", "nhom"),
        ),
        "ky_ma_hieu": (("ky ma hieu", "ma hieu", "model", "ma san pham", "chung loai"), ()),
        "nhan_hieu": (("nhan hieu", "thuong hieu", "brand"), ()),
        "nam_san_xuat": (("nam san xuat", "nam sx"), ()),
        "xuat_xu": (("xuat xu", "nuoc san xuat", "origin"), ()),
        "hang_san_xuat": (("hang san xuat", "nha san xuat", "hang sx", "manufacturer"), ()),
        "cau_hinh": (
            ("cau hinh", "tinh nang", "thong so", "quy cach", "dac tinh", "yeu cau ky thuat"),
            (),
        ),
        "don_vi_tinh": (("don vi tinh", "dvt"), ()),
        "so_luong": (("so luong", "khoi luong moi thau", "khoi luong", "sl"), ()),
        "don_gia_vnd": (
            ("don gia trung thau", "don gia du thau", "don gia", "gia don vi"),
            ("thanh tien",),
        ),
        "thanh_tien_vnd": (("thanh tien", "tong gia", "gia trung thau"), ()),
        "dia_diem": (("dia diem thuc hien", "dia diem"), ()),
        "ngay_hoan_thanh": (("ngay hoan thanh",), ()),
        "tien_do": (("thoi gian giao hang", "tien do cung cap", "tien do"), ()),
    }

    for field, (patterns, exclude) in mappings.items():
        idx = find_col(patterns, exclude)
        if idx is not None:
            col_map[field] = idx

    table_type = "service" if is_service else "goods"
    return table_type, col_map


def _extract_meta_from_top_rows(rows: Sequence[Sequence[Any]]) -> Dict[str, str]:
    """Extract Mã TBMT and Tên gói thầu from metadata rows above the header."""
    meta = {"ma_tbmt": "", "ten_goi_thau": ""}
    tbmt_pattern = re.compile(r"\b(IB\d{10,}|20\d{2}\d{6,})\b", re.IGNORECASE)

    for row in rows[:8]:
        texts = [clean_text(c) for c in row if clean_text(c)]
        if not texts:
            continue
        joined = " ".join(texts)
        norm = strip_accents(joined)

        if not meta["ma_tbmt"] and ("ma tbmt" in norm or "so tbmt" in norm or tbmt_pattern.search(joined)):
            if len(texts) >= 2 and ("ma tbmt" in strip_accents(texts[0]) or "so tbmt" in strip_accents(texts[0])):
                meta["ma_tbmt"] = texts[1]
            else:
                m = tbmt_pattern.search(joined)
                if m:
                    meta["ma_tbmt"] = m.group(1)
                elif ":" in joined:
                    meta["ma_tbmt"] = joined.split(":", 1)[1].strip()

        if not meta["ten_goi_thau"] and "ten goi thau" in norm:
            if len(texts) >= 2 and "ten goi thau" in strip_accents(texts[0]):
                meta["ten_goi_thau"] = texts[1]
            elif ":" in joined:
                meta["ten_goi_thau"] = joined.split(":", 1)[1].strip()

    return meta


def _find_header_row_index(rows: Sequence[Sequence[Any]]) -> Optional[int]:
    """Locate the header row index inside the first 25 rows."""
    best_idx: Optional[int] = None
    best_score = 0
    keywords = (
        "stt",
        "danh muc",
        "ten hang hoa",
        "mo ta dich vu",
        "ky ma hieu",
        "nhan hieu",
        "hang san xuat",
        "so luong",
        "khoi luong",
        "don gia",
        "thanh tien",
    )
    for idx, row in enumerate(rows[:25]):
        joined = " | ".join(strip_accents(clean_text(c)) for c in row if c is not None)
        if not joined:
            continue
        score = sum(1 for kw in keywords if kw in joined)
        if score > best_score and score >= 2:
            best_score = score
            best_idx = idx
    return best_idx


def normalize_table_rows(
    headers: Sequence[str],
    data_rows: Sequence[Sequence[Any]],
    meta: Optional[Dict[str, str]] = None,
) -> Tuple[Dict[str, str], List[Dict[str, Any]]]:
    """Normalize raw table rows (from Excel or HTML) into structured item dicts."""
    table_type, col_map = _detect_column_map(headers)
    result_meta = dict(meta or {})
    result_meta.setdefault("ma_tbmt", "")
    result_meta.setdefault("ten_goi_thau", "")
    result_meta["table_type"] = table_type

    if "ten_hang_hoa" not in col_map and "don_gia_vnd" not in col_map:
        logger.warning("Could not detect required columns from headers: %s", headers)
        return result_meta, []

    items: List[Dict[str, Any]] = []
    for raw_row in data_rows:
        if not raw_row or all(not clean_text(c) for c in raw_row):
            continue
        if _is_total_row(raw_row):
            continue

        def get_cell(field: str) -> Any:
            idx = col_map.get(field)
            if idx is None or idx >= len(raw_row):
                return ""
            return raw_row[idx]

        name = clean_text(get_cell("ten_hang_hoa"))
        if not name:
            continue

        ky_ma_hieu = clean_text(get_cell("ky_ma_hieu"))
        nhan_hieu = clean_text(get_cell("nhan_hieu"))
        hang_sx = clean_text(get_cell("hang_san_xuat"))
        cau_hinh = clean_text(get_cell("cau_hinh"))
        so_luong = parse_vnd_amount(get_cell("so_luong"))
        don_gia = parse_vnd_amount(get_cell("don_gia_vnd"))
        thanh_tien = parse_vnd_amount(get_cell("thanh_tien_vnd"))

        # Compute unit price from total / qty when missing
        if don_gia is None and thanh_tien is not None and so_luong and so_luong > 0:
            don_gia = thanh_tien / so_luong
        if thanh_tien is None and don_gia is not None and so_luong is not None:
            thanh_tien = don_gia * so_luong

        can_manual = (
            table_type == "service"
            or (
                is_missing_or_custom(ky_ma_hieu)
                and is_missing_or_custom(nhan_hieu)
                and is_missing_or_custom(hang_sx)
            )
            or is_missing_or_custom(ky_ma_hieu)
            and "gia cong" in strip_accents(name + " " + cau_hinh)
        )

        items.append(
            {
                "item_type": table_type,
                "stt": clean_text(get_cell("stt")) or str(len(items) + 1),
                "ten_hang_hoa": name,
                "ky_ma_hieu": "" if is_missing_or_custom(ky_ma_hieu) else ky_ma_hieu,
                "ky_ma_hieu_raw": ky_ma_hieu,
                "nhan_hieu": "" if is_missing_or_custom(nhan_hieu) else nhan_hieu,
                "nam_san_xuat": clean_text(get_cell("nam_san_xuat")),
                "xuat_xu": clean_text(get_cell("xuat_xu")),
                "hang_san_xuat": "" if is_missing_or_custom(hang_sx) else hang_sx,
                "hang_san_xuat_raw": hang_sx,
                "cau_hinh": cau_hinh,
                "don_vi_tinh": clean_text(get_cell("don_vi_tinh")),
                "so_luong": so_luong,
                "don_gia_vnd": don_gia,
                "thanh_tien_vnd": thanh_tien,
                "dia_diem": clean_text(get_cell("dia_diem")),
                "ngay_hoan_thanh": clean_text(get_cell("ngay_hoan_thanh")),
                "tien_do": clean_text(get_cell("tien_do")),
                "can_manual_review": can_manual,
            }
        )

    return result_meta, items


def parse_excel_file(excel_path: Path | str) -> Tuple[Dict[str, str], List[Dict[str, Any]]]:
    """Parse a muasamcong `.xlsx` file (supports both goods and related services).

    For the related services format, handles:
      - Sheet `Danh sách hàng hóa`
      - Row 2: `Mã TBMT`
      - Row 3: `Tên gói thầu`
      - Row 4: header row
      - Last row: total summary (skipped)
    """
    path = Path(excel_path)
    if not path.exists():
        raise FileNotFoundError(f"Excel file not found: {path}")

    wb = openpyxl.load_workbook(str(path), data_only=True)
    try:
        # Prefer sheet named 'Danh sách hàng hóa' if present
        target_sheet = wb.sheetnames[0]
        for sname in wb.sheetnames:
            norm_name = strip_accents(sname)
            if "danh sach hang hoa" in norm_name or "hang hoa" in norm_name or "dich vu" in norm_name:
                target_sheet = sname
                break

        ws = wb[target_sheet]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()

    if not rows:
        return {"ma_tbmt": "", "ten_goi_thau": "", "sheet_name": target_sheet, "table_type": "goods"}, []

    header_idx = _find_header_row_index(rows)
    if header_idx is None:
        logger.warning("Could not locate header row in %s (sheet=%s)", path, target_sheet)
        return {"ma_tbmt": "", "ten_goi_thau": "", "sheet_name": target_sheet, "table_type": "goods"}, []

    meta = _extract_meta_from_top_rows(rows[:header_idx])
    meta["sheet_name"] = target_sheet

    headers = [clean_text(c) for c in rows[header_idx]]
    data_rows = rows[header_idx + 1 :]
    return normalize_table_rows(headers, data_rows, meta=meta)
