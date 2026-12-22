"""Unit tests for Vietnamese currency parsing, Excel formats, query builder, and comparator."""

from __future__ import annotations

from pathlib import Path

import openpyxl
import pytest

from src.comparator import STATUS_HIGH_ALERT, STATUS_LOW_CONF, STATUS_OK, compare_item_prices
from src.config import Config
from src.excel_parser import is_missing_or_custom, parse_excel_file, parse_vnd_amount
from src.query_builder import build_search_queries


@pytest.mark.parametrize(
    "raw,expected",
    [
        ("5.300.000", 5300000.0),
        ("5.300.000,50", 5300000.5),
        ("5,300,000", 5300000.0),
        ("12.500 đ", 12500.0),
        ("1.250.000 VND", 1250000.0),
        (250000, 250000.0),
        (0, 0.0),
        ("", None),
        (None, None),
        ("-", None),
        ("Không có", None),
        ("Đặt hàng gia công theo yêu cầu", None),
    ],
)
def test_parse_vnd_amount(raw, expected):
    assert parse_vnd_amount(raw) == expected


@pytest.mark.parametrize(
    "text,expected",
    [
        ("", True),
        ("Không có", True),
        ("Đặt hàng gia công theo yêu cầu", True),
        ("N/A", True),
        ("HL-NĐTH", False),
        ("Arduino", False),
    ],
)
def test_is_missing_or_custom(text, expected):
    assert is_missing_or_custom(text) is expected


def test_parse_related_services_excel_format(tmp_path: Path):
    """Verify exact muasamcong related services Excel layout:
    Sheet 'Danh sách hàng hóa', row 2 Mã TBMT, row 3 Tên gói thầu,
    row 4 header, last row total summary.
    """
    xlsx_path = tmp_path / "dich_vu_lien_quan.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Danh sách hàng hóa"

    ws.append(["BẢNG GIÁ DỊCH VỤ LIÊN QUAN"])
    ws.append(["Mã TBMT", "IB2600009999-00"])
    ws.append(["Tên gói thầu", "Cung cấp và lắp đặt thiết bị phòng học STEM"])
    ws.append(
        [
            "STT",
            "Mô tả dịch vụ",
            "Khối lượng mời thầu",
            "Đơn vị tính",
            "Địa điểm thực hiện dịch vụ",
            "Ngày hoàn thành dịch vụ",
            "Đơn giá dự thầu",
            "Thành tiền",
            "Thời gian giao hàng (ngày)/ Tiến độ cung cấp",
        ]
    )
    ws.append(
        [
            1,
            "Lắp đặt, cài đặt hệ thống thiết bị STEM",
            3,
            "Gói",
            "Trường THPT A",
            "30/12/2026",
            "5.300.000",
            "15.900.000",
            "30 ngày",
        ]
    )
    ws.append(
        [
            2,
            "Tập huấn chuyển giao công nghệ cho giáo viên",
            1,
            "Lớp",
            "Trường THPT A",
            "31/12/2026",
            "2.500.000",
            "2.500.000",
            "15 ngày",
        ]
    )
    ws.append(["Tổng cộng", "", "", "", "", "", "", "18.400.000", ""])
    wb.save(str(xlsx_path))

    meta, items = parse_excel_file(xlsx_path)

    assert meta["sheet_name"] == "Danh sách hàng hóa"
    assert meta["table_type"] == "service"
    assert meta["ma_tbmt"] == "IB2600009999-00"
    assert meta["ten_goi_thau"] == "Cung cấp và lắp đặt thiết bị phòng học STEM"
    assert len(items) == 2

    first = items[0]
    assert first["item_type"] == "service"
    assert first["don_gia_vnd"] == 5300000.0
    assert first["thanh_tien_vnd"] == 15900000.0
    assert first["so_luong"] == 3.0
    assert first["don_vi_tinh"] == "Gói"
    assert first["dia_diem"] == "Trường THPT A"
    assert first["tien_do"] == "30 ngày"
    assert first["can_manual_review"] is True


def test_parse_goods_excel_and_query_splitting(tmp_path: Path):
    xlsx_path = tmp_path / "hang_hoa.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Danh mục hàng hóa"
    ws.append(["Mã TBMT", "IB2600008888-00"])
    ws.append(
        [
            "STT",
            "Danh mục hàng hóa",
            "Ký mã hiệu",
            "Nhãn hiệu",
            "Năm sản xuất",
            "Xuất xứ",
            "Hãng sản xuất",
            "Cấu hình/tính năng",
            "Số lượng",
            "Đơn giá",
            "Thành tiền",
        ]
    )
    ws.append(
        [
            1,
            "Bộ thí nghiệm điện - điện tử",
            "HL-NĐTH; 51614; 51621",
            "Hùng Linh; Cornelsen",
            2026,
            "Việt Nam; Đức",
            "Hùng Linh; Cornelsen",
            "Thực hành mạch điện",
            5,
            "18.500.000",
            "92.500.000",
        ]
    )
    ws.append(
        [
            2,
            "Kệ gỗ đựng thiết bị",
            "Đặt hàng gia công theo yêu cầu",
            "Không có",
            2026,
            "Việt Nam",
            "Không có",
            "Gỗ MDF",
            2,
            "4.000.000",
            "8.000.000",
        ]
    )
    wb.save(str(xlsx_path))

    meta, items = parse_excel_file(xlsx_path)
    assert meta["table_type"] == "goods"
    assert len(items) == 2

    cfg = Config(mock=True)
    plan1 = build_search_queries(items[0], cfg)
    assert "Hùng Linh" in plan1.brands
    assert "Cornelsen" in plan1.brands
    assert "HL-NĐTH" in plan1.models
    assert "51614" in plan1.models
    assert 2 <= len(plan1.queries) <= 3
    assert plan1.can_manual_review is False

    plan2 = build_search_queries(items[1], cfg)
    assert plan2.can_manual_review is True
    assert items[1]["can_manual_review"] is True


def test_comparator_statuses():
    cfg = Config(alert_threshold_pct=20.0, min_valid_sources=2, min_match_confidence=60)
    pkg = {"ma_tbmt": "IB2600001001-00", "ten_goi_thau": "Gói test"}
    item = {"stt": "1", "ten_hang_hoa": "Arduino Kit", "don_gia_vnd": 3000000.0}

    # HIGH_PRICE_ALERT: median is 2,000,000 -> +50%
    high_quotes = [
        {"price_vnd": 1900000.0, "match_confidence": 90, "source_url": "https://a.vn", "source_name": "a.vn"},
        {"price_vnd": 2100000.0, "match_confidence": 85, "source_url": "https://b.vn", "source_name": "b.vn"},
    ]
    res_high = compare_item_prices(pkg, item, high_quotes, ["arduino k000007"], cfg)
    assert res_high["status"] == STATUS_HIGH_ALERT
    assert res_high["median_market_price_vnd"] == 2000000.0
    assert res_high["diff_vs_median_pct"] == 50.0

    # OK: median is 2,800,000 -> +7.14%
    ok_quotes = [
        {"price_vnd": 2700000.0, "match_confidence": 90, "source_url": "https://a.vn", "source_name": "a.vn"},
        {"price_vnd": 2900000.0, "match_confidence": 85, "source_url": "https://b.vn", "source_name": "b.vn"},
    ]
    res_ok = compare_item_prices(pkg, item, ok_quotes, ["arduino k000007"], cfg)
    assert res_ok["status"] == STATUS_OK

    # LOW_CONFIDENCE: only 1 source
    low_quotes = [
        {"price_vnd": 2800000.0, "match_confidence": 90, "source_url": "https://a.vn", "source_name": "a.vn"},
    ]
    res_low = compare_item_prices(pkg, item, low_quotes, ["arduino k000007"], cfg)
    assert res_low["status"] == STATUS_LOW_CONF
