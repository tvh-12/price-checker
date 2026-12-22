"""Playwright scraper for muasamcong.mof.gov.vn with pluggable provider interface."""

from __future__ import annotations

import logging
import random
import re
import time
from abc import ABC, abstractmethod
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

from .config import Config
from .db import Database
from .excel_parser import clean_text, normalize_table_rows, parse_excel_file, parse_vnd_amount, strip_accents

logger = logging.getLogger(__name__)

WINNING_STATUS_LABEL = "Có nhà thầu trúng thầu"


class BidDataProvider(ABC):
    """Abstract interface so an XHR/JSON API provider can later replace Playwright."""

    @abstractmethod
    def collect(
        self,
        keyword: str,
        limit: int,
        db: Optional[Database] = None,
        force: bool = False,
    ) -> List[Dict[str, Any]]:
        """Collect winning bid packages and their itemized goods/services."""


def _polite_sleep(config: Config) -> None:
    delay = random.uniform(config.request_delay_min, config.request_delay_max)
    if delay > 0:
        logger.debug("Sleeping %.2fs between requests", delay)
        time.sleep(delay)


def _with_retry(fn: Callable[[], Any], max_retries: int, label: str) -> Any:
    last_exc: Optional[Exception] = None
    for attempt in range(1, max_retries + 1):
        try:
            return fn()
        except Exception as exc:  # pragma: no cover - network/browser dependent
            last_exc = exc
            logger.warning("%s failed (attempt %d/%d): %s", label, attempt, max_retries, exc)
            if attempt < max_retries:
                time.sleep(min(2.0 * attempt, 6.0))
    raise RuntimeError(f"{label} failed after {max_retries} attempts: {last_exc}") from last_exc


class MuasamcongPlaywrightScraper(BidDataProvider):
    """Scrapes winning contractor-selection packages from muasamcong.mof.gov.vn."""

    def __init__(self, config: Config) -> None:
        self.config = config

    def _detect_captcha(self, page) -> bool:
        """Return True only when a visible interactive CAPTCHA challenge is blocking the page.

        Ignores hidden/background reCAPTCHA v3 script iframes and badges that exist
        on muasamcong.mof.gov.vn even when no challenge is shown.
        """
        try:
            challenge_frames = page.locator(
                "iframe[src*='recaptcha'][src*='bframe'], "
                "iframe[title*='recaptcha challenge' i], "
                "iframe[title*='hcaptcha' i]"
            )
            count = challenge_frames.count()
            for i in range(count):
                frame = challenge_frames.nth(i)
                if not frame.is_visible():
                    continue
                box = frame.bounding_box()
                if box and box.get("width", 0) >= 200 and box.get("height", 0) >= 200:
                    return True

            # Also check for a standalone visible reCAPTCHA v2 checkbox widget on screen
            # (excluding tiny floating invisible badges usually positioned off-screen/corner).
            anchor_frames = page.locator("iframe[src*='recaptcha'][src*='anchor']")
            for i in range(anchor_frames.count()):
                frame = anchor_frames.nth(i)
                src = frame.get_attribute("src") or ""
                if "size=invisible" in src.lower():
                    continue
                if not frame.is_visible():
                    continue
                box = frame.bounding_box()
                if box and box.get("width", 0) >= 250 and box.get("height", 0) >= 60:
                    return True
        except Exception:
            return False
        return False

    def _handle_captcha_if_present(self, page) -> None:
        if not self._detect_captcha(page):
            return
        if self.config.headless:
            raise RuntimeError(
                "Phát hiện reCAPTCHA/xác minh trên muasamcong.mof.gov.vn. "
                "Vui lòng chạy lại với cờ `--headed` để tự hoàn tất xác minh trên trình duyệt."
            )
        logger.warning(
            "Phát hiện reCAPTCHA! Vui lòng hoàn tất xác minh trực tiếp trong cửa sổ trình duyệt "
            "(đợi tối đa 180 giây)..."
        )
        deadline = time.time() + 180
        while time.time() < deadline:
            time.sleep(3)
            if not self._detect_captcha(page):
                logger.info("Đã vượt qua màn hình xác minh, tiếp tục thu thập.")
                return
        raise RuntimeError("Hết thời gian chờ xác minh reCAPTCHA từ người dùng.")

    def _extract_cards_from_page(self, page) -> List[Dict[str, Any]]:
        """Extract package summary cards from the current search result page."""
        results: List[Dict[str, Any]] = []
        raw_cards = page.evaluate(
            """() => {
                const nodes = Array.from(document.querySelectorAll(
                    '.content__body__left__item, .card, .item-result, [class*="search-result"] > div'
                ));
                const seen = new Set();
                const items = [];
                for (const el of nodes) {
                    const txt = (el.innerText || '').trim();
                    if (!txt || txt.length < 40) continue;
                    const key = txt.slice(0, 120);
                    if (seen.has(key)) continue;
                    seen.add(key);
                    const links = Array.from(el.querySelectorAll('a[href]')).map(a => ({
                        text: (a.innerText || '').trim(),
                        href: a.href || ''
                    }));
                    items.push({ text: txt, links });
                }
                return items;
            }"""
        )

        tbmt_re = re.compile(r"\b(IB\d{10,}(?:-\d+)?|20\d{2}\d{6,})\b", re.IGNORECASE)
        date_re = re.compile(r"(\d{2}/\d{2}/\d{4})")
        price_re = re.compile(
            r"(?:giá trúng thầu|giá gói thầu)[:\s]*([\d.,]+\s*(?:vnđ|vnd|đ)?)",
            re.IGNORECASE,
        )

        for card in raw_cards:
            text = card.get("text", "")
            norm_text = strip_accents(text)
            if strip_accents(WINNING_STATUS_LABEL) not in norm_text:
                continue

            ma_tbmt = ""
            m_tbmt = tbmt_re.search(text)
            if m_tbmt:
                ma_tbmt = m_tbmt.group(1)

            detail_url = ""
            ten_goi_thau = ""
            for link in card.get("links", []):
                href = link.get("href", "")
                ltext = clean_text(link.get("text", ""))
                if not href or "javascript:" in href.lower():
                    continue
                if len(ltext) > len(ten_goi_thau):
                    ten_goi_thau = ltext
                    detail_url = href

            lines = [clean_text(line) for line in text.splitlines() if clean_text(line)]
            chu_dau_tu = ""
            nha_thau = ""
            ngay_pd = ""
            gia_vnd = None

            for idx, line in enumerate(lines):
                nl = strip_accents(line)
                if not chu_dau_tu and ("chu dau tu" in nl or "ben moi thau" in nl):
                    chu_dau_tu = line.split(":", 1)[-1].strip() if ":" in line else (lines[idx + 1] if idx + 1 < len(lines) else "")
                if not nha_thau and "nha thau trung thau" in nl:
                    nha_thau = line.split(":", 1)[-1].strip() if ":" in line else (lines[idx + 1] if idx + 1 < len(lines) else "")
                if not ngay_pd and ("ngay phe duyet" in nl or "ngay dang tai" in nl):
                    m_d = date_re.search(line)
                    if m_d:
                        ngay_pd = m_d.group(1)

            m_price = price_re.search(text)
            if m_price:
                gia_vnd = parse_vnd_amount(m_price.group(1))

            if ma_tbmt and detail_url:
                results.append(
                    {
                        "ma_tbmt": ma_tbmt,
                        "ten_goi_thau": ten_goi_thau or ma_tbmt,
                        "chu_dau_tu": chu_dau_tu,
                        "nha_thau_trung_thau": nha_thau,
                        "gia_trung_thau_vnd": gia_vnd,
                        "ngay_phe_duyet": ngay_pd,
                        "detail_url": detail_url,
                        "status": WINNING_STATUS_LABEL,
                    }
                )

        return results

    def _download_or_parse_items(
        self, page, pkg: Dict[str, Any]
    ) -> Tuple[List[Dict[str, Any]], str]:
        """Navigate to KQLCNT tab, prefer `Xuất Excel`, fallback to HTML table."""
        _with_retry(
            lambda: page.goto(
                pkg["detail_url"],
                wait_until="domcontentloaded",
                timeout=self.config.request_timeout_sec * 1000,
            ),
            self.config.max_retries,
            f"Open detail {pkg['ma_tbmt']}",
        )
        _polite_sleep(self.config)
        self._handle_captcha_if_present(page)

        # Click tab "Kết quả lựa chọn nhà thầu"
        tab_locators = [
            page.get_by_role("tab", name=re.compile(r"Kết quả lựa chọn nhà thầu", re.I)),
            page.get_by_text(re.compile(r"Kết quả lựa chọn nhà thầu", re.I)).first,
        ]
        for loc in tab_locators:
            try:
                if loc.count() > 0:
                    loc.first.click(timeout=5000)
                    time.sleep(2)
                    break
            except Exception:
                continue

        # Scroll to "Danh mục hàng hóa" / "Bảng giá trúng thầu"
        try:
            section = page.get_by_text(
                re.compile(r"(Danh mục hàng hóa|Bảng giá trúng thầu|Hàng hóa trúng thầu)", re.I)
            ).first
            if section.count() > 0:
                section.scroll_into_view_if_needed(timeout=5000)
        except Exception:
            page.evaluate("window.scrollTo(0, document.body.scrollHeight * 0.6)")

        # Attempt Excel export first
        export_btn = page.locator(
            "button:has-text('Xuất Excel'), a:has-text('Xuất Excel'), button:has-text('Tải xuống Excel')"
        ).first
        try:
            if export_btn.count() > 0 and export_btn.is_visible():
                self.config.download_dir.mkdir(parents=True, exist_ok=True)
                with page.expect_download(timeout=15000) as dl_info:
                    export_btn.click()
                dl = dl_info.value
                safe_tbmt = re.sub(r"[^A-Za-z0-9_-]", "_", pkg["ma_tbmt"])
                dest = self.config.download_dir / f"{safe_tbmt}_{dl.suggested_filename}"
                dl.save_as(str(dest))
                logger.info("Downloaded Excel for %s -> %s", pkg["ma_tbmt"], dest)
                meta, items = parse_excel_file(dest)
                if meta.get("ten_goi_thau") and not pkg.get("ten_goi_thau"):
                    pkg["ten_goi_thau"] = meta["ten_goi_thau"]
                if items:
                    return items, "excel"
        except Exception as exc:
            logger.warning("Excel export failed for %s (%s); falling back to HTML table.", pkg["ma_tbmt"], exc)

        # Fallback: extract HTML tables directly
        tables = page.evaluate(
            """() => {
                const out = [];
                for (const t of document.querySelectorAll('table')) {
                    const headerCells = Array.from(t.querySelectorAll('thead th, thead td'));
                    let headers = headerCells.map(c => (c.innerText || '').trim());
                    const bodyRows = Array.from(t.querySelectorAll('tbody tr'));
                    const rows = bodyRows.map(tr =>
                        Array.from(tr.querySelectorAll('td, th')).map(td => (td.innerText || '').trim())
                    );
                    if (!headers.length && rows.length > 0) {
                        headers = rows.shift();
                    }
                    if (headers.length >= 4 && rows.length > 0) {
                        out.push({ headers, rows });
                    }
                }
                return out;
            }"""
        )
        all_items: List[Dict[str, Any]] = []
        for tbl in tables:
            headers_norm = " ".join(strip_accents(h) for h in tbl.get("headers", []))
            if any(k in headers_norm for k in ("hang hoa", "dich vu", "don gia", "thanh tien")):
                _, parsed = normalize_table_rows(
                    tbl["headers"],
                    tbl["rows"],
                    meta={"ma_tbmt": pkg["ma_tbmt"], "ten_goi_thau": pkg.get("ten_goi_thau", "")},
                )
                all_items.extend(parsed)
        return all_items, "html"

    def collect(
        self,
        keyword: str,
        limit: int,
        db: Optional[Database] = None,
        force: bool = False,
    ) -> List[Dict[str, Any]]:
        try:
            from playwright.sync_api import sync_playwright
        except ImportError as exc:
            raise RuntimeError(
                "Chưa cài đặt Playwright. Chạy `pip install playwright && playwright install chromium`."
            ) from exc

        self.config.browser_profile_dir.mkdir(parents=True, exist_ok=True)
        collected: List[Dict[str, Any]] = []
        seen_tbmt = set()

        with sync_playwright() as p:
            context = p.chromium.launch_persistent_context(
                user_data_dir=str(self.config.browser_profile_dir),
                headless=self.config.headless,
                accept_downloads=True,
                viewport={"width": 1366, "height": 900},
                locale="vi-VN",
            )
            page = context.pages[0] if context.pages else context.new_page()
            try:
                logger.info("Opening %s", self.config.muasamcong_url)
                _with_retry(
                    lambda: page.goto(
                        self.config.muasamcong_url,
                        wait_until="domcontentloaded",
                        timeout=self.config.request_timeout_sec * 1000,
                    ),
                    self.config.max_retries,
                    "Open muasamcong search page",
                )
                _polite_sleep(self.config)
                self._handle_captcha_if_present(page)

                # Fill search box on muasamcong.mof.gov.vn:
                # Exact verified element: input[type="text"][name="keyword"]
                # placeholder="Nhập từ khoá (ví dụ: IB000202 hoặc Mua sắm thiết bị)"
                candidate_selectors = [
                    "input[name='keyword']",
                    "input[type='text'][placeholder*='từ khoá']",
                    "input[type='text'][placeholder*='từ khóa']",
                    "input[type='text'][placeholder*='Tìm kiếm']",
                    "input[type='search']",
                ]
                search_input = None
                deadline = time.time() + 20
                while time.time() < deadline and search_input is None:
                    for fr in [page.main_frame, *page.frames]:
                        for sel in candidate_selectors:
                            try:
                                loc = fr.locator(sel).first
                                if loc.count() > 0 and loc.is_visible():
                                    search_input = loc
                                    break
                            except Exception:
                                continue
                        if search_input is not None:
                            break
                    if search_input is None:
                        time.sleep(0.5)

                if search_input is None:
                    try:
                        inputs_debug = page.evaluate(
                            """() => Array.from(document.querySelectorAll('input')).map(i => ({
                                type: i.type, name: i.name, id: i.id,
                                placeholder: i.placeholder, visible: !!(i.offsetParent)
                            })).filter(x => x.visible).slice(0, 15)"""
                        )
                        logger.error(
                            "Search input not found | url=%s | title=%r | visible_inputs=%s",
                            page.url,
                            page.title(),
                            inputs_debug,
                        )
                    except Exception as diag_exc:
                        logger.error("Could not dump visible inputs: %s", diag_exc)
                    raise RuntimeError(
                        "Không tìm thấy ô tìm kiếm trên trang muasamcong.mof.gov.vn "
                        "(xem danh sách visible_inputs trong log để cập nhật selector)."
                    )

                logger.info("Found search input: placeholder=%r", search_input.get_attribute("placeholder"))
                search_input.click()
                search_input.fill(keyword)
                search_input.press("Enter")
                # Also click explicit search button if present
                try:
                    search_btn = page.locator(
                        "button[type='submit'], button:has-text('Tìm kiếm')"
                    ).first
                    if search_btn.count() > 0 and search_btn.is_visible():
                        search_btn.click(timeout=3000)
                except Exception:
                    pass
                _polite_sleep(self.config)
                self._handle_captcha_if_present(page)

                # Paginate search results
                candidates: List[Dict[str, Any]] = []
                max_pages = max(1, min(20, limit * 3))
                for page_num in range(1, max_pages + 1):
                    logger.info("Scanning search result page %d for keyword=%r", page_num, keyword)
                    page_cards = self._extract_cards_from_page(page)
                    for pkg in page_cards:
                        tbmt = pkg["ma_tbmt"]
                        if tbmt in seen_tbmt:
                            continue
                        seen_tbmt.add(tbmt)
                        if db and not force and db.is_package_processed(tbmt):
                            logger.info("Skipping already processed package %s (use --force to rescan)", tbmt)
                            continue
                        candidates.append(pkg)
                        if len(candidates) >= limit:
                            break

                    if len(candidates) >= limit:
                        break

                    next_btn = page.locator(
                        "button.btn-next:not([disabled]), li.next:not(.disabled) a, "
                        "button[aria-label*='Next']:not([disabled])"
                    ).first
                    if next_btn.count() == 0 or not next_btn.is_visible():
                        break
                    next_btn.click()
                    _polite_sleep(self.config)
                    self._handle_captcha_if_present(page)

                # Visit detail pages
                for pkg in candidates[:limit]:
                    try:
                        items, src_type = self._download_or_parse_items(page, pkg)
                        pkg["source_type"] = src_type
                        pkg["items"] = items
                        collected.append(pkg)
                        logger.info(
                            "Collected %d items from %s (source=%s)",
                            len(items),
                            pkg["ma_tbmt"],
                            src_type,
                        )
                    except Exception as exc:
                        logger.error("Failed collecting details for %s: %s", pkg["ma_tbmt"], exc)
                    _polite_sleep(self.config)
            finally:
                context.close()

        return collected


class MockBidProvider(BidDataProvider):
    """Deterministic mock provider for offline testing without hitting muasamcong."""

    def collect(
        self,
        keyword: str,
        limit: int,
        db: Optional[Database] = None,
        force: bool = False,
    ) -> List[Dict[str, Any]]:
        kw = keyword.strip() or "STEM"
        sample_packages: List[Dict[str, Any]] = [
            {
                "ma_tbmt": "IB2600001001-00",
                "ten_goi_thau": f"Mua sắm thiết bị phòng thực hành {kw} năm 2026",
                "chu_dau_tu": "Trường THPT Chuyên Demo",
                "nha_thau_trung_thau": "Công ty TNHH Thiết bị Giáo dục Mẫu A",
                "gia_trung_thau_vnd": 145600000.0,
                "ngay_phe_duyet": "15/11/2026",
                "detail_url": "https://muasamcong.mof.gov.vn/web/guest/contractor-selection?render=index#mock-1",
                "status": WINNING_STATUS_LABEL,
                "source_type": "mock_excel",
                "items": [
                    {
                        "item_type": "goods",
                        "stt": "1",
                        "ten_hang_hoa": "Bộ thí nghiệm điện - điện tử STEM",
                        "ky_ma_hieu": "HL-NĐTH; 51614; 51621",
                        "ky_ma_hieu_raw": "HL-NĐTH; 51614; 51621",
                        "nhan_hieu": "Hùng Linh; Cornelsen",
                        "nam_san_xuat": "2026",
                        "xuat_xu": "Việt Nam; Đức",
                        "hang_san_xuat": "Hùng Linh; Cornelsen",
                        "hang_san_xuat_raw": "Hùng Linh; Cornelsen",
                        "cau_hinh": "Bộ linh kiện thực hành mạch điện cơ bản và cảm biến",
                        "don_vi_tinh": "Bộ",
                        "so_luong": 5.0,
                        "don_gia_vnd": 18500000.0,
                        "thanh_tien_vnd": 92500000.0,
                        "can_manual_review": False,
                    },
                    {
                        "item_type": "goods",
                        "stt": "2",
                        "ten_hang_hoa": "Bộ robot lập trình giáo dục Arduino Starter Kit",
                        "ky_ma_hieu": "K000007",
                        "ky_ma_hieu_raw": "K000007",
                        "nhan_hieu": "Arduino",
                        "nam_san_xuat": "2026",
                        "xuat_xu": "Italy",
                        "hang_san_xuat": "Arduino",
                        "hang_san_xuat_raw": "Arduino",
                        "cau_hinh": "Bo mạch Uno R3 kèm sách hướng dẫn và 15 dự án",
                        "don_vi_tinh": "Bộ",
                        "so_luong": 10.0,
                        "don_gia_vnd": 2650000.0,
                        "thanh_tien_vnd": 26500000.0,
                        "can_manual_review": False,
                    },
                    {
                        "item_type": "goods",
                        "stt": "3",
                        "ten_hang_hoa": "Kệ gỗ lưu trữ dụng cụ thực hành",
                        "ky_ma_hieu": "",
                        "ky_ma_hieu_raw": "Đặt hàng gia công theo yêu cầu",
                        "nhan_hieu": "",
                        "nam_san_xuat": "2026",
                        "xuat_xu": "Việt Nam",
                        "hang_san_xuat": "",
                        "hang_san_xuat_raw": "Không có",
                        "cau_hinh": "Gỗ công nghiệp MDF chống ẩm, 4 tầng",
                        "don_vi_tinh": "Cái",
                        "so_luong": 4.0,
                        "don_gia_vnd": 6650000.0,
                        "thanh_tien_vnd": 26600000.0,
                        "can_manual_review": True,
                    },
                ],
            },
            {
                "ma_tbmt": "IB2600001002-00",
                "ten_goi_thau": f"Dịch vụ lắp đặt và tập huấn sử dụng thiết bị {kw}",
                "chu_dau_tu": "Phòng GD&ĐT Quận Demo",
                "nha_thau_trung_thau": "Công ty CP Giải pháp Công nghệ B",
                "gia_trung_thau_vnd": 15900000.0,
                "ngay_phe_duyet": "20/11/2026",
                "detail_url": "https://muasamcong.mof.gov.vn/web/guest/contractor-selection?render=index#mock-2",
                "status": WINNING_STATUS_LABEL,
                "source_type": "mock_service_excel",
                "items": [
                    {
                        "item_type": "service",
                        "stt": "1",
                        "ten_hang_hoa": "Dịch vụ lắp đặt, cài đặt và hướng dẫn vận hành phòng STEM",
                        "ky_ma_hieu": "",
                        "ky_ma_hieu_raw": "",
                        "nhan_hieu": "",
                        "nam_san_xuat": "",
                        "xuat_xu": "",
                        "hang_san_xuat": "",
                        "hang_san_xuat_raw": "",
                        "cau_hinh": "",
                        "don_vi_tinh": "Gói",
                        "so_luong": 3.0,
                        "don_gia_vnd": 5300000.0,
                        "thanh_tien_vnd": 15900000.0,
                        "dia_diem": "Tại các trường thuộc Quận Demo",
                        "ngay_hoan_thanh": "30/12/2026",
                        "tien_do": "30 ngày",
                        "can_manual_review": True,
                    }
                ],
            },
        ]

        out: List[Dict[str, Any]] = []
        for pkg in sample_packages:
            if db and not force and db.is_package_processed(pkg["ma_tbmt"]):
                logger.info("[mock] Skipping already processed %s", pkg["ma_tbmt"])
                continue
            out.append(pkg)
            if len(out) >= limit:
                break
        return out
