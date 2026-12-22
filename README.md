# muasamcong-price-checker

Công cụ Python (đóng gói dạng AI Skill) tự động thu thập giá trúng thầu từ Hệ thống mạng đấu thầu quốc gia (`https://muasamcong.mof.gov.vn/web/guest/contractor-selection?render=index`), chuẩn hóa danh mục hàng hóa/dịch vụ, tra cứu giá thị trường đa nguồn trên Internet bằng Search API + LLM (Structured JSON), so sánh chênh lệch và xuất báo cáo Excel/JSON/CSV.

## Tính năng chính
- **Tìm kiếm & lọc tự động trên `muasamcong.mof.gov.vn`** bằng Playwright (`--headed` / `--headless`), lưu session/cookie profile, chỉ lấy gói thầu có nhãn **`"Có nhà thầu trúng thầu"`**.
- **Thu thập chi tiết hàng hóa/dịch vụ trúng thầu**: ưu tiên bấm nút **`Xuất Excel`**, tự động fallback sang đọc bảng HTML nếu không tải được Excel.
- **Hỗ trợ 2 định dạng Excel thực tế**:
  - Bảng **hàng hóa** (Ký mã hiệu, Nhãn hiệu, Hãng sản xuất, Xuất xứ, Số lượng, Đơn giá, Thành tiền...).
  - Bảng **dịch vụ liên quan** (Sheet `Danh sách hàng hóa`, dòng 2 `Mã TBMT`, dòng 3 `Tên gói thầu`, dòng 4 header, dòng cuối tổng cộng).
- **Chuẩn hóa số tiền Việt Nam** (`"5.300.000"` -> `5300000`, xử lý ô trống, `"Không có"`, `"Đặt hàng gia công theo yêu cầu"`).
- **Sinh từ khóa thông minh bằng LLM / rule**: tách các dòng gộp nhiều hãng/model bằng dấu `;` và gắn cờ `can_manual_review = True` cho hàng không có mã/hãng hoặc hàng gia công.
- **Tra cứu giá đa nguồn cắm-rút**: hỗ trợ `Tavily`, `SerpAPI`, `Google Custom Search` và chế độ `--mock`.
- **Trích xuất giá bằng LLM (Structured JSON Output)**: `source_url`, `source_name`, `matched_product_name`, `matched_model`, `price_raw`, `currency`, `price_vnd`, `vat_included`, `match_confidence`, `notes`.
- **Chống trùng lặp với SQLite** (`ma_tbmt`) và lưu lịch sử giá.
- **Báo cáo Excel chuyên nghiệp** (3 sheet, Conditional Formatting tô đỏ `HIGH_PRICE_ALERT`, tô vàng `LOW_CONFIDENCE`, hyperlink nguồn) cùng file JSON/CSV.

## Yêu cầu hệ thống
- Python 3.11+
- Playwright Chromium

## Cài đặt
```bash
git clone https://github.com/<your-username>/muasamcong-price-checker.git
cd muasamcong-price-checker

python -m venv .venv
# Windows PowerShell
.venv\Scripts\Activate.ps1
# Linux / macOS
# source .venv/bin/activate

pip install -r requirements.txt
playwright install chromium
```

## Cấu hình `.env`
Sao chép `.env.example` thành `.env` và điền các API key cần thiết:
```bash
cp .env.example .env
```

Các biến chính:
- `GEMINI_API_KEY`: API key Gemini để tách hãng/model và trích xuất giá từ kết quả web.
- `GEMINI_MODEL`: mặc định `gemini-3.5-flash-lite`.
- `SEARCH_PROVIDER`: `tavily` | `serpapi` | `google_cse` | `auto`.
- `TAVILY_API_KEY` / `SERPAPI_KEY` / `GOOGLE_CSE_API_KEY` + `GOOGLE_CSE_ID`.
- `USD_TO_VND_RATE`, `EUR_TO_VND_RATE`: tỷ giá quy đổi ngoại tệ.
- `ALERT_THRESHOLD_PCT`: ngưỡng chênh lệch % cảnh báo (mặc định `20`).
- `REQUEST_DELAY_MIN`, `REQUEST_DELAY_MAX`: độ trễ giữa các request (mặc định `2`–`5` giây).

## Cách sử dụng

### Chạy thử không tốn API key (`--mock`)
```bash
python -m src.main --keyword "STEM" --limit 2 --mock
```

### Phân tích trực tiếp từ file Excel tải sẵn
```bash
python -m src.main --input-excel "data/sample_bid.xlsx" --threshold 20
```

### Chạy toàn luồng trên `muasamcong.mof.gov.vn`
```bash
# Khuyến nghị dùng --headed khi chạy lần đầu hoặc nếu có reCAPTCHA
python -m src.main --keyword "STEM" --limit 5 --headed --threshold 20

# Chạy ẩn sau khi đã lưu session
python -m src.main --keyword "máy tính" --limit 5 --headless
```

### Chạy unit test
```bash
pytest -v
```

## Kiến trúc mô-đun
```text
muasamcong-price-checker/
├── SKILL.md                  # Định nghĩa AI Skill
├── README.md                 # Hướng dẫn cài đặt và sử dụng
├── LICENSE                   # MIT License
├── .gitignore
├── .env.example
├── requirements.txt
├── src/
│   ├── __init__.py
│   ├── config.py             # Đọc cấu hình từ .env và CLI
│   ├── db.py                 # SQLite lưu gói thầu, lịch sử giá, chống trùng lặp
│   ├── scraper_muasamcong.py # Playwright scraper (có thể thay thế bằng XHR/JSON provider)
│   ├── excel_parser.py       # Parser bảng hàng hóa & dịch vụ liên quan, chuẩn hóa tiền VN
│   ├── query_builder.py      # Tách hãng/model gộp ";" và sinh 2–3 truy vấn tối ưu
│   ├── price_search.py       # Adapter Search API + LLM trích xuất Structured JSON + mock
│   ├── comparator.py         # Tính min/median, % chênh lệch, gắn cờ cảnh báo
│   ├── reporter.py           # Xuất Excel (3 sheet, tô màu, hyperlink) + JSON/CSV
│   └── main.py               # CLI entry point
└── tests/
    └── test_excel_parser.py  # Unit test cho parser tiền VN & Excel dịch vụ liên quan
```

## Lưu ý tuân thủ & Bảo vệ hệ thống
- Tôn trọng tài nguyên máy chủ `muasamcong.mof.gov.vn`: **không giảm độ trễ xuống dưới 2 giây** giữa các request và luôn dùng `--limit` hợp lý.
- Nếu hệ thống hiển thị reCAPTCHA hoặc xác minh người dùng, **không cố vượt qua tự động**; hãy chạy ở chế độ `--headed` để người dùng tự xử lý trực tiếp trên trình duyệt.
- Không commit file `.env`, thư mục `data/browser_profile/`, hoặc dữ liệu nhạy cảm lên GitHub.

## Giấy phép
MIT License — xem chi tiết tại [LICENSE](LICENSE).
