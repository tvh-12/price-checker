# muasamcong-price-checker

**AI Skill + công cụ Python** giúp tự động hóa quy trình thu thập giá trúng thầu trên Hệ thống mạng đấu thầu quốc gia (`https://muasamcong.mof.gov.vn/web/guest/contractor-selection?render=index`), tra cứu giá thị trường từ nhiều nguồn trên Internet, so sánh chênh lệch và xuất báo cáo Excel/JSON/CSV có cảnh báo.

---

## 1. Skill này làm được gì?

- **Tìm kiếm & lọc gói thầu tự động** trên `muasamcong.mof.gov.vn` bằng Playwright (`--headed` / `--headless`), lưu phiên/cookie, chỉ lấy gói có nhãn **`"Có nhà thầu trúng thầu"`**.
- **Tự tải file Excel chi tiết** (nút **`Xuất Excel`** ở tab *Kết quả lựa chọn nhà thầu*), tự động fallback sang đọc bảng HTML nếu không tải được Excel.
- **Hỗ trợ cả 2 định dạng Excel thực tế**: bảng **hàng hóa** và bảng **dịch vụ liên quan** (sheet `Danh sách hàng hóa`).
- **Chuẩn hóa số tiền Việt Nam** (`"5.300.000"` → `5300000`), xử lý ô trống, `"Không có"`, `"Đặt hàng gia công theo yêu cầu"`.
- **Sinh truy vấn tìm kiếm thông minh**: tách các hãng/model gộp dấu `;` bằng Gemini API (có rule-based fallback nếu chưa có key).
- **Tra cứu giá đa nguồn cắm-rút**: hỗ trợ `Tavily`, `SerpAPI`, `Google Custom Search` và chế độ `--mock` (test không tốn API key).
- **Trích xuất giá bằng LLM (Structured JSON)** kèm quy đổi ngoại tệ (`VND`/`USD`/`EUR`), VAT và độ khớp `0–100%` (có regex fallback).
- **Chống trùng lặp bằng SQLite** theo `ma_tbmt` (lần chạy sau không quét lại gói cũ trừ khi thêm `--force`).
- **Xuất báo cáo chuyên nghiệp** vào `reports/`:
  - `.xlsx` gồm 3 sheet: **`Tổng quan gói thầu`**, **`Chi tiết so sánh giá`** (tô đỏ `HIGH_PRICE_ALERT`, tô vàng `LOW_CONFIDENCE`, hyperlink nguồn), **`Dữ liệu nguồn web`**.
  - `.json` và `.csv` để dễ tích hợp tiếp.

---

## 2. Yêu cầu chuẩn bị

### 2.1. Công cụ cần có
- **Python 3.11+** (tối thiểu 3.10).
- **Git**.
- Kết nối Internet (khi chạy thật; chế độ `--mock` không cần Internet).

### 2.2. Clone repo và cài đặt thư viện

```powershell
git clone https://github.com/tvh-12/price-checker.git
cd price-checker

# (Khuyên dùng) Tạo môi trường ảo
python -m venv .venv
# Windows PowerShell:
.venv\Scripts\Activate.ps1
# macOS / Linux:
# source .venv/bin/activate

# Cài Python dependencies
pip install -r requirements.txt

# Cài trình duyệt Chromium cho Playwright (cần khi quét trực tiếp muasamcong)
playwright install chromium
```

### 2.3. Tạo file `.env` và phân loại biến môi trường

Sao chép file mẫu `.env.example` thành `.env`:

```powershell
# Windows PowerShell
Copy-Item .env.example .env
# macOS / Linux
# cp .env.example .env
```

> **Quan trọng:** Không điền key thật vào `.env.example` và **không bao giờ commit file `.env`** lên GitHub. File `.env` đã có sẵn trong `.gitignore`.

Toàn bộ biến môi trường đều được đọc tập trung trong `src/config.py`:

#### Nhóm BẮT BUỘC khi chạy tra cứu giá thật *(không cần nếu chạy `--mock`)*
Chỉ cần cấu hình **ít nhất 1 trong 3** dịch vụ tìm kiếm dưới đây:

| Biến | Ghi chú | Cách lấy key |
| --- | --- | --- |
| `TAVILY_API_KEY` *(khuyên dùng)* | Dễ cấu hình nhất, trả về snippet sạch cho LLM | Đăng ký tại https://app.tavily.com/ → Dashboard → copy key `tvly-...` |
| `SERPAPI_KEY` | Lấy trực tiếp kết quả Google Việt Nam (`gl=vn`, `hl=vi`) | Đăng ký tại https://serpapi.com/ → mục API Key |
| `GOOGLE_CSE_API_KEY` + `GOOGLE_CSE_ID` | Dùng **cả 2 biến** cùng lúc | Bật Custom Search API tại https://console.cloud.google.com/apis/credentials và lấy `cx` tại https://programmablesearchengine.google.com/ |

#### Nhóm TÙY CHỌN (đã có fallback hoặc giá trị mặc định)

| Biến | Mặc định | Ý nghĩa |
| --- | --- | --- |
| `GEMINI_API_KEY` | *(trống)* | **Nên có** để tách hãng/model và bóc tách giá chuẩn JSON (độ chính xác cao hơn hẳn). Lấy tại https://aistudio.google.com/apikey. Nếu để trống, code tự dùng rule-based + regex fallback. |
| `GEMINI_MODEL` | `gemini-3.5-flash-lite` | Tên model Gemini sử dụng (lưu ý `gemini-2.5-flash` đã ngừng hỗ trợ cho key mới). |
| `SEARCH_PROVIDER` | `auto` | `auto` \| `tavily` \| `serpapi` \| `google_cse`. Để `auto` sẽ tự chọn theo thứ tự ưu tiên: Tavily → SerpAPI → Google CSE. |
| `SEARCH_MAX_RESULTS` | `6` | Số kết quả tìm kiếm tối đa mỗi truy vấn. |
| `USD_TO_VND_RATE` | `25400` | Tỷ giá quy đổi USD → VND. |
| `EUR_TO_VND_RATE` | `27500` | Tỷ giá quy đổi EUR → VND. |
| `ALERT_THRESHOLD_PCT` | `20` | Ngưỡng % chênh lệch so với giá trung vị để gắn cờ `HIGH_PRICE_ALERT`. |
| `MIN_VALID_SOURCES` | `2` | Số nguồn web hợp lệ tối thiểu (dưới mức này gắn `LOW_CONFIDENCE`). |
| `MIN_MATCH_CONFIDENCE` | `60` | Độ khớp tối thiểu 0–100% để coi là nguồn tin cậy cao. |
| `MUASAMCONG_URL` | `https://muasamcong.mof.gov.vn/web/guest/contractor-selection?render=index` | URL trang tìm kiếm đấu thầu. |
| `REQUEST_DELAY_MIN` | `2.0` | Độ trễ tối thiểu (giây) giữa các request Playwright. |
| `REQUEST_DELAY_MAX` | `5.0` | Độ trễ tối đa (giây) giữa các request Playwright. |
| `REQUEST_TIMEOUT_SEC` | `30` | Timeout (giây) cho tải trang & Search API. |
| `MAX_RETRIES` | `3` | Số lần thử lại khi request lỗi. |
| `BROWSER_PROFILE_DIR` | `data/browser_profile` | Thư mục lưu session/cookie Playwright. |
| `DOWNLOAD_DIR` | `data/downloads` | Thư mục lưu file Excel tải về từ `muasamcong`. |
| `DB_PATH` | `data/muasamcong.db` | File SQLite lưu lịch sử & chống trùng lặp `ma_tbmt`. |
| `OUTPUT_DIR` | `reports` | Thư mục xuất báo cáo `.xlsx`, `.json`, `.csv`. |

#### Mẫu `.env` tối thiểu để chạy thật
```env
GEMINI_API_KEY=your_gemini_api_key_here
GEMINI_MODEL=gemini-3.5-flash-lite

SEARCH_PROVIDER=auto
TAVILY_API_KEY=your_tavily_api_key_here
SERPAPI_KEY=
GOOGLE_CSE_API_KEY=
GOOGLE_CSE_ID=
```

---

## 3. Hướng dẫn cài đặt và sử dụng theo từng nền tảng

### 3.1. Claude
- **Claude Code (CLI):** Copy/clone repo vào thư mục skills để gọi trực tiếp bằng `/muasamcong-price-checker`:
  ```powershell
  # Dùng toàn máy (global)
  git clone https://github.com/tvh-12/price-checker.git "$HOME\.claude\skills\muasamcong-price-checker"
  # Hoặc chỉ trong 1 project
  git clone https://github.com/tvh-12/price-checker.git ".claude\skills\muasamcong-price-checker"
  ```
  Sau đó cài `requirements.txt`, `playwright install chromium` và tạo `.env` bên trong thư mục skill vừa clone. Khi chat với Claude Code, gõ:
  ```text
  /muasamcong-price-checker kiểm tra giá từ khóa "STEM" tối đa 2 gói thầu
  ```
- **Claude Desktop / Claude Projects (web):** Claude web/desktop không trực tiếp chạy Playwright trên máy bạn. Hãy:
  1. Tải file [`SKILL.md`](SKILL.md) lên mục **Project Knowledge** (hoặc dán vào Custom Instructions) để Claude hiểu quy trình, định dạng Excel và cách đọc 3 sheet báo cáo.
  2. Chạy script Python trên máy bạn để sinh file `reports/*.xlsx` hoặc `*.csv`.
  3. Upload file báo cáo đó lên cuộc trò chuyện để Claude phân tích sâu, tổng hợp phát hiện bất thường và viết nhận xét.

### 3.2. Gemini
- **Gemini CLI:** Clone repo vào thư mục skills của Gemini CLI:
  ```powershell
  git clone https://github.com/tvh-12/price-checker.git "$HOME\.gemini\skills\muasamcong-price-checker"
  ```
  Cài thư viện + tạo `.env` trong thư mục đó, rồi yêu cầu Gemini CLI chạy skill bằng ngôn ngữ tự nhiên hoặc gọi lệnh `python -m src.main ...`.
- **Gemini Gems / Google AI Studio (web):** Không có terminal chạy Playwright trực tiếp. Hãy đính kèm [`SKILL.md`](SKILL.md) làm **Knowledge / System Instructions** cho Gem, chạy script trên máy để lấy báo cáo `.xlsx`/`.json`/`.csv`, sau đó upload kết quả vào Gem để phân tích.

### 3.3. ChatGPT
- **Custom GPTs:**
  1. Vào **Explore GPTs → Create**.
  2. Dán nội dung phần hướng dẫn của [`SKILL.md`](SKILL.md) vào ô **Instructions**.
  3. Upload file [`SKILL.md`](SKILL.md) vào mục **Knowledge**.
  4. Lưu ý: ChatGPT trên web không tự chạy Playwright hay truy cập trực tiếp máy tính của bạn. Quy trình dùng là: chạy script Python tại máy → upload file Excel/CSV/JSON trong `reports/` lên GPT để nhờ rà soát, giải thích chênh lệch và soạn báo cáo.

### 3.4. Các AI Agent / IDE khác hỗ trợ `SKILL.md`
Đặt thư mục repo (kèm `.env` đã cấu hình và dependencies đã cài) vào đúng đường dẫn skills của công cụ:

| Nền tảng | Thư mục global | Thư mục theo project |
| --- | --- | --- |
| **Antigravity** | `~/.gemini/antigravity/skills/muasamcong-price-checker/` | `.agents/skills/muasamcong-price-checker/` |
| **Cursor** | `~/.cursor/skills/muasamcong-price-checker/` | `.cursor/skills/muasamcong-price-checker/` |
| **Codex CLI** | `~/.codex/skills/muasamcong-price-checker/` | `.codex/skills/muasamcong-price-checker/` |

### 3.5. Chạy trực tiếp bằng Python (CLI)
Không cần gắn vào AI agent nào, chỉ cần mở terminal **bên trong thư mục repo** (nơi có thư mục `src/`):

```powershell
# 1. Test nhanh bằng dữ liệu giả lập (không tốn API key, không mở trình duyệt)
python -m src.main --keyword "STEM" --limit 2 --mock --force

# 2. Chạy từ file Excel tải sẵn (bỏ qua Playwright)
python -m src.main --input-excel "data/downloads/ten_file.xlsx" --threshold 20

# 3. Chạy thật trên muasamcong.mof.gov.vn (khuyên dùng --headed để tự xử lý nếu có reCAPTCHA)
python -m src.main --keyword "STEM" --limit 2 --headed --threshold 20 --verbose
```

#### Bảng tham số CLI
| Tham số | Mô tả | Mặc định |
| --- | --- | --- |
| `--keyword` | Từ khóa tìm kiếm trên `muasamcong` | `""` |
| `--limit` | Số gói thầu tối đa cần thu thập | `5` |
| `--input-excel` | Đường dẫn file `.xlsx` có sẵn để bỏ qua bước scrape | `None` |
| `--threshold` | Ngưỡng % chênh lệch cảnh báo `HIGH_PRICE_ALERT` | từ `.env` (`20`) |
| `--mock` | Bật chế độ mock (dữ liệu mẫu, không gọi API/browser thật) | `False` |
| `--headed` | Mở trình duyệt có giao diện (nên dùng lần đầu) | `False` |
| `--headless` | Chạy trình duyệt ẩn | `True` |
| `--force` | Quét lại kể cả các mã `ma_tbmt` đã lưu trong SQLite | `False` |
| `--output-dir` | Thư mục xuất báo cáo | `reports` |
| `--verbose` | Hiển thị log chi tiết (`DEBUG`) | `False` |

---

## 4. Ví dụ câu lệnh / prompt mẫu để test ngay

### Prompt mẫu cho AI Agent (Claude Code, Codex, Antigravity, Cursor, Gemini CLI)
- Test nhanh không tốn API:
  > *"Chạy skill `muasamcong-price-checker` ở chế độ `--mock` với từ khóa `"STEM"`, giới hạn 2 gói thầu, sau đó tóm tắt các dòng `HIGH_PRICE_ALERT` và `LOW_CONFIDENCE`."*
- Test từ file Excel có sẵn:
  > *"Dùng `muasamcong-price-checker` kiểm tra file `data/downloads/IB2600622886-00.xlsx` với ngưỡng cảnh báo 15%, liệt kê 5 mặt hàng chênh cao nhất kèm link nguồn."*
- Chạy thật trên cổng đấu thầu:
  > *"Dùng `muasamcong-price-checker` tìm từ khóa `"máy tính"`, tối đa 2 gói thầu ở chế độ `--headed`, ngưỡng 20%."*

### Cách đọc báo cáo đầu ra (`reports/<keyword>_<timestamp>.xlsx`)
Trong sheet **`Chi tiết so sánh giá`**:
- **Giá trên Mua sắm công:** `Đơn giá trúng thầu (VND)` (cột I) và `Thành tiền (VND)` (cột J).
- **Giá tra cứu trên Internet:** `Giá TT min (VND)` (cột K) và `Giá TT trung vị (VND)` (cột L).
- **Chênh lệch:** số **âm** nghĩa là giá trúng thầu thấp hơn giá thị trường; số **dương > ngưỡng** sẽ tô **đỏ** (`HIGH_PRICE_ALERT`).
- **Dòng tô vàng (`LOW_CONFIDENCE`) / ô giá thị trường để trống:** chưa tìm thấy giá công khai (`Số nguồn = 0`), hàng gia công theo yêu cầu, dịch vụ đặc thù, hoặc độ khớp thấp.
- Xem chi tiết từng link web, giá gốc (`VND`/`USD`/`EUR`), VAT và ghi chú tại sheet **`Dữ liệu nguồn web`**.

---

## 5. Lỗi thường gặp & Lưu ý bảo mật

### Lỗi thường gặp
- **`ModuleNotFoundError: No module named 'src'`**
  Bạn đang đứng ở thư mục cha. Hãy `cd` vào bên trong thư mục repo (nơi chứa `src/`) rồi mới chạy `python -m src.main ...`.
- **Lỗi Gemini `404 NOT_FOUND` với `gemini-2.5-flash`**
  Model cũ đã ngừng hỗ trợ cho key mới. Đảm bảo trong `.env` đặt: `GEMINI_MODEL=gemini-3.5-flash-lite`.
- **Chạy thật mất vài phút**
  Gói thầu lớn (ví dụ 50+ mặt hàng) cần hàng trăm lượt gọi Tavily + Gemini tuần tự. Khi test nhanh, hãy dùng `--limit 1` hoặc `--limit 2`, hoặc dùng `--input-excel` với file nhỏ.
- **Gemini bản miễn phí chạm giới hạn (`429 RESOURCE_EXHAUSTED`)**
  Quota Gemini Free được tính **theo Project** (không theo từng key). Khi chạm ngưỡng, code sẽ tự fallback sang rule-based + regex để vẫn hoàn thành báo cáo (độ khớp có thể thấp hơn).
- **Gặp reCAPTCHA trên `muasamcong.mof.gov.vn`**
  Chạy với `--headed` để tự tích xác minh trong cửa sổ trình duyệt; công cụ **không** hỗ trợ vượt/giải CAPTCHA tự động. Phiên được lưu lại trong `data/browser_profile/` để hạn chế hỏi lại.

### Bảo mật & tuân thủ
- **Tuyệt đối không commit file `.env`**, API key, hoặc dữ liệu nội bộ lên GitHub. Nếu lỡ lộ key, hãy thu hồi (revoke) ngay trên trang quản trị của Google AI Studio / Tavily / SerpAPI.
- Giữ độ trễ mặc định `REQUEST_DELAY_MIN=2.0` – `REQUEST_DELAY_MAX=5.0` để tôn trọng hệ thống `muasamcong.mof.gov.vn`.

---

## Cấu trúc thư mục

```text
price-checker/
├── SKILL.md                  # Định nghĩa AI Skill chuẩn (dùng cho Claude/Gemini/ChatGPT/Cursor/Codex/Antigravity)
├── README.md                 # Tài liệu hướng dẫn này
├── LICENSE                   # MIT License
├── .gitignore                # Chặn .env, data/, downloads/, reports/, *.db
├── .env.example              # Mẫu biến môi trường (không chứa key thật)
├── requirements.txt          # Thư viện Python cần cài
├── src/
│   ├── __init__.py
│   ├── config.py             # Đọc biến môi trường (.env) & tham số CLI
│   ├── db.py                 # SQLite lưu lịch sử & chống trùng lặp ma_tbmt
│   ├── scraper_muasamcong.py # Playwright tìm kiếm, lọc gói trúng thầu, tải Excel / đọc HTML
│   ├── excel_parser.py       # Đọc bảng hàng hóa & dịch vụ liên quan, chuẩn hóa tiền VN
│   ├── query_builder.py      # Tách hãng/model gộp ";" và sinh truy vấn tìm kiếm
│   ├── price_search.py       # Adapter Tavily / SerpAPI / Google CSE + LLM Structured JSON + mock
│   ├── comparator.py         # Tính min/median, % chênh lệch, gắn nhãn cảnh báo
│   ├── reporter.py           # Xuất Excel (3 sheet, tô màu, hyperlink) + JSON/CSV
│   └── main.py               # CLI entry point
└── tests/
    └── test_excel_parser.py  # Unit test cho parser tiền VN, Excel, query builder, comparator
```

## Giấy phép
MIT License — xem chi tiết tại [LICENSE](LICENSE).
