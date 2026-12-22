---
name: muasamcong-price-checker
description: Tự động hóa thu thập giá trúng thầu trên Hệ thống mạng đấu thầu quốc gia (muasamcong.mof.gov.vn), đọc cả bảng hàng hóa và bảng dịch vụ liên quan, sinh truy vấn thông minh bằng LLM, tra cứu giá thị trường đa nguồn, so sánh chênh lệch và xuất báo cáo Excel/JSON/CSV có cảnh báo.
---

# muasamcong-price-checker Skill

Skill này giúp AI Agent gọi bộ công cụ Python `muasamcong-price-checker` để kiểm tra, đối chiếu giá trúng thầu trên `muasamcong.mof.gov.vn` với giá thị trường trên Internet.

## Khi nào sử dụng
- Người dùng cung cấp từ khóa đấu thầu (ví dụ: `"STEM"`, `"thiết bị y tế"`, `"máy tính"`) và muốn kiểm tra giá trúng thầu so với giá thị trường.
- Người dùng đã có sẵn file Excel tải về từ `muasamcong` (bảng hàng hóa hoặc bảng dịch vụ liên quan) và muốn đối chiếu giá thị trường ngay bằng cờ `--input-excel`.
- Người dùng muốn chạy thử nghiệm không tốn API key hoặc không cần mở trình duyệt bằng chế độ `--mock`.

## Cách gọi CLI

### 1. Chạy thử nhanh bằng dữ liệu giả lập (không tốn API key)
```bash
python -m src.main --keyword "STEM" --limit 3 --mock
```

### 2. Chạy từ file Excel có sẵn (bỏ qua bước Playwright)
```bash
python -m src.main --input-excel "path/to/file.xlsx" --threshold 20
```

### 3. Chạy toàn luồng trực tiếp trên `muasamcong.mof.gov.vn`
```bash
python -m src.main --keyword "thiết bị y tế" --limit 5 --headed --threshold 20
```
- Dùng `--headed` để mở cửa sổ trình duyệt thật nếu cổng yêu cầu người dùng tự xử lý reCAPTCHA/xác minh.
- Dùng `--headless` cho các lần chạy tự động không cần tương tác (khi session/cookie đã ổn định).

### 4. Tham số hỗ trợ
| Tham số | Mô tả | Mặc định |
| --- | --- | --- |
| `--keyword` | Từ khóa tìm kiếm trên `muasamcong` | `""` |
| `--limit` | Số gói thầu tối đa cần thu thập | `5` |
| `--input-excel` | Đường dẫn file Excel (`.xlsx`) có sẵn để bỏ qua bước scrape | `None` |
| `--threshold` | Ngưỡng % chênh lệch cảnh báo `HIGH_PRICE_ALERT` | `20.0` |
| `--mock` | Bật chế độ mock (dữ liệu mẫu + bỏ qua gọi API/browser thật) | `False` |
| `--headed` | Mở trình duyệt Playwright có giao diện | `False` |
| `--headless` | Chạy trình duyệt Playwright ẩn | `True` |
| `--force` | Quét lại kể cả `ma_tbmt` đã có trong SQLite | `False` |
| `--output-dir` | Thư mục xuất báo cáo Excel/JSON/CSV | `reports` |

## Cách đọc kết quả đầu ra
Sau khi chạy thành công, các file được sinh ra trong `reports/`:
- `reports/<keyword>_<timestamp>.xlsx`: gồm 3 sheet:
  1. `Tổng quan gói thầu`: thông tin `Mã TBMT`, `Tên gói thầu`, `Chủ đầu tư`, `Nhà thầu trúng thầu`, `Giá trúng thầu (VND)`, `Ngày phê duyệt KQLCNT`, URL chi tiết, và số mục cảnh báo.
  2. `Chi tiết so sánh giá`: từng mặt hàng/dịch vụ kèm `min_market_price_vnd`, `median_market_price_vnd`, `diff_vs_median_pct`, `diff_vs_min_pct`, trạng thái (`OK`, `HIGH_PRICE_ALERT`, `LOW_CONFIDENCE`), và hyperlink nguồn tham khảo. Dòng `HIGH_PRICE_ALERT` tô đỏ, `LOW_CONFIDENCE` tô vàng.
  3. `Dữ liệu nguồn web`: toàn bộ bản ghi giá trích xuất được từ Internet (`source_url`, `source_name`, `matched_product_name`, `matched_model`, `price_raw`, `currency`, `price_vnd`, `vat_included`, `match_confidence`, `notes`).
- `reports/<keyword>_<timestamp>.json` và `.csv`: dữ liệu phẳng/cấu trúc để tích hợp tiếp.

## Quy tắc trình bày kết quả trong khung chat (BẮT BUỘC cho Agent)
Ngay sau khi chạy xong `python -m src.main ...`, Agent **phải** hiển thị kết quả trực tiếp trong khung chat/phiên làm việc của người dùng:
1. **Đưa rõ file báo cáo kết quả cuối cùng** (dạng link có thể bấm / đường dẫn tuyệt đối):
   - File chính: `reports/<keyword>_<timestamp>.xlsx` (nêu rõ 3 sheet: `Tổng quan gói thầu`, `Chi tiết so sánh giá`, `Dữ liệu nguồn web`).
   - File phụ: `reports/<keyword>_<timestamp>.json` và `.csv`.
   - Phân biệt rõ với file gốc đầu vào trong `data/downloads/` (không nhầm file gốc là kết quả cuối cùng).
2. **Đọc file `.json` (hoặc `.xlsx`) vừa sinh ra và tóm tắt ngắn gọn ngay trong chat**:
   - Tổng số gói thầu, tổng số mặt hàng, số lượng theo từng trạng thái: `OK`, `HIGH_PRICE_ALERT`, `LOW_CONFIDENCE`.
   - Bảng Markdown các mặt hàng **`HIGH_PRICE_ALERT`** (nếu có): Tên hàng | Giá trúng thầu (VND) | Giá TT trung vị (VND) | Chênh lệch (%) | Link nguồn tham khảo.
   - Ghi chú ngắn nếu có nhiều dòng `LOW_CONFIDENCE` (chưa tìm thấy giá công khai, hàng gia công, dịch vụ liên quan, hoặc độ khớp thấp).
3. Nếu nền tảng hỗ trợ đính kèm/preview file trực tiếp trong chat, hãy đính kèm hoặc hiển thị preview của file `.xlsx` kết quả.

## Lưu ý cho Agent
- Luôn kiểm tra `.env` hoặc biến môi trường (`GEMINI_API_KEY`, `TAVILY_API_KEY` / `SERPAPI_KEY` / `GOOGLE_CSE_API_KEY` + `GOOGLE_CSE_ID`). Nếu chưa có API key, đề xuất dùng `--mock` hoặc hướng dẫn người dùng cấu hình từ `.env.example`.
- Không tự ý vượt reCAPTCHA hay anti-bot: nếu `muasamcong` hiển thị CAPTCHA, chạy với `--headed` để người dùng tự hoàn tất xác minh trong cửa sổ trình duyệt.
- Không lặp truy vấn dày đặc; giữ độ trễ mặc định `2–5 giây` giữa các request.
