# Reconciliation-Tool — Getting Started

Tool Python chuyển file đối soát hằng ngày (UPC, Ví, sao kê HDBank/BVBank) thành
file upload bút toán Nợ/Có cho hệ thống kế toán.

Repo: https://github.com/galaxypayvn/Reconciliation-Tool (nhánh `main`)

---

## 1. Yêu cầu

| Thành phần | Phiên bản | Ghi chú |
|---|---|---|
| Python | **>= 3.11** (CI dùng 3.12) | `pandas==3.0.5` không cài được trên 3.10 |
| pip packages | `requirements.txt` | openpyxl, pandas, xlrd, pyinstaller |

macOS:
```bash
brew install python@3.12
```

## 2. Cài đặt

```bash
cd Reconciliation-Tool
python3.12 -m venv .venv
source .venv/bin/activate            # Windows: .venv\Scripts\activate
python -m pip install --upgrade pip
python -m pip install -r requirements.txt

# Tạo thư mục input (đã gitignore)
mkdir -p DAILY_RECON/UPC DAILY_RECON/WALLET DAILY_RECON/STATEMENT
```

## 3. Chạy

1. Chép file của ngày cần xử lý vào đúng thư mục (xem mục 5). Chỉ để file cần xử lý.
2. Chạy:
   ```bash
   python run_reconciliation.py     # đủ 3 bước
   # hoặc từng bước để debug
   python convert_data_to_json.py
   python get_data_4.py
   python export_upload_file_1.py
   ```
3. Kết quả trong `csv_recon_report/`:
   - `recon_summary.xlsx` — đối chiếu tổng tiền / số GD với file gốc
   - `upload_file_<HH-MM>_<DD-MM-YYYY>.xlsx/.csv` — file upload chứng từ

> `csv_recon_report/` bị **xoá và tạo lại mỗi lần chạy** → sao lưu output trước khi chạy lần sau.
> Nếu thấy `⛔ Stopped. Do NOT use files in csv_recon_report` → KHÔNG dùng output.

macOS cho người dùng cuối: double-click `MacOS/run.command`.

## 4. Test

```bash
python -m unittest discover -s tests -v   # unit test, không cần dữ liệu thật
python tests/golden.py                    # golden test bộ nhỏ (DAILY_RECON/EXAMPLE)
python tests/golden.py --full             # bộ đầy đủ (DAILY_RECON/FILES) – bắt buộc trước release
python tests/golden.py [--full] --update  # chỉ khi thay đổi output có chủ đích & Kế toán đã duyệt
```
Bộ file mẫu + `tests/golden_data/` chứa dữ liệu thật → không commit, xin người bàn giao.

## 5. File đầu vào

| Loại | Thư mục | Tên file (prefix) |
|---|---|---|
| Đối soát UPC | `DAILY_RECON/UPC` | `RECON_REPORT_INPUT_YYYYMMDD (…).xlsx` |
| Đối soát Ví (cũ) | `DAILY_RECON/WALLET` | `DS_Daily_gui FA_YYYYMMDD-Vi (…).xlsx` |
| Đối soát Ví (mới) | `DAILY_RECON/WALLET` | `RECON_REPORT_WALLET_INPUT_…` / `RECON_REPORT_WALLET_OUTPUT_….xlsx` |
| Sao kê HDBank | `DAILY_RECON/STATEMENT` | `HDBANK_068704070165977_….xls` (sheet `PrintPage`) |
| Sao kê BVBank | `DAILY_RECON/STATEMENT` | `SAOKE_BVBank_0697041105669_….xls` |

Phần ngoặc trong tên file quyết định ngày hạch toán — **không đổi tên tuỳ ý**:
- `(13-15)` → file gộp nhiều ngày trong tháng
- `(31.07-02.08)` → khoảng vắt tháng, dồn về ngày cuối tháng tương ứng

## 6. Kiến trúc & luồng xử lý

```
DAILY_RECON/*  (xlsx/xls)
   │
   ▼  STEP 1  convert_data_to_json.py
   │    - Xoá/tạo lại csv_recon_report/
   │    - Mỗi sheet → 1 CSV; dò dòng header theo HEADER_COLUMNS
   │    - Giữ sheet chi tiết GD / ví, sheet PrintPage (HDBank)
   ▼  recon_export.json
   │
   ▼  STEP 2  get_data_4.py  → process_file_data()
   │    - Nhận diện loại file theo prefix tên file
   │    - Chuẩn hoá ngày, trạng thái đối soát (NEW_WALLET_RECON_STATUS)
   │    - Gom merchant (VJ/VIETJET → VIETJET, trừ KIOSK/SKYSHOP)
   │    - Group theo (File, Đối tác, Merchant ID, Loại GD, Ngày, Kết quả đối soát, Ghi chú, Số tham chiếu)
   │      → cộng tiền + đếm GD
   ▼  recon_summary.json / .csv / .xlsx
   │
   ▼  STEP 3  export_upload_file_1.py  → main()
   │    Với mỗi dòng summary:
   │    1. Ngày hạch toán (MPGS sau 23:00 hoặc MISS_GPAY "lệch ngày" → +1 ngày;
   │       XLý/HLệch Nạp/Rút Ví → lấy ngày từ tên file)
   │    2. Tiêu đề chứng từ: build_title_upc / _wallet / _hdbank / _bvb (theo loại file)
   │    3. Diễn giải: build_description
   │    4. TK Nợ/Có + Mã BP: build_posting_info (thường)
   │       hoặc build_posting_info_mpgs (MPGS, HDBank, BVBank)
   │    5. Loại chứng từ: build_document_type (SA, KA, KZ, DZ, DK, RV, CL)
   │    6. Sinh 2 dòng Nợ/Có (bỏ qua: amount=0, PAYMENT_INTERNAL, "BVB-Cắt tiền")
   │    7. Sort theo ngày hạch toán, đánh STT (mỗi cặp Nợ/Có chung 1 STT)
   ▼  upload_file_<HH-MM>_<DD-MM-YYYY>.csv / .xlsx  (~60 cột template kế toán)
```

| File | Dòng | Vai trò |
|---|---|---|
| `run_reconciliation.py` | 54 | Entry point, chạy tuần tự 3 step, dừng khi lỗi |
| `convert_data_to_json.py` | 404 | Step 1 |
| `get_data_4.py` | 2.332 | Step 2 – quy tắc nghiệp vụ, gom nhóm |
| `export_upload_file_1.py` | 2.047 | Step 3 – tiêu đề, tài khoản, chứng từ |
| `business_unit.py` | 468 | Bảng `BUSINESS_UNIT`: tên merchant → Mã BP |
| `helper.py` | 1.080 | Ngày, tách merchant từ diễn giải HDBank/BVBank, csv→xlsx |

Giá trị cố định trong file upload: Mã công ty `1080`, tiền tệ `VND`,
Profit center `10800001`, Cost center `8001601000` cho TK đầu `63*`/`644*`.

## 7. Sửa ở đâu

| Yêu cầu | Vị trí |
|---|---|
| Merchant / đối tác mới | `business_unit.py` (Mã BP); `mapping_merchant`, `build_posting_info*`, `build_title_*`, `build_description` (export); `extract_hdbank_merchant` / `extract_bvbank_merchant` (helper) |
| Đổi tài khoản hạch toán | `build_posting_info`, `build_posting_info_mpgs` |
| Đổi loại chứng từ | `build_document_type` |
| Loại file nguồn mới | prefix + `HEADER_COLUMNS` + `parse_csv_file` (step 1); nhánh trong `process_file_data` (step 2); nhánh chọn title trong `main` (step 3) |
| Template nguồn đổi tên cột | `HEADER_COLUMNS`, hằng `*_KEY` đầu `get_data_4.py` |
| Thêm trạng thái đối soát | `NEW_WALLET_RECON_STATUS` |
| Đổi template upload | `rows_out.append({...})` trong `export_upload_file_1.main` |

Quy trình: yêu cầu bằng văn bản từ Kế toán → nhánh `feature/*` → unit test cho quy tắc mới
→ golden test full → Kế toán duyệt diff → `--update` snapshot → PR vào `main`.

## 8. Build & phát hành

- PR vào `main`: GitHub Actions chạy unit test + build `.exe` + smoke test.
- Merge `main`: artifact `ReconciliationTool-Windows` trong tab Actions.
- macOS: `python -m PyInstaller --onefile --name Reconciliation run_reconciliation.py` → `dist/`.

## 9. Lưu ý đã biết

- Bug BVBank: 2 khoản chuyển tiền lớn liên tiếp cùng diễn giải → khoản 2 thành "BVB-Phí chuyển tiền"
  (Nợ 3311401000) thay vì "Chuyển tiền QR Vietjet" (Nợ 3388403100). Kế toán kiểm tra tay.
- `ReconciliationTool.exe` (~9.5MB) đang được commit trong repo → nên bỏ khỏi git, dùng artifact CI.
- `README.txt` đã lỗi thời, dùng file này thay thế.
