# Reconciliation-Tool

## Mô tả dự án

**Reconciliation-Tool** là công cụ Python của Galaxy Pay (GPAY) dùng cho Phòng Kế toán / Đối soát.
Tool đọc các file đối soát và sao kê ngân hàng hằng ngày, rồi tự động sinh **file upload chứng từ
kế toán dạng bút toán kép Nợ/Có** (mỗi chứng từ = 2 dòng), thay cho việc lập bút toán thủ công trên Excel.

| Mục | Nội dung |
|---|---|
| Đầu vào | Đối soát UPC, đối soát Ví (cũ & mới), sao kê HDBank, sao kê BVBank |
| Đầu ra | `recon_summary.xlsx` (bảng tổng hợp để đối chiếu) và `upload_file_<HH-MM>_<DD-MM-YYYY>.xlsx/.csv` (~60 cột theo template kế toán) |
| Người dùng | Phòng Kế toán / Đối soát – chạy mỗi ngày làm việc |
| Hình thức | Script Python cho dev; `ReconciliationTool.exe` (Windows, build bằng GitHub Actions) cho người dùng cuối |
| Mức độ | Cao – ảnh hưởng trực tiếp số liệu hạch toán |
| Repo | https://github.com/galaxypayvn/Reconciliation-Tool (nhánh `main`) |

### Luồng xử lý

```
DAILY_RECON/{UPC,WALLET,STATEMENT}
  → STEP 1 convert_data_to_json.py   Excel → CSV → recon_export.json
  → STEP 2 get_data_4.py             chuẩn hoá + gom nhóm → recon_summary.xlsx
  → STEP 3 export_upload_file_1.py   tiêu đề, TK Nợ/Có, Mã BP, loại CT → upload_file_*.xlsx
```

## Quick start

```bash
brew install python@3.12      # nếu chưa có Python >= 3.11
./setup.sh                    # tạo .venv, cài package, tạo DAILY_RECON/, chạy unit test
source .venv/bin/activate
# chép file của ngày cần xử lý vào DAILY_RECON/...
python run_reconciliation.py
```

Hướng dẫn chi tiết (quy định file đầu vào, kiến trúc, nơi sửa code, test, build): **[GETTING_STARTED.md](GETTING_STARTED.md)**.

## Quy tắc khi làm việc

1. **Không commit dữ liệu thật**: `DAILY_RECON/`, `csv_recon_report/`, `tests/golden_data/` đã gitignore – không gửi qua kênh công khai.
2. **Mọi thay đổi quy tắc hạch toán** phải có yêu cầu bằng văn bản từ Kế toán (kèm ví dụ GD + bút toán mong muốn).
3. Làm trên nhánh `feature/*` → thêm unit test → chạy `python tests/golden.py --full` → nếu output đổi, gửi Kế toán duyệt rồi mới `--update` snapshot → PR vào `main`.
4. Chỉ phát hành `.exe` lấy từ artifact GitHub Actions của nhánh `main`.
5. Tool báo `⛔ Stopped` → **không dùng** file trong `csv_recon_report` của lần chạy đó.
6. `csv_recon_report/` bị xoá mỗi lần chạy → sao lưu output trước khi chạy lại.

## Vấn đề đã biết

- Bug BVBank: 2 khoản chuyển tiền lớn liên tiếp cùng diễn giải → khoản 2 hạch toán sai thành "BVB-Phí chuyển tiền" (`@expectedFailure` trong `tests/test_bugfixes.py`). Kế toán cần kiểm tra tay.
- `README.txt` đã lỗi thời – dùng README.md và GETTING_STARTED.md.
- `ReconciliationTool.exe` đang commit trong repo – nên bỏ khỏi git.
- `MacOS/run.command` gọi `python3` hệ thống, không dùng `.venv` → trên máy dev hãy chạy qua `.venv`.
