# QAQC BP30.1 — Dashboard Hồ Sơ QLCL (Tiến Bộ Plaza)

Dashboard theo dõi hồ sơ QLCL gói thầu **BP30.1 - Thi công hoàn thiện nội thất** (tối ưu cho điện thoại & cập nhật theo tuần).

## Cấu trúc dữ liệu
- `data/dashboard_data.json`: Dữ liệu tổng hợp (2.MAT, 3.Nghiệm thu vật liệu, 4.Nghiệm thu công việc, Cảnh báo).
- `scripts/update_from_excel.py`: Script cập nhật lại `data/dashboard_data.json` từ các file Excel trên OneDrive.

## Cập nhật hàng tuần
1. Tải các file Excel mới nhất từ OneDrive (`2.MAT`, `3.Nghiệm thu vật liệu`, `4.Nghiệm thu công việc`).
2. Chạy `python3 scripts/update_from_excel.py` để cập nhật `data/dashboard_data.json`.
3. `git add data/dashboard_data.json && git commit -m "Update weekly QAQC data" && git push` — GitHub Pages sẽ tự động cập nhật sau ~30 giây.
