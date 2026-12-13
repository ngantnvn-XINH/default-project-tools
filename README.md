# Default Project Tools

Bộ công cụ tiện ích cho nghiệp vụ thuế/kế toán trên Windows (Python 3.12).

## Các công cụ

### 1. `to_md.py` — Chuyển file hàng loạt sang Markdown
Dùng Microsoft MarkItDown, chuyển Excel/Word/PDF/PowerPoint/HTML/CSV/... sang `.md`.

```
pip install -r requirements.txt
python to_md.py "C:\Duong\dan_file" "C:\Duong\xuat_md"
```

### 2. `bc_hoan_thue_to_html.py` — Báo cáo hoàn thuế ra HTML trực quan
Đọc file Excel "BÁO CÁO CHI TIẾT KẾT QUẢ THANH TRA, KIỂM TRA HOÀN THUẾ"
(P4 - kiểm tra trước hoàn) và xuất báo cáo HTML: thẻ tổng hợp, biểu đồ
tỷ lệ hoàn trả, bảng chi tiết đúng cấu trúc tờ khai.

```
python bc_hoan_thue_to_html.py
```

Kết quả xuất ra thư mục `output/` (thư mục này bị `.gitignore` loại trừ
vì chứa dữ liệu thật của doanh nghiệp).

## Cài đặt

```
pip install -r requirements.txt
```
