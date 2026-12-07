# Kho Giáo Án Mẫu 12 Môn Tiểu Học

Kho lưu trữ giáo án mẫu chuẩn phục vụ **Bộ Trợ Lý Kế Hoạch Dạy Học & Giáo Án Tiểu Học (V5.9)** tự động tải ngầm về bộ nhớ đệm cục bộ.

## 1. Cấu trúc thư mục chuẩn

```text
kho-giao-an-tieu-hoc/
├── .github/workflows/build_manifest.yml   # Tự động cập nhật manifest.json khi đẩy file mới
├── scripts/build_manifest.py              # Kịch bản quét 12 môn & tính mã băm SHA-256
├── manifest.json                          # Mục lục tự động cho phần mềm đọc qua raw.githubusercontent.com
├── toan/               (khoi_1 .. khoi_5)
├── tieng_viet/         (khoi_1 .. khoi_5)
├── tu_nhien_xa_hoi/    (khoi_1 .. khoi_3)
├── khoa_hoc/           (khoi_4 .. khoi_5)
├── lich_su_dia_li/     (khoi_4 .. khoi_5)
├── cong_nghe/          (khoi_3 .. khoi_5)
├── tin_hoc/            (khoi_3 .. khoi_5)
├── dao_duc/            (khoi_1 .. khoi_5)
├── am_nhac/            (khoi_1 .. khoi_5)
├── mi_thuat/           (khoi_1 .. khoi_5)
├── gdtc/               (khoi_1 .. khoi_5)
└── hdtn/               (khoi_1 .. khoi_5)
```

## 2. Quy ước đặt tên tệp Word (`.docx` / `.doc`)

* **Tệp theo từng tuần:** Đặt tên có cụm `Tuan_XX` hoặc `Tuần XX` (ví dụ: `Toan_4_Tuan_12.docx`, `Tuan_14.docx`, `TV4_Tuan15.docx`). Có thể thả nhiều tệp cùng một tuần vào chung thư mục `khoi_X/` — phần mềm tự gom đủ tất cả.
* **Tệp gộp nhiều tuần:** Đặt tên có dạng `Tuan_12-13.docx` hoặc `Tuan_12+13.docx`.
* **Tệp gộp cả năm (ví dụ Mĩ thuật):** Đặt tên có cụm `ca_nam` hoặc `Cả năm` (ví dụ: `Mi_thuat_4_ca_nam.docx`). Khi không có tệp riêng của `tuan_X`, phần mềm tự động chuyển sang lấy nhánh `ca_nam`.

## 3. Quy trình cập nhật giáo án mới

1. Chép tệp `.docx` mới vào đúng thư mục `<mon>/khoi_<X>/` (hoặc tải trực tiếp trên web GitHub vào thư mục đó).
2. Đẩy lên nhánh `main` (`git add . && git commit -m "Them tuan XX" && git push`).
3. GitHub Actions tự động chạy và cập nhật `manifest.json` sau khoảng 15–30 giây. Không cần đóng gói lại tệp `.exe` phần mềm.
