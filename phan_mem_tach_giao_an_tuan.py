# -*- coding: utf-8 -*-
"""
PHẦN MỀM TÁCH GIÁO ÁN TỔNG HỢP TUẦN THEO CHUẨN KHO GITHUB (12 MÔN + MỞ RỘNG)
Đồng bộ 100% với Quy_Cach_Dat_Ten_Kho_Giao_An_GitHub_12_Mon.xlsx (V5.9)
- Tự động quét thư mục chứa các tệp giáo án tổng hợp tuần (.docx)
- Tự động nhận diện Khối (1-5) và Tuần (1-35) từ bảng Kế hoạch dạy học hoặc tên tệp
- Loại bỏ hoàn toàn bảng Kế hoạch dạy học ở đầu tệp, tiêu đề Thứ/Buổi, dòng gạch ngang '---' và khung chữ ký cuối tệp
- Tách riêng từng môn học, giữ nguyên 100% định dạng, bảng biểu và hình ảnh minh họa
- Xuất đúng cấu trúc thư mục dự án: <thu_muc_du_an>/<ma_mon>/khoi_<X>/<TienTo>_<X>_Tuan_<XX>.docx
"""

import argparse
import re
import sys
import threading
import unicodedata
from pathlib import Path
from typing import Optional

try:
    from docx import Document
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.text.paragraph import Paragraph
except ImportError:
    print("LỖI: Chưa cài thư viện python-docx. Hãy chạy lệnh: pip install python-docx")
    sys.exit(1)

# Danh mục 12 môn chuẩn + 3 môn mở rộng (+ tùy chọn môn ngoài danh mục như GDĐP)
SUBJECT_RULES = [
    ("toan_tang_cuong", "Toan_TC", "Toán tăng cường", "mo_rong",
     r"^TO[ÁA]N\s*T[ĂA]NG\s*C[ƯU][ỜO]NG\b"),
    ("tieng_viet_tang_cuong", "TV_TC", "Tiếng Việt tăng cường", "mo_rong",
     r"^TI[ẾE]NG\s*VI[ỆE]T\s*T[ĂA]NG\s*C[ƯU][ỜO]NG\b"),
    ("toan", "Toan", "Toán", "co_ban",
     r"^TO[ÁA]N\b"),
    ("tieng_viet", "Tieng_Viet", "Tiếng Việt", "co_ban",
     r"^TI[ẾE]NG\s*VI[ỆE]T\b"),
    ("tu_nhien_xa_hoi", "TNXH", "Tự nhiên và Xã hội", "co_ban",
     r"^(T[ỰU]\s*NHI[ÊE]N\s*V[ÀA]\s*X[ÃA]\s*H[ỘO]I|TN\s*-?\s*XH)\b"),
    ("khoa_hoc", "Khoa_Hoc", "Khoa học", "co_ban",
     r"^KHOA\s*H[ỌO]C\b"),
    ("lich_su_dia_li", "LSDL", "Lịch sử và Địa lí", "co_ban",
     r"^(L[ỊI]CH\s*S[ỬU]\s*V[ÀA]\s*[ĐD][ỊI]A\s*L[ÍÝ]|LS\s*-?\s*[ĐD]L)\b"),
    ("cong_nghe", "Cong_Nghe", "Công nghệ", "co_ban",
     r"^(TIN\s*H[ỌO]C\s*V[ÀA]\s*C[ÔO]NG\s*NGH[ỆE]\s*\(\s*C[ÔO]NG\s*NGH[ỆE]\s*\)|C[ÔO]NG\s*NGH[ỆE])\b"),
    ("tin_hoc", "Tin_Hoc", "Tin học", "chuyen_biet",
     r"^(TIN\s*H[ỌO]C\s*V[ÀA]\s*C[ÔO]NG\s*NGH[ỆE]\s*\(\s*TIN\s*H[ỌO]C\s*\)|TIN\s*H[ỌO]C)\b"),
    ("dao_duc", "Dao_Duc", "Đạo đức", "co_ban",
     r"^[ĐD][ẠA]O\s*[ĐD][ỨU]C\b"),
    ("mi_thuat", "Mi_Thuat", "Mĩ thuật", "co_ban",
     r"^M[ĨỸ]\s*THU[ẬA]T\b"),
    ("hdtn", "HDTN", "Hoạt động trải nghiệm", "co_ban",
     r"^(HO[ẠA]T\s*[ĐD][ỘO]NG\s*TR[ẢA]I\s*NGHI[ỆE]M|H[ĐD]TN)\b"),
    ("am_nhac", "Am_Nhac", "Âm nhạc", "chuyen_biet",
     r"^[ÂA]M\s*NH[ẠA]C\b"),
    ("gdtc", "GDTC", "Giáo dục thể chất", "chuyen_biet",
     r"^(GI[ÁA]O\s*D[ỤU]C\s*TH[ỂE]\s*CH[ẤA]T|GDTC|TH[ỂE]\s*D[ỤU]C)\b"),
    ("tieng_anh", "Tieng_Anh", "Tiếng Anh", "mo_rong",
     r"^(TI[ẾE]NG\s*ANH|ENGLISH)\b"),
    ("gddp", "GDDP", "Giáo dục địa phương", "ngoai_danh_muc",
     r"^(GI[ÁA]O\s*D[ỤU]C\s*[ĐD][ỊI]A\s*PH[ƯU][ƠO]NG|GD[ĐD]P)\b"),
]

# Các dòng mốc thời gian / hành chính kết thúc khối bài trước đó
STRUCTURAL_PATTERNS = [
    r"^TU[ẦA]N\s*\d+\b",
    r"^TH[ỨU]\s*[2-7]\b",
    r"^BU[ỔO]I\s*(S[ÁA]NG|CHI[ỀE]U)\b",
    r"^BD\s*CLB\b",
    r"^B[ỒO]I\s*D[ƯU][ỠO]NG\s*CLB\b",
    r"^T[ỔO]\s*CM\s*DUY[ỆE]T\b",
    r"^BGH\s*DUY[ỆE]T\b",
    r"^NG[ƯU][ỜO]I\s*TH[ỰU]C\s*HI[ỆE]N\b",
]


def norm_text(s: str) -> str:
    return unicodedata.normalize("NFC", s or "")


def match_subject(text: str):
    clean = re.sub(r"\s+", " ", norm_text(text).strip())
    if not clean or len(clean) > 100:
        return None
    head = re.split(r"[\(:]", clean)[0].strip()
    if not head or head != head.upper():
        return None
    u = clean.upper()
    for ma_dir, prefix, ten_mon, nhom, pat in SUBJECT_RULES:
        if re.search(pat, u):
            return (ma_dir, prefix, ten_mon, nhom)
    return None


def is_structural_marker(text: str) -> bool:
    clean = re.sub(r"\s+", " ", norm_text(text).strip())
    if not clean:
        return False
    if set(clean) <= {"-", "_", "=", "*", " "}:
        return True
    u = clean.upper()
    for pat in STRUCTURAL_PATTERNS:
        if re.search(pat, u):
            return True
    return False


def detect_metadata(doc: Document, file_path: Path, default_khoi: Optional[int] = None):
    """Tự động nhận diện (khoi, tuan) từ bảng đầu tệp và tên tệp."""
    fname = norm_text(file_path.stem).upper()
    tuan = None
    khoi = default_khoi

    # 1. Tìm số tuần từ tên tệp
    m_tuan_fn = re.search(r"TU[ẦA]N\s*0*([1-9][0-9]?)", fname)
    if m_tuan_fn:
        tuan = int(m_tuan_fn.group(1))

    # 2. Quét bảng Kế hoạch dạy học đầu tệp (nếu có) để lấy chính xác Tuần và Lớp (Khối)
    children = list(doc.element.body)
    if children and isinstance(children[0], CT_Tbl):
        tbl_text = norm_text(" ".join(children[0].itertext()))
        if "KẾ HOẠCH DẠY HỌC" in tbl_text.upper():
            if tuan is None:
                m_tuan_tb = re.search(r"Tuần\s*0*([1-9][0-9]?)", tbl_text, re.IGNORECASE)
                if m_tuan_tb:
                    tuan = int(m_tuan_tb.group(1))
            if khoi is None:
                m_lop = re.search(r"\b([1-5])[A-Z]\b", tbl_text)
                if not m_lop:
                    m_lop = re.search(r"(?:Lớp|Khối)\s*([1-5])\b", tbl_text, re.IGNORECASE)
                if m_lop:
                    khoi = int(m_lop.group(1))

    # 3. Dự phòng tìm Khối trong tên tệp (VD: Lop_3, Khoi_3, K3)
    if khoi is None:
        m_khoi_fn = re.search(r"(?:L[ỚO]P|KH[ỐO]I|K)\s*_?\s*([1-5])\b", fname)
        if m_khoi_fn:
            khoi = int(m_khoi_fn.group(1))

    # 4. Dự phòng tìm Tuần trong các đoạn văn đầu tệp ("TUẦN 24")
    if tuan is None:
        for child in children[:15]:
            if isinstance(child, CT_P):
                t = norm_text(Paragraph(child, doc).text).strip()
                m_t = re.match(r"^TU[ẦA]N\s*0*([1-9][0-9]?)\b", t, re.IGNORECASE)
                if m_t:
                    tuan = int(m_t.group(1))
                    break

    return khoi, tuan


def make_page_break_p():
    p = OxmlElement("w:p")
    r = OxmlElement("w:r")
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    r.append(br)
    p.append(r)
    return p


def trim_block_indices(children, indices):
    """Loại bỏ các đoạn trống hoặc dòng kẻ ngang thừa ở cuối mỗi tiết dạy."""
    trimmed = list(indices)
    while len(trimmed) > 1:
        el = children[trimmed[-1]]
        if isinstance(el, CT_P):
            txt = "".join(el.itertext()).strip()
            if not txt or set(txt) <= {"-", "_", "=", " "}:
                trimmed.pop()
                continue
        break
    return trimmed


def split_weekly_docx(
    file_path: Path,
    output_root: Path,
    default_khoi: Optional[int] = None,
    include_extra_subjects: bool = False,
    log_fn=print,
):
    """Tách 1 tệp giáo án tuần thành nhiều tệp môn học chuẩn."""
    src_doc = Document(str(file_path))
    khoi, tuan = detect_metadata(src_doc, file_path, default_khoi=default_khoi)

    if khoi is None:
        raise ValueError("Không xác định được Khối (1–5). Hãy chọn Khối mặc định trên giao diện.")
    if tuan is None:
        raise ValueError("Không xác định được số Tuần (1–35) trong tên tệp hoặc bảng KHDH.")

    children = list(src_doc.element.body)
    blocks_by_subject = {}
    subject_meta = {}

    current_subj = None
    current_indices = []

    for idx, child in enumerate(children):
        tag = child.tag.split("}")[-1]
        if tag == "sectPr":
            continue
        # Bỏ qua bảng Kế hoạch dạy học ở đầu tệp
        if idx == 0 and isinstance(child, CT_Tbl):
            first_txt = norm_text("".join(child.itertext())).upper()
            if "KẾ HOẠCH DẠY HỌC" in first_txt:
                continue

        if isinstance(child, CT_P):
            txt = norm_text(Paragraph(child, src_doc).text).strip()
            subj = match_subject(txt)
            if subj is not None:
                if current_subj is not None and current_indices:
                    ma = current_subj[0]
                    blocks_by_subject.setdefault(ma, []).append(
                        trim_block_indices(children, current_indices)
                    )
                current_subj = subj
                subject_meta[subj[0]] = subj
                current_indices = [idx]
                continue

            if is_structural_marker(txt):
                if current_subj is not None and current_indices:
                    ma = current_subj[0]
                    blocks_by_subject.setdefault(ma, []).append(
                        trim_block_indices(children, current_indices)
                    )
                current_subj = None
                current_indices = []
                continue

        if current_subj is not None:
            current_indices.append(idx)

    if current_subj is not None and current_indices:
        ma = current_subj[0]
        blocks_by_subject.setdefault(ma, []).append(
            trim_block_indices(children, current_indices)
        )

    if not blocks_by_subject:
        raise ValueError("Không tìm thấy tiêu đề môn học nào trong nội dung giáo án.")

    saved_files = []
    for ma_dir, lesson_groups in blocks_by_subject.items():
        _, prefix, ten_mon, nhom = subject_meta[ma_dir]
        if nhom == "ngoai_danh_muc" and not include_extra_subjects:
            log_fn(f"   [Bỏ qua môn ngoài danh mục] {ten_mon} ({len(lesson_groups)} tiết)")
            continue

        # Nhân bản tài liệu gốc để giữ nguyên 100% style, font, lề trang và hình ảnh nhúng
        out_doc = Document(str(file_path))
        out_body = out_doc.element.body
        out_children = list(out_body)

        sect_pr = None
        for el in out_children:
            if el.tag.split("}")[-1] == "sectPr":
                sect_pr = el
            else:
                out_body.remove(el)

        # Chèn lại lần lượt các tiết của môn này, ngắt trang giữa các tiết
        for g_idx, group in enumerate(lesson_groups):
            if g_idx > 0:
                pb = make_page_break_p()
                if sect_pr is not None:
                    sect_pr.addprevious(pb)
                else:
                    out_body.append(pb)

            for el_idx in group:
                el_to_insert = out_children[el_idx]
                if sect_pr is not None:
                    sect_pr.addprevious(el_to_insert)
                else:
                    out_body.append(el_to_insert)

        dest_dir = output_root / ma_dir / f"khoi_{khoi}"
        dest_dir.mkdir(parents=True, exist_ok=True)
        out_name = f"{prefix}_{khoi}_Tuan_{tuan:02d}.docx"
        out_path = dest_dir / out_name
        out_doc.save(str(out_path))
        saved_files.append((ten_mon, len(lesson_groups), out_path))
        log_fn(f"   [OK] {ten_mon} ({len(lesson_groups)} bài/tiết) -> {ma_dir}/khoi_{khoi}/{out_name}")

    return khoi, tuan, saved_files


def batch_process_folder(
    src_dir: Path,
    dst_dir: Path,
    default_khoi: Optional[int] = None,
    include_extra_subjects: bool = False,
    log_fn=print,
):
    docx_files = sorted(
        p for p in src_dir.rglob("*.docx")
        if p.is_file() and not p.name.startswith("~$") and dst_dir.resolve() not in p.resolve().parents
    )
    if not docx_files:
        log_fn("Không tìm thấy tệp .docx nào trong thư mục nguồn!")
        return 0, 0

    total_src = 0
    total_out = 0
    for fpath in docx_files:
        log_fn(f"\n>> Đang xử lý: {fpath.name}")
        try:
            khoi, tuan, saved = split_weekly_docx(
                fpath,
                dst_dir,
                default_khoi=default_khoi,
                include_extra_subjects=include_extra_subjects,
                log_fn=log_fn,
            )
            total_src += 1
            total_out += len(saved)
        except Exception as e:
            log_fn(f"   [LỖI] {fpath.name}: {e}")

    log_fn(f"\n================ HOÀN TẤT ================")
    log_fn(f"Đã xử lý: {total_src}/{len(docx_files)} tệp tuần | Xuất ra: {total_out} tệp môn chuẩn.")
    log_fn(f"Thư mục dự án: {dst_dir}")
    return total_src, total_out


def launch_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, scrolledtext, ttk

    root = tk.Tk()
    root.title("Phần mềm Tách Giáo Án Tuần Chuẩn Kho GitHub (V1.0)")
    root.geometry("780x560")
    root.resizable(True, True)

    frm = ttk.Frame(root, padding=14)
    frm.pack(fill="both", expand=True)

    ttk.Label(
        frm,
        text="TÁCH GIÁO ÁN TỔNG HỢP TUẦN SANG CÁC MÔN CHUẨN DỰ ÁN",
        font=("Segoe UI", 12, "bold"),
    ).pack(anchor="w", pady=(0, 10))

    row1 = ttk.Frame(frm)
    row1.pack(fill="x", pady=4)
    ttk.Label(row1, text="Thư mục giáo án tuần:", width=22).pack(side="left")
    src_var = tk.StringVar()
    ttk.Entry(row1, textvariable=src_var).pack(side="left", fill="x", expand=True, padx=5)
    ttk.Button(
        row1,
        text="Chọn thư mục...",
        command=lambda: src_var.set(filedialog.askdirectory(title="Chọn thư mục chứa giáo án tuần") or src_var.get()),
    ).pack(side="left")

    row2 = ttk.Frame(frm)
    row2.pack(fill="x", pady=4)
    ttk.Label(row2, text="Thư mục dự án lưu trữ:", width=22).pack(side="left")
    dst_var = tk.StringVar(value=r"D:\KhoGiaoAnTieuHoc")
    ttk.Entry(row2, textvariable=dst_var).pack(side="left", fill="x", expand=True, padx=5)
    ttk.Button(
        row2,
        text="Chọn thư mục...",
        command=lambda: dst_var.set(filedialog.askdirectory(title="Chọn thư mục dự án (VD: D:\\KhoGiaoAnTieuHoc)") or dst_var.get()),
    ).pack(side="left")

    row3 = ttk.Frame(frm)
    row3.pack(fill="x", pady=6)
    ttk.Label(row3, text="Khối lớp mặc định:", width=22).pack(side="left")
    khoi_var = tk.StringVar(value="Tự động nhận diện (Khuyến dùng)")
    cb_khoi = ttk.Combobox(
        row3,
        textvariable=khoi_var,
        state="readonly",
        width=30,
        values=["Tự động nhận diện (Khuyến dùng)", "Khối 1", "Khối 2", "Khối 3", "Khối 4", "Khối 5"],
    )
    cb_khoi.pack(side="left", padx=5)

    extra_var = tk.BooleanVar(value=False)
    ttk.Checkbutton(
        row3,
        text="Xuất cả môn ngoài 12 môn chuẩn (VD: GDĐP -> gddp/)",
        variable=extra_var,
    ).pack(side="left", padx=12)

    log_box = scrolledtext.ScrolledText(frm, height=18, font=("Consolas", 9))
    log_box.pack(fill="both", expand=True, pady=8)

    def append_log(msg):
        root.after(0, lambda: (log_box.insert("end", msg + "\n"), log_box.see("end")))

    btn_run = ttk.Button(frm, text="QUÉT THƯ MỤC & TÁCH GIÁO ÁN CHUẨN")
    btn_run.pack(pady=4)

    def on_run():
        s = src_var.get().strip()
        d = dst_var.get().strip()
        if not s or not Path(s).is_dir():
            messagebox.showwarning("Thiếu thông tin", "Vui lòng chọn thư mục chứa các tệp giáo án tuần hợp lệ!")
            return
        if not d:
            messagebox.showwarning("Thiếu thông tin", "Vui lòng chọn thư mục dự án lưu kết quả!")
            return

        k_str = khoi_var.get()
        k_val = int(k_str.split()[-1]) if k_str.startswith("Khối ") else None

        log_box.delete("1.0", "end")
        btn_run.config(state="disabled")

        def worker():
            try:
                batch_process_folder(
                    Path(s),
                    Path(d),
                    default_khoi=k_val,
                    include_extra_subjects=extra_var.get(),
                    log_fn=append_log,
                )
            finally:
                root.after(0, lambda: btn_run.config(state="normal"))

        threading.Thread(target=worker, daemon=True).start()

    btn_run.config(command=on_run)
    root.mainloop()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Tách giáo án tổng hợp tuần theo chuẩn kho GitHub")
    parser.add_argument("--src", type=str, help="Thư mục chứa các file giáo án tuần (.docx)")
    parser.add_argument("--dst", type=str, help="Thư mục dự án đích (VD: D:\\KhoGiaoAnTieuHoc)")
    parser.add_argument("--khoi", type=int, choices=[1, 2, 3, 4, 5], default=None, help="Khối lớp (1-5)")
    parser.add_argument("--include-extra", action="store_true", help="Tách thêm môn ngoài danh mục (như GDĐP)")
    args = parser.parse_args()

    if args.src and args.dst:
        batch_process_folder(
            Path(args.src),
            Path(args.dst),
            default_khoi=args.khoi,
            include_extra_subjects=args.include_extra,
        )
    else:
        launch_gui()
