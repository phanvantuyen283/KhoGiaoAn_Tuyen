# -*- coding: utf-8 -*-
import os
import re
import shutil
import subprocess
import sys
import tkinter as tk
import unicodedata
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext


# Danh sách 13 môn chuẩn (khớp chuẩn đặt tên của sap_xep_giao_an.py)
DANH_SACH_MON = [
    ("Toán", "toan", "Toan"),
    ("Tiếng Việt", "tieng_viet", "Tieng_Viet"),
    ("Tự nhiên và Xã hội", "tu_nhien_xa_hoi", "TNXH"),
    ("Khoa học", "khoa_hoc", "Khoa_Hoc"),
    ("Lịch sử và Địa lí", "lich_su_dia_li", "LSDL"),
    ("Công nghệ", "cong_nghe", "Cong_Nghe"),
    ("Đạo đức", "dao_duc", "Dao_Duc"),
    ("Mĩ thuật", "mi_thuat", "Mi_Thuat"),
    ("Hoạt động trải nghiệm", "hdtn", "HDTN"),
    ("Tin học", "tin_hoc", "Tin_Hoc"),
    ("Âm nhạc", "am_nhac", "Am_Nhac"),
    ("Giáo dục thể chất", "gdtc", "GDTC"),
    ("Tiếng Anh", "tieng_anh", "Tieng_Anh"),
]


def bo_dau(text):
    """Chuyển chuỗi tiếng Việt có dấu sang không dấu để đối chiếu chính xác."""
    text = text.replace("đ", "d").replace("Đ", "D")
    nfkd = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch))


def phan_tich_day_tuan(raw_str):
    """Phân tích chuỗi số tuần (đơn hoặc gộp tuần tăng dần, hợp lệ từ 1 đến 40)."""
    nums = [int(x) for x in re.findall(r"\d+", raw_str)]
    valid = [n for n in nums if 1 <= n <= 40]
    if not valid:
        return []
    if len(valid) == 1:
        return valid
    # Chỉ coi là gộp tuần nếu dãy số tăng dần (VD: 1-2, 1-2-3, 19+20)
    # Nếu số sau nhỏ hơn hoặc bằng số trước (VD: "Tuần 11 - 4") thì chỉ lấy số đầu tiên
    kq = [valid[0]]
    for n in valid[1:]:
        if n > kq[-1]:
            kq.append(n)
        else:
            break
    return kq


def trich_xuat_so_tuan(stem, khoi):
    """
    Trích xuất số tuần từ tên file Word (không phụ thuộc tên môn trong file).
    Trả về tuple (loai, gia_tri):
      - ("tuan", [11]) hoặc ("tuan", [1, 2, 3])
      - ("ca_nam", None)
      - ("loi", "Lý do")
    """
    u = bo_dau(stem).strip().upper()

    # Tầng 1: Từ khóa tuần rõ ràng (TUAN, WEEK)
    m = re.search(
        r"(?:TUAN|WEEK)\s*[-_.:]?\s*(\d+(?:\s*(?:-|–|—|\+|&|,|VA|DEN)\s*\d+)*)",
        u,
    )
    if m:
        ds = phan_tich_day_tuan(m.group(1))
        if ds:
            return "tuan", ds

    # Tầng 2: Ký hiệu viết tắt T hoặc W đi liền số (VD: T11, T.12, W8, W08, T1-2)
    m = re.search(
        r"(?<![A-Z0-9])(?:T|W)\s*[-_.:]?\s*(\d+(?:\s*(?:-|–|—|\+)\s*\d+)*)(?!\d)",
        u,
    )
    if m:
        ds = phan_tich_day_tuan(m.group(1))
        if ds:
            return "tuan", ds

    # Kiểm tra tệp gộp cả năm
    if re.search(r"\b(?:CA\s*NAM|CA_NAM|TRON\s*BO|FULL\s*NAM)\b", u):
        return "ca_nam", None

    # Tầng 3: Không có chữ Tuần/Week -> Lọc bỏ số nhiễu rồi lấy số tuần còn lại
    cleaned = u
    # Bỏ hậu tố bản sao kiểu Windows ở cuối tên: (1), (2)
    cleaned = re.sub(r"\s*\(\d+\)\s*$", " ", cleaned)
    # Bỏ năm học (2024-2025, 2025_2026) và năm 4 chữ số
    cleaned = re.sub(r"\b(?:19|20)\d{2}\s*[-–_/]\s*(?:19|20)\d{2}\b", " ", cleaned)
    cleaned = re.sub(r"\b(?:19|20)\d{2}\b", " ", cleaned)
    # Bỏ ngày tháng có dấu gạch chéo hoặc đủ ngày/tháng/năm
    cleaned = re.sub(r"\b\d{1,2}/\d{1,2}(?:/\d{2,4})?\b", " ", cleaned)
    cleaned = re.sub(r"\b\d{1,2}[-.]\d{1,2}[-.]\d{2,4}\b", " ", cleaned)
    # Bỏ số khối/lớp rõ ràng: LOP 4, KHOI 4, K4, E4, L4, GRADE 4
    cleaned = re.sub(r"(?<![A-Z0-9])(?:LOP|KHOI|GRADE|K|E|L)\s*[-_.:]?\s*[1-5]\b", " ", cleaned)
    # Bỏ số khối đứng ngay sau tên/ký hiệu môn (VD: CN4, TOAN 4, CONG NGHE 4)
    mon_tokens = (
        r"TOAN|TV|TIENG\s*VIET|TNXH|KHOA\s*HOC|KH|LSDL|LICH\s*SU|DIA\s*LI|"
        r"CONG\s*NGHE|CN|DAO\s*DUC|DD|MI\s*THUAT|MY\s*THUAT|MT|HDTN|"
        r"TIN\s*HOC|TIN|AM\s*NHAC|AN|GDTC|THE\s*DUC|TD|TIENG\s*ANH|ENGLISH|TA"
    )
    cleaned = re.sub(
        r"\b(?:" + mon_tokens + r")\s*[-_.]?\s*" + str(khoi) + r"\b",
        " ",
        cleaned,
    )
    # Bỏ học kì, bài, tiết, chủ đề, unit, lesson (chỉ bỏ số gắn liền với từ khóa đó)
    cleaned = re.sub(r"\b(?:HOC\s*KI|HOC\s*KY|HK|KI|KY)\s*[-_.:]?\s*[12]\b", " ", cleaned)
    cleaned = re.sub(
        r"\b(?:TIET|BAI|CHU\s*DE|CHUONG|UNIT|LESSON|PERIOD)\s*[-_.:]?\s*\d+(?:[-+]\d+)?\b",
        " ",
        cleaned,
    )

    # Tìm dải tuần dạng 1-2 hoặc 1-2-3 còn lại
    m_range = re.search(r"(?<!\d)(\d{1,2}\s*[-–+]\s*\d{1,2}(?:\s*[-–+]\s*\d{1,2})*)(?!\d)", cleaned)
    if m_range:
        ds = phan_tich_day_tuan(m_range.group(1))
        if ds:
            return "tuan", ds

    # Tìm các số đơn lẻ còn lại (1..40)
    nums = [int(x) for x in re.findall(r"\d+", cleaned) if 1 <= int(x) <= 40]
    if len(nums) == 1:
        return "tuan", nums
    if len(nums) > 1:
        khac_khoi = [n for n in nums if n != khoi]
        if len(khac_khoi) == 1:
            return "tuan", khac_khoi
        if khac_khoi:
            return "tuan", [khac_khoi[-1]]
        return "tuan", [nums[-1]]

    return "loi", "Không tìm thấy số tuần trong tên tệp"


def tao_ten_chuan(file_path, prefix, khoi):
    """Tạo tên tệp chuẩn theo mẫu {Prefix}_{Khoi}_Tuan_{XX}{ext}."""
    stem = file_path.stem
    ext = file_path.suffix.lower()
    loai, gia_tri = trich_xuat_so_tuan(stem, khoi)

    if loai == "tuan":
        if len(gia_tri) == 1:
            return f"{prefix}_{khoi}_Tuan_{gia_tri[0]:02d}{ext}", None
        return f"{prefix}_{khoi}_Tuan_{min(gia_tri):02d}-{max(gia_tri):02d}{ext}", None

    if loai == "ca_nam":
        return f"{prefix}_{khoi}_ca_nam{ext}", None

    return None, gia_tri


class UngDungChuanHoaMotMon:
    def __init__(self, root):
        self.root = root
        self.root.title("Chuẩn Hóa Tên Giáo Án Theo Môn (Dựa Trên Số Tuần)")
        self.root.geometry("820x680")
        self.root.resizable(True, True)

        self.thu_muc_mac_dinh = Path(__file__).resolve().parent
        self.var_thu_muc = tk.StringVar(value=str(self.thu_muc_mac_dinh))
        self.var_khoi = tk.IntVar(value=4)
        self.var_mon_idx = tk.IntVar(value=5)  # Mặc định chọn Công nghệ
        self.var_che_do = tk.StringVar(value="copy")  # "copy" hoặc "rename"
        self.var_quet_con = tk.BooleanVar(value=False)
        self.thu_muc_ket_qua_gan_nhat = None

        self._tao_giao_dien()

    def _tao_giao_dien(self):
        pad = {"padx": 14, "pady": 5}

        lbl_title = tk.Label(
            self.root,
            text="CHUẨN HÓA TÊN TỆP GIÁO ÁN THEO MÔN HỌC",
            font=("Segoe UI", 13, "bold"),
            fg="#1a5276",
        )
        lbl_title.pack(pady=(10, 4))

        # Khung 1: Thư mục chứa file Word
        frm_dir = tk.LabelFrame(
            self.root, text=" 1. Thư mục chứa các file Word của môn học ", font=("Segoe UI", 10, "bold")
        )
        frm_dir.pack(fill="x", **pad)

        row_dir = tk.Frame(frm_dir)
        row_dir.pack(fill="x", padx=8, pady=(6, 2))

        ent_dir = tk.Entry(row_dir, textvariable=self.var_thu_muc, font=("Segoe UI", 10))
        ent_dir.pack(side="left", fill="x", expand=True, padx=(0, 6))

        btn_browse = tk.Button(
            row_dir,
            text="Chọn thư mục...",
            font=("Segoe UI", 9, "bold"),
            command=self.chon_thu_muc,
            cursor="hand2",
        )
        btn_browse.pack(side="right")

        chk_sub = tk.Checkbutton(
            frm_dir,
            text="Quét cả các thư mục con bên trong",
            variable=self.var_quet_con,
            font=("Segoe UI", 9),
            cursor="hand2",
        )
        chk_sub.pack(anchor="w", padx=8, pady=(0, 6))

        # Khung 2: Chọn Khối lớp
        frm_khoi = tk.LabelFrame(
            self.root, text=" 2. Chọn Khối lớp ", font=("Segoe UI", 10, "bold")
        )
        frm_khoi.pack(fill="x", **pad)

        for k in range(1, 6):
            rb = tk.Radiobutton(
                frm_khoi,
                text=f"Khối {k}",
                variable=self.var_khoi,
                value=k,
                font=("Segoe UI", 10, "bold"),
                cursor="hand2",
            )
            rb.pack(side="left", padx=18, pady=6)

        # Khung 3: Tích chọn tên môn học
        frm_mon = tk.LabelFrame(
            self.root,
            text=" 3. Tích chọn Môn học (áp dụng cho toàn bộ tệp trong thư mục) ",
            font=("Segoe UI", 10, "bold"),
        )
        frm_mon.pack(fill="x", **pad)

        grid_mon = tk.Frame(frm_mon)
        grid_mon.pack(fill="x", padx=8, pady=6)

        so_cot = 3
        for idx, (ten_hien_thi, _, prefix) in enumerate(DANH_SACH_MON):
            r = idx // so_cot
            c = idx % so_cot
            rb_mon = tk.Radiobutton(
                grid_mon,
                text=f"{ten_hien_thi} ({prefix})",
                variable=self.var_mon_idx,
                value=idx,
                font=("Segoe UI", 9),
                anchor="w",
                cursor="hand2",
            )
            rb_mon.grid(row=r, column=c, sticky="w", padx=10, pady=2)

        for c in range(so_cot):
            grid_mon.grid_columnconfigure(c, weight=1)

        # Khung 4: Chế độ lưu tệp
        frm_mode = tk.LabelFrame(
            self.root, text=" 4. Chế độ xử lý ", font=("Segoe UI", 10, "bold")
        )
        frm_mode.pack(fill="x", **pad)

        rb_copy = tk.Radiobutton(
            frm_mode,
            text="Sao chép sang thư mục chuẩn mới (Kho_Giao_An_Chuan_K{Khối}/{môn}/khoi_{Khối}) - Giữ nguyên tệp gốc",
            variable=self.var_che_do,
            value="copy",
            font=("Segoe UI", 9),
            cursor="hand2",
        )
        rb_copy.pack(anchor="w", padx=10, pady=(4, 2))

        rb_rename = tk.Radiobutton(
            frm_mode,
            text="Đổi tên trực tiếp các tệp gốc ngay tại thư mục hiện tại",
            variable=self.var_che_do,
            value="rename",
            font=("Segoe UI", 9),
            cursor="hand2",
        )
        rb_rename.pack(anchor="w", padx=10, pady=(0, 6))

        # Khung 5: Các nút thao tác
        frm_action = tk.Frame(self.root)
        frm_action.pack(fill="x", **pad)

        self.btn_preview = tk.Button(
            frm_action,
            text="XEM TRƯỚC KẾT QUẢ",
            font=("Segoe UI", 10, "bold"),
            bg="#2874a6",
            fg="white",
            activebackground="#1b4f72",
            activeforeground="white",
            height=2,
            command=self.xem_truoc,
            cursor="hand2",
        )
        self.btn_preview.pack(side="left", fill="x", expand=True, padx=(0, 6))

        self.btn_run = tk.Button(
            frm_action,
            text="THỰC HIỆN CHUẨN HÓA",
            font=("Segoe UI", 10, "bold"),
            bg="#1e8449",
            fg="white",
            activebackground="#145a32",
            activeforeground="white",
            height=2,
            command=self.thuc_hien,
            cursor="hand2",
        )
        self.btn_run.pack(side="left", fill="x", expand=True, padx=(0, 6))

        self.btn_open = tk.Button(
            frm_action,
            text="Mở thư mục kết quả",
            font=("Segoe UI", 10, "bold"),
            height=2,
            state="disabled",
            command=self.mo_thu_muc_ket_qua,
            cursor="hand2",
        )
        self.btn_open.pack(side="right")

        # Khung 6: Nhật ký / Xem trước
        frm_log = tk.LabelFrame(
            self.root, text=" 5. Bảng xem trước & Kết quả xử lý ", font=("Segoe UI", 10, "bold")
        )
        frm_log.pack(fill="both", expand=True, padx=14, pady=(5, 12))

        self.txt_log = scrolledtext.ScrolledText(frm_log, font=("Consolas", 9), wrap="word")
        self.txt_log.pack(fill="both", expand=True, padx=8, pady=8)
        self.ghi_log(
            "Hướng dẫn nhanh:\n"
            "  1. Chọn thư mục chứa các file Word (.doc, .docx) của CÙNG MỘT MÔN.\n"
            "  2. Chọn Khối lớp và tích chọn đúng tên Môn học.\n"
            "  3. Bấm 'XEM TRƯỚC KẾT QUẢ' để kiểm tra tên mới trước khi bấm 'THỰC HIỆN CHUẨN HÓA'.\n"
        )

    def ghi_log(self, noi_dung):
        self.txt_log.insert(tk.END, noi_dung + "\n")
        self.txt_log.see(tk.END)

    def chon_thu_muc(self):
        duong_dan = filedialog.askdirectory(
            initialdir=self.var_thu_muc.get(), title="Chọn thư mục chứa giáo án của môn học"
        )
        if duong_dan:
            self.var_thu_muc.set(duong_dan)

    def mo_thu_muc_ket_qua(self):
        if self.thu_muc_ket_qua_gan_nhat and self.thu_muc_ket_qua_gan_nhat.exists():
            if sys.platform.startswith("win"):
                os.startfile(str(self.thu_muc_ket_qua_gan_nhat))
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(self.thu_muc_ket_qua_gan_nhat)])
            else:
                subprocess.Popen(["xdg-open", str(self.thu_muc_ket_qua_gan_nhat)])

    def _lap_ke_hoach(self):
        """Quét thư mục và lập danh sách dự kiến đổi tên/sao chép, có chống trùng tên."""
        thu_muc_goc = Path(self.var_thu_muc.get().strip())
        if not thu_muc_goc.is_dir():
            messagebox.showerror("Lỗi đường dẫn", "Thư mục nguồn không tồn tại. Vui lòng chọn lại!")
            return None

        khoi = self.var_khoi.get()
        ten_mon, mon_dir, prefix = DANH_SACH_MON[self.var_mon_idx.get()]
        che_do = self.var_che_do.get()

        if self.var_quet_con.get():
            ds_tep = sorted(thu_muc_goc.rglob("*"))
        else:
            ds_tep = sorted(thu_muc_goc.iterdir())

        tep_word = []
        for p in ds_tep:
            if not p.is_file():
                continue
            if any(parent.name.startswith("Kho_Giao_An_Chuan_K") for parent in p.parents):
                continue
            if p.name.startswith("~$") or p.suffix.lower() not in (".doc", ".docx"):
                continue
            tep_word.append(p)

        if che_do == "copy":
            noi_luu_chung = thu_muc_goc / f"Kho_Giao_An_Chuan_K{khoi}" / mon_dir / f"khoi_{khoi}"
        else:
            noi_luu_chung = None

        ke_hoach = []
        bo_qua = []
        da_dung_ten = {}  # key: (thu_muc_dich, ten_file_lower) -> so_dem

        for file_path in tep_word:
            ten_moi, loi = tao_ten_chuan(file_path, prefix, khoi)
            if loi:
                bo_qua.append((file_path, loi))
                continue

            thu_muc_dich = noi_luu_chung if che_do == "copy" else file_path.parent
            key_goc = (thu_muc_dich, ten_moi.lower())

            # Chống ghi đè khi có 2 tệp trùng số tuần và cùng phần mở rộng
            ghi_chu = ""
            if key_goc not in da_dung_ten:
                da_dung_ten[key_goc] = 1
                ten_cuoi = ten_moi
            else:
                da_dung_ten[key_goc] += 1
                so_thu_tu = da_dung_ten[key_goc]
                p_moi = Path(ten_moi)
                ten_cuoi = f"{p_moi.stem}_{so_thu_tu}{p_moi.suffix}"
                ghi_chu = " [TRÙNG TUẦN - tự thêm hậu tố tránh ghi đè]"

            duong_dan_dich = thu_muc_dich / ten_cuoi
            ke_hoach.append((file_path, duong_dan_dich, ghi_chu))

        return {
            "thu_muc_goc": thu_muc_goc,
            "khoi": khoi,
            "ten_mon": ten_mon,
            "mon_dir": mon_dir,
            "prefix": prefix,
            "che_do": che_do,
            "noi_luu_chung": noi_luu_chung,
            "ke_hoach": ke_hoach,
            "bo_qua": bo_qua,
        }

    def xem_truoc(self):
        info = self._lap_ke_hoach()
        if info is None:
            return

        self.txt_log.delete("1.0", tk.END)
        che_do_txt = "SAO CHÉP sang thư mục chuẩn" if info["che_do"] == "copy" else "ĐỔI TÊN TRỰC TIẾP tại chỗ"
        self.ghi_log(
            f"[XEM TRƯỚC] Môn: {info['ten_mon']} ({info['prefix']}) | Khối {info['khoi']} | Chế độ: {che_do_txt}"
        )
        if info["che_do"] == "copy":
            self.ghi_log(f"Thư mục đích dự kiến: {info['noi_luu_chung']}")
        self.ghi_log("-" * 78)

        if not info["ke_hoach"] and not info["bo_qua"]:
            self.ghi_log("Không tìm thấy tệp Word (.doc, .docx) nào trong thư mục đã chọn.")
            return

        for src, dst, ghi_chu in info["ke_hoach"]:
            if info["che_do"] == "rename" and src.name == dst.name:
                self.ghi_log(f"  [GIỮ NGUYÊN] {src.name}")
            else:
                self.ghi_log(f"  {src.name}  ==>  {dst.name}{ghi_chu}")

        self.ghi_log("-" * 78)
        self.ghi_log(f"Tổng số tệp nhận diện được: {len(info['ke_hoach'])} tệp.")

        if info["bo_qua"]:
            self.ghi_log(f"\n[CẢNH BÁO] Có {len(info['bo_qua'])} tệp không tìm thấy số tuần (sẽ bỏ qua):")
            for src, ly_do in info["bo_qua"]:
                self.ghi_log(f"  - {src.name}  -->  ({ly_do})")

    def thuc_hien(self):
        info = self._lap_ke_hoach()
        if info is None:
            return

        if not info["ke_hoach"]:
            messagebox.showwarning(
                "Không có tệp để xử lý",
                "Không tìm thấy tệp Word hợp lệ nào có số tuần trong thư mục đã chọn.",
            )
            self.xem_truoc()
            return

        if info["che_do"] == "rename":
            xac_nhan = messagebox.askyesno(
                "Xác nhận đổi tên trực tiếp",
                f"Bạn sắp ĐỔI TÊN TRỰC TIẾP {len(info['ke_hoach'])} tệp gốc sang chuẩn "
                f"môn {info['ten_mon']} - Khối {info['khoi']}.\n\nBạn có chắc chắn muốn tiếp tục?",
            )
            if not xac_nhan:
                return

        self.txt_log.delete("1.0", tk.END)
        thanh_cong = 0
        giu_nguyen = 0
        loi_thuc_thi = []

        if info["che_do"] == "copy":
            info["noi_luu_chung"].mkdir(parents=True, exist_ok=True)
            for src, dst, ghi_chu in info["ke_hoach"]:
                try:
                    shutil.copy2(src, dst)
                    thanh_cong += 1
                    self.ghi_log(f"  [OK] {src.name}  ==>  {dst.name}{ghi_chu}")
                except Exception as e:
                    loi_thuc_thi.append((src.name, str(e)))
            self.thu_muc_ket_qua_gan_nhat = info["noi_luu_chung"]
        else:
            # Đổi tên 2 bước qua tên tạm để tránh đụng tên chéo
            can_doi = []
            for src, dst, ghi_chu in info["ke_hoach"]:
                if src == dst:
                    giu_nguyen += 1
                    self.ghi_log(f"  [GIỮ NGUYÊN] {src.name}")
                else:
                    can_doi.append((src, dst, ghi_chu))

            tam_list = []
            for idx, (src, dst, ghi_chu) in enumerate(can_doi):
                tam = src.parent / f"__tmp_rename_{idx}_{src.name}"
                try:
                    src.rename(tam)
                    tam_list.append((src.name, tam, dst, ghi_chu))
                except Exception as e:
                    loi_thuc_thi.append((src.name, str(e)))

            for ten_cu, tam, dst, ghi_chu in tam_list:
                try:
                    dst_cuoi = dst
                    if dst_cuoi.exists():
                        dem = 2
                        while True:
                            ung_vien = dst.parent / f"{dst.stem}_dup{dem}{dst.suffix}"
                            if not ung_vien.exists():
                                dst_cuoi = ung_vien
                                break
                            dem += 1
                    tam.rename(dst_cuoi)
                    thanh_cong += 1
                    self.ghi_log(f"  [OK] {ten_cu}  ==>  {dst_cuoi.name}{ghi_chu}")
                except Exception as e:
                    loi_thuc_thi.append((ten_cu, str(e)))

            self.thu_muc_ket_qua_gan_nhat = info["thu_muc_goc"]

        self.ghi_log("-" * 78)
        self.ghi_log(
            f"[HOÀN TẤT] Môn {info['ten_mon']} - Khối {info['khoi']}: "
            f"Thành công {thanh_cong} tệp" + (f", giữ nguyên {giu_nguyen} tệp." if giu_nguyen else ".")
        )
        self.ghi_log(f"Thư mục kết quả: {self.thu_muc_ket_qua_gan_nhat}")

        if info["bo_qua"]:
            self.ghi_log(f"\n[BỎ QUA] {len(info['bo_qua'])} tệp không tìm thấy số tuần:")
            for src, ly_do in info["bo_qua"]:
                self.ghi_log(f"  - {src.name}  -->  ({ly_do})")

        if loi_thuc_thi:
            self.ghi_log(f"\n[LỖI] {len(loi_thuc_thi)} tệp gặp lỗi khi xử lý (có thể đang mở trong Word):")
            for ten, msg in loi_thuc_thi:
                self.ghi_log(f"  - {ten}  -->  {msg}")

        if thanh_cong > 0 or giu_nguyen > 0:
            self.btn_open.config(state="normal")

        messagebox.showinfo(
            "Hoàn tất",
            f"Đã xử lý xong {thanh_cong} tệp môn {info['ten_mon']} (Khối {info['khoi']})!",
        )


if __name__ == "__main__":
    root = tk.Tk()
    app = UngDungChuanHoaMotMon(root)
    root.mainloop()