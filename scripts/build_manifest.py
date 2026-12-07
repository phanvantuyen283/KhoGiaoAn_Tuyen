#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Tự động quét toàn bộ kho giáo án 12 môn Tiểu học và xuất tệp manifest.json ở thư mục gốc.
Tương thích 100% với bộ tải kho mẫu trực tuyến trong mod_ghep_giao_an.py (V5.9).

Cấu trúc chuẩn:
    <ma_mon>/khoi_<1..5>/<file .docx/.doc>
    hoặc
    <ma_mon>/khoi_<1..5>/<tuan_XX hoặc ca_nam>/<file .docx/.doc>

Quy ước nhận diện tự động:
    - Tên tệp hoặc thư mục con chứa "tuan_12", "Tuần 12", "Tuan12", "T12" -> nhánh "tuan_12"
    - Hỗ trợ tệp gộp nhiều tuần: "Tuan_12-13.docx", "Tuan_12+13.docx" -> tự gắn vào cả "tuan_12" và "tuan_13"
    - Tên tệp hoặc thư mục con chứa "ca_nam", "Cả năm", "tron_bo", "full" (hoặc tệp không ghi số tuần) -> nhánh "ca_nam"
"""

from __future__ import annotations

import os
import re
import json
import hashlib
import unicodedata
from datetime import datetime, timezone
from pathlib import Path

# 12 môn chuẩn Tiểu học + các khóa mở rộng được mod_ghep_giao_an.py V5.9 hỗ trợ
VALID_SUBJECT_KEYS = {
    "toan",
    "tieng_viet",
    "tu_nhien_xa_hoi",
    "khoa_hoc",
    "lich_su_dia_li",
    "cong_nghe",
    "tin_hoc",
    "dao_duc",
    "am_nhac",
    "mi_thuat",
    "gdtc",
    "hdtn",
    "tieng_anh",
    "toan_tang_cuong",
    "tieng_viet_tang_cuong",
}

VALID_EXTENSIONS = {".docx", ".doc"}


def bo_dau_tieng_viet(text: str) -> str:
    """Chuyển chuỗi tiếng Việt có dấu sang không dấu chữ thường để nhận diện số tuần/cả năm ổn định."""
    s = unicodedata.normalize("NFD", str(text or ""))
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    s = s.replace("đ", "d").replace("Đ", "D")
    return s.lower()


def tinh_sha256_file(file_path: Path) -> str:
    h = hashlib.sha256()
    with file_path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def xac_dinh_buckets(rel_parts_after_grade: list[str], filename: str) -> list[str]:
    """
    Xác định danh sách khóa lưu trữ ('tuan_1'..'tuan_35' hoặc 'ca_nam') từ thư mục con hoặc tên tệp.
    Ưu tiên thư mục con trực tiếp (nếu người dùng chia theo thư mục tuan_12/ hoặc ca_nam/).
    """
    candidates = []
    if len(rel_parts_after_grade) >= 2:
        candidates.append(rel_parts_after_grade[0])
    candidates.append(Path(filename).stem)

    for raw in candidates:
        norm = bo_dau_tieng_viet(raw)

        # 1. Nhận diện rõ ràng nhánh cả năm
        if re.search(r'(?:^|[^a-z0-9])(ca[\s_\-]*nam|tron[\s_\-]*bo|full[\s_\-]*nam|all[\s_\-]*weeks?)(?:$|[^a-z0-9])', norm):
            return ["ca_nam"]

        # 2. Nhận diện dải nhiều tuần: Tuan_12-14, Tuan 12+13, Tuan_12_13
        m_range = re.search(r'(?:^|[^a-z0-9])tuan[\s_\-\.]*(\d{1,2})\s*(?:\-|\+|&|,|den)\s*(\d{1,2})(?:$|[^0-9])', norm)
        if m_range:
            w1, w2 = int(m_range.group(1)), int(m_range.group(2))
            if 1 <= w1 <= 35 and 1 <= w2 <= 35:
                if w1 <= w2 and (w2 - w1) <= 6 and any(sep in m_range.group(0) for sep in ("-", "den")):
                    return [f"tuan_{w}" for w in range(w1, w2 + 1)]
                return sorted({f"tuan_{w1}", f"tuan_{w2}"}, key=lambda k: int(k.split("_")[1]))

        # 3. Nhận diện 1 tuần chuẩn: Tuan_12, Tuan 12, tuan12, week_12 (1..35)
        m_week = re.search(r'(?:^|[^a-z0-9])(?:tuan|week|w)[\s_\-\.]*0?(\d{1,2})(?:$|[^0-9])', norm)
        if m_week:
            w = int(m_week.group(1))
            if 1 <= w <= 35:
                return [f"tuan_{w}"]

        # 4. Dạng viết tắt ngắn đầu/cuối tên tệp: T12_Toan4.docx hoặc Toan4_T12.docx
        m_short = re.search(r'(?:^|[_\-\s])t0?(\d{1,2})(?:$|[_\-\s])', norm)
        if m_short:
            w = int(m_short.group(1))
            if 1 <= w <= 35:
                return [f"tuan_{w}"]

    # Dự phòng: tệp không ghi số tuần (VD: Mi_thuat_4.docx) -> đưa vào ca_nam
    return ["ca_nam"]


def sort_bucket_key(bucket_name: str):
    if bucket_name == "ca_nam":
        return (0, 0)
    m = re.match(r'^tuan_(\d+)$', bucket_name)
    if m:
        return (1, int(m.group(1)))
    return (2, bucket_name)


def build_manifest(repo_root: Path) -> dict:
    subjects_tree = {}
    total_unique_files = 0

    for mon_dir in sorted(repo_root.iterdir(), key=lambda p: p.name):
        if not mon_dir.is_dir() or mon_dir.name not in VALID_SUBJECT_KEYS:
            continue
        mon_key = mon_dir.name
        mon_grades = {}

        for grade_dir in sorted(mon_dir.iterdir(), key=lambda p: p.name):
            if not grade_dir.is_dir():
                continue
            m_grade = re.match(r'^khoi_([1-5])$', grade_dir.name)
            if not m_grade:
                continue
            grade_key = grade_dir.name
            buckets = {}

            for root, _dirs, files in os.walk(grade_dir):
                for fname in sorted(files):
                    if fname.startswith("~$") or fname.startswith("."):
                        continue
                    ext = os.path.splitext(fname)[1].lower()
                    if ext not in VALID_EXTENSIONS:
                        continue

                    full_path = Path(root) / fname
                    rel_posix = full_path.relative_to(repo_root).as_posix()
                    rel_after_grade = list(full_path.relative_to(grade_dir).parts)

                    file_entry = {
                        "name": fname,
                        "path": rel_posix,
                        "sha": tinh_sha256_file(full_path),
                        "size": full_path.stat().st_size,
                    }
                    total_unique_files += 1

                    for bkey in xac_dinh_buckets(rel_after_grade, fname):
                        buckets.setdefault(bkey, []).append(file_entry)

            if buckets:
                sorted_buckets = {}
                for bk in sorted(buckets.keys(), key=sort_bucket_key):
                    sorted_buckets[bk] = sorted(buckets[bk], key=lambda item: item["path"])
                mon_grades[grade_key] = sorted_buckets

        if mon_grades:
            subjects_tree[mon_key] = dict(sorted(mon_grades.items(), key=lambda kv: int(kv[0].split("_")[1])))

    return {
        "schema_version": "2.0",
        "updated_at": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "total_files": total_unique_files,
        "subjects": dict(sorted(subjects_tree.items())),
    }


def main():
    repo_root = Path(__file__).resolve().parent.parent
    manifest = build_manifest(repo_root)
    out_path = repo_root / "manifest.json"
    with out_path.open("w", encoding="utf-8", newline="\n") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=2)
        f.write("\n")
    print(f"[OK] Da tao manifest.json: {len(manifest['subjects'])} mon | {manifest['total_files']} tep giao an.")


if __name__ == "__main__":
    main()
