<#
.SYNOPSIS
    Tự động khởi tạo cây thư mục kho giáo án 12 môn Tiểu học chuẩn GitHub (tương thích mod_ghep_giao_an.py V5.9).
.EXAMPLE
    .\Khoi_Tao_Kho_GitHub.ps1
    .\Khoi_Tao_Kho_GitHub.ps1 -TargetDir "D:\KhoGiaoAnTieuHoc"
#>
param(
    [string]$TargetDir = "C:\KhoGiaoAnTieuHoc"
)

$ErrorActionPreference = "Stop"
$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)

function Write-Utf8File([string]$Path, [string]$Content) {
    $parent = Split-Path -Parent $Path
    if ($parent -and -not (Test-Path $parent)) {
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
    }
    [System.IO.File]::WriteAllText($Path, $Content, $Utf8NoBom)
}

Write-Host "=== KHOI TAO KHO GIAO AN 12 MON TIEU HOC ===" -ForegroundColor Cyan
Write-Host "Thu muc dich: $TargetDir" -ForegroundColor Yellow

New-Item -ItemType Directory -Path $TargetDir -Force | Out-Null

# 1. Tạo cây thư mục 12 môn theo đúng khối học CT GDPT 2018 (kèm .gitkeep để Git nhận thư mục trống)
$SubjectGrades = @{
    "toan"            = @(1, 2, 3, 4, 5)
    "tieng_viet"      = @(1, 2, 3, 4, 5)
    "tu_nhien_xa_hoi" = @(1, 2, 3)
    "khoa_hoc"        = @(4, 5)
    "lich_su_dia_li"  = @(4, 5)
    "cong_nghe"       = @(3, 4, 5)
    "tin_hoc"         = @(3, 4, 5)
    "dao_duc"         = @(1, 2, 3, 4, 5)
    "am_nhac"         = @(1, 2, 3, 4, 5)
    "mi_thuat"        = @(1, 2, 3, 4, 5)
    "gdtc"            = @(1, 2, 3, 4, 5)
    "hdtn"            = @(1, 2, 3, 4, 5)
}

$folderCount = 0
foreach ($mon in ($SubjectGrades.Keys | Sort-Object)) {
    foreach ($khoi in $SubjectGrades[$mon]) {
        $dirPath = Join-Path $TargetDir "$mon\khoi_$khoi"
        New-Item -ItemType Directory -Path $dirPath -Force | Out-Null
        $gitkeep = Join-Path $dirPath ".gitkeep"
        if (-not (Test-Path $gitkeep)) {
            Write-Utf8File $gitkeep ""
        }
        $folderCount++
    }
}
Write-Host "[OK] Da tao 12 mon voi $folderCount thu muc khoi lop." -ForegroundColor Green

# 2. Tạo .gitignore
$GitIgnore = @'
# Tệp tạm của Microsoft Word (tránh đẩy nhầm lên kho)
~$*.docx
~$*.doc
~WRL*.tmp
*.tmp
*.bak

# Tệp hệ thống Windows / macOS
Thumbs.db
ehthumbs.db
Desktop.ini
.DS_Store

# Python cache (nếu chạy thử build_manifest.py trên máy)
__pycache__/
*.pyc
'@
Write-Utf8File (Join-Path $TargetDir ".gitignore") ($GitIgnore + "`n")

# 3. Tạo scripts\build_manifest.py
$BuildManifestPy = @'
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
'@
Write-Utf8File (Join-Path $TargetDir "scripts\build_manifest.py") ($BuildManifestPy + "`n")

# 4. Tạo .github\workflows\build_manifest.yml
$WorkflowYml = @'
name: Cap nhat Manifest Kho Giao An

on:
  push:
    branches:
      - main
    paths-ignore:
      - 'manifest.json'
      - 'README.md'
  workflow_dispatch:

permissions:
  contents: write

jobs:
  build-manifest:
    runs-on: ubuntu-latest
    steps:
      - name: Tai ma nguon kho luu tru
        uses: actions/checkout@v4
        with:
          fetch-depth: 0

      - name: Thiet lap Python 3
        uses: actions/setup-python@v5
        with:
          python-version: '3.11'

      - name: Quet thu muc 12 mon va tao manifest.json
        run: python scripts/build_manifest.py

      - name: Commit va day manifest.json neu co thay doi
        run: |
          git config user.name "github-actions[bot]"
          git config user.email "41898282+github-actions[bot]@users.noreply.github.com"
          if git diff --quiet manifest.json; then
            echo "Khong co thay doi nao trong manifest.json."
          else
            git add manifest.json
            git commit -m "chore: tu dong cap nhat manifest.json"
            git push
          fi
'@
Write-Utf8File (Join-Path $TargetDir ".github\workflows\build_manifest.yml") ($WorkflowYml + "`n")

# 5. Tạo README.md và manifest.json ban đầu
$ReadmeMd = @'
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
'@
Write-Utf8File (Join-Path $TargetDir "README.md") ($ReadmeMd + "`n")

$InitManifest = @'
{
  "schema_version": "2.0",
  "updated_at": "2026-12-07T00:00:00Z",
  "total_files": 0,
  "subjects": {}
}
'@
Write-Utf8File (Join-Path $TargetDir "manifest.json") ($InitManifest + "`n")

Write-Host "[OK] Da ghi day du .gitignore, build_manifest.py, build_manifest.yml, README.md va manifest.json." -ForegroundColor Green

# 6. Khởi tạo Git cục bộ nếu máy đã cài Git
if (Get-Command git -ErrorAction SilentlyContinue) {
    Push-Location $TargetDir
    try {
        if (-not (Test-Path (Join-Path $TargetDir ".git"))) {
            git init -b main | Out-Null
            Write-Host "[OK] Da khoi tao kho Git cuc bo (nhanh main)." -ForegroundColor Green
        } else {
            Write-Host "[INFO] Thu muc da co san .git, giu nguyen lich su Git." -ForegroundColor Cyan
        }
    } finally {
        Pop-Location
    }
} else {
    Write-Host "[LUU Y] Chua tim thay lenh 'git' tren may. Ban co the tai Git for Windows hoac dung GitHub Desktop." -ForegroundColor Yellow
}

Write-Host ""
Write-Host "=== CAC BUOC TIEP THEO DE DAY LEN GITHUB ===" -ForegroundColor Cyan
Write-Host "1. Tao Repository moi tren GitHub (VD: kho-giao-an-tieu-hoc), KHONG tick README/.gitignore."
Write-Host "2. Vao Settings -> Actions -> General -> Workflow permissions -> bat 'Read and write permissions' -> Save."
Write-Host "3. Chep thu 1-2 file giao an mau vao thu muc mon/khoi_X (VD: toan\khoi_4\Toan_4_Tuan_12.docx)."
Write-Host "4. Mo PowerShell tai $TargetDir va chay 4 lenh sau (thay TEN_TK_GITHUB bang ten tai khoan cua ban):"
Write-Host '   git add .' -ForegroundColor White
Write-Host '   git commit -m "Khoi tao kho giao an 12 mon"' -ForegroundColor White
Write-Host '   git remote add origin https://github.com/TEN_TK_GITHUB/kho-giao-an-tieu-hoc.git' -ForegroundColor White
Write-Host '   git push -u origin main' -ForegroundColor White
