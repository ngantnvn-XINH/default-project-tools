# -*- coding: utf-8 -*-
"""
Chuyen doi hang loat file (Excel/Word/PDF/PowerPoint/HTML/...) sang Markdown.
Cach dung:
    python to_md.py <thu_muc_chua_file> [thu_muc_dich]
    python to_md.py "C:\\Duong\\dan\\file" "C:\\Duong\\xuat_md"
Neu bo qua thu_muc_dich, se xuat ra cung thu muc voi file goc.
"""
import sys
from pathlib import Path
from markitdown import MarkItDown

SUPPORTED = {".xlsx", ".xls", ".xlsm", ".docx", ".doc", ".pdf",
             ".pptx", ".ppt", ".html", ".htm", ".csv", ".json", ".xml",
             ".zip", ".epub", ".jpg", ".jpeg", ".png"}


def convert(src_dir: Path, out_dir: Path):
    md = MarkItDown()
    files = [f for f in src_dir.rglob("*") if f.is_file() and f.suffix.lower() in SUPPORTED]
    if not files:
        print(f"[!] Khong tim thay file ho tro trong: {src_dir}")
        return
    ok = fail = 0
    for f in files:
        rel = f.relative_to(src_dir)
        target = out_dir / rel.with_suffix(".md")
        target.parent.mkdir(parents=True, exist_ok=True)
        try:
            result = md.convert(str(f))
            target.write_text(result.text_content, encoding="utf-8")
            print(f"[OK] {rel} -> {target.name}")
            ok += 1
        except Exception as e:
            print(f"[FAIL] {rel}: {e}")
            fail += 1
    print(f"\nTong: {ok} thanh cong, {fail} that bai.")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    src = Path(sys.argv[1])
    out = Path(sys.argv[2]) if len(sys.argv) > 2 else src
    convert(src, out)
