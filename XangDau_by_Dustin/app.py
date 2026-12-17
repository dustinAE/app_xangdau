"""Launcher, with a headless CLI for automation and verification."""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

APP_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent


def main():
    parser = argparse.ArgumentParser(description="xăng dầu by dustin — Excel → Word hàng loạt")
    parser.add_argument("--excel", type=Path, help="File .xlsx; chạy không giao diện khi có tham số này")
    parser.add_argument("--template", type=Path, default=APP_DIR / "templates/Lenh_dieu_phuong_tien_Mau06.docx")
    parser.add_argument("--sheet", default="Sheet1")
    parser.add_argument("--header", type=int, default=1)
    parser.add_argument("--from-row", type=int)
    parser.add_argument("--to-row", type=int)
    parser.add_argument("--output", type=Path, default=APP_DIR / "output")
    parser.add_argument("--prefix", default="Lenh_dieu_xe")
    parser.add_argument("--skip-invalid", action="store_true")
    parser.add_argument("--tp", action="store_true", help="Điền @typesep là TP (trưởng phòng) thay vì PTP")
    args = parser.parse_args()
    if args.excel:
        from engine import WordTemplate, app_values, export_batch, read_sheet
        try:
            data = read_sheet(args.excel, args.sheet, args.header)
            result = export_batch(data, WordTemplate(args.template), args.output,
                                  data.select(args.from_row, args.to_row), args.prefix, args.skip_invalid,
                                  extra=app_values(args.tp))
            print(json.dumps(result, ensure_ascii=False, indent=2))
            return 2 if result["failed"] else 0
        except Exception as exc:
            print(f"Lỗi: {exc}", file=sys.stderr)
            return 1
    from gui import main as run_gui
    run_gui()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
