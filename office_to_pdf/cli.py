import argparse
import os
import sys
from typing import Iterable, List, Optional

from .converter import convert_file_to_pdf, is_office_file, ConversionError


def _iter_input_files(paths: Iterable[str], recurse: bool) -> Iterable[str]:
    for p in paths:
        ap = os.path.abspath(p)
        if os.path.isdir(ap):
            if recurse:
                for root, _dirs, files in os.walk(ap):
                    for name in files:
                        fp = os.path.join(root, name)
                        if is_office_file(fp):
                            yield fp
            else:
                continue
        elif os.path.isfile(ap):
            if is_office_file(ap):
                yield ap


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Convert Office files to PDF")
    parser.add_argument("paths", nargs="+", help="File or folder paths")
    parser.add_argument("--outdir", default=None, help="Root output directory (optional)")
    parser.add_argument("--overwrite", action="store_true", help="Overwrite existing PDFs")
    parser.add_argument("--recurse", action="store_true", help="Recurse into subfolders")

    args = parser.parse_args(argv)

    errors = 0
    for src in _iter_input_files(args.paths, args.recurse):
        try:
            if args.outdir:
                rel = None
                for base in args.paths:
                    base_abs = os.path.abspath(base)
                    try:
                        rel = os.path.relpath(src, base_abs)
                        break
                    except ValueError:
                        continue
                if rel is None:
                    rel = os.path.basename(src)
                out_path = os.path.join(os.path.abspath(args.outdir), os.path.splitext(rel)[0] + ".pdf")
                os.makedirs(os.path.dirname(out_path), exist_ok=True)
                convert_file_to_pdf(src, out_path, overwrite=args.overwrite)
            else:
                convert_file_to_pdf(src, None, overwrite=args.overwrite)
            print(f"OK: {src}")
        except FileExistsError as exc:
            print(f"SKIP (exists): {exc}")
        except ConversionError as exc:
            errors += 1
            print(f"ERROR: {src} → {exc}")
        except Exception as exc:  # noqa: BLE001
            errors += 1
            print(f"Unexpected ERROR: {src} → {exc}")

    return 1 if errors else 0


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())
