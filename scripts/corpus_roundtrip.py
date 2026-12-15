"""Mass round-trip check over real configuration templates."""
from __future__ import annotations

import argparse
import random
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))
from mxlbuilder.xml_mxl import read_xml, write_xml  # noqa: E402

def first_diff(src: bytes, out: bytes) -> str:
    n = min(len(src), len(out))
    i = next((k for k in range(n) if src[k] != out[k]), n)
    return (
        f"at {i}: src={src[max(0, i - 70):i + 90]!r} "
        f"out={out[max(0, i - 70):i + 90]!r}"
    )


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("count", nargs="?", default="200", help="sample size per configuration, or all")
    parser.add_argument("--root", required=True, type=Path, help="directory with unpacked configurations")
    args = parser.parse_args()
    limit = None
    if args.count != "all":
        try:
            limit = int(args.count)
        except ValueError:
            parser.error("count must be a positive integer or all")
        if limit <= 0:
            parser.error("count must be a positive integer or all")
    rng = random.Random(42)
    total = ok = skipped = 0
    failures: list[tuple[Path, str]] = []
    for conf in ["БП_РФ", "ЗУП_РФ", "SmallBusinessKz"]:
        files = sorted((args.root / conf).rglob("Ext/Template.xml"))
        rng.shuffle(files)
        sample = files[:limit]
        c_ok = 0
        for i, p in enumerate(sample, 1):
            if i % 1000 == 0:
                print(f"{conf}: {i}/{len(sample)}", flush=True)
            try:
                src = p.read_bytes()
                doc = read_xml(src)
            except ValueError as e:
                if "not a spreadsheet document" in str(e):
                    skipped += 1
                    continue
                failures.append((p, f"ERROR {type(e).__name__}: {e}"))
                total += 1
                continue
            except Exception as e:
                failures.append((p, f"ERROR {type(e).__name__}: {e}"))
                total += 1
                continue
            total += 1
            try:
                out = write_xml(doc)
                if out == src:
                    ok += 1
                    c_ok += 1
                else:
                    failures.append((p, first_diff(src, out)))
            except Exception as e:
                failures.append((p, f"ERROR {type(e).__name__}: {e}"))
        print(f"{conf}: {c_ok} ok", flush=True)
    print(f"\nTOTAL {ok}/{total} (skipped non-spreadsheet: {skipped})")
    for p, msg in failures[:25]:
        print(f"\nFAIL {p}\n  {msg}")
    return int(bool(failures) or total == 0)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    raise SystemExit(main())
