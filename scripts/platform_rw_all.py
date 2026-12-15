"""Open every binary fixture and its rewritten copy with an installed 1C platform."""
from __future__ import annotations

import argparse
from pathlib import Path
from tempfile import TemporaryDirectory

from mxlbuilder.binary_mxl import read_binary, write_binary

ROOT = Path(__file__).resolve().parents[1]


def verify_one(conn, path: Path, temp: Path):
    original = read_binary(path)
    output = temp / path.name
    output.write_bytes(write_binary(original))
    if read_binary(output).binary_root != original.binary_root:
        raise ValueError("binary records differ after rewriting")

    def dimensions(file):
        doc = conn.NewObject("ТабличныйДокумент")
        doc.Прочитать(str(file))
        return doc.ВысотаТаблицы, doc.ШиринаТаблицы

    before, after = dimensions(path), dimensions(output)
    if before != after:
        raise ValueError(f"1C dimensions differ: {before} vs {after}")
    return after


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--ib", type=Path, default=ROOT / "testib")
    parser.add_argument("--fixtures", type=Path, default=ROOT / "tests" / "fixtures" / "binary")
    args = parser.parse_args()
    files = sorted(args.fixtures.resolve().glob("*.mxl"))
    if not files:
        parser.error("no .mxl files found")
    import win32com.client
    com = win32com.client.Dispatch("V83.COMConnector")
    conn = com.Connect(f'File="{args.ib.resolve()}";')
    failures = 0
    with TemporaryDirectory() as temp:
        for path in files:
            try:
                height, width = verify_one(conn, path, Path(temp))
                print(f"{path.name}: OK {height} x {width}", flush=True)
            except Exception as exc:
                failures += 1
                print(f"{path.name}: FAIL {exc}", flush=True)
    print(f"OK {len(files) - failures}/{len(files)}")
    return int(bool(failures))


if __name__ == "__main__":
    raise SystemExit(main())
