# Test fixtures (not distributed)

The corpus tests (`test_mxlbuilder.py`, `test_lossless.py`, `test_binary_roundtrip.py`)
validate the codecs against **real 1C configuration layouts**. Those fixtures are
**not included** in this repository because they are:

- **large** — ≈48 MB of paired binary/XML dumps (e.g. `entities`, `sample3`);
- **proprietary** — dumps of real configurations (БП РФ, ЗУП РФ, SmallBusinessKz, …).

Without the fixtures, every test marked `requires_fixtures` is **skipped** automatically
(see `tests/conftest.py`); the synthetic suite (builder, DSL, converters, Word, parameters,
binary round-trip of built layouts) still runs and passes.

## Providing fixtures locally

Place paired files with the same stem under:

```
tests/fixtures/xml/<name>.xml      # platform config dump (Template.xml)
tests/fixtures/binary/<name>.mxl   # the same layout saved as binary MOXCEL8
```

Then run:

```bash
python -m pytest tests/ -q
```

The corpus checks assert:
- XML round-trip is **byte-identical** (`write_xml(read_xml(src)) == src`);
- binary round-trip (binary → model → binary) has **zero** resolved-format discrepancies;
- the platform reads the generated `.mxl` (optional, needs 1C + COM connector).
