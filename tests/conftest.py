"""Pytest configuration for the distributed test suite.

The real-configuration fixtures (tests/fixtures/) are NOT distributed: they are
large (≈48 MB) dumps of proprietary 1C configurations. Tests that need them are
marked ``requires_fixtures`` and skipped automatically when the fixtures are
absent, so the synthetic test suite runs standalone.

To run the full corpus tests, place paired ``.mxl`` / ``.xml`` fixtures under
tests/fixtures/binary and tests/fixtures/xml (see tests/fixtures/README.md).
"""
from __future__ import annotations

from pathlib import Path

import pytest

FIXTURES = Path(__file__).parent / "fixtures"
HAS_FIXTURES = (FIXTURES / "xml").is_dir() and any((FIXTURES / "xml").glob("*.xml"))


def pytest_configure(config: pytest.Config) -> None:
    config.addinivalue_line(
        "markers",
        "requires_fixtures: test needs real-configuration fixtures (not distributed)",
    )


def pytest_collection_modifyitems(config: pytest.Config, items: list) -> None:
    if HAS_FIXTURES:
        return
    skip = pytest.mark.skip(
        reason="real-configuration fixtures not distributed; see tests/fixtures/README.md"
    )
    for item in items:
        if "requires_fixtures" in item.keywords:
            item.add_marker(skip)
