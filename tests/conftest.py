"""Shared fixtures and collection hooks for all tests."""

from __future__ import annotations

from pathlib import Path

import pytest

TESTS_ROOT = Path(__file__).resolve().parent
TIERS = ("unit", "integration")


def pytest_collection_modifyitems(items: list[pytest.Item]) -> None:
    for item in items:
        item_path = Path(item.path).resolve()
        for tier in TIERS:
            if item_path.is_relative_to(TESTS_ROOT / tier):
                item.add_marker(getattr(pytest.mark, tier))
                break
