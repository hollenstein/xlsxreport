---
name: python-dev
description: Python code conventions and the check workflow after code changes (ruff, pyrefly, pytest, import and module layout, error messages). Use whenever writing, modifying or refactoring Python code in a project that has opted in to this skill.
metadata:
  version: 2026-11-28
---

# Python development conventions

Run everything through `uv` (see `AGENTS.md`).

## Checks after changing Python code

Run in this order and fix problems before moving on:

1. `uv run ruff format`
2. `uv run ruff check --fix`
3. `uv run pyrefly check` (the scope, for example only `src/`, is configured in `pyproject.toml`)
4. `uv run pytest`

## Code structure and imports

- Put `from __future__ import annotations` as the very first import in every `.py` file.
- Order modules from high to low abstraction: public API functions and classes at the top, then progressively lower-level details, with private helpers at the bottom.
- In unit and integration tests, invert this: helpers, fixtures and setup first, then the test functions and classes.

## Style

- Do not add a magic trailing comma to force a multiline layout. Let `ruff format` decide, and keep the trailing commas it adds itself.

## pandas

- Don't use `.values` on a Series, Index or DataFrame; its type is unclear (`ndarray | ExtensionArray | Categorical`), and on tz-aware datetimes it drops the timezone. `dict.values()` is fine.
- Use `.to_numpy()` with `dtype=` wherever the code depends on it, `.array` to keep the pandas array (e.g. a `Categorical`; not on a DataFrame), or keep working on the Series.
- Nullable dtypes: without `dtype=`, `Int64` and `boolean` give a different dtype when they contain `pd.NA`, so always pass `dtype=`. On `pd.NA`, `dtype=float` gives NaN, `dtype=bool` and `dtype=int` raise, and `dtype=str` gives the string `'<NA>'`.
- Masks: `dtype=bool` silently turns NaN and non-empty strings into True in `object` or `float` columns. Check `pd.api.types.is_bool_dtype` first. Pass `na_value=` only when missing entries have a known meaning (e.g. no annotation means not a contaminant).
- `.to_numpy()` may return a view (read-only in pandas 3); pass `copy=True` before modifying it in place.

## Error messages

- Say exactly what went wrong and name the invalid value with `!r`.
- Follow with actionable guidance on how to fix it.
- Explain the problem and its consequence in terms a user without a technical background understands. Leave out storage and implementation details such as file formats, stores or internal structures; keep them in the docstring.
- Example: `f"Invalid mode {mode!r}. Must be one of 'read' or 'write'."`

## Docstrings and tests

- For docstrings, use the `python-docstrings` skill.
- For unit and integration tests, use the `python-unit-tests` skill.
