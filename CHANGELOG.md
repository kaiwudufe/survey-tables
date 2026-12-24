# Changelog

## 0.2.0 — 2026-12-24

- Added `language="zh"` / `language="en"` option to both table functions.
  - English headers: `Variable`, `Category`, `Frequency`, `Percent (%)`, `Total`.
  - English missing label: `Missing`; default English sheet: `Three-line Table`.
  - Default remains `language="zh"` for existing Chinese output.
- Renamed implementation module to `survey_tables.py` inside the package.
- Rewrote README examples in English.
- Added English-output tests.

## 0.1.0 — 2026-12-24

- Initial PyPI release.
- Added `frequency_three_line_table` and `crosstable_three_line_table`.
- Three-line Excel table styling, merged variable column, notebook display,
  category ordering via `value_labels`, row/column/total/none percentages.
