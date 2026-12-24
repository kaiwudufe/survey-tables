# survey-tables

[![PyPI version](https://img.shields.io/pypi/v/survey-tables.svg)](https://pypi.org/project/survey-tables/)
[![Python versions](https://img.shields.io/pypi/pyversions/survey-tables.svg)](https://pypi.org/project/survey-tables/)
[![CI](https://github.com/kaiwudufe/survey-tables/actions/workflows/ci.yml/badge.svg)](https://github.com/kaiwudufe/survey-tables/actions/workflows/ci.yml)

Three-line Excel frequency and crosstab tables for survey data, with Jupyter notebook display.

- **PyPI:** https://pypi.org/project/survey-tables/
- **GitHub:** https://github.com/kaiwudufe/survey-tables
- **Issues:** https://github.com/kaiwudufe/survey-tables/issues

## Installation

```bash
pip install survey-tables
```

For notebook display (optional; IPython is usually already installed in Jupyter):

```bash
pip install "survey-tables[notebook]"
```

## Quick start

```python
import pandas as pd
from survey_tables import frequency_three_line_table, crosstable_three_line_table

value_labels = {
    "yn": {1: "Participated", 2: "Not participated"},
    "gender": {1: "Male", 2: "Female"},
    "degree2": {1: "Bachelor", 2: "Master"},
}

df = pd.DataFrame({
    "yn": [1, 1, 2, 2, 1, 2, 1, 2],
    "gender": [1, 2, 1, 2, 1, 2, 1, 2],
    "degree2": [1, 1, 2, 2, 1, 2, 2, 2],
})

# Frequency table
freq = frequency_three_line_table(
    df,
    ["gender", "degree2"],
    report_folder="report_folder",
    value_labels=value_labels,
    language="en",
)

# Crosstab: row variables x one column variable
ct = crosstable_three_line_table(
    df,
    var_list=["gender", "degree2"],
    col_var="yn",
    report_folder="report_folder",
    value_labels=value_labels,
    percent="row",
    language="en",
)
```

Example English output for the crosstab:

| Variable | Category | Participated | Not participated | Total |
|---|---|---|---|---|
| gender | Male | 3 (75.00%) | 1 (25.00%) | 4 |
|  | Female | 1 (25.00%) | 3 (75.00%) | 4 |
| degree2 | Bachelor | 3 (100.00%) | 0 (0.00%) | 3 |
|  | Master | 1 (20.00%) | 4 (80.00%) | 5 |

## Output language

Both functions accept `language="zh"` (default) or `language="en"`.

| Element | `language="zh"` | `language="en"` |
|---|---|---|
| First two columns | `变量`, `类别` | `Variable`, `Category` |
| Total column | `合计` | `Total` |
| Missing label | `缺失` | `Missing` |
| Frequency headers | `频数`, `百分比(%)` | `Frequency`, `Percent (%)` |
| Default sheet name | `三线表` | `Three-line Table` |

## Functions

### `frequency_three_line_table(...)`

```python
frequency_three_line_table(
    df,
    var_list,
    report_folder,
    value_labels=None,
    filename="frequency_three_line_table.xlsx",
    show=True,
    sheet_name=None,
    dropna=False,
    language="zh",
)
```

Returns a DataFrame with frequency columns (`Frequency`, `Percent (%)` for
English) and exports a three-line Excel table.

### `crosstable_three_line_table(...)`

```python
crosstable_three_line_table(
    df,
    var_list,
    col_var,
    report_folder,
    value_labels=None,
    filename="crosstable_three_line_table.xlsx",
    percent="row",
    show_total=True,
    sheet_name=None,
    show=True,
    pct_digits=2,
    dropna=False,
    language="zh",
)
```

One column variable (`col_var`) × a list of row variables (`var_list`).
Categories become rows; `col_var` categories become value columns. Cells contain
`count (xx.xx%)` unless `percent="none"`.

`percent` options:

| Value | Meaning |
|---|---|
| `"row"` (default) | Each row sums to 100% across `col_var` groups |
| `"column"` | Each column sums to 100% within each row variable's categories |
| `"total"` | Percentage of that row variable's total |
| `"none"` | Integer counts only |

Other options:

- `show_total=True` adds a `Total` (`合计`) column with row totals.
- `pct_digits` controls percentage decimals (default 2).
- `dropna=False` shows missing categories as `Missing` (`缺失`).
- `value_labels=None` tries to use a global `value_labels` variable from the
  caller's notebook namespace; pass it explicitly for portable code.
- Category order follows `value_labels` order when provided; otherwise frequency
  descending.
- `sheet_name=None` uses the language default; pass a string to override.

## Excel style

Both functions write a three-line table:

- worksheet `Three-line Table` for English (or `三线表` for Chinese)
- header bold with thick top border and thin bottom border
- thick bottom border on the last row
- first two columns left-aligned; value columns right-aligned; vertical center
- first `Variable`/`变量` column merged per variable block
- gridlines hidden

## Requirements

- Python >= 3.10
- pandas, numpy, openpyxl
- optional: IPython for notebook `display()` fallback

## Tests

```bash
python -m unittest discover -s tests -p "test_*.py" -v
```

## Source

This package is derived from the `survey_tables` module in the OpenCode
`data-analysis` skill.
