"""Frequency and crosstab three-line table helpers.

Restored/adapted from the user's `frequency_three_line_table` notebook function
and extended with `crosstable_three_line_table`.

Installable distribution: `pip install survey-tables`
"""

from __future__ import annotations

import inspect
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side

__all__ = ["frequency_three_line_table", "crosstable_three_line_table"]


# ---------------------------------------------------------------------------
# shared helpers
# ---------------------------------------------------------------------------
def _display(df) -> None:
    try:
        from IPython.display import display
        display(df)
    except Exception:
        print(df.to_string())


def _caller_global_value_labels():
    """Support the notebook convenience: value_labels = {...} defined globally."""
    try:
        frame = inspect.currentframe()
        while frame is not None:
            if frame.f_globals.get("__name__") != __name__:
                return frame.f_globals.get("value_labels")
            frame = frame.f_back
    except Exception:
        pass
    return None


def _resolve_value_labels(value_labels):
    if value_labels is not None:
        return value_labels
    return _caller_global_value_labels()


_LANGUAGE_TEXT = {
    "zh": {
        "variable": "变量",
        "category": "类别",
        "frequency": "频数",
        "percent_pct": "百分比(%)",
        "total": "合计",
        "missing": "缺失",
        "sheet": "三线表",
    },
    "en": {
        "variable": "Variable",
        "category": "Category",
        "frequency": "Frequency",
        "percent_pct": "Percent (%)",
        "total": "Total",
        "missing": "Missing",
        "sheet": "Three-line Table",
    },
}


def _language_text(language: str) -> dict:
    if language not in _LANGUAGE_TEXT:
        raise ValueError("language must be 'zh' or 'en'")
    return _LANGUAGE_TEXT[language]


def _display_label(value, mapping=None, missing_label: str = "缺失") -> str:
    if pd.isna(value):
        return missing_label
    if mapping:
        if value in mapping:
            return str(mapping[value])
        try:
            # e.g. numpy int vs Python int
            if value.item() in mapping:
                return str(mapping[value.item()])
        except Exception:
            pass
    return str(value)


def _ordered_categories(series: pd.Series, mapping=None, dropna: bool = False,
                        missing_label: str = "缺失"):
    """Return (ordered raw values, ordered display labels) like frequency table."""
    vc = series.value_counts(dropna=dropna)
    observed = list(vc.index)

    if mapping:
        keys_present = any((k in vc.index) for k in mapping.keys())
        if keys_present:
            order = [k for k in mapping.keys() if k in vc.index]
            labels = [_display_label(k, mapping, missing_label=missing_label)
                      for k in order]
            rest = [x for x in observed if x not in order]
            order += rest
            labels += [_display_label(x, mapping, missing_label=missing_label)
                       for x in rest]
            return order, labels
        # data already stores display labels
        values = [v for v in mapping.values() if v in vc.index]
        rest = [x for x in observed if x not in values]
        order = values + rest
        return order, [str(x) for x in order]

    return observed, [_display_label(x, missing_label=missing_label)
                      for x in observed]


def _write_three_line_workbook(ws, headers, rows, merge_first_col: bool = True,
                               left_aligned_cols: int = 2) -> None:
    """Write headers+rows with the reference frequency-table formatting."""
    ws.sheet_view.showGridLines = False
    ws.append(list(headers))
    for r in rows:
        ws.append(list(r))

    n_cols = len(headers)
    n_rows = ws.max_row
    thin = Side(style="thin", color="000000")
    thick = Side(style="medium", color="000000")

    # Header: bold + thick top + thin bottom
    for c in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=c)
        cell.border = Border(top=thick, bottom=thin)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(
            horizontal="left" if c <= left_aligned_cols else "right",
            vertical="center",
        )

    # Bottom thick line
    for c in range(1, n_cols + 1):
        ws.cell(row=n_rows, column=c).border = Border(bottom=thick)

    # Alignment: first columns left, data columns right, all vertical center
    for r in range(1, n_rows + 1):
        for c in range(1, n_cols + 1):
            cell = ws.cell(row=r, column=c)
            cell.alignment = Alignment(
                horizontal="left" if c <= left_aligned_cols else "right",
                vertical="center",
            )

    # Merge first column by variable groups
    if merge_first_col and rows:
        starts = [i for i, r in enumerate(rows) if r[0] != ""]
        for k, s in enumerate(starts):
            end_idx = starts[k + 1] - 1 if k + 1 < len(starts) else len(rows) - 1
            if end_idx > s:
                ws.merge_cells(
                    start_row=s + 2, start_column=1,
                    end_row=end_idx + 2, end_column=1,
                )


def _save_workbook(ws, report_folder, filename: str):
    if report_folder is None:
        return None
    folder = Path(report_folder)
    folder.mkdir(parents=True, exist_ok=True)
    if not str(filename).lower().endswith(".xlsx"):
        filename = f"{filename}.xlsx"
    save_path = folder / filename
    ws.parent.save(save_path)
    print(f"Saved: {save_path}")
    return save_path


# ---------------------------------------------------------------------------
# frequency table
# ---------------------------------------------------------------------------
def frequency_three_line_table(df: pd.DataFrame, var_list, report_folder,
                               value_labels=None,
                               filename="frequency_three_line_table.xlsx",
                               show: bool = True, sheet_name: str | None = None,
                               dropna: bool = False, language: str = "zh"):
    """Frequency analysis for variables in `var_list` as a three-line table.

    Displays the table in Jupyter and exports it to Excel. Category order follows
    `value_labels` order when provided; otherwise frequency descending.

    Parameters
    ----------
    df : DataFrame
    var_list : list of column names
    report_folder : folder for the Excel file; None = do not save
    value_labels : optional {variable: {code_or_label: display_label}} mapping.
        If None, tries the caller's global `value_labels` variable (notebook
        convenience).
    filename : output filename (default `frequency_three_line_table.xlsx`)
    show : display the table in notebook (default True)
    sheet_name : Excel sheet title; default depends on `language`
        (`三线表` for zh, `Three-line Table` for en)
    dropna : passed to value_counts(dropna=...); default False includes Missing
    language : "zh" (default) or "en" for output headers and missing label

    Returns
    -------
    DataFrame with columns for the chosen language:
        zh: 变量, 类别, 频数, 百分比(%)
        en: Variable, Category, Frequency, Percent (%)
    """
    texts = _language_text(language)
    if sheet_name is None:
        sheet_name = texts["sheet"]
    value_labels = _resolve_value_labels(value_labels)
    missing_cols = [v for v in var_list if v not in df.columns]
    if missing_cols:
        raise KeyError(f"Columns not found: {missing_cols}")

    rows = []
    for var in var_list:
        mapping = (value_labels or {}).get(var)
        raw_order, label_order = _ordered_categories(
            df[var], mapping=mapping, dropna=dropna,
            missing_label=texts["missing"],
        )
        vc = df[var].value_counts(dropna=dropna)
        total = vc.sum()

        for j, (cat, label) in enumerate(zip(raw_order, label_order)):
            cnt = int(vc.get(cat, 0))
            rows.append([
                var if j == 0 else "",
                label,
                cnt,
                round(cnt / total * 100, 2) if total else np.nan,
            ])

    headers = [texts["variable"], texts["category"],
               texts["frequency"], texts["percent_pct"]]
    freq_df = pd.DataFrame(rows, columns=headers)

    if show:
        _display(freq_df)

    wb = Workbook()
    ws = wb.active
    ws.title = str(sheet_name)[:31]
    _write_three_line_workbook(ws, headers, rows, merge_first_col=True)

    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 10
    ws.column_dimensions["D"].width = 12
    for r in range(2, ws.max_row + 1):
        ws.cell(row=r, column=4).number_format = "0.00"

    _save_workbook(ws, report_folder, filename)
    return freq_df


# ---------------------------------------------------------------------------
# crosstab table
# ---------------------------------------------------------------------------
def crosstable_three_line_table(df: pd.DataFrame, var_list, col_var,
                                report_folder, value_labels=None,
                                filename="crosstable_three_line_table.xlsx",
                                percent: str = "row",
                                show_total: bool = True,
                                sheet_name: str | None = None,
                                show: bool = True, pct_digits: int = 2,
                                dropna: bool = False, language: str = "zh"):
    """Crosstab of row variables (`var_list`) by one column variable (`col_var`).

    For every category of each row variable, shows counts and percentages across
    the categories of `col_var`. Exports a three-line Excel table with merged
    variable cells, matching `frequency_three_line_table` formatting.

    Parameters
    ----------
    df : DataFrame
    var_list : list of row variable names
    col_var : single column variable name (e.g. "yn")
    report_folder : folder for the Excel file; None = do not save
    value_labels : optional {variable: {code: label}} mapping; if None tries the
        caller's global `value_labels` variable (notebook convenience)
    filename : output filename (default `crosstable_three_line_table.xlsx`)
    percent : {"row", "column", "total", "none"}
        Percentage shown in each cell alongside count as `n (xx.x%)`:
        - "row" (default): within each row category across col_var groups
        - "column": within each col_var group across row categories
        - "total": percentage of the variable's total N
        - "none": counts only
    show_total : add a total column with row totals (default True)
    sheet_name : Excel sheet title; default depends on `language`
        (`三线表` for zh, `Three-line Table` for en)
    show : display the table in notebook (default True)
    pct_digits : decimals for percentages (default 2)
    dropna : drop missing categories when True; default False shows Missing
    language : "zh" (default) or "en" for output headers and missing label

    Returns
    -------
    DataFrame with columns depending on language:
        zh: 变量, 类别, <col_var categories...>, [合计]
        en: Variable, Category, <col_var categories...>, [Total]
    """
    texts = _language_text(language)
    if sheet_name is None:
        sheet_name = texts["sheet"]
    if col_var not in df.columns:
        raise KeyError(f"Column not found: {col_var}")
    missing_cols = [v for v in var_list if v not in df.columns]
    if missing_cols:
        raise KeyError(f"Columns not found: {missing_cols}")
    if percent not in ("row", "column", "total", "none", None):
        raise ValueError("percent must be 'row', 'column', 'total', or 'none'")

    missing_label = texts["missing"]
    value_labels = _resolve_value_labels(value_labels)
    col_mapping = (value_labels or {}).get(col_var)

    # Categories of the column variable
    col_raw_order, col_labels = _ordered_categories(
        df[col_var], mapping=col_mapping, dropna=dropna,
        missing_label=missing_label,
    )
    if percent is None:
        percent = "none"

    rows = []
    used_col_labels = list(col_labels)

    for var in var_list:
        mapping = (value_labels or {}).get(var)
        row_raw_order, row_labels = _ordered_categories(
            df[var], mapping=mapping, dropna=dropna,
            missing_label=missing_label,
        )

        # Build label series for crosstab (strings, so missing is explicit label)
        row_series = df[var].map(
            lambda x: _display_label(x, mapping, missing_label=missing_label)
        )
        col_series = df[col_var].map(
            lambda x: _display_label(x, col_mapping, missing_label=missing_label)
        )

        ct = pd.crosstab(row_series, col_series)
        ct = ct.reindex(index=row_labels, columns=used_col_labels, fill_value=0).astype(int)

        grand_total = ct.to_numpy().sum()
        col_sums = ct.sum(axis=0)
        row_sums = ct.sum(axis=1)

        for j, (row_label, row_raw) in enumerate(zip(row_labels, row_raw_order)):
            cells = []
            for col_label in used_col_labels:
                n = int(ct.loc[row_label, col_label])
                if percent == "none":
                    cells.append(n)
                else:
                    if percent == "row":
                        denom = row_sums.loc[row_label]
                    elif percent == "column":
                        denom = col_sums.loc[col_label]
                    else:  # total
                        denom = grand_total
                    pct = (n / denom * 100) if denom else 0.0
                    cells.append(f"{n} ({pct:.{pct_digits}f}%)")

            row_out = [var if j == 0 else "", row_label] + cells
            if show_total:
                row_out.append(int(row_sums.loc[row_label]))
            rows.append(row_out)

    headers = [texts["variable"], texts["category"]] + used_col_labels
    if show_total:
        headers.append(texts["total"])
    crosstab_df = pd.DataFrame(rows, columns=headers)

    if show:
        _display(crosstab_df)

    # Excel
    wb = Workbook()
    ws = wb.active
    ws.title = str(sheet_name)[:31]
    _write_three_line_workbook(
        ws, headers, rows, merge_first_col=True, left_aligned_cols=2
    )

    # Column widths
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 20
    from openpyxl.utils import get_column_letter

    for c in range(3, len(headers) + 1):
        letter = get_column_letter(c)
        max_len = max(
            len(str(ws.cell(row=r, column=c).value or ""))
            for r in range(1, ws.max_row + 1)
        )
        ws.column_dimensions[letter].width = max(12, min(max_len + 3, 24))

    _save_workbook(ws, report_folder, filename)
    return crosstab_df
