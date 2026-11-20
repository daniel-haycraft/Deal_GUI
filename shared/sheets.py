"""Sheet reading and writing shared by every automation (.xlsx and .csv)."""

import re
from pathlib import Path

import pandas as pd

SUPPORTED = (".xlsx", ".csv")


def norm_header(name):
    """Lowercase, "#" -> "number", everything that is not a letter or digit removed."""
    text = str(name).lower().replace("#", "number")
    return re.sub(r"[^a-z0-9]", "", text)


def find_column(columns, aliases):
    for col in columns:
        if norm_header(col) in aliases:
            return col
    return None


def is_blank(value):
    try:
        if pd.isna(value):
            return True
    except (TypeError, ValueError):
        pass
    return str(value).strip() == ""


def clean_text(value):
    """Turn whatever Excel gave us (int, float, text) into a clean string."""
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    text = str(value).strip()
    if re.fullmatch(r"\d+\.0+", text):
        text = text.split(".")[0]
    return text


def read_sheet(path, aliases, missing_message):
    """
    Return (dataframe, sheet name, matched column). For .xlsx it uses the first
    sheet that has a column matching `aliases`. Raises ValueError with
    missing_message if no such column exists.
    """
    path = Path(path)
    if path.suffix.lower() not in SUPPORTED:
        raise ValueError("Only .xlsx and .csv files are supported.")
    if path.suffix.lower() == ".csv":
        try:
            df = pd.read_csv(path, dtype=str, keep_default_na=False, encoding="utf-8-sig")
        except UnicodeDecodeError:
            df = pd.read_csv(path, dtype=str, keep_default_na=False, encoding="cp1252")
        col = find_column(df.columns, aliases)
        if col is None:
            raise ValueError(missing_message)
        return df, "csv", col
    book = pd.ExcelFile(path)
    for sheet in book.sheet_names:
        df = book.parse(sheet)
        col = find_column(df.columns, aliases)
        if col is not None:
            return df, sheet, col
    raise ValueError(missing_message)


def output_path(path, suffix):
    """Same folder and file type as the original, with suffix added to the name."""
    path = Path(path)
    return path.with_name(f"{path.stem}{suffix}{path.suffix.lower()}")


def write_sheet(df, out_path):
    out_path = Path(out_path)
    try:
        if out_path.suffix.lower() == ".csv":
            df.to_csv(out_path, index=False, encoding="utf-8-sig")
        else:
            with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
                df.to_excel(writer, index=False, sheet_name="Sheet1")
                # Show date columns as plain dates instead of date + 00:00:00
                ws = writer.sheets["Sheet1"]
                for idx, col in enumerate(df.columns, start=1):
                    if pd.api.types.is_datetime64_any_dtype(df[col]):
                        for row in range(2, len(df) + 2):
                            ws.cell(row=row, column=idx).number_format = "mm/dd/yyyy"
    except PermissionError:
        raise PermissionError(
            f"Could not save {out_path.name}. Close it in Excel and drop the file again."
        )
    return out_path
