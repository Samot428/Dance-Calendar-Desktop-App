import sys, os
from dataclasses import dataclass
from typing import Optional
import pandas as pd
import sqlite3
from openpyxl import load_workbook
import re

def resource_path(relative_path):
    """Get absolute path to resource, works for dev and for PyInstaller"""
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

def read_excel_to_df(path: str,
                     sheet: Optional[str | int] = 0,
                     header: int = 0,
                     ignore_time_cells: bool = True,
                     ignore_time_columns: Optional[list] = None):
    """
    Returns (df, mask_df)
    - df: pandas DataFrame read with pandas.read_excel(header=header)
    - mask_df: DataFrame of booleans same shape as df. True where the cell has a fill (background/pattern)
      and the cell is NOT a time cell (unless ignore_time_cells=False).
    - ignore_time_columns: list of column names (as in the DataFrame) to always ignore for the mask.
    """
    # read values with pandas
    df = pd.read_excel(path, sheet_name=sheet, header=header, engine="openpyxl")
    wb = load_workbook(path, data_only=True)
    ws = wb[sheet] if isinstance(sheet, str) else wb.worksheets[sheet]
    
    start_row = header + 2 # openpyxl rows are 1-based; if header=0, data begins at row 2
    nrows, ncols = len(df.index), len(df.columns)
    mask = []

    # map DataFrame column positions to names for ignore_time_columns
    col_names = list(df.columns)
    
    ignore_time_columns = ignore_time_columns or []

    # helper to detect time-format cells
    def cell_looks_like_time(cell):
        try:
            # openpyxl marks dates/times via is_date
            if getattr(cell, "is_date", False):
                return True
            nf = getattr(cell, "number_format", "") or ""
            # common time format hints: ':' and h/H or AM/PM
            if ":" in nf and re.search(r"[hHmMsS]|AM|PM|am|pm", nf):
                return True
        except Exception:
            pass
        return False

    # ensure we don't ask for rows beyond sheet
    max_row = min(ws.max_row, start_row + nrows - 1)
    max_col = min(ws.max_column, ncols)

    for r_idx, row in enumerate(ws.iter_rows(min_row=start_row, max_row=max_row, min_col=1, max_col=max_col), start=0):
        mask_row = []
        for c_idx, cell in enumerate(row):
            filled = False
            # detect fill: patternType != 'none' or fgColor set to non-default
            fill = getattr(cell, "fill", None)
            if fill is not None:
                pattern = getattr(fill, "patternType", None)
                if pattern and pattern != "none":
                    filled = True
                else:
                    fg = getattr(fill, "fgColor", None)
                    rgb = getattr(fg, "rgb", None) if fg is not None else None
                    # treat other rgb values (not None and not default '00000000') as colored
                    if rgb and not str(rgb).startswith("000000"):
                        filled = True

            # if this column is explicitly ignored for time, force not filled
            col_name = col_names[c_idx] if c_idx < len(col_names) else None
            if filled and ignore_time_cells:
                if col_name in ignore_time_columns or cell_looks_like_time(cell):
                    filled = False

            mask_row.append(filled)

        # if sheet had fewer columns than df, extend with False
        if len(mask_row) < ncols:
            mask_row.extend([False] * (ncols - len(mask_row)))
        mask.append(mask_row)

    # if sheet had fewer rows than df, extend mask
    if len(mask) < nrows:
        for _ in range(nrows - len(mask)):
            mask.append([False] * ncols)

    mask_df = pd.DataFrame(mask, columns=df.columns, index=df.index)
    return df, mask_df

def build_dancer_dict(mask:pd.DataFrame, df:pd.DataFrame | None=None, time_col:str | None=None, as_pairs: bool = False):
    """
    Return dict mapping dancer_name -> list of booleans (availability per row).
    If as_pairs=True and df is provided, returns dancer_name -> list of (time, bool).
    time_col: column name to treat as time (defaults to df.columns[0] or mask.columns[0]).
    """
    if time_col is None:
        if df is not None:
            time_col = df.columns[0]
        else:
            time_col = mask.columns[0]

    dancers = [c for c in mask.columns if c != time_col]
    if as_pairs and df is not None:
        times = df[time_col].astype(str).tolist()
        return {d: list(zip(times, mask[d].tolist())) for d in dancers}, times
    return {d: mask[d].tolist() for d in dancers}, times

def couple_time(couple, dancers_availability, time_counter):
    time = {}
    n = len(dancers_availability[couple[0]]) # number of times
    first = dancers_availability[couple[0]]
    second = dancers_availability[couple[1]]
    casy_path = resource_path("texty/casy.txt")
    # Ensure directory exists
    os.makedirs(os.path.dirname(casy_path), exist_ok=True)
    with open(casy_path, "a+") as file:
        lines = file.readlines()
        for i in range(n):
            cas = first[i][0]
            time[cas] = "True" if first[i][1] & second[i][1] else "False"
            if first[i][1] & second[i][1]:
                time_counter[cas] += 1 

    return time
# import sys 
# path = r"C:\Users\TOMI\Desktop\MOZNOSTI.xlsx"
# if len(sys.argv) > 1:
#     path = sys.argv[1]
# try:
#     df, mask = read_excel_to_df(path=path)
#     # pd.set_option("display.max_rows", None)
#     # pd.set_option("display.max_columns", None)
#     # pd.set_option("display.width", 2000)
#     # pd.set_option("display.max_colwidth", None)
#     # print("Values (head):")
#     # print(df)
#     # print("\nColor mask (head) -- True means cell has a fill:")
#     # print(mask)
    
#     # dancers_map = build_dancer_dict(mask, df=df, as_pairs=False)
#     # for name, avail in dancers_map.items():
#     #     print(name, avail)
#     dancers_availability = build_dancer_dict(mask, df=df, as_pairs=True)
#     # first = next(iter(dancer_map_with_times.items()))
#     couples = [("Tomáš", "Karin"), ("Samo", "Sofia"), ("Matúš", "Tami")]
#     couples_availability = {}
#     for c in couples:
#         time = couple_time(couple=c, dancers_availability=dancers_availability)
#         couples_availability[f"{c[0]} a {c[1]}"] = time
#         print(c, time)
# except Exception as e:
#     print("Error reading Excel:", e)