"""Sold-out history logic: which items were out of stock at a chosen date & time.

Same rule as the "FESTIVAL ITEMS LIVE SOLDOUT'S" workbook: an item is out at a
branch if its latest IN/OUT event up to the chosen time is an OUT.
"""
from __future__ import annotations

import io
import re
from datetime import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# Code in the branch name ("Harley's - BLR - Bellandur") -> city
CITY_BY_CODE = {
    "BLR": "Bengaluru",
    "HYD": "Hyderabad",
    "MUM": "Mumbai",
    "PUNE": "Pune",
    "GUR": "Gurugram",
    "DELHI": "Delhi",
    "VIJAYAWADA": "AP",
    "GUN": "AP",
}

# Raw file column -> internal name
RAW_COLUMNS = {
    "sku": "sku",
    "item name": "item",
    "category": "category",
    "item in/out": "status",
    "user name": "marked_by",
    "date and time": "when",
    "branch name": "branch",
}

CITY_VIEW_HEADERS = ["Branch Name", "Item Name", "SKU", "Out Since", "Marked By", "Out For", "Branch Last Update"]
SUMMARY_HEADERS = ["City", "Branch Name", "Items Out", "Item Names"]


def city_of(branch: str) -> str:
    parts = str(branch).split("-")
    if len(parts) < 2:
        return "Not Mapped"
    return CITY_BY_CODE.get(parts[1].strip().upper(), "Not Mapped")


def _parse_when(col: pd.Series) -> pd.Series:
    if pd.api.types.is_datetime64_any_dtype(col):
        return col
    text = col.astype(str).str.strip()
    out = pd.to_datetime(text, format="%d-%m-%Y %H:%M", errors="coerce")
    for fmt in ("%d-%m-%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y %H:%M:%S", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M"):
        if not out.isna().any():
            break
        out = out.fillna(pd.to_datetime(text, format=fmt, errors="coerce"))
    return out


def _clean_sku(v) -> str:
    s = str(v).strip()
    return s[:-2] if re.fullmatch(r"-?\d+\.0", s) else s


def read_raw(file, name: str) -> pd.DataFrame:
    """Read one uploaded raw sold-out file (xlsx/xls/csv) into a clean event table."""
    if name.lower().endswith(".csv"):
        df = pd.read_csv(file, dtype=str)
    else:
        xl = pd.ExcelFile(file)
        sheet = "Raw Data" if "Raw Data" in xl.sheet_names else xl.sheet_names[0]
        df = xl.parse(sheet)
    lookup = {str(c).strip().lower(): c for c in df.columns}
    missing = [c for c in RAW_COLUMNS if c not in lookup]
    if missing:
        raise ValueError(f"{name}: missing column(s): {', '.join(m.title() for m in missing)}")
    df = df[[lookup[c] for c in RAW_COLUMNS]].copy()
    df.columns = list(RAW_COLUMNS.values())
    df = df.dropna(subset=["sku", "branch", "when"])
    df["when"] = _parse_when(df["when"])
    bad = int(df["when"].isna().sum())
    df = df.dropna(subset=["when"])
    df["sku"] = df["sku"].map(_clean_sku)
    for c in ("item", "category", "status", "marked_by", "branch"):
        df[c] = df[c].fillna("").astype(str).str.strip()
    df["status"] = df["status"].str.upper()
    df.attrs["bad_dates"] = bad
    return df


def combine(frames: list[pd.DataFrame]) -> pd.DataFrame:
    df = pd.concat(frames, ignore_index=True).drop_duplicates()
    return df.sort_values("when", kind="stable").reset_index(drop=True)


def out_as_of(events: pd.DataFrame, as_of: datetime, categories: list[str] | None = None,
              city: str = "ALL") -> tuple[pd.DataFrame, pd.Timestamp]:
    """Items out at `as_of`. Returns (City View table, effective status time)."""
    last_data = events["when"].max()
    status_time = min(pd.Timestamp(as_of), last_data)
    cutoff = status_time + pd.Timedelta(seconds=30)  # include the selected minute
    upto = events[events["when"] < cutoff]
    cols = ["branch", "item", "sku", "when", "marked_by", "out_for", "branch_last_update", "city"]
    if upto.empty:
        return pd.DataFrame(columns=cols), status_time
    latest = upto.groupby(["branch", "sku"])["when"].transform("max")
    out = upto[(upto["status"] == "OUT") & (upto["when"] == latest)].copy()
    if categories:
        out = out[out["category"].isin(categories)]
    out["city"] = out["branch"].map(city_of)
    if city and city.upper() != "ALL":
        out = out[out["city"] == city]
    out["branch_last_update"] = out["branch"].map(upto.groupby("branch")["when"].max())
    out["out_for"] = status_time - out["when"]
    out["_b"] = out["branch"].str.lower()
    out["_i"] = (out["item"] + " #" + out["sku"]).str.lower()
    out = out.sort_values(["_b", "_i", "when"], kind="stable")
    return out[cols].reset_index(drop=True), status_time


def branch_summary(out: pd.DataFrame) -> pd.DataFrame:
    if out.empty:
        return pd.DataFrame(columns=SUMMARY_HEADERS)
    g = out.groupby("branch", sort=False).agg(city=("city", "first"), n=("item", "size"), items=("item", ", ".join))
    g = g.reset_index()[["city", "branch", "n", "items"]]
    g.columns = SUMMARY_HEADERS
    return g


def fmt_duration(td) -> str:
    mins = int(round(td.total_seconds() / 60))
    return f"{mins // 60}h {mins % 60:02d}m"


def fmt_when(ts) -> str:
    return ts.strftime("%d/%b %I:%M %p")


def status_text(status_time) -> str:
    return "Status up to: " + status_time.strftime("%d-%b %I:%M %p")


def counts_text(out: pd.DataFrame) -> str:
    return f"Branches with items out: {out['branch'].nunique()}    |    Items out: {len(out)}"


def report_title(categories: list[str] | None) -> str:
    return f"{categories[0]} - Out of Stock" if categories and len(categories) == 1 else "Festival Items - Out of Stock"


def to_excel(out: pd.DataFrame, status_time, as_of: datetime, city: str, categories: list[str] | None) -> bytes:
    """Export one date in the same layout as the live workbook (City View + Branch Summary)."""
    return to_excel_multi([(out, status_time, as_of)], city, categories)


def to_excel_multi(reports: list[tuple[pd.DataFrame, pd.Timestamp, datetime]], city: str,
                   categories: list[str] | None) -> bytes:
    """Export one or more dates. Each date gets its own City View + Branch Summary sheets."""
    bold = Font(name="Calibri", bold=True, size=11)
    title = Font(name="Calibri", bold=True, size=13)
    red = Font(name="Calibri", bold=True, size=11, color="FFC00000")
    head_font = Font(name="Calibri", bold=True, size=11, color="FFFFFFFF")
    head_fill = PatternFill("solid", fgColor="FF1F4E78")
    side = Side(style="thin", color="FFBFBFBF")
    box = Border(left=side, right=side, top=side, bottom=side)
    dt_fmt = 'dd/mmm\\ hh:mm\\ AM/PM'

    wb = Workbook()
    wb.remove(wb.active)
    for out, status_time, as_of in reports:
        tag = "" if len(reports) == 1 else f" {pd.Timestamp(as_of):%d-%b}"
        cv = wb.create_sheet("City View" + tag)
        bs = wb.create_sheet(("Branch Summary" if not tag else "Summary") + tag)
        cv["A1"] = report_title(categories); cv["A1"].font = title
        cv["A2"] = "City"; cv["A2"].font = bold
        cv["B2"] = city; cv["B2"].font = bold; cv["B2"].border = box
        cv["C2"] = status_text(status_time); cv["C2"].font = red
        cv["A3"] = counts_text(out); cv["A3"].font = bold
        cv["A4"] = "As on Date & Time"; cv["A4"].font = bold
        cv["B4"] = pd.Timestamp(as_of).to_pydatetime(); cv["B4"].font = bold; cv["B4"].border = box
        cv["B4"].number_format = "dd-mmm-yyyy hh:mm AM/PM"; cv["B4"].alignment = Alignment(horizontal="left")
        for i, h in enumerate(CITY_VIEW_HEADERS, 1):
            c = cv.cell(5, i, h); c.font = head_font; c.fill = head_fill; c.border = box
        for r, row in enumerate(out.itertuples(index=False), 6):
            sku = int(row.sku) if row.sku.lstrip("-").isdigit() else row.sku
            vals = [row.branch, row.item, sku, row.when.to_pydatetime(), row.marked_by,
                    row.out_for.to_pytimedelta(), row.branch_last_update.to_pydatetime()]
            for i, v in enumerate(vals, 1):
                c = cv.cell(r, i, v); c.border = box
            cv.cell(r, 4).number_format = dt_fmt
            cv.cell(r, 6).number_format = '[h]"h "mm"m"'
            cv.cell(r, 7).number_format = dt_fmt
        for col, w in zip("ABCDEFG", (42, 60, 8, 20, 24, 14, 20)):
            cv.column_dimensions[col].width = w
        cv.freeze_panes = "A6"

        bs["A1"] = f"Branch wise items out - City: {city}"; bs["A1"].font = title
        bs["A2"] = status_text(status_time); bs["A2"].font = red
        for i, h in enumerate(SUMMARY_HEADERS, 1):
            c = bs.cell(4, i, h); c.font = head_font; c.fill = head_fill; c.border = box
        wrap = Alignment(vertical="top", wrap_text=True)
        for r, row in enumerate(branch_summary(out).itertuples(index=False), 5):
            for i, v in enumerate(row, 1):
                c = bs.cell(r, i, v); c.border = box; c.alignment = wrap
        for col, w in zip("ABCD", (18, 42, 11, 110)):
            bs.column_dimensions[col].width = w
        bs.freeze_panes = "A5"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
