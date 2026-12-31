"""Festival Items - Sold Out History.

Upload the raw sold-out data, pick a date and time, and see which items were
out of stock at that moment. Run locally with:  streamlit run streamlit_app.py
"""
from datetime import datetime, time

import pandas as pd
import streamlit as st

import soldout_core as core

# After an update the server can still hold the previous copy of soldout_core in memory; reload it if so.
if not hasattr(core, "to_excel_multi"):
    import importlib
    core = importlib.reload(core)

st.set_page_config(page_title="Sold Out History", page_icon="🎄", layout="wide")
st.title("Festival Items - Sold Out History")
st.caption("Upload the raw sold-out data, select one or more dates and a time, and see which items were out at that moment.")

files = st.file_uploader(
    "Raw sold-out data (Excel or CSV). Upload all days together so items that stayed out overnight are carried forward.",
    type=["xlsx", "xls", "csv"],
    accept_multiple_files=True,
)
if not files:
    st.info("Upload the raw data file to begin.")
    st.stop()


@st.cache_data(show_spinner="Reading raw data...")
def load(payloads: list[tuple[str, bytes]]) -> tuple[pd.DataFrame, int]:
    import io
    frames = [core.read_raw(io.BytesIO(data), name) for name, data in payloads]
    return core.combine(frames), sum(f.attrs.get("bad_dates", 0) for f in frames)


try:
    events, bad_dates = load([(f.name, f.getvalue()) for f in files])
except ValueError as e:
    st.error(str(e))
    st.stop()
if events.empty:
    st.error("No usable rows found in the uploaded file(s).")
    st.stop()
if bad_dates:
    st.warning(f"{bad_dates} row(s) skipped because 'Date and Time' could not be read.")

first, last = events["when"].min(), events["when"].max()
data_range = f"{first:%d-%b-%Y %I:%M %p}  to  {last:%d-%b-%Y %I:%M %p}"
st.info(f"**Raw data available from {data_range}** ({len(events):,} rows). "
        "Select dates and a time inside this range.", icon="📅")

categories = sorted(c for c in events["category"].unique() if c)
# The festival category is selected by default. The POS renamed "Christmas Specials" to "New Year Specials"
# on 28-Dec-2026 (same items), so whichever of the two names is in the upload is pre-selected - both when the
# upload spans the rename. If neither is in the upload, the current name is still offered and selected.
FESTIVAL_CATEGORIES = ["New Year Specials", "Christmas Specials"]
default_cat = [c for c in categories if c.lower() in [f.lower() for f in FESTIVAL_CATEGORIES]]
if not default_cat:
    categories = sorted(categories + [FESTIVAL_CATEGORIES[0]])
    default_cat = [FESTIVAL_CATEGORIES[0]]
cities = sorted({core.city_of(b) for b in events["branch"].unique()})

all_days = [d.date() for d in pd.date_range(first.normalize(), last.normalize(), freq="D")]

with st.form("filters"):
    c1, c2, c3, c4, c5, c6 = st.columns([2.0, 0.7, 0.7, 0.8, 1.1, 2.0])
    days = c1.multiselect("Dates", all_days, default=[all_days[-1]], format_func=lambda d: f"{d:%d-%b-%Y}",
                          help="Pick one or more dates. The same time is checked on every selected date.")
    hour = c2.selectbox("Hour", list(range(1, 13)), index=(last.hour % 12 or 12) - 1)
    minute = c3.selectbox("Minute", list(range(60)), index=last.minute, format_func=lambda m: f"{m:02d}")
    ampm = c4.selectbox("AM / PM", ["AM", "PM"], index=1 if last.hour >= 12 else 0)
    city = c5.selectbox("City", ["ALL"] + cities)
    chosen = c6.multiselect("Category", categories, default=default_cat, help="Leave empty to include every category.")
    st.form_submit_button("Apply", type="primary")
st.caption(f"Hour / Minute / AM-PM start at the time of the last row in the uploaded data ({last:%I:%M %p}). "
           "Change them and press Apply to check a different time.")

days = sorted(days)
if not days:
    st.warning("Select at least one date and press Apply.")
    st.stop()

at = time(hour % 12 + (12 if ampm == "PM" else 0), minute)
at_text = datetime.combine(days[0], at).strftime("%I:%M %p")
reports = {}  # date -> (out, status_time, as_of)
for d in days:
    as_of = datetime.combine(d, at)
    out, status_time = core.out_as_of(events, as_of, chosen or None, city)
    reports[d] = (out, status_time, as_of)

# Leave some items out of the report - everywhere, or only in chosen cities (works instantly, no Apply needed).
pool = events[events["category"].isin(chosen)] if chosen else events
item_options = sorted(i for i in pool["item"].unique() if i)
# Default: the plum items are left out for Bengaluru. Both boxes can be changed or cleared on the page.
DEFAULT_EXCLUDE_WORD, DEFAULT_EXCLUDE_CITY = "plum", "Bengaluru"
default_excluded = [i for i in item_options if DEFAULT_EXCLUDE_WORD in i.lower()]
default_excl_cities = [DEFAULT_EXCLUDE_CITY] if default_excluded and DEFAULT_EXCLUDE_CITY in cities else []
x1, x2 = st.columns([2.2, 1])
excluded = x1.multiselect("Exclude items", item_options, default=default_excluded, placeholder="No items excluded",
                          help="Items picked here are left out of the tables, counts and Excel export. "
                               "The list shows the items of the selected category. "
                               "Plum items are excluded for Bengaluru by default.")
excl_cities = x2.multiselect("Exclude them only in these cities", cities, default=default_excl_cities,
                             placeholder="All cities",
                             help="Leave empty to exclude the items in every city.")
if excluded:
    for d, (o, s_time, a) in reports.items():
        drop = o["item"].isin(excluded)
        if excl_cities:
            drop &= o["city"].isin(excl_cities)
        reports[d] = (o[~drop].reset_index(drop=True), s_time, a)
    st.caption(f"Excluded {len(excluded)} item(s) in {', '.join(excl_cities) if excl_cities else 'all cities'}: "
               + ", ".join(excluded))

# Filter the report to some of the selected dates (works instantly, no Apply needed).
shown = days
if len(days) > 1:
    shown = sorted(st.multiselect("Show dates in report", days, default=days, format_func=lambda d: f"{d:%d-%b-%Y}"))
    if not shown:
        st.warning("Choose at least one date to show.")
        st.stop()

late = [f"{d:%d-%b}" for d, (_, _, a) in reports.items() if d in shown if pd.Timestamp(a) > last]
early = [f"{d:%d-%b}" for d, (_, _, a) in reports.items() if d in shown if pd.Timestamp(a) < first.floor("min")]
if late:
    st.error(f"**{at_text} on {', '.join(late)} is after the raw data ends.** The raw data is only available from "
             f"{data_range}. Showing the last available status, as of {last:%d-%b-%Y %I:%M %p}.", icon="⚠️")
if early:
    st.error(f"**{at_text} on {', '.join(early)} is before the raw data starts.** The raw data is only available "
             f"from {data_range}, so nothing can be shown for this time.", icon="⚠️")
if not late and not early:
    st.success(f"Selected time is inside the raw data range ({data_range}).", icon="✅")

if len(shown) == 1:
    st.subheader(f"Sold out as on {reports[shown[0]][2]:%d-%b-%Y %I:%M %p}")
else:
    st.subheader(f"Sold out as on {at_text} - {', '.join(f'{d:%d-%b}' for d in shown)}")

out = pd.concat([reports[d][0].assign(date=d) for d in shown], ignore_index=True)

m1, m2, m3 = st.columns(3)
m1.metric("Branches with items out", out["branch"].nunique())
m2.metric("Items out" if len(shown) == 1 else "Items out (all shown dates)", len(out))
if len(shown) == 1:
    m3.metric("Status up to", reports[shown[0]][1].strftime("%d-%b %I:%M %p"))
else:
    m3.metric("Dates shown", len(shown))

if len(shown) == 1:
    file_name = f"Sold Out as on {reports[shown[0]][2]:%d-%b-%Y %I.%M %p}.xlsx"
else:
    file_name = f"Sold Out {shown[0]:%d-%b} to {shown[-1]:%d-%b-%Y} at {at_text.replace(':', '.')}.xlsx"
st.download_button(
    "⬇ Export to Excel",
    data=core.to_excel_multi([reports[d] for d in shown], city, chosen or None),
    file_name=file_name,
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    help="One City View and one Branch Summary sheet per date shown.",
)

cat_text = ", ".join(chosen) if chosen else "any category"
none_msg = f"No sold out items in {cat_text} at the selected date and time."
if out.empty:
    st.info(f"**Nothing is sold out in {cat_text}**" + ("" if city == "ALL" else f" for {city}")
            + f" at {at_text} on {', '.join(f'{d:%d-%b}' for d in shown)}. "
            "Pick another category above and press Apply to check it.", icon="ℹ️")
elif len(shown) > 1:
    clear = [f"{d:%d-%b}" for d in shown if reports[d][0].empty]
    if clear:
        st.info(f"Nothing was sold out in {cat_text} on {', '.join(clear)}.", icon="ℹ️")

tab_city, tab_branch = st.tabs(["City View", "Branch Summary"])
with tab_city:
    view = pd.DataFrame({
        "Date": out["date"].map(lambda d: f"{d:%d-%b-%Y}"),
        "Branch Name": out["branch"],
        "Item Name": out["item"],
        "SKU": out["sku"],
        "Out Since": out["when"].map(core.fmt_when),
        "Marked By": out["marked_by"],
        "Out For": out["out_for"].map(core.fmt_duration),
        "Branch Last Update": out["branch_last_update"].map(core.fmt_when),
    })
    if view.empty:
        st.success(none_msg)
    else:
        st.dataframe(view, hide_index=True, width="stretch", height=min(700, 38 + 35 * len(view)))
with tab_branch:
    parts = []
    for d in shown:
        part = core.branch_summary(reports[d][0])
        part.insert(0, "Date", f"{d:%d-%b-%Y}")
        parts.append(part)
    summary = pd.concat(parts, ignore_index=True)
    if summary.empty:
        st.success(none_msg)
    else:
        st.dataframe(summary, hide_index=True, width="stretch", height=min(700, 38 + 35 * len(summary)))
