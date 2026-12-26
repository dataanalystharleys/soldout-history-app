"""Festival Items - Sold Out History.

Upload the raw sold-out data, pick a date and time, and see which items were
out of stock at that moment. Run locally with:  streamlit run streamlit_app.py
"""
from datetime import datetime, time

import pandas as pd
import streamlit as st

import soldout_core as core

st.set_page_config(page_title="Sold Out History", page_icon="🎄", layout="wide")
st.title("Festival Items - Sold Out History")
st.caption("Upload the raw sold-out data, select a date and time, and see which items were out at that moment.")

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
        "Select a date and time inside this range.", icon="📅")

categories = sorted(c for c in events["category"].unique() if c)
default_cat = [c for c in categories if c == "Christmas Specials"]
cities = sorted({core.city_of(b) for b in events["branch"].unique()})

with st.form("filters"):
    c1, c2, c3, c4, c5, c6 = st.columns([1.3, 0.7, 0.7, 0.8, 1.1, 2.2])
    day = c1.date_input("Date", value=last.date(), min_value=first.date(), max_value=last.date(), format="DD-MM-YYYY")
    hour = c2.selectbox("Hour", list(range(1, 13)), index=(last.hour % 12 or 12) - 1)
    minute = c3.selectbox("Minute", list(range(60)), index=last.minute, format_func=lambda m: f"{m:02d}")
    ampm = c4.selectbox("AM / PM", ["AM", "PM"], index=1 if last.hour >= 12 else 0)
    city = c5.selectbox("City", ["ALL"] + cities)
    chosen = c6.multiselect("Category", categories, default=default_cat, help="Leave empty to include every category.")
    st.form_submit_button("Apply", type="primary")

at = time(hour % 12 + (12 if ampm == "PM" else 0), minute)
as_of = datetime.combine(day, at)
st.subheader(f"Sold out as on {as_of:%d-%b-%Y %I:%M %p}")
out, status_time = core.out_as_of(events, as_of, chosen or None, city)

if pd.Timestamp(as_of) > last:
    st.error(f"**Selected time {as_of:%d-%b-%Y %I:%M %p} is outside the raw data.** The raw data is only available "
             f"from {data_range}. Showing the last available status, as of {last:%d-%b-%Y %I:%M %p}.", icon="⚠️")
elif pd.Timestamp(as_of) < first.floor("min"):
    st.error(f"**Selected time {as_of:%d-%b-%Y %I:%M %p} is before the raw data starts.** The raw data is only "
             f"available from {data_range}, so nothing can be shown for this time.", icon="⚠️")
else:
    st.success(f"Selected time is inside the raw data range ({data_range}).", icon="✅")

m1, m2, m3 = st.columns(3)
m1.metric("Branches with items out", out["branch"].nunique())
m2.metric("Items out", len(out))
m3.metric("Status up to", status_time.strftime("%d-%b %I:%M %p"))

st.download_button(
    "⬇ Export to Excel",
    data=core.to_excel(out, status_time, as_of, city, chosen or None),
    file_name=f"Sold Out as on {as_of:%d-%b-%Y %I.%M %p}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)

tab_city, tab_branch = st.tabs(["City View", "Branch Summary"])
with tab_city:
    view = pd.DataFrame({
        "Branch Name": out["branch"],
        "Item Name": out["item"],
        "SKU": out["sku"],
        "Out Since": out["when"].map(core.fmt_when),
        "Marked By": out["marked_by"],
        "Out For": out["out_for"].map(core.fmt_duration),
        "Branch Last Update": out["branch_last_update"].map(core.fmt_when),
    })
    if view.empty:
        st.success("No items were out at the selected date and time.")
    else:
        st.dataframe(view, hide_index=True, width="stretch", height=min(700, 38 + 35 * len(view)))
with tab_branch:
    summary = core.branch_summary(out)
    if summary.empty:
        st.success("No items were out at the selected date and time.")
    else:
        st.dataframe(summary, hide_index=True, width="stretch", height=min(700, 38 + 35 * len(summary)))
