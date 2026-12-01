"""Paving Project Tracker - Streamlit app (v3).

Run with:  streamlit run app.py
Needs:     pip install -r requirements.txt   (streamlit, pandas, numpy, altair, openpyxl)

Screen code lives here; all formulas, plan comparison, checks and Excel writers are in calc.py.

The input section mirrors a daily field sheet:
  Date / Total Tonnage / Begin PM / End PM
  Labor table      (Classification, Number of worker, Wage $/hr, Hour, Cost)
  Equipment table  (Equipment, Number of equipment, Equipment Cost $/hr, Hour, Cost)
It can be downloaded as an editable Excel file (formulas included).
"""
import datetime as dt
import io
import json
import os

import altair as alt
import numpy as np
import pandas as pd
import streamlit as st
from calc import (
    MAX_OT_HOURS, OT_PREMIUM, SENSITIVITY_OPTIONS,
    COL_COST, COL_DAYS, COL_FINISH, COL_PLAN, COL_PROD,
    add_week, build_results_workbook, build_workbook, calendar_html, clean_days, clean_equip,
    clean_labor, crew_rates, deadline_plan, evaluate_plans, parse_holidays, parse_template,
    project_finish, recommend, select_pace_days, sensitivity, sensitivity_summary,
    validate_days, weekly_table,
)

DAYS_FILE = "project_days.csv"
LABOR_FILE = "project_labor.csv"
EQUIP_FILE = "project_equipment.csv"
SETTINGS_FILE = "project_settings.json"

DAYS_COLS = ["Date", "Total Tonnage", "Begin PM", "End PM"]
LABOR_COLS = ["Date", "Classification", "Number of Workers", "Wage ($/hr)", "Hours"]
EQUIP_COLS = ["Date", "Equipment", "Number of Equipment", "Equipment Cost ($/hr)", "Hours"]

DEFAULT_LABOR = ["Labor", "Operator", "Foreman"]
DEFAULT_EQUIPMENT = ["Grinder", "Haul Truck", "Sweeper"]

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

st.set_page_config(page_title="Paving Project Tracker", layout="wide")


# ------------------------------------------------- streamlit version helpers
def df_show(df, **kw):
    try:
        return st.dataframe(df, width="stretch", **kw)
    except Exception:
        return st.dataframe(df, use_container_width=True, **kw)


def df_edit(df, **kw):
    try:
        return st.data_editor(df, width="stretch", **kw)
    except Exception:
        return st.data_editor(df, use_container_width=True, **kw)


def chart_show(chart):
    try:
        st.altair_chart(chart, width="stretch")
    except Exception:
        st.altair_chart(chart, use_container_width=True)


# ---------------------------------------------------------------- persistence
def _typed(cols_types: dict) -> pd.DataFrame:
    return pd.DataFrame({c: pd.Series(dtype=t) for c, t in cols_types.items()})


def empty_days():
    return _typed({"Date": "object", "Total Tonnage": "float", "Begin PM": "float", "End PM": "float"})


def empty_labor():
    return _typed(
        {"Date": "object", "Classification": "object", "Number of Workers": "float",
         "Wage ($/hr)": "float", "Hours": "float"}
    )


def empty_equip():
    return _typed(
        {"Date": "object", "Equipment": "object", "Number of Equipment": "float",
         "Equipment Cost ($/hr)": "float", "Hours": "float"}
    )


def load_csv(path, cols, empty_fn):
    if os.path.exists(path):
        try:
            df = pd.read_csv(path)
            df["Date"] = pd.to_datetime(df["Date"]).dt.date
            return df[cols]
        except Exception:
            return empty_fn()
    return empty_fn()


def load_total_miles() -> float:
    if os.path.exists(SETTINGS_FILE):
        with open(SETTINGS_FILE) as f:
            return float(json.load(f).get("total_miles", 10.0))
    return 10.0


def save_total_miles(value: float) -> None:
    with open(SETTINGS_FILE, "w") as f:
        json.dump({"total_miles": value}, f)


def persist() -> None:
    st.session_state.days.to_csv(DAYS_FILE, index=False)
    st.session_state.labor.to_csv(LABOR_FILE, index=False)
    st.session_state.equip.to_csv(EQUIP_FILE, index=False)


def date_series(df):
    return pd.to_datetime(df["Date"]).dt.date


def without_date(df, d):
    if df.empty:
        return df
    return df[date_series(df) != d]


# ------------------------------------------------------------------ analysis
















# -------------------------------------------------------------- excel export










def saved_day_records():
    """All saved days as dicts for the Excel writer."""
    s = st.session_state
    out = []
    if s.days.empty:
        return out
    for _, row in s.days.sort_values("Date").iterrows():
        d = row["Date"]
        lab = s.labor[date_series(s.labor) == d] if not s.labor.empty else s.labor
        eq = s.equip[date_series(s.equip) == d] if not s.equip.empty else s.equip
        out.append(
            {
                "date": d,
                "tonnage": row["Total Tonnage"],
                "begin": row["Begin PM"],
                "end": row["End PM"],
                "labor": [tuple(x) for x in lab[["Classification", "Number of Workers", "Wage ($/hr)", "Hours"]].values],
                "equip": [tuple(x) for x in eq[["Equipment", "Number of Equipment", "Equipment Cost ($/hr)", "Hours"]].values],
            }
        )
    return out


# ----------------------------------------------------------- excel import












# ------------------------------------------------------------- session state
ss = st.session_state
if "days" not in ss:
    ss.days = load_csv(DAYS_FILE, DAYS_COLS, empty_days)
if "labor" not in ss:
    ss.labor = load_csv(LABOR_FILE, LABOR_COLS, empty_labor)
if "equip" not in ss:
    ss.equip = load_csv(EQUIP_FILE, EQUIP_COLS, empty_equip)
if "total_miles" not in ss:
    ss.total_miles = load_total_miles()
if "form_v" not in ss:
    ss.form_v = 0
if "eq_rows" not in ss:
    ss.eq_rows = len(DEFAULT_EQUIPMENT)
if "flash" not in ss:
    ss.flash = None
if "upload_v" not in ss:
    ss.upload_v = 0
if "loaded_date" not in ss:
    ss.loaded_date = None
if "prefill_msg" not in ss:
    ss.prefill_msg = None


def store_day(d, tonnage, begin, end, labor_rows, equip_rows):
    """Add a day to the saved tables, replacing any existing rows for that date."""
    day_row = pd.DataFrame([[d, tonnage, begin, end]], columns=DAYS_COLS)
    lab_df = (
        pd.DataFrame([[d, *r] for r in labor_rows], columns=LABOR_COLS)
        if labor_rows else empty_labor()
    )
    eq_df = (
        pd.DataFrame([[d, *r] for r in equip_rows], columns=EQUIP_COLS)
        if equip_rows else empty_equip()
    )
    ss.days = pd.concat([without_date(ss.days, d), day_row], ignore_index=True)
    ss.labor = pd.concat([without_date(ss.labor, d), lab_df], ignore_index=True)
    ss.equip = pd.concat([without_date(ss.equip, d), eq_df], ignore_index=True)


def load_day_into_form(day, set_date=True):
    """Fill the input-sheet widgets from a day record (call before the widgets are drawn).

    set_date=False leaves the Date picker alone (used when the date was just picked).
    """
    ss.form_v += 1
    nv = ss.form_v
    if set_date:
        ss["work_date"] = day["date"]
        ss.loaded_date = day["date"]
        ss.prefill_msg = None
    ss[f"ton_{nv}"] = float(day["tonnage"])
    ss[f"bpm_{nv}"] = float(day["begin"])
    ss[f"epm_{nv}"] = float(day["end"])
    for i, cls in enumerate(DEFAULT_LABOR):
        match = next(
            (r for r in day["labor"] if r[0].strip().lower()[:3] == cls.lower()[:3]), None
        )
        n, wage, hrs = (match[1], match[2], match[3]) if match else (0, 0, 0)
        ss[f"lab_n_{i}_{nv}"] = int(round(n))
        ss[f"lab_w_{i}_{nv}"] = float(wage)
        ss[f"lab_h_{i}_{nv}"] = float(hrs)
    rows = day["equip"]
    ss.eq_rows = max(len(rows), len(DEFAULT_EQUIPMENT))
    for i in range(ss.eq_rows):
        name, n, rate, hrs = rows[i] if i < len(rows) else ("", 0, 0, 0)
        ss[f"eq_name_{i}_{nv}"] = str(name)
        ss[f"eq_n_{i}_{nv}"] = int(round(n))
        ss[f"eq_r_{i}_{nv}"] = float(rate)
        ss[f"eq_h_{i}_{nv}"] = float(hrs)


def prefill_for_date(d):
    """Fill the form from saved data for date d.

    * a saved entry for d  -> load it as-is (so it can be reviewed / edited)
    * otherwise            -> carry forward the most recent saved day's crew, wages and
                              equipment; Begin PM starts at that day's End PM
    Returns a message for the user, or None when nothing has been saved yet.
    """
    records = saved_day_records()  # sorted by date
    if not records:
        return None
    exact = next((r for r in records if r["date"] == d), None)
    if exact:
        load_day_into_form(exact, set_date=False)
        return f"Loaded the saved entry for {d}. Saving will replace it."
    earlier = [r for r in records if r["date"] < d]
    src = earlier[-1] if earlier else records[-1]
    carry = dict(src)
    carry["tonnage"] = 0.0
    carry["begin"] = float(src["end"]) if earlier else 0.0
    carry["end"] = carry["begin"]
    load_day_into_form(carry, set_date=False)
    if earlier:
        return (
            f"Pre-filled crew, wages and equipment from {src['date']}. "
            "Begin PM starts at that day's End PM; enter today's tonnage and End PM."
        )
    return f"Pre-filled crew, wages and equipment from the saved entry for {src['date']}."


# ------------------------------------------------------------ recovery plans panel
def recovery_panel(remaining, pace, labor, equip, last_work, deadline, holidays, days):
    """Compare baseline / overtime / added crew / both and show a recommendation."""
    st.subheader("Recovery plans: compare alternatives")
    try:
        rates = crew_rates(labor, equip, days)
    except ValueError as exc:
        st.warning(str(exc))
        return
    st.caption(
        f"Baseline = the crew logged on {rates['date']} (${rates['labor_per_hr']:,.2f}/hr labor + "
        f"${rates['equip_per_hr']:,.2f}/hr equipment, {rates['std_hours']:g}-hour day) working at the "
        f"pace above. Overtime labor is paid at {OT_PREMIUM:g}x; overtime is capped at "
        f"{MAX_OT_HOURS:g} hours per day. All plans finish the same remaining work."
    )
    c1, c2, c3, c4 = st.columns(4)
    ot_hours = c1.number_input("Overtime hours per day", min_value=0.0, max_value=10.0,
                               value=2.0, step=0.5, key="rp_ot")
    ot_eff = c2.number_input("Productivity of overtime hours (0-1)", min_value=0.0, max_value=1.5,
                             value=0.9, step=0.05, key="rp_oteff")
    add_pct = c3.number_input("Added crew and equipment (%)", min_value=0.0, max_value=200.0,
                              value=25.0, step=5.0, key="rp_add")
    crew_eff = c4.number_input("Productivity of added resources (0-1)", min_value=0.0, max_value=1.5,
                               value=0.8, step=0.05, key="rp_ceff",
                               help="Below 1 reflects lane-closure limits and site congestion.")
    if st.button("Compare plans", type="primary", key="rp_run"):
        ss.compare_on = True
    if not ss.get("compare_on"):
        st.info("Set the inputs above, then click Compare plans.")
        return

    kw = dict(remaining=remaining, pace=pace, labor_per_hr=rates["labor_per_hr"],
              equip_per_hr=rates["equip_per_hr"], std_hours=rates["std_hours"],
              last_work=last_work, deadline=deadline, holidays=holidays, ot_hours=ot_hours,
              ot_eff=ot_eff, crew_add_pct=add_pct, crew_eff=crew_eff)
    try:
        results = evaluate_plans(**kw)
        sens_all = [(lab, sensitivity(kw, p, v)) for lab, (p, v) in SENSITIVITY_OPTIONS.items()]
    except ValueError as exc:
        st.error(str(exc))
        return
    rec = recommend(results, deadline)
    {"error": st.error, "warning": st.warning, "success": st.success}.get(rec["level"], st.info)(rec["text"])

    base = results.iloc[0]
    pref = results[results[COL_PLAN] == rec["preferred"]]
    m1, m2, m3 = st.columns(3)
    m1.metric("Baseline finish", f"{base[COL_FINISH]:%a %b %d}")
    if not pref.empty:
        m2.metric("Preferred plan finish", f"{pref.iloc[0][COL_FINISH]:%a %b %d}")
        m3.metric("Preferred cost vs baseline", f"${pref.iloc[0][COL_COST] - base[COL_COST]:,.0f}")

    show = results.copy()
    for col in (COL_PROD,):
        show[col] = show[col].round(2)
    for col in (COL_COST, "Cost per mile ($)"):
        show[col] = show[col].round(0)
    df_show(show, hide_index=True)

    chart_df = pd.DataFrame({
        "Plan": results[COL_PLAN], "Cost": results[COL_COST], "Days": results[COL_DAYS],
        "Meets deadline": results["Meets deadline"], "Finish": results[COL_FINISH].astype(str),
    })
    color = alt.Color("Meets deadline:N", scale=alt.Scale(
        domain=["Yes", "No", "n/a"], range=["#2e7d32", "#c62828", "#78909c"]))
    pc1, pc2 = st.columns(2)
    with pc1:
        st.markdown("**Total cost to finish the remaining work**")
        chart_show(alt.Chart(chart_df).mark_bar().encode(
            x=alt.X("Plan:N", sort=None, title=None), y=alt.Y("Cost:Q", title="Total cost ($)"),
            color=color, tooltip=["Plan", alt.Tooltip("Cost:Q", format="$,.0f"), "Finish"],
        ).properties(height=320))
    with pc2:
        st.markdown("**Work days needed**")
        chart_show(alt.Chart(chart_df).mark_bar().encode(
            x=alt.X("Plan:N", sort=None, title=None), y=alt.Y("Days:Q", title="Work days"),
            color=color, tooltip=["Plan", "Days", "Finish"],
        ).properties(height=320))

    st.markdown("**Sensitivity: does the recommendation change?**")
    label = st.selectbox("Assumption to vary", list(SENSITIVITY_OPTIONS), key="rp_sens")
    table = dict(sens_all)[label]
    df_show(table, hide_index=True)
    st.write(sensitivity_summary(table, label))

    assumptions = {
        "Remaining lane miles": remaining, "Baseline pace (lane miles/work day)": pace,
        "Latest crew labor ($/hr)": rates["labor_per_hr"], "Latest crew equipment ($/hr)": rates["equip_per_hr"],
        "Standard hours per day": rates["std_hours"], "Overtime hours per day": ot_hours,
        "Overtime wage premium (x)": OT_PREMIUM, "Productivity of overtime hours": ot_eff,
        "Added crew and equipment (%)": add_pct, "Productivity of added resources": crew_eff,
        "Deadline": deadline if deadline is not None else "none", "Last logged work day": last_work,
    }
    st.download_button(
        "Download comparison (Excel)",
        data=build_results_workbook(results, rec, sens_all, assumptions),
        file_name="plan_comparison.xlsx",
        mime=XLSX_MIME,
    )


# ------------------------------------------------------------------- sidebar
with st.sidebar:
    st.header("Project Setup")
    total = st.number_input(
        "Project total lane miles",
        min_value=0.01,
        value=float(ss.total_miles),
        step=0.1,
        format="%.2f",
    )
    if total != ss.total_miles:
        ss.total_miles = total
        save_total_miles(total)
    st.checkbox(
        "Auto-fill input from saved entries",
        value=True,
        key="autofill",
        help="Picking a saved date loads that entry. Picking a new date carries forward "
        "the most recent saved day's crew, wages and equipment.",
    )

    st.caption("Work weeks run Monday-Friday. Weekend dates are not accepted.")
    holiday_text = st.text_input(
        "Non-work days (optional)",
        value="",
        placeholder="2026-11-26, 2026-11-27",
        help="Comma-separated YYYY-MM-DD dates the crew will not work (holidays). "
        "They are skipped in every projection.",
    )
    holidays, bad_holidays = parse_holidays(holiday_text)
    if bad_holidays:
        st.warning(f"Ignored invalid date(s): {', '.join(bad_holidays)}. Use YYYY-MM-DD.")

st.title("Paving Project Tracker")
cal_slot = st.container()

if ss.flash:
    st.success(ss.flash)
    ss.flash = None

# --------------------------------------------------------------- input sheet
st.header("1. Daily Input Sheet")

# ---- Upload a filled input template (same layout as the Excel download)
with st.expander("Upload a filled input template (.xlsx)", expanded=False):
    st.caption(
        "Use the sheet from 'Download this input sheet', filled in. One sheet per day; "
        "the Date, Total Tonnage, Begin PM, End PM, Labor and Equipment tables are read by their labels."
    )
    up = st.file_uploader("Input template", type=["xlsx"], key=f"upload_{ss.upload_v}")
    if up is not None:
        try:
            up_days, up_warn = parse_template(up.getvalue())
        except Exception as exc:
            up_days, up_warn = [], [f"Could not read that file: {exc}"]
        for w in up_warn:
            st.warning(w)
        if not up_days and not up_warn:
            st.warning("No days found in that file.")
        if up_days:
            preview = pd.DataFrame(
                [
                    {
                        "Sheet": x["sheet"],
                        "Date": x["date"],
                        "Total Tonnage": x["tonnage"],
                        "Begin PM": x["begin"],
                        "End PM": x["end"],
                        "Lane Miles": x["end"] - x["begin"],
                        "Labor Cost ($)": sum(n * r * h for _, n, r, h in x["labor"]),
                        "Equipment Cost ($)": sum(n * r * h for _, n, r, h in x["equip"]),
                    }
                    for x in up_days
                ]
            )
            df_show(preview, hide_index=True)
            labels = [f"{x['date']} ({x['sheet']})" for x in up_days]
            pick = st.selectbox("Day to load into the input form", labels)
            ub1, ub2 = st.columns(2)
            if ub1.button(f"Import all {len(up_days)} day(s) into saved data"):
                for x in up_days:
                    store_day(x["date"], x["tonnage"], x["begin"], x["end"], x["labor"], x["equip"])
                persist()
                ss.upload_v += 1
                ss.flash = f"Imported {len(up_days)} day(s) from the template."
                st.rerun()
            if ub2.button("Load selected day into the input form"):
                load_day_into_form(up_days[labels.index(pick)])
                st.success(
                    "Loaded into the input sheet below. Review it, then click Save day. "
                    "(The form has fixed Labor / Operator / Foreman rows; other classifications "
                    "are only kept when you use 'Import all'.)"
                )

top_l, top_r = st.columns(2)
with top_l:
    work_date = st.date_input("Date", value=dt.date.today(), key="work_date")
    is_weekend = work_date.weekday() >= 5
    if is_weekend:
        st.warning("That date is a weekend. Choose a Monday-Friday work day.")

    # When the date changes (or on first load), pre-fill the form from saved data.
    if ss.loaded_date != work_date:
        ss.prefill_msg = prefill_for_date(work_date) if ss.get("autofill", True) else None
        ss.loaded_date = work_date
    if ss.prefill_msg:
        st.info(ss.prefill_msg)
    elif not ss.days.empty and work_date in set(date_series(ss.days)):
        st.info("A saved entry already exists for this date. Saving will replace it.")

    if st.button("Clear form"):
        ss.form_v += 1
        ss.eq_rows = len(DEFAULT_EQUIPMENT)
        ss.prefill_msg = None
        st.rerun()

v = ss.form_v  # read after any pre-fill, which switches to a fresh set of widget keys

with top_r:
    tonnage = st.number_input("Total Tonnage", min_value=0.0, step=10.0, format="%.2f", key=f"ton_{v}")
    begin_pm = st.number_input("Begin PM", min_value=0.0, step=0.1, format="%.2f", key=f"bpm_{v}")
    end_pm = st.number_input("End PM", min_value=0.0, step=0.1, format="%.2f", key=f"epm_{v}")
    lane_miles = end_pm - begin_pm
    st.caption(f"Lane miles done (End PM - Begin PM): **{lane_miles:,.2f}**")

W = [2, 2, 2, 2, 2]

# ---- Labor table
st.subheader("Labor")
for col, text in zip(st.columns(W), ["Classification", "Number of worker", "Wage ($/hr)", "Hour", "Cost ($)"]):
    col.markdown(f"**{text}**")

labor_rows, labor_total = [], 0.0
for i, name in enumerate(DEFAULT_LABOR):
    c = st.columns(W)
    c[0].text_input(f"Classification {i}", value=name, disabled=True, label_visibility="collapsed")
    n = c[1].number_input(f"Workers {i}", min_value=0, step=1, key=f"lab_n_{i}_{v}", label_visibility="collapsed")
    wage = c[2].number_input(f"Wage {i}", min_value=0.0, step=1.0, format="%.2f", key=f"lab_w_{i}_{v}", label_visibility="collapsed")
    hrs = c[3].number_input(f"Labor hours {i}", min_value=0.0, step=0.5, key=f"lab_h_{i}_{v}", label_visibility="collapsed")
    cost = n * wage * hrs
    c[4].text_input(f"Labor cost {i}", value=f"${cost:,.2f}", disabled=True, label_visibility="collapsed")
    labor_rows.append((name, n, wage, hrs))
    labor_total += cost

# ---- Equipment table
st.subheader("Equipment")
for col, text in zip(st.columns(W), ["Equipment", "Number of equipment", "Equipment Cost ($/hr)", "Hour", "Cost ($)"]):
    col.markdown(f"**{text}**")

equip_rows, equip_total = [], 0.0
for i in range(ss.eq_rows):
    c = st.columns(W)
    default_name = DEFAULT_EQUIPMENT[i] if i < len(DEFAULT_EQUIPMENT) else ""
    name = c[0].text_input(f"Equipment name {i}", value=default_name, key=f"eq_name_{i}_{v}", label_visibility="collapsed")
    n = c[1].number_input(f"Equipment count {i}", min_value=0, step=1, key=f"eq_n_{i}_{v}", label_visibility="collapsed")
    rate = c[2].number_input(f"Equipment rate {i}", min_value=0.0, step=5.0, format="%.2f", key=f"eq_r_{i}_{v}", label_visibility="collapsed")
    hrs = c[3].number_input(f"Equipment hours {i}", min_value=0.0, step=0.5, key=f"eq_h_{i}_{v}", label_visibility="collapsed")
    cost = n * rate * hrs
    c[4].text_input(f"Equipment cost {i}", value=f"${cost:,.2f}", disabled=True, label_visibility="collapsed")
    equip_rows.append((name.strip(), n, rate, hrs))
    equip_total += cost

b1, b2, _ = st.columns([1, 1, 4])
if b1.button("Add equipment row"):
    ss.eq_rows += 1
    st.rerun()
if b2.button("Remove last row", disabled=ss.eq_rows <= 1):
    ss.eq_rows -= 1
    st.rerun()

t1, t2, t3 = st.columns(3)
t1.metric("Labor cost", f"${labor_total:,.2f}")
t2.metric("Equipment cost", f"${equip_total:,.2f}")
t3.metric("Total daily cost", f"${labor_total + equip_total:,.2f}")

# ---- Save / download
named_equip = [r for r in equip_rows if r[0]]
current_day = {
    "date": work_date,
    "tonnage": tonnage,
    "begin": begin_pm,
    "end": end_pm,
    "labor": labor_rows,
    "equip": named_equip,
}

a1, a2, a3 = st.columns([1, 1.4, 1.4])
save_clicked = a1.button("Save day", type="primary", disabled=is_weekend)
a2.download_button(
    "Download this input sheet (Excel)",
    data=build_workbook([current_day]),
    file_name=f"input_sheet_{work_date}.xlsx",
    mime=XLSX_MIME,
)
records = saved_day_records()
a3.download_button(
    "Download all saved days (Excel)",
    data=build_workbook(records) if records else b"",
    file_name="input_sheets_all_days.xlsx",
    mime=XLSX_MIME,
    disabled=not records,
)

if save_clicked:
    if end_pm < begin_pm:
        st.error("End PM must be greater than or equal to Begin PM.")
    else:
        d = work_date
        store_day(d, tonnage, begin_pm, end_pm, labor_rows, named_equip)
        persist()
        ss.prefill_msg = None  # the form keeps what you just saved
        ss.flash = f"Saved {d}. Lane miles done: {lane_miles:,.2f}."
        st.rerun()

# ------------------------------------------------------------- saved data
with st.expander("Saved data (edit or delete rows, then Save)"):
    st.markdown("**Days**")
    ed_days = df_edit(
        ss.days, num_rows="dynamic", key="ed_days",
        column_config={"Date": st.column_config.DateColumn("Date", format="YYYY-MM-DD")},
    )
    st.markdown("**Labor**")
    ed_labor = df_edit(
        ss.labor, num_rows="dynamic", key="ed_labor",
        column_config={"Date": st.column_config.DateColumn("Date", format="YYYY-MM-DD")},
    )
    st.markdown("**Equipment**")
    ed_equip = df_edit(
        ss.equip, num_rows="dynamic", key="ed_equip",
        column_config={"Date": st.column_config.DateColumn("Date", format="YYYY-MM-DD")},
    )
    if st.button("Save table changes"):
        ss.days = ed_days.reset_index(drop=True)
        ss.labor = ed_labor.reset_index(drop=True)
        ss.equip = ed_equip.reset_index(drop=True)
        persist()
        st.rerun()

days = clean_days(ss.days)
labor = clean_labor(ss.labor)
equip = clean_equip(ss.equip)

if days.empty and labor.empty and equip.empty:
    st.info("Save your first day to see the weekly summary and charts.")
    st.stop()

all_dates = pd.concat([days["Date"], labor["Date"], equip["Date"]])
first = all_dates.min()
first_monday = first - pd.to_timedelta(first.weekday(), unit="D")
days = add_week(days, first_monday)
labor = add_week(labor, first_monday)
equip = add_week(equip, first_monday)

# ------------------------------------------------------------ weekly summary
st.header("2. Weekly Summary (5-day work weeks)")
weekly = weekly_table(days, labor, equip)
df_show(weekly.drop(columns="Week No"), hide_index=True)

with st.expander("Daily detail"):
    if days.empty:
        st.write("No saved days yet.")
    else:
        detail = days[["Date", "Week", "Total Tonnage", "Begin PM", "End PM", "Lane Miles Done"]].copy()
        lc = labor.groupby("Date")["Cost ($)"].sum() if not labor.empty else pd.Series(dtype=float)
        ec = equip.groupby("Date")["Cost ($)"].sum() if not equip.empty else pd.Series(dtype=float)
        detail["Labor Cost ($)"] = detail["Date"].map(lc).fillna(0)
        detail["Equipment Cost ($)"] = detail["Date"].map(ec).fillna(0)
        detail["Total Cost ($)"] = detail["Labor Cost ($)"] + detail["Equipment Cost ($)"]
        detail["Date"] = detail["Date"].dt.date
        df_show(detail, hide_index=True)

# ------------------------------------------------------------------- output
completed = float(days["Lane Miles Done"].sum()) if not days.empty else 0.0
total_miles = float(ss.total_miles)
remaining = max(total_miles - completed, 0.0)
pct = min(completed / total_miles * 100, 100.0)
tot_labor = float(labor["Cost ($)"].sum()) if not labor.empty else 0.0
tot_equip = float(equip["Cost ($)"].sum()) if not equip.empty else 0.0

st.header("3. Output")
m1, m2, m3, m4 = st.columns(4)
m1.metric("Lane miles done (End PM - Begin PM)", f"{completed:,.2f}")
m2.metric("Project total miles", f"{total_miles:,.2f}")
m3.metric("Remaining miles", f"{remaining:,.2f}")
m4.metric("Complete", f"{pct:.1f}%")
n1, n2, n3 = st.columns(3)
n1.metric("Total labor cost", f"${tot_labor:,.2f}")
n2.metric("Total equipment cost", f"${tot_equip:,.2f}")
n3.metric("Total cost", f"${tot_labor + tot_equip:,.2f}")
if completed > total_miles:
    st.warning("Completed miles exceed the project total miles.")
data_checks = validate_days(days, holidays)
if data_checks:
    with st.expander(f"Data checks ({len(data_checks)})", expanded=True):
        for msg in data_checks:
            {"error": st.error, "warning": st.warning}.get(msg["level"], st.info)(msg["text"])

# ------------------------------------------------- projected completion
proj_date, deadline = None, None
st.subheader("Projected completion (5-day work week)")
daily_miles = (
    days.groupby("Date")["Lane Miles Done"].sum().sort_index()
    if not days.empty
    else pd.Series(dtype=float)
)
pace_basis = st.radio(
    "Pace based on",
    ["All logged work days", "Most recent 5 work days"],
    horizontal=True,
    key="pace_basis",
)
if daily_miles.empty:
    st.info("Save at least one day of production to project a completion date.")
elif remaining <= 0:
    st.success("Project complete: lane miles done meet or exceed the project total.")
else:
    pace_days = select_pace_days(daily_miles, pace_basis)
    pace = float(pace_days.mean())  # lane miles per logged work day
    last_work = daily_miles.index.max().date()
    if pace <= 0:
        st.warning(
            "The selected work days show no progress, so a completion date can't be projected yet."
        )
    else:
        # Count only Monday-Friday (minus any listed non-work days), starting after the last logged day
        work_days_left, proj_date = project_finish(remaining, pace, last_work, holidays)

        p1, p2, p3, p4 = st.columns(4)
        p1.metric("Projected completion date", f"{proj_date:%a %b %d, %Y}")
        p2.metric("Work days remaining", f"{work_days_left}")
        p3.metric("Work weeks remaining", f"{work_days_left / 5:.1f}")
        p4.metric("Pace (lane miles / work day)", f"{pace:,.2f}")
        st.caption(
            f"Based on the average of {len(pace_days)} logged work day(s). Counts Monday-Friday only "
            f"(no weather delays; holidays only if listed in the sidebar) and starts after the last logged day, "
            f"{last_work:%b %d, %Y}. {remaining:,.2f} miles remain."
        )
        # ---- Deadline check (optional)
        st.markdown("**Deadline check**")
        deadline = st.date_input(
            "Deadline (leave empty to skip this check)", value=None, key="deadline"
        )
        if deadline is None:
            st.info("No deadline set, so the deadline check is not calculated.")
        elif deadline.weekday() >= 5:
            st.warning("The deadline falls on a weekend. Choose a Monday-Friday date.")
        else:
            plan = deadline_plan(remaining, last_work, deadline, holidays)
            if plan["days_left"] == 0:
                st.error("The deadline is on or before the last logged work day.")
            else:
                d1, d2 = st.columns(2)
                d1.metric("Work days until deadline", f"{plan['days_left']}")
                d2.metric("Required PM per day", f"{plan['required']:,.2f}")
                st.caption(
                    "Average PM per day needed from the next work day through the deadline. "
                    "Mon-Fri only, no holidays."
                )

if proj_date is not None:
    recovery_panel(remaining, pace, labor, equip, last_work, deadline, holidays, days)

# ------------------------------------------------------------------- charts
left, right = st.columns(2)

with left:
    st.subheader("Miles completed per week")
    bar = (
        alt.Chart(weekly[["Week No", "Week", "Lane Miles Done"]])
        .mark_bar()
        .encode(
            x=alt.X("Week:N", sort=alt.EncodingSortField("Week No"), title="Week"),
            y=alt.Y("Lane Miles Done:Q", title="Miles complete"),
            tooltip=["Week", alt.Tooltip("Lane Miles Done:Q", format=".2f")],
        )
        .properties(height=380)
    )
    labels = bar.mark_text(dy=-6).encode(text=alt.Text("Lane Miles Done:Q", format=".2f"))
    chart_show(bar + labels)

with right:
    st.subheader("Completion progress")
    pie_df = pd.DataFrame(
        {"Status": ["Completed", "Remaining"], "Miles": [min(completed, total_miles), remaining]}
    )
    pie_df["Percent"] = pie_df["Miles"] / total_miles * 100
    pie_df["Label"] = [f"{p:.1f}%" if m > 0 else "" for p, m in zip(pie_df["Percent"], pie_df["Miles"])]

    pie_base = alt.Chart(pie_df).encode(theta=alt.Theta("Miles:Q", stack=True))
    pie_arc = pie_base.mark_arc(outerRadius=140).encode(
        color=alt.Color(
            "Status:N",
            scale=alt.Scale(domain=["Completed", "Remaining"], range=["#2e7d32", "#cfd8dc"]),
        ),
        tooltip=[
            "Status",
            alt.Tooltip("Miles:Q", format=".2f"),
            alt.Tooltip("Percent:Q", format=".1f", title="Percent (%)"),
        ],
    )
    pie_text = pie_base.mark_text(radius=100, size=22, fontWeight="bold").encode(
        text="Label:N",
        color=alt.condition("datum.Status == 'Completed'", alt.value("white"), alt.value("#263238")),
    )
    chart_show((pie_arc + pie_text).properties(height=380))
    st.caption(f"{completed:,.2f} of {total_miles:,.2f} miles complete ({pct:.1f}%)")

# ------------------------------------------------------------- daily cost
st.header("4. Daily Cost Tracking")
day_lab = labor.groupby("Date")["Cost ($)"].sum() if not labor.empty else pd.Series(dtype=float)
day_eq = equip.groupby("Date")["Cost ($)"].sum() if not equip.empty else pd.Series(dtype=float)
cost_dates = pd.to_datetime(sorted(set(day_lab.index) | set(day_eq.index)))

if len(cost_dates) == 0:
    st.info("No cost data yet.")
else:
    daily_cost = pd.DataFrame(
        {
            "Date": cost_dates,
            "Labor": day_lab.reindex(cost_dates).fillna(0).values,
            "Equipment": day_eq.reindex(cost_dates).fillna(0).values,
        }
    )
    daily_cost["Total"] = daily_cost["Labor"] + daily_cost["Equipment"]
    daily_cost["Cumulative"] = daily_cost["Total"].cumsum()
    daily_cost["Day"] = daily_cost["Date"].dt.strftime("%m/%d/%y")
    day_order = daily_cost["Day"].tolist()

    k1, k2, k3 = st.columns(3)
    k1.metric("Average daily cost", f"${daily_cost['Total'].mean():,.2f}")
    peak = daily_cost.loc[daily_cost["Total"].idxmax()]
    k2.metric(f"Highest day ({peak['Day']})", f"${peak['Total']:,.2f}")
    k3.metric("Cumulative cost", f"${daily_cost['Cumulative'].iloc[-1]:,.2f}")

    cl, cr = st.columns(2)
    with cl:
        st.subheader("Daily cost (labor + equipment)")
        long_cost = daily_cost.melt(
            id_vars=["Day", "Total"],
            value_vars=["Labor", "Equipment"],
            var_name="Type",
            value_name="Cost",
        )
        cost_bar = (
            alt.Chart(long_cost)
            .mark_bar()
            .encode(
                x=alt.X("Day:N", sort=day_order, title="Work day"),
                y=alt.Y("Cost:Q", title="Cost ($)", stack="zero"),
                color=alt.Color(
                    "Type:N",
                    scale=alt.Scale(domain=["Labor", "Equipment"], range=["#1565c0", "#ef6c00"]),
                ),
                tooltip=[
                    "Day",
                    "Type",
                    alt.Tooltip("Cost:Q", format="$,.2f"),
                    alt.Tooltip("Total:Q", format="$,.2f", title="Day total"),
                ],
            )
            .properties(height=380)
        )
        chart_show(cost_bar)

    with cr:
        st.subheader("Cumulative cost")
        line = (
            alt.Chart(daily_cost)
            .mark_line(point=True)
            .encode(
                x=alt.X("Day:N", sort=day_order, title="Work day"),
                y=alt.Y("Cumulative:Q", title="Cumulative cost ($)"),
                tooltip=[
                    "Day",
                    alt.Tooltip("Total:Q", format="$,.2f", title="Day total"),
                    alt.Tooltip("Cumulative:Q", format="$,.2f"),
                ],
            )
            .properties(height=380)
        )
        chart_show(line)

# ------------------------------------------------------------- tonnage tracking
st.header("5. Tonnage Tracking")
if days.empty:
    st.info("No tonnage data yet.")
else:
    daily_ton = (
        days.groupby("Date", as_index=False)["Total Tonnage"].sum().sort_values("Date")
    )
    daily_ton["Cumulative Tonnage"] = daily_ton["Total Tonnage"].cumsum()
    daily_ton["Day"] = daily_ton["Date"].dt.strftime("%m/%d/%y")
    ton_order = daily_ton["Day"].tolist()

    tk1, tk2, tk3 = st.columns(3)
    tk1.metric("Average daily tonnage", f"{daily_ton['Total Tonnage'].mean():,.2f}")
    ton_peak = daily_ton.loc[daily_ton["Total Tonnage"].idxmax()]
    tk2.metric(f"Highest day ({ton_peak['Day']})", f"{ton_peak['Total Tonnage']:,.2f}")
    tk3.metric("Cumulative tonnage", f"{daily_ton['Cumulative Tonnage'].iloc[-1]:,.2f}")

    ton_table = daily_ton[["Date", "Total Tonnage", "Cumulative Tonnage"]].copy()
    ton_table["Date"] = ton_table["Date"].dt.date
    df_show(
        ton_table,
        hide_index=True,
        column_config={
            "Total Tonnage": st.column_config.NumberColumn("Daily Tonnage", format="%.2f"),
            "Cumulative Tonnage": st.column_config.NumberColumn("Cumulative Tonnage", format="%.2f"),
        },
    )

    tl, tr = st.columns(2)
    with tl:
        st.subheader("Daily tonnage")
        ton_bar = (
            alt.Chart(daily_ton)
            .mark_bar(color="#455a64")
            .encode(
                x=alt.X("Day:N", sort=ton_order, title="Work day"),
                y=alt.Y("Total Tonnage:Q", title="Tons"),
                tooltip=["Day", alt.Tooltip("Total Tonnage:Q", format=",.2f", title="Tons")],
            )
            .properties(height=380)
        )
        chart_show(ton_bar)

    with tr:
        st.subheader("Cumulative tonnage")
        ton_line = (
            alt.Chart(daily_ton)
            .mark_line(point=True, color="#455a64")
            .encode(
                x=alt.X("Day:N", sort=ton_order, title="Work day"),
                y=alt.Y("Cumulative Tonnage:Q", title="Cumulative tons"),
                tooltip=[
                    "Day",
                    alt.Tooltip("Total Tonnage:Q", format=",.2f", title="Day total"),
                    alt.Tooltip("Cumulative Tonnage:Q", format=",.2f", title="Cumulative"),
                ],
            )
            .properties(height=380)
        )
        chart_show(ton_line)

# ------------------------------------------------------------- calendar (shown at top of page)
with cal_slot:
    st.subheader("Calendar")
    st.markdown(
        calendar_html(set(days["Date"].dt.date), proj_date, deadline),
        unsafe_allow_html=True,
    )
    st.markdown(
        "<span style='color:#1565c0'>&#9632;</span> Report logged &nbsp;&nbsp; "
        "<span style='color:#2e7d32'>&#9632;</span> Projected completion &nbsp;&nbsp; "
        "<span style='color:#c62828'>&#9632;</span> Deadline",
        unsafe_allow_html=True,
    )
