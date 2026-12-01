"""Calculation engine for the Paving Project Tracker (no Streamlit code in this file).

app.py draws the screen; every formula, projection, plan comparison, check and
Excel writer lives here so it can be tested on its own (see test_checks.py).

Credit: the cleaning, weekly-summary, deadline, calendar and Excel read/write
functions are the tracker code from Project 1 / the earlier app versions, moved
here unchanged except where noted. Recovery-plan comparison, sensitivity,
validation and results export are new for Term Project #2.
"""
import datetime as dt
import io
import math

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

WEEKMASK = "1111100"      # Monday-Friday work weeks
OT_PREMIUM = 1.5          # overtime labor is paid at 1.5 x the regular wage
MAX_OT_HOURS = 4.0        # overtime cap used by the recovery plans (hours/day)

# ---- column names used by the plan comparison table
COL_PLAN, COL_PROD, COL_OT = "Plan", "Production (mi/day)", "OT (h/day)"
COL_DAYS, COL_FINISH = "Work days", "Finish date"
COL_COST, COL_CPM = "Total cost ($)", "Cost per mile ($)"
COL_MEETS, COL_VS = "Meets deadline", "Work days vs deadline"


THIN = Side(style="thin", color="999999")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEADER_FILL = PatternFill("solid", fgColor="D9D9D9")
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")
BOLD = Font(bold=True)
MONEY = '"$"#,##0.00'
MIN_EQUIP_ROWS = 10


def _numeric(out, cols):
    for c in cols:
        out[c] = pd.to_numeric(out[c], errors="coerce").fillna(0)


def clean_days(df):
    out = df[df["Date"].notna()].copy()
    _numeric(out, ["Total Tonnage", "Begin PM", "End PM"])
    out["Date"] = pd.to_datetime(out["Date"])
    out["Lane Miles Done"] = out["End PM"] - out["Begin PM"]
    return out


def clean_labor(df):
    out = df[df["Date"].notna()].copy()
    _numeric(out, ["Number of Workers", "Wage ($/hr)", "Hours"])
    out["Date"] = pd.to_datetime(out["Date"])
    out["Cost ($)"] = out["Number of Workers"] * out["Wage ($/hr)"] * out["Hours"]
    out["Worker-Hours"] = out["Number of Workers"] * out["Hours"]
    return out


def clean_equip(df):
    out = df[df["Date"].notna()].copy()
    _numeric(out, ["Number of Equipment", "Equipment Cost ($/hr)", "Hours"])
    out["Date"] = pd.to_datetime(out["Date"])
    out["Cost ($)"] = out["Number of Equipment"] * out["Equipment Cost ($/hr)"] * out["Hours"]
    out["Equipment-Hours"] = out["Number of Equipment"] * out["Hours"]
    return out


def add_week(df, first_monday):
    """Monday-Friday work weeks, numbered from the project's first week."""
    out = df.copy()
    if out.empty:
        out["Week Start"] = pd.Series(dtype="datetime64[ns]")
        out["Week No"] = pd.Series(dtype="int64")
        out["Week"] = pd.Series(dtype="object")
        return out
    out["Week Start"] = out["Date"] - pd.to_timedelta(out["Date"].dt.weekday, unit="D")
    out["Week No"] = ((out["Week Start"] - first_monday).dt.days // 7) + 1
    out["Week"] = [f"Wk {int(n)} ({s:%b %d})" for n, s in zip(out["Week No"], out["Week Start"])]
    return out


def _agg(df, spec):
    if df.empty:
        cols = {"Week No": pd.Series(dtype="int64"), "Week": pd.Series(dtype="object")}
        cols.update({k: pd.Series(dtype="float") for k in spec})
        return pd.DataFrame(cols)
    return df.groupby(["Week No", "Week"], as_index=False).agg(**spec)


def weekly_table(days, labor, equip):
    frames = [f[["Week No", "Week"]] for f in (days, labor, equip) if not f.empty]
    out = pd.concat(frames).drop_duplicates().sort_values("Week No").reset_index(drop=True)
    parts = [
        _agg(days, {"Work Days": ("Date", "nunique"),
                    "HMA Tonnage": ("Total Tonnage", "sum"),
                    "Lane Miles Done": ("Lane Miles Done", "sum")}),
        _agg(labor, {"Worker-Hours": ("Worker-Hours", "sum"),
                     "Labor Cost ($)": ("Cost ($)", "sum")}),
        _agg(equip, {"Equipment-Hours": ("Equipment-Hours", "sum"),
                     "Equipment Cost ($)": ("Cost ($)", "sum")}),
    ]
    for p in parts:
        out = out.merge(p, on=["Week No", "Week"], how="left")
    out = out.fillna(0)
    out["Total Cost ($)"] = out["Labor Cost ($)"] + out["Equipment Cost ($)"]
    return out


def deadline_plan(remaining, last_work, deadline, holidays=()):
    """Work days left and the average PM per day needed to hit `deadline`."""
    if deadline is None:
        return None
    one_day = dt.timedelta(days=1)
    days_left = max(
        int(np.busday_count(last_work + one_day, deadline + one_day,
                            weekmask=WEEKMASK, holidays=list(holidays))), 0
    )
    required = remaining / days_left if days_left else None
    return {"days_left": days_left, "required": required}


def calendar_html(report_dates, completion, deadline):
    """Month grids: report days blue, projected completion green, deadline red."""
    import calendar

    marks = {d: "#1565c0" for d in report_dates}          # blue
    if completion is not None:
        marks[completion] = "#2e7d32"                      # green
    if deadline is not None:
        marks[deadline] = "#c62828"                        # red (wins if dates overlap)

    anchor = list(report_dates) + [d for d in (completion, deadline) if d is not None]
    if not anchor:
        return ""
    first, last = min(anchor), max(anchor)

    months, y, m = [], first.year, first.month
    while (y, m) <= (last.year, last.month):
        months.append((y, m))
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)

    cell = "width:36px;height:30px;text-align:center;vertical-align:middle;padding:0;border:none;"
    cal = calendar.Calendar(firstweekday=0)  # weeks start on Monday
    blocks = []
    for y, m in months:
        head = "".join(
            f"<th style='{cell}font-weight:500;opacity:.6'>{n}</th>" for n in "MTWTFSS"
        )
        body = ""
        for week in cal.monthdatescalendar(y, m):
            body += "<tr>"
            for d in week:
                if d.month != m:
                    body += f"<td style='{cell}'></td>"
                elif d in marks:
                    body += (
                        f"<td style='{cell}'><div style='background:{marks[d]};color:white;"
                        f"border-radius:6px;margin:1px;line-height:28px;font-weight:600'>{d.day}</div></td>"
                    )
                else:
                    dim = "opacity:.45;" if d.weekday() >= 5 else ""
                    body += f"<td style='{cell}{dim}'>{d.day}</td>"
            body += "</tr>"
        blocks.append(
            "<div style='display:inline-block;vertical-align:top;margin:0 24px 16px 0'>"
            f"<div style='font-weight:600;margin-bottom:4px'>{calendar.month_name[m]} {y}</div>"
            f"<table style='border-collapse:collapse;border:none'><tr>{head}</tr>{body}</table></div>"
        )
    return "".join(blocks)


def _header(ws, row, labels):
    for col, text in enumerate(labels, start=1):
        c = ws.cell(row=row, column=col, value=text)
        c.font = BOLD
        c.fill = HEADER_FILL
        c.border = BORDER
        c.alignment = Alignment(horizontal="center", wrap_text=True)


def _input(ws, row, col, value, fmt=None):
    c = ws.cell(row=row, column=col, value=value)
    c.fill = INPUT_FILL
    c.border = BORDER
    if fmt:
        c.number_format = fmt
    return c


def write_day_sheet(ws, day):
    """day = dict(date, tonnage, begin, end, labor=[(name,n,wage,hrs)], equip=[(name,n,rate,hrs)])"""
    ws["A1"], ws["A1"].font = "Date", BOLD
    _input(ws, 1, 2, day["date"], "mm/dd/yyyy")
    ws["D1"], ws["D1"].font = "Total Tonnage", BOLD
    _input(ws, 1, 5, day["tonnage"], "#,##0.00")
    ws["D3"], ws["D3"].font = "Begin PM", BOLD
    _input(ws, 3, 5, day["begin"], "0.00")
    ws["D4"], ws["D4"].font = "End PM", BOLD
    _input(ws, 4, 5, day["end"], "0.00")
    ws["D5"], ws["D5"].font = "Lane Miles Done", BOLD
    c = ws["E5"]
    c.value, c.border, c.number_format = "=E4-E3", BORDER, "0.00"

    # Labor table
    r0 = 7
    _header(ws, r0, ["Classification", "Number of worker", "Wage ($/hr)", "Hour", "Cost($)"])
    labor = list(day["labor"])
    for i, (name, n, wage, hrs) in enumerate(labor):
        r = r0 + 1 + i
        ws.cell(row=r, column=1, value=name).border = BORDER
        _input(ws, r, 2, n)
        _input(ws, r, 3, wage, MONEY)
        _input(ws, r, 4, hrs, "0.0#")
        cc = ws.cell(row=r, column=5, value=f"=B{r}*C{r}*D{r}")
        cc.border, cc.number_format = BORDER, MONEY
    l_first, l_last = r0 + 1, r0 + len(labor)
    l_tot = l_last + 1
    ws.cell(row=l_tot, column=1, value="Total labor").font = BOLD
    c = ws.cell(row=l_tot, column=5, value=f"=SUM(E{l_first}:E{l_last})")
    c.font, c.border, c.number_format = BOLD, BORDER, MONEY

    # Equipment table
    e0 = l_tot + 3
    _header(ws, e0, ["Equipment", "Number of equipment", "Equipment Cost ($/hr)", "Hour", "Cost($)"])
    equip = list(day["equip"])
    n_rows = max(len(equip), MIN_EQUIP_ROWS)
    for i in range(n_rows):
        r = e0 + 1 + i
        name, n, rate, hrs = equip[i] if i < len(equip) else (None, None, None, None)
        _input(ws, r, 1, name)
        _input(ws, r, 2, n)
        _input(ws, r, 3, rate, MONEY)
        _input(ws, r, 4, hrs, "0.0#")
        cc = ws.cell(row=r, column=5, value=f"=B{r}*C{r}*D{r}")
        cc.border, cc.number_format = BORDER, MONEY
    e_first, e_last = e0 + 1, e0 + n_rows
    e_tot = e_last + 1
    ws.cell(row=e_tot, column=1, value="Total equipment").font = BOLD
    c = ws.cell(row=e_tot, column=5, value=f"=SUM(E{e_first}:E{e_last})")
    c.font, c.border, c.number_format = BOLD, BORDER, MONEY

    g = e_tot + 2
    ws.cell(row=g, column=1, value="Total daily cost").font = BOLD
    c = ws.cell(row=g, column=5, value=f"=E{l_tot}+E{e_tot}")
    c.font, c.border, c.number_format = BOLD, BORDER, MONEY

    for col, w in zip("ABCDE", (22, 20, 24, 16, 16)):
        ws.column_dimensions[col].width = w


def build_workbook(days) -> bytes:
    wb = Workbook()
    wb.remove(wb.active)
    used = set()
    for day in days:
        base = f"{day['date']:%Y-%m-%d}"
        name, k = base, 2
        while name in used:
            name, k = f"{base} ({k})", k + 1
        used.add(name)
        write_day_sheet(wb.create_sheet(title=name), day)
    add_notes_sheet(wb)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _num(x):
    if x is None:
        return 0.0
    if isinstance(x, (int, float)):
        return float(x)
    try:
        return float(str(x).replace("$", "").replace(",", "").strip() or 0)
    except ValueError:
        return 0.0


def _right_of(ws, label):
    """Value of the first non-empty cell to the right of a cell whose text equals `label`."""
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.strip().lower() == label:
                for k in range(c.column + 1, c.column + 9):
                    val = ws.cell(row=c.row, column=k).value
                    if val is not None and val != "":
                        return val
    return None


def _find_header(ws, first_label):
    """(row, col) of a table header cell, e.g. 'Classification' followed by 'Number of ...'."""
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.strip().lower() == first_label:
                nxt = ws.cell(row=c.row, column=c.column + 1).value
                if isinstance(nxt, str) and nxt.strip().lower().startswith("number"):
                    return c.row, c.column
    return None


def _header_cols(ws, row, c0):
    cols = {}
    for col in range(c0, c0 + 8):
        h = ws.cell(row=row, column=col).value
        if not isinstance(h, str):
            continue
        t = h.strip().lower()
        if t.startswith("number"):
            cols["n"] = col
        elif "/hr" in t:
            cols["rate"] = col
        elif t.startswith("hour"):
            cols["hrs"] = col
    return cols


def _read_rows(ws, start_row, c0, cols, stop_row=None):
    rows = []
    for r in range(start_row, ws.max_row + 1):
        if stop_row is not None and r >= stop_row:
            break
        name = ws.cell(row=r, column=c0).value
        if isinstance(name, str) and name.strip().lower().startswith("total"):
            break
        if name is None or str(name).strip() == "":
            continue
        rows.append(
            (
                str(name).strip(),
                _num(ws.cell(row=r, column=cols["n"]).value),
                _num(ws.cell(row=r, column=cols["rate"]).value),
                _num(ws.cell(row=r, column=cols["hrs"]).value),
            )
        )
    return rows


def parse_template(data: bytes):
    """Read a filled input template (one sheet per day). Returns (days, warnings)."""
    wb = load_workbook(io.BytesIO(data), data_only=True)
    found, warnings = {}, []
    for ws in wb.worksheets:
        if ws.title.strip().lower() == "notes":
            continue  # documentation sheet, not a day
        raw_date = _right_of(ws, "date")
        ts = pd.to_datetime(raw_date, errors="coerce") if raw_date is not None else pd.NaT
        if pd.isna(ts):
            warnings.append(f"Sheet '{ws.title}' skipped: no valid date next to the 'Date' label.")
            continue
        d = ts.date()
        tonnage = _num(_right_of(ws, "total tonnage"))
        begin = _num(_right_of(ws, "begin pm"))
        end = _num(_right_of(ws, "end pm"))

        lh = _find_header(ws, "classification")
        eh = _find_header(ws, "equipment")
        labor, equip = [], []
        if lh:
            cols = _header_cols(ws, *lh)
            if {"n", "rate", "hrs"} <= cols.keys():
                stop = eh[0] if eh and eh[0] > lh[0] else None
                labor = _read_rows(ws, lh[0] + 1, lh[1], cols, stop)
        if eh:
            cols = _header_cols(ws, *eh)
            if {"n", "rate", "hrs"} <= cols.keys():
                equip = _read_rows(ws, eh[0] + 1, eh[1], cols)

        if d.weekday() >= 5:
            warnings.append(f"Sheet '{ws.title}' skipped: {d} is a weekend.")
            continue
        if end < begin:
            warnings.append(f"Sheet '{ws.title}' skipped: End PM is less than Begin PM.")
            continue
        if d in found:
            warnings.append(f"Date {d} appears on more than one sheet; using '{ws.title}'.")
        found[d] = {
            "sheet": ws.title, "date": d, "tonnage": tonnage, "begin": begin,
            "end": end, "labor": labor, "equip": equip,
        }
    return [found[k] for k in sorted(found)], warnings


# =====================================================================
# NEW FOR TERM PROJECT #2
# =====================================================================

# ------------------------------------------------------- pace and finish date
def parse_holidays(text):
    """'2026-11-26, 2026-11-27' -> ([date, date], [bad tokens]). Blank text is fine."""
    good, bad = [], []
    for tok in str(text or "").replace(";", ",").split(","):
        tok = tok.strip()
        if not tok:
            continue
        ts = pd.to_datetime(tok, errors="coerce")
        (bad if pd.isna(ts) else good).append(tok if pd.isna(ts) else ts.date())
    return good, bad


def select_pace_days(daily_miles, basis):
    """Daily lane miles used for the pace: all logged days, or the last 5 logged days."""
    return daily_miles if basis == "All logged work days" else daily_miles.tail(5)


def project_finish(remaining, pace, last_work, holidays=()):
    """(work days left, finish date): ceil(remaining / pace) work days after last_work."""
    if pace <= 0:
        raise ValueError("Pace must be greater than zero to project a finish date.")
    work_days_left = int(math.ceil(remaining / pace - 1e-9))
    finish = np.busday_offset(last_work, work_days_left, roll="forward",
                              weekmask=WEEKMASK, holidays=list(holidays))
    return work_days_left, pd.Timestamp(finish).date()


# ----------------------------------------------------------- crew cost rates
def crew_rates(labor, equip, days=None):
    """Hourly cost of the crew on the most recent logged day (cleaned labor / equip tables).

    If `days` is given, only labor/equipment rows whose date has a saved day record are used,
    so leftover rows from a deleted day cannot become the baseline crew.

    Returns dict(date, labor_per_hr, equip_per_hr, std_hours).
    """
    if days is not None and not days.empty:
        valid = set(pd.to_datetime(days["Date"]).dt.normalize())
        labor = labor[labor["Date"].dt.normalize().isin(valid)]
        equip = equip[equip["Date"].dt.normalize().isin(valid)]
    dates = [t["Date"].max() for t in (labor, equip) if not t.empty]
    if not dates:
        raise ValueError("Save at least one day with labor and equipment before comparing plans.")
    last = max(dates)
    lab = labor[labor["Date"] == last]
    eq = equip[equip["Date"] == last]
    hours = pd.concat([lab["Hours"], eq["Hours"]])
    std = float(hours.max()) if len(hours) and hours.max() > 0 else 8.0
    return {
        "date": last.date(),
        "labor_per_hr": float((lab["Number of Workers"] * lab["Wage ($/hr)"]).sum()),
        "equip_per_hr": float((eq["Number of Equipment"] * eq["Equipment Cost ($/hr)"]).sum()),
        "std_hours": std,
    }


# ------------------------------------------------------- recovery plan model
def check_plan_inputs(remaining, pace, labor_per_hr, equip_per_hr, std_hours,
                      ot_hours, ot_eff, crew_add_pct, crew_eff):
    """Raise ValueError with a plain-language message for any invalid plan input."""
    if remaining <= 0:
        raise ValueError("Remaining miles must be greater than zero to compare plans.")
    if pace <= 0:
        raise ValueError("Baseline pace must be greater than zero.")
    if labor_per_hr < 0 or equip_per_hr < 0 or labor_per_hr + equip_per_hr <= 0:
        raise ValueError("The latest day has no labor or equipment cost to build plans from.")
    if std_hours <= 0:
        raise ValueError("Standard shift hours must be greater than zero.")
    if not 0 < ot_hours <= MAX_OT_HOURS:
        raise ValueError(f"Overtime hours must be greater than 0 and at most {MAX_OT_HOURS:g} per day.")
    if not 0 < crew_add_pct <= 100:
        raise ValueError("Added crew must be between 0 and 100 percent (greater than 0).")
    if not 0 < ot_eff <= 1 or not 0 < crew_eff <= 1:
        raise ValueError("Productivity factors must be greater than 0 and at most 1.")


def evaluate_plans(remaining, pace, labor_per_hr, equip_per_hr, std_hours, last_work,
                   deadline=None, holidays=(), ot_hours=2.0, ot_eff=0.9,
                   crew_add_pct=25.0, crew_eff=0.8, ot_premium=OT_PREMIUM):
    """Compare four operating plans on the same remaining work.

    production/day = pace x (1 + add x crew_eff) x (std + ot x ot_eff) / std
    cost/day       = (1 + add) x [ labor/hr x (std + ot x premium) + equip/hr x (std + ot) ]
    work days      = ceil(remaining / production)       total cost = work days x cost/day
    """
    check_plan_inputs(remaining, pace, labor_per_hr, equip_per_hr, std_hours,
                      ot_hours, ot_eff, crew_add_pct, crew_eff)
    add = crew_add_pct / 100.0
    specs = [
        ("Baseline (current crew)", 0.0, 0.0),
        (f"Overtime (+{ot_hours:g} h/day)", 0.0, ot_hours),
        (f"Add crew (+{crew_add_pct:g}%)", add, 0.0),
        (f"Add crew + overtime", add, ot_hours),
    ]
    rows = []
    for name, a, ot in specs:
        prod = pace * (1 + a * crew_eff) * (std_hours + ot * ot_eff) / std_hours
        cost_day = (1 + a) * (labor_per_hr * (std_hours + ot * ot_premium)
                              + equip_per_hr * (std_hours + ot))
        days = max(1, int(math.ceil(remaining / prod - 1e-9)))
        finish = pd.Timestamp(np.busday_offset(last_work, days, roll="forward",
                                               weekmask=WEEKMASK, holidays=list(holidays))).date()
        total = days * cost_day
        if deadline is None:
            meets, vs = "n/a", None
        else:
            vs = int(np.busday_count(deadline, finish, weekmask=WEEKMASK, holidays=list(holidays)))
            meets = "Yes" if finish <= deadline else "No"
        rows.append({COL_PLAN: name, COL_PROD: prod, COL_OT: ot, COL_DAYS: days,
                     COL_FINISH: finish, COL_COST: total, COL_CPM: total / remaining,
                     COL_MEETS: meets, COL_VS: vs})
    return pd.DataFrame(rows)


def recommend(results, deadline=None):
    """Pick the preferred plan. Returns dict(preferred, level, text).

    No deadline : lowest total cost.   Deadline : lowest total cost among plans that meet it.
    No plan meets the deadline -> preferred is None and the text is an early warning.
    """
    base = results.iloc[0]
    tail = " This is the best among the alternatives evaluated, not a proven optimum."
    if deadline is None:
        best = results.sort_values([COL_COST, COL_DAYS]).iloc[0]
        return {"preferred": best[COL_PLAN], "level": "info",
                "text": f"No deadline is set. Lowest-cost plan: {best[COL_PLAN]} "
                        f"(${best[COL_COST]:,.0f}, finishing {best[COL_FINISH]:%a %b %d}). "
                        "Set a deadline to see which plans can meet it." + tail}
    ok = results[results[COL_MEETS] == "Yes"]
    if ok.empty:
        fast = results.sort_values([COL_DAYS, COL_COST]).iloc[0]
        return {"preferred": None, "level": "error",
                "text": "EARLY WARNING: no plan evaluated meets the deadline. The fastest "
                        f"({fast[COL_PLAN]}) finishes {fast[COL_FINISH]:%a %b %d}, "
                        f"{int(fast[COL_VS])} work day(s) late. Consider notifying the owner of a "
                        "probable delay and reviewing resources, work hours or the deadline."}
    best = ok.sort_values([COL_COST, COL_DAYS]).iloc[0]
    if best[COL_PLAN] == base[COL_PLAN]:
        return {"preferred": best[COL_PLAN], "level": "success",
                "text": "The current crew already meets the deadline, finishing "
                        f"{base[COL_FINISH]:%a %b %d} for ${base[COL_COST]:,.0f}. No recovery needed."
                        + tail}
    saved = int(base[COL_DAYS] - best[COL_DAYS])
    extra = best[COL_COST] - base[COL_COST]
    pct = extra / base[COL_COST] * 100
    diff = f"${abs(extra):,.0f} {'more' if extra >= 0 else 'less'} than the baseline ({pct:+.1f}%)"
    lead = ("The current crew would finish "
            f"{base[COL_FINISH]:%a %b %d}, {int(base[COL_VS])} work day(s) after the deadline. "
            if base[COL_MEETS] == "No" else "")
    return {"preferred": best[COL_PLAN], "level": "warning" if base[COL_MEETS] == "No" else "info",
            "text": f"{lead}Preferred plan: {best[COL_PLAN]}, finishing {best[COL_FINISH]:%a %b %d}, "
                    f"{saved} work day(s) earlier than the baseline, at {diff}." + tail}


# ------------------------------------------------------------- sensitivity
SENSITIVITY_OPTIONS = {
    "Baseline pace (x current pace)": ("pace_scale", [0.8, 0.9, 1.0, 1.1, 1.2]),
    "Productivity of overtime hours": ("ot_eff", [0.6, 0.8, 1.0]),
    "Productivity of added crew": ("crew_eff", [0.5, 0.75, 1.0]),
}


def sensitivity(base_kwargs, param, values):
    """Re-run the comparison while varying ONE assumption; the plans themselves stay the same."""
    rows = []
    for v in values:
        kw = dict(base_kwargs)
        if param == "pace_scale":
            kw["pace"] = base_kwargs["pace"] * v
        else:
            kw[param] = v
        res = evaluate_plans(**kw)
        rec = recommend(res, kw.get("deadline"))
        base = res.iloc[0]
        row = {"Value": v, "Baseline finish": base[COL_FINISH],
               "Plans meeting deadline": int((res[COL_MEETS] == "Yes").sum())
               if kw.get("deadline") else len(res),
               "Preferred plan": rec["preferred"] or "None meets deadline",
               "Preferred finish": None, "Preferred cost ($)": None}
        if rec["preferred"]:
            pr = res[res[COL_PLAN] == rec["preferred"]].iloc[0]
            row["Preferred finish"], row["Preferred cost ($)"] = pr[COL_FINISH], pr[COL_COST]
        rows.append(row)
    return pd.DataFrame(rows)


def sensitivity_summary(table, label):
    """One plain sentence: does the preferred plan change across the values tried?"""
    prefs = table["Preferred plan"].tolist()
    if len(set(prefs)) == 1:
        return (f"The preferred plan stays '{prefs[0]}' for every value of {label.lower()} tried, "
                "so the recommendation is robust to this assumption.")
    changes = [f"{table['Value'].iloc[i]:g}: {prefs[i]}" for i in range(len(prefs))
               if i == 0 or prefs[i] != prefs[i - 1]]
    return (f"The preferred plan changes with {label.lower()} ({'; '.join(changes)}), "
            "so this assumption should be confirmed before relying on the recommendation.")


# ----------------------------------------------------------- input checks
def validate_days(days, holidays=()):
    """Sanity checks on cleaned day records. Returns a list of {'level', 'text'}."""
    out = []
    if days.empty:
        return out
    d = days.sort_values("Date").reset_index(drop=True)
    miles = d["Lane Miles Done"]
    for i, r in d.iterrows():
        day = f"{r['Date']:%b %d}"
        if r["End PM"] < r["Begin PM"]:
            out.append({"level": "error", "text": f"{day}: End PM is less than Begin PM."})
        if r["Total Tonnage"] == 0 and miles[i] > 0:
            out.append({"level": "warning",
                        "text": f"{day}: {miles[i]:.2f} PM of progress but 0 tons placed."})
        if r["Total Tonnage"] > 0 and miles[i] == 0:
            out.append({"level": "warning", "text": f"{day}: tons placed but no PM progress."})
        others = miles.drop(i)
        if len(others) >= 2 and others.median() > 0 and miles[i] > 3 * others.median():
            out.append({"level": "warning",
                        "text": f"{day}: {miles[i]:.2f} PM is more than 3x the median of the other "
                                "days. Check Begin/End PM for a typo."})
        if i > 0 and abs(r["Begin PM"] - d["End PM"][i - 1]) > 1e-9:
            out.append({"level": "info",
                        "text": f"{day}: Begin PM {r['Begin PM']:.2f} does not match the previous "
                                f"End PM {d['End PM'][i - 1]:.2f} (different lane or pass?)."})
    first, last = d["Date"].min().date(), d["Date"].max().date()
    all_days = pd.bdate_range(first, last)
    logged = set(d["Date"].dt.normalize())
    hol = {pd.Timestamp(h) for h in holidays}
    missing = [x for x in all_days if x not in logged and x not in hol]
    if missing:
        out.append({"level": "info",
                    "text": f"{len(missing)} weekday(s) between the first and last report have no "
                            "report. The pace averages logged days only."})
    return out


# ------------------------------------------------------------ Excel outputs
NOTES_ROWS = [
    ("PURPOSE", "Daily field-report input for the Paving Project Tracker (CE 236 Term Project #2).", ""),
    ("Layout", "One sheet per work day, named YYYY-MM-DD. The tool reads values by their labels.", ""),
    ("Date", "Work date (Monday-Friday).", "date"),
    ("Total Tonnage", "Asphalt placed that day.", "tons"),
    ("Begin PM / End PM", "Postmile at the start and end of paving that day.", "postmile (PM)"),
    ("Lane Miles Done", "End PM - Begin PM (1 PM treated as 1 lane mile).", "lane miles"),
    ("Classification / Equipment", "Labor class or equipment type.", "text"),
    ("Number of worker / equipment", "Count on site that day.", "count"),
    ("Wage / Equipment Cost", "Hourly rate per worker or per machine.", "$/hr"),
    ("Hour", "Hours worked or charged that day.", "hours"),
    ("Cost($)", "Number x rate x hours (formula).", "$"),
    ("SOURCE", "Synthetic data created by the project team to demonstrate the tool. Rates and "
               "crew sizes are representative of an asphalt paving operation; no confidential data.", ""),
    ("ASSUMPTIONS", "Work weeks are Monday-Friday; no holidays or weather delays unless entered; "
                    "overtime labor is paid at 1.5 x the regular wage.", ""),
]


def add_notes_sheet(wb):
    """Add the Notes sheet (column definitions, units, sources, assumptions) to a workbook."""
    ws = wb.create_sheet("Notes")
    _header(ws, 1, ["Item", "Definition", "Units"])
    for r, (a, b, c) in enumerate(NOTES_ROWS, start=2):
        for col, val in enumerate((a, b, c), start=1):
            cell = ws.cell(row=r, column=col, value=val)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            if col == 1:
                cell.font = BOLD
    for col, w in zip("ABC", (28, 80, 16)):
        ws.column_dimensions[col].width = w
    return ws


def _write_table(ws, df, row0, title=None):
    """Write a DataFrame at row0 (optional bold title above); returns the next free row."""
    if title:
        ws.cell(row=row0, column=1, value=title).font = BOLD
        row0 += 1
    _header(ws, row0, list(df.columns))
    for i, rec in enumerate(df.itertuples(index=False), start=1):
        for j, val in enumerate(rec, start=1):
            if isinstance(val, (dt.date, pd.Timestamp)):
                val = f"{val:%Y-%m-%d}"
            elif isinstance(val, (np.integer,)):
                val = int(val)
            elif isinstance(val, (np.floating,)):
                val = None if np.isnan(val) else float(val)
            elif val is not None and pd.isna(val):
                val = None
            ws.cell(row=row0 + i, column=j, value=val).border = BORDER
    for j in range(1, len(df.columns) + 1):
        ws.column_dimensions[ws.cell(row=row0, column=j).column_letter].width = 24
    return row0 + len(df) + 2


def build_results_workbook(results, rec, sens_tables, assumptions):
    """Excel export of the plan comparison: Comparison, Sensitivity, Assumptions, Notes."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Comparison"
    r = _write_table(ws, results, 1, "Recovery plan comparison (same remaining work, same assumptions)")
    ws.cell(row=r, column=1, value="Recommendation").font = BOLD
    ws.cell(row=r + 1, column=1, value=rec["text"])
    ws2 = wb.create_sheet("Sensitivity")
    r = 1
    for title, tbl in sens_tables:
        r = _write_table(ws2, tbl, r, f"Sensitivity: {title}")
    ws3 = wb.create_sheet("Assumptions")
    _header(ws3, 1, ["Assumption", "Value"])
    for i, (k, v) in enumerate(assumptions.items(), start=2):
        ws3.cell(row=i, column=1, value=k).border = BORDER
        ws3.cell(row=i, column=2, value=f"{v:%Y-%m-%d}" if isinstance(v, dt.date) else v).border = BORDER
    ws3.column_dimensions["A"].width = 46
    ws3.column_dimensions["B"].width = 22
    add_notes_sheet(wb)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
