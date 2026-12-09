"""Test Equity OS - Tax Compliance Specialist report updater - Streamlit app.

Daily use: upload the latest master report + each person's EOD workbook -> download the updated master.
"""
import datetime as dt
import hashlib

import pandas as pd
import streamlit as st

import config
import tax_updater as T

st.set_page_config(page_title="Tax Compliance Specialist report", page_icon="🧾", layout="wide")
show = lambda name: (name or "").replace("\u00a0", " ").strip()  # noqa: E731  (names contain a hidden space)


def password_ok() -> bool:
    """Optional password: add APP_PASSWORD to the app's Secrets to switch it on."""
    try:
        secret = st.secrets.get("APP_PASSWORD")
    except Exception:  # noqa: BLE001  (no secrets file locally)
        secret = None
    if not secret or st.session_state.get("authed"):
        return True
    pw = st.text_input("Password", type="password")
    if pw and pw == secret:
        st.session_state["authed"] = True
        st.rerun()
    elif pw:
        st.error("Wrong password.")
    return False


@st.cache_data(show_spinner=False)
def master_present(master: bytes, serial: int):
    T.check_master(master)
    return T.rows_already_present(master, T.serial_to_date(serial))


@st.cache_data(show_spinner="Reading EOD file...")
def parse(data: bytes, name: str):
    return T.parse_eod(data, name)


st.title("🧾 Test Equity OS - Tax Compliance Specialist report")
st.caption("Upload the latest master report and each person's EOD workbook. The app adds the day's rows to the "
           "master and gives you the updated workbook - charts, formulas and formatting untouched.")
if not password_ok():
    st.stop()

st.subheader("1. Master report")
master_file = st.file_uploader("Latest 'Test Equity - OS - Tax Compliance Specialist' workbook (.xlsx)", type=["xlsx"], key="master")
st.subheader("2. EOD files")
eod_files = st.file_uploader("EOD workbook - one per person (2 to 5 people)", type=["xlsx"],
                             accept_multiple_files=True, key="eods")
if not master_file or not eod_files:
    st.info("Upload the master report and at least one EOD file to continue.")
    st.stop()

parsed = [parse(f.getvalue(), f.name) for f in eod_files]
for e in [p for p in parsed if p.errors]:
    st.error(f"**{e.filename}**: " + " ".join(e.errors))
parsed = [p for p in parsed if not p.errors]
if not parsed:
    st.stop()

# ---- who sent each file
people = []
for i, p in enumerate(parsed):
    idx = config.AGENTS.index(p.agent) if p.agent in config.AGENTS else None
    who = st.selectbox(f"Who sent **{p.filename}**?", config.AGENTS, index=idx, key=f"who{i}",
                       format_func=show, placeholder="Choose the person")
    people.append(who)
if any(w is None for w in people):
    st.info("Choose the person for every file to continue.")
    st.stop()
if len(set(people)) < len(people):
    st.warning("Two files are assigned to the same person - their rows would be added twice if both hold the same day.")

# ---- date
st.subheader("3. Report date")
report_date = st.date_input("Date to report", value=T.latest_date(parsed) or dt.date.today(), format="MM/DD/YYYY")
serial = T.to_serial(report_date)
st.caption(f"Week label will be **{T.week_label(report_date)}**; rows go to the {report_date.strftime('%b')}'{report_date:%y} month sheet.")

try:
    present = master_present(master_file.getvalue(), serial)
except ValueError as e:
    st.error(str(e))
    st.stop()

names = {k: config.SHEETS[k]["master"] for k in config.SHEETS}
table = pd.DataFrame(
    [{"Person": show(w), "File": p.filename, **{names[k]: n for k, n in p.count_on(serial).items()}}
     for p, w in zip(parsed, people)])
table["Total"] = table[list(names.values())].sum(axis=1)
st.dataframe(table, hide_index=True, use_container_width=True)
for p, w in zip(parsed, people):
    for w_ in p.warnings:
        st.warning(f"**{p.filename}**: {w_}")
    if sum(p.count_on(serial).values()) == 0:
        st.warning(f"**{show(w)}** ({p.filename}) has no rows dated {report_date:%d-%b-%Y} in any of the four sheets.")
    for title, c in p.unhandled.items():
        if c.get(serial):
            st.warning(f"**{p.filename}**: sheet '{title}' has {c[serial]} rows for this date. This app does not add "
                       "that sheet yet - add those rows to the report by hand.")

work = {k: [] for k in config.SHEETS}
for p, w in zip(parsed, people):
    for k in config.SHEETS:
        for vals in p.rows_on(k, serial):
            work[k].append((w, vals))
total = sum(len(v) for v in work.values())
if total == 0:
    st.stop()

dup = {names[k]: n for k, n in present.items() if n and work[k]}
allow = True
if dup:
    st.error("The master already has rows for this date: " + ", ".join(f"{s} ({n})" for s, n in dup.items()) +
             ". Adding the EODs again would double-count them.")
    allow = st.checkbox("I understand - add them anyway")

# ---- preview
st.subheader("4. Preview of rows to add")
pv = pd.DataFrame([{"Sheet": names[k], "Person": show(w)} for k, es in work.items() for w, _ in es])
st.dataframe(pv.pivot_table(index="Sheet", columns="Person", aggfunc="size", fill_value=0, margins=True,
                            margins_name="Total"), use_container_width=True)
for k, es in work.items():
    if es:
        with st.expander(f"{names[k]} - {len(es)} rows"):
            df = pd.DataFrame([[show(w)] + [("" if v is None else str(v)) for v in vals[1:9]] for w, vals in es])
            st.dataframe(df, hide_index=True, use_container_width=True)

# ---- build
st.subheader("5. Update the report")
key = hashlib.md5(master_file.getvalue()[:4096] + b"".join(f.getvalue()[:20000] for f in eod_files)
                  + str(report_date).encode() + "|".join(people).encode()).hexdigest()
if st.button("Update report", type="primary", disabled=not allow):
    with st.spinner("Updating the workbook (about 20 seconds)..."):
        try:
            out = T.append_rows(master_file.getvalue(), work, report_date)
            st.session_state["result"] = (key, out, T.output_filename(master_file.name, report_date))
        except ValueError as e:
            st.session_state.pop("result", None)
            st.error(str(e))

res = st.session_state.get("result")
if res and res[0] == key:
    _, out, fname = res
    st.success(f"Added {sum(out.rows_added.values())} rows ({', '.join(f'{s}: {n}' for s, n in out.rows_added.items())}) "
               f"and set the report date on '{out.month_sheet}' to {out.report_date:%d-%b-%Y}.")
    st.download_button("⬇️ Download updated report", data=out.data, file_name=fname,
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.caption("Open it in Excel: formulas recalculate automatically on opening. Viewers that do not recalculate "
               "(some previewers) may show yesterday's totals.")
