"""Streamlit front-end: Quotes EOD, and UPS / FedEx tracking EOD -> masters (committed to GitHub)."""
from __future__ import annotations

import io
from datetime import date

import pandas as pd
import streamlit as st

import config
import eod_processor
import tracking
from github_store import GitHubRepo
from master_writer import append_quotes, append_tracking

st.set_page_config(page_title="EOD → Master", page_icon="📊", layout="wide")

def secret(name, default=None):
    try:
        return st.secrets.get(name, default)
    except Exception:           # no secrets file (local run)
        return default


# ---------- password gate ----------
pw = secret("APP_PASSWORD")
if pw and st.session_state.get("ok") is not True:
    st.title("📊 EOD → Master reports")
    if st.text_input("Team password", type="password") == pw:
        st.session_state["ok"] = True
        st.rerun()
    st.stop()

# ---------- GitHub (optional; use a separate DATA repo so history size never hurts the app repo) ----------
repo = None
data_repo = secret("GITHUB_DATA_REPO") or secret("GITHUB_REPO")
if secret("GITHUB_TOKEN") and data_repo:
    repo = GitHubRepo(secret("GITHUB_TOKEN"), data_repo, secret("GITHUB_BRANCH", "main"))

XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def load_master(key: str, path: str, label: str):
    """Master bytes from GitHub (cached in the session) or from an upload."""
    if repo:
        if f"m_{key}" not in st.session_state:
            with st.spinner(f"Downloading {label} master from GitHub..."):
                st.session_state[f"m_{key}"] = repo.get(path)
        return st.session_state[f"m_{key}"]
    up = st.file_uploader(f"{label} master workbook (GitHub not configured)", type=["xlsx"], key=f"up_{key}")
    return up.getvalue() if up else None


@st.cache_data(show_spinner="Reading master...", max_entries=4)
def cached_keys(master_bytes: bytes, carrier: str):
    return tracking.existing_keys(master_bytes, carrier)


def commit(path, content, msg):
    if repo:
        repo.put(path, content, msg)


st.title("📊 EOD → Master reports")
if repo and st.button("🔄 Reload masters from GitHub"):
    for k in [k for k in st.session_state if k.startswith("m_")]:
        del st.session_state[k]
    st.rerun()

tab_q, tab_t = st.tabs(["Quotes (email follow-ups)", "UPS & FedEx tracking"])

# =====================================================================  QUOTES
with tab_q:
    st.caption("Rows go to the **Quote** tab; Daily / Weekly / Monthly tabs recalculate from it.")
    master = load_master("quotes", config.MASTER_PATH, "Quotes")
    files = st.file_uploader("Agents' Quotes EOD files (Mark, Randhel ...)", type=["xlsx"],
                             accept_multiple_files=True, key="q_files")
    if master and files:
        rep = eod_processor.build_report([(f.name, io.BytesIO(f.getvalue())) for f in files], master)
        c1, c2, c3 = st.columns(3)
        c1.metric("New rows", len(rep.new_rows)); c2.metric("Already in master", len(rep.duplicates))
        c3.metric("Errors", len(rep.errors))
        for e in rep.errors: st.error(e)
        for w in rep.warnings: st.warning(w)
        if rep.new_rows:
            df = pd.DataFrame([{"Date": r.date, "Week": r.week_label, "Agent": r.agent, "Task": r.task,
                                "OE No.": r.oe, "Result": r.result, "Comment": r.comment, "File": r.source}
                               for r in rep.new_rows])
            st.dataframe(df, use_container_width=True, hide_index=True)
            st.dataframe(df.pivot_table(index="Agent", columns="Result", values="OE No.", aggfunc="count",
                                        fill_value=0, margins=True, margins_name="Total"), use_container_width=True)
        if st.button("✅ Update Quotes master", type="primary", key="q_go",
                     disabled=not rep.new_rows or bool(rep.errors)):
            with st.spinner("Updating..."):
                new = append_quotes(master, rep.new_rows)
                st.session_state["q_out"] = new
                stamp = date.today().isoformat()
                commit(config.MASTER_PATH, new, f"Quotes EOD {stamp} (+{len(rep.new_rows)})")
                for f in files:
                    commit(f"{config.PROCESSED_DIR}/{stamp}/{f.name}", f.getvalue(), f"Archive {f.name}")
                if repo: st.session_state["m_quotes"] = new
            st.success(f"Added {len(rep.new_rows)} rows" + (" and committed to GitHub." if repo else "."))
    if st.session_state.get("q_out"):
        st.download_button("⬇️ Download Quotes master", st.session_state["q_out"],
                           file_name=f"Equity_OS_Quotes_{date.today():%d-%b-%Y}.xlsx", mime=XLSX)

# =====================================================================  TRACKING
with tab_t:
    st.caption("Drop **all** UPS and FedEx EOD files together - each row is routed by its tracking number "
               "(1Z… = UPS, digits = FedEx) to the right master's *Tracking* tab.")
    c_a, c_b = st.columns(2)
    masters = {}
    for col, (carrier, cfg) in zip((c_a, c_b), config.TRACKING.items()):
        with col:
            masters[carrier] = load_master(carrier, cfg["master_path"], cfg["label"])
    tfiles = st.file_uploader("Agents' UPS / FedEx EOD files", type=["xlsx"], accept_multiple_files=True, key="t_files")

    if tfiles:
        blobs = [(f.name, f.getvalue()) for f in tfiles]
        mk = lambda: [(n, io.BytesIO(b)) for n, b in blobs]
        # first pass only to learn the report date
        probe = [r for n, f in mk() for r in tracking.parse_file(f, n)[0]]
        default_date = tracking.modal_date(probe) or date.today()
        c1, c2 = st.columns(2)
        report_date = c1.date_input("Report date", value=default_date)
        fix = c2.checkbox("Correct rows whose date differs from the report date (typos in agent files)", value=True)

        need = {r.carrier for r in probe}
        if any(masters.get(c) is None for c in need):
            st.info("Load the master(s) needed for these files to continue.")
        else:
            rep = tracking.build_report(mk(), masters, report_date=report_date, fix_dates=fix,
                                        keys_loader=cached_keys)
            m = st.columns(4)
            m[0].metric("UPS new", len(rep.new_rows.get("ups", [])))
            m[1].metric("FedEx new", len(rep.new_rows.get("fedex", [])))
            m[2].metric("Already in master", sum(len(v) for v in rep.duplicates.values()))
            m[3].metric("Errors", len(rep.errors))
            for e in rep.errors: st.error(e)
            for w in rep.warnings: st.warning(w)

            for carrier, rows in rep.new_rows.items():
                st.markdown(f"**{config.TRACKING[carrier]['label']} – rows to add**")
                df = pd.DataFrame([{"Date": r.date, "Week": r.week_label, "Name": r.name, "Tracking": r.tracking,
                                    "Reference": r.ref, "Tracking Status": r.tstatus, "Disposition": r.disp,
                                    "Status": r.status, "File": r.source} for r in rows])
                st.dataframe(df.pivot_table(index="Name", columns="Tracking Status", values="Tracking",
                                            aggfunc="count", fill_value=0, margins=True, margins_name="Total"),
                             use_container_width=True)
                with st.expander(f"Show all {len(df)} rows"):
                    st.dataframe(df, use_container_width=True, hide_index=True)
            if rep.duplicates:
                with st.expander("Already in master (skipped)"):
                    st.dataframe(pd.DataFrame([{"Carrier": c, "Date": r.date, "Name": r.name,
                                                "Tracking": r.tracking, "File": r.source}
                                               for c, v in rep.duplicates.items() for r in v]), hide_index=True)

            if st.button("✅ Update tracking masters", type="primary", key="t_go",
                         disabled=not rep.new_rows or bool(rep.errors)):
                stamp = date.today().isoformat()
                outs = {}
                with st.spinner("Updating masters..."):
                    for carrier, rows in rep.new_rows.items():
                        outs[carrier] = append_tracking(masters[carrier], carrier, rows)
                        commit(config.TRACKING[carrier]["master_path"], outs[carrier],
                               f"{config.TRACKING[carrier]['label']} EOD {stamp} (+{len(rows)})")
                        if repo: st.session_state[f"m_{carrier}"] = outs[carrier]
                    for n, b in blobs:
                        commit(f"{config.PROCESSED_DIR}/{stamp}/{n}", b, f"Archive {n}")
                st.session_state["t_out"] = outs
                st.success("Masters updated" + (" and committed to GitHub." if repo else "."))

    for carrier, data in (st.session_state.get("t_out") or {}).items():
        st.download_button(f"⬇️ Download {config.TRACKING[carrier]['label']} master", data,
                           file_name=f"{config.TRACKING[carrier]['label']}_Tracking_{date.today():%d-%b-%Y}.xlsx",
                           mime=XLSX, key=f"dl_{carrier}")
