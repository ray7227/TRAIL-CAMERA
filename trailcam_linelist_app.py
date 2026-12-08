"""Trail Camera Linelist Builder

AddaxAI export + (optional) existing linelist workbook -> full linelist workbook
with live Summary, By Camera, Monthly, Activity, Temperature, Seasons and Appendix sheets.

Run:  streamlit run trailcam_linelist_app.py
Needs linelist_core.py and workbook_builder.py in the same folder.
"""
import os
import tempfile
from datetime import datetime

import pandas as pd
import streamlit as st

from linelist_core import merge_cameras, merge_rows, rows_from_addax, rows_from_workbook, sort_rows
from workbook_builder import TITLE, build_workbook

st.set_page_config(page_title="Trail Camera Linelist Builder", layout="wide")
st.title("Trail Camera Linelist Builder")
st.caption("AddaxAI export → linelist workbook. Add to an existing workbook to keep everything already entered.")

c1, c2 = st.columns(2)
addax = c1.file_uploader("AddaxAI spreadsheet export (.xlsx)", type=["xlsx"])
existing = c2.file_uploader("Existing linelist workbook (optional)", type=["xlsx"],
                            help="The old HRFN linelist or a workbook made by this tool. "
                                 "Cameras in the AddaxAI export are updated; everything else is kept.")
photo_folder = st.text_input("Photo folder (optional)",
                             help="Only needed if the photos moved since AddaxAI ran. Used to read temperatures.")
title = st.text_input("Study title", TITLE)

if (addax or existing) and st.button("Build workbook", type="primary"):
    if photo_folder and not os.path.isdir(photo_folder):
        st.error("Photo folder not found.")
        st.stop()
    with tempfile.TemporaryDirectory() as tmp:
        rows, setup, new, matched = [], {}, [], 0
        with st.spinner("Reading files and photo temperatures..."):
            if existing:
                p = os.path.join(tmp, "existing.xlsx")
                open(p, "wb").write(existing.getbuffer())
                try:
                    rows, setup = rows_from_workbook(p)
                except Exception as e:
                    st.error(f"Could not read the existing workbook: {e}")
                    st.stop()
            if addax:
                p = os.path.join(tmp, "addax.xlsx")
                open(p, "wb").write(addax.getbuffer())
                new, cams = rows_from_addax(p, photo_folder or None)
                rows, matched = merge_rows(rows, new)
                setup["cameras"] = merge_cameras(setup.get("cameras"), cams)
            rows = sort_rows(rows)
            out = os.path.join(tmp, "out.xlsx")
            build_workbook(rows, setup, out, title)
            data = open(out, "rb").read()

    flagged = sum(r.get("ai_check") == "CHECK" for r in rows)
    missed = sum(r.get("ai_check") == "Not found by AI" for r in rows)
    no_dir = sum(not r.get("direction") for r in rows)
    m = st.columns(5)
    m[0].metric("Linelist rows", len(rows))
    m[1].metric("New AI rows", len(new))
    m[2].metric("Rows to check", flagged)
    m[3].metric("Missed by AI (kept)", missed)
    m[4].metric("Need direction", no_dir)
    if addax and new and all(r.get("temp") is None for r in new):
        st.info("No temperatures read from photos. Check the photos are where AddaxAI saw them, or set the photo folder.")

    cams = sorted({r["camera"] for r in rows if r.get("camera") is not None})
    name = f"Cam_{'_'.join(str(c) for c in cams)}_Trail_Camera_Linelist_{datetime.now():%y%m%d}.xlsx"
    st.download_button("Download workbook", data, file_name=name,
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    df = pd.DataFrame([{
        "Image Number": r["images"], "Camera": r["camera"], "Date": r["date"], "Start": r["start"],
        "Common Name": r["common"], "Temp (°C)": r["temp"], "#": r["count"], "Direction": r["direction"],
        "AI Check": r.get("ai_check") or "", "AI labels": r.get("ai_labels") or "",
    } for r in rows])
    st.dataframe(df, use_container_width=True, hide_index=True)
