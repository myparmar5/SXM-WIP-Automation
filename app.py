"""Upload a WIP export and download its SXM station-count report."""
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st

from report import build_family_report, build_report, family_breakdowns, make_workbook

st.set_page_config(page_title="SXM WIP Automation", page_icon="📊", layout="wide")
st.title("SXM WIP Automation")
st.write("Upload a WIP report to review SXM station counts and station breakdowns by product family.")


uploaded = st.file_uploader("Choose a WIP workbook", type=["xlsx", "xlsm"])
if uploaded is not None:
    try:
        with pd.ExcelFile(BytesIO(uploaded.getvalue()), engine="openpyxl") as book:
            sheet = st.selectbox("Worksheet", book.sheet_names) if len(book.sheet_names) > 1 else book.sheet_names[0]
            source = pd.read_excel(book, sheet_name=sheet, dtype=str, keep_default_na=False)
        summary, unmapped, duplicates, audit = build_report(source)
        family_report = build_family_report(source)
        result = make_workbook(summary, unmapped, duplicates, audit, family_report)
    except Exception as exc:
        st.error(f"Could not process this workbook: {exc}")
    else:
        pivot, unknown_pns, family_audit = family_report
        st.subheader("Station counts by PG / product family")
        st.caption("Expand a family to see its current stations. Counts are nonblank Product SN rows; duplicates are retained.")
        for family, table in family_breakdowns(pivot).items():
            total = int(table.iloc[-1]["Count of Product SN"]) if not table.empty else 0
            label = f"{family} — {total:,} records" if total else f"{family} — No records"
            with st.expander(label):
                if table.empty:
                    st.info("No records available for this family.")
                else:
                    st.dataframe(
                        table, hide_index=True, use_container_width=True,
                        height=min(900, 38 + 35 * len(table)),
                    )
        with st.expander(f"Unclassified PN rows ({family_audit['Rows with unclassified PN']:,})"):
            st.dataframe(unknown_pns, hide_index=True, use_container_width=True)
            st.dataframe(pd.DataFrame(list(family_audit.items()), columns=["Check", "Result"]),
                         hide_index=True, use_container_width=True)
        st.download_button(
            "Download Excel report",
            data=result,
            file_name=f"{Path(uploaded.name).stem}_SXM_WIP_Report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
        st.divider()
        st.subheader("Original SXM summary")
        st.caption("Counts spreadsheet rows for eligible Tesla models. Total covers only main SXM stations. Test and repair stations are consolidated here as before.")
        a, b, c = st.columns(3)
        a.metric("Main SXM total", f"{audit['Main station subtotal']:,}")
        b.metric("Rows included by model", f"{audit['Rows included by model']:,}")
        c.metric("Unmapped station rows", f"{audit['Rows with unmapped or blank station']:,}")
        st.subheader("Station counts")
        st.dataframe(summary, hide_index=True, use_container_width=True, height=880)
        if len(unmapped):
            st.warning("Some included rows have unlisted stations. They are excluded from station totals; review the list below.")
            st.dataframe(unmapped, hide_index=True, use_container_width=True)
        with st.expander(f"Duplicate SNs ({len(duplicates):,} values; not removed)"):
            st.dataframe(duplicates, hide_index=True, use_container_width=True)
        with st.expander("Audit checks"):
            st.dataframe(pd.DataFrame(list(audit.items()), columns=["Check", "Result"]), hide_index=True, use_container_width=True)
