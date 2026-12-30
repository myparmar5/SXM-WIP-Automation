"""WIP station counting and Excel export; independent of Streamlit."""
from __future__ import annotations

from io import BytesIO
import re

import pandas as pd
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

MAIN_STATIONS = [
    "RECEIVE", "VI1", "Disassembly", "Assembley", "Temp_HS_ASSY",
    "Baking3", "Prod_Baking_In", "Prod_Baking_Out", "UPGRADE", "VI2",
    "ASSY1", "BBD", "TEST", "ASSY2", "FI", "FQC",
]
OTHER_STATIONS = [
    "Packing", "PACK_OUT", "Pre-Shipping", "Post-Shipping",
    "Repair", "TPC", "FA_HOLD",
]
ALLOWED_MODELS = {"tesla", "tesla sxm4", "tesla sxm5", "tesla sxm6", "sxm6"}
TEST_STATIONS = {
    "bat", "bit", "fla", "flb", "flc", "chiflash", "ict", "ist", "ist2",
    "fpf", "fct", "oqa", "eft", "iot", "dg5", "dg6", "i3c", "pdt",
}
STATION_LOOKUP = {name.casefold(): name for name in MAIN_STATIONS + OTHER_STATIONS}


def normalize_station(value: object) -> str | None:
    if pd.isna(value):
        return None
    key = str(value).strip().casefold()
    if key in TEST_STATIONS:
        return "TEST"
    if key == "repair" or key.endswith("_repair"):
        return "Repair"
    return STATION_LOOKUP.get(key)


def find_column(frame: pd.DataFrame, wanted: str) -> str:
    def key(value: object) -> str:
        return re.sub(r"[^a-z0-9]", "", str(value).casefold())
    matches = [column for column in frame.columns if key(column) == key(wanted)]
    if len(matches) != 1:
        raise ValueError(f"Expected exactly one '{wanted}' column; found {len(matches)}.")
    return matches[0]


def build_report(frame: pd.DataFrame):
    """Preserve original row-count and duplicate-audit semantics."""
    model_col = find_column(frame, "Model")
    station_col = find_column(frame, "Workstation Name")
    sn_col = find_column(frame, "Product SN")
    models = frame[model_col].fillna("").astype(str).str.strip().str.casefold()
    valid = frame.loc[models.isin(ALLOWED_MODELS)].copy()
    mapped = valid[station_col].map(normalize_station)
    counts = mapped.value_counts()
    main = [{"Group": "SXM" if i == 0 else "", "Station": n,
             "Count": int(counts.get(n, 0))} for i, n in enumerate(MAIN_STATIONS)]
    subtotal = sum(row["Count"] for row in main)
    other = [{"Group": "", "Station": n, "Count": int(counts.get(n, 0))}
             for n in OTHER_STATIONS]
    summary = pd.DataFrame(main + [{"Group": "Total", "Station": "", "Count": subtotal}] + other)
    unknown = valid.loc[mapped.isna(), station_col].fillna("").astype(str).str.strip()
    unknown = unknown.replace("", "(blank)")
    unmapped = unknown.value_counts().rename_axis("Source Station").reset_index(name="Rows")
    sns = valid[sn_col].fillna("").astype(str).str.strip()
    duplicates = sns[sns.ne("")].value_counts()
    duplicate_sns = duplicates[duplicates.gt(1)].rename_axis("SN").reset_index(name="Occurrences")
    audit = {
        "Source rows": len(frame),
        "Rows included by model": len(valid),
        "Rows excluded by model": len(frame) - len(valid),
        "Rows counted in listed stations": int(mapped.notna().sum()),
        "Main station subtotal": subtotal,
        "Other station rows": sum(row["Count"] for row in other),
        "Rows with unmapped or blank station": int(mapped.isna().sum()),
        "Duplicate SN values in included models": len(duplicate_sns),
        "Blank SN rows in included models": int(sns.eq("").sum()),
    }
    assert audit["Rows included by model"] == audit["Rows counted in listed stations"] + audit["Rows with unmapped or blank station"]
    assert audit["Rows counted in listed stations"] == subtotal + audit["Other station rows"]
    return summary, unmapped, duplicate_sns, audit


def make_workbook(summary, unmapped, duplicate_sns, audit) -> bytes:
    """Export a plain, editable workbook without embedded input data."""
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        summary.to_excel(writer, index=False, sheet_name="SXM Summary")
        pd.DataFrame(list(audit.items()), columns=["Check", "Result"]).to_excel(
            writer, index=False, sheet_name="Review")
        unmapped.to_excel(writer, index=False, sheet_name="Unmapped Stations")
        duplicate_sns.to_excel(writer, index=False, sheet_name="Duplicate SNs")
        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            if ws.title != "SXM Summary":
                ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.font = Font(bold=True)
            for col_idx, cells in enumerate(ws.columns, start=1):
                width = min(max(max(len(str(c.value if c.value is not None else "")) for c in cells) + 2, 12), 55)
                ws.column_dimensions[get_column_letter(col_idx)].width = width
                for cell in cells:
                    # Values from uploads are literal text, never executable Excel formulas.
                    if isinstance(cell.value, str):
                        cell.data_type = "s"
        for row in writer.book["SXM Summary"].iter_rows(min_row=2):
            if row[0].value == "Total":
                for cell in row:
                    cell.font = Font(bold=True)
    return output.getvalue()
