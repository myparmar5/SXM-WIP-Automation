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



# Family classification uses the current Product PN, not Outgoing PN or Model.
PG_FAMILIES = [f"PG {n}" for n in (506, 510, 520, 525, 530, 535, 540)]
FAMILIES = PG_FAMILIES + ["PCIE", "SKJ", "Red October", "Delta"]
SKJ_PNS = {
    "935-23187-0001-000", "935-23187-0001-0R0",
    "965-24496-0000-000", "965-24496-0000-0R0",
}
DELTA_PNS = {
    "935-23587-A800-0R1", "935-23587-0000-201",
    "935-23587-0000-2R0", "935-23587-A800-201",
    "935-23587-A800-002", "935-23587-0000-204",
}


def classify_family(value: object) -> str | None:
    """Return the specified family for an exact PN or supported PN pattern."""
    if pd.isna(value):
        return None
    pn = str(value).strip().upper()
    if pn in SKJ_PNS:
        return "SKJ"
    if pn in DELTA_PNS:
        return "Delta"
    pg = re.fullmatch(r"[A-Z0-9]{3}-2G(506|510|520|525|530|535|540)-[A-Z0-9]{4}-[A-Z0-9]{3}", pn)
    if pg:
        return f"PG {pg.group(1)}"
    if re.fullmatch(r"900-210[A-Z0-9]{2}-[A-Z0-9]{4}-[A-Z0-9]{3}", pn):
        return "PCIE"
    if re.fullmatch(r"920-23487-[A-Z0-9]{4}-[A-Z0-9]{3}", pn):
        return "Red October"
    return None


def build_family_report(frame: pd.DataFrame, selected_families=None):
    """Pivot current Workstation Name by family, counting nonblank Product SN."""
    pn_col = find_column(frame, "Product PN")
    sn_col = find_column(frame, "Product SN")
    station_col = find_column(frame, "Workstation Name")
    selected = set(FAMILIES if selected_families is None else selected_families)
    if not selected.issubset(FAMILIES):
        raise ValueError("Unknown family selection.")
    columns = [family for family in FAMILIES if family in selected]
    pn = frame[pn_col].fillna("").astype(str).str.strip().str.upper()
    family = pn.map(classify_family)
    sn = frame[sn_col].fillna("").astype(str).str.strip()
    station = frame[station_col].fillna("").astype(str).str.strip().replace("", "(blank)")
    is_selected = family.isin(columns)
    counted = is_selected & sn.ne("")
    data = pd.DataFrame({"Workstation Name": station[counted], "Family": family[counted]})
    # Keep source station names (including SCRAP and repair/test substations)
    # rather than applying the existing SXM grouping rules.
    if len(data):
        pivot = pd.crosstab(data["Workstation Name"], data["Family"])
        pivot = pivot.reindex(columns=columns, fill_value=0).sort_index(key=lambda x: x.str.casefold())
    else:
        pivot = pd.DataFrame(columns=columns, index=pd.Index([], name="Workstation Name"), dtype=int)
    pivot.columns.name = None
    pivot["Grand Total"] = pivot.sum(axis=1).astype(int)
    totals = pivot.sum(axis=0).astype(int)
    pivot = pivot.reset_index()
    pivot = pd.concat([pivot, pd.DataFrame([{"Workstation Name": "Grand Total", **totals.to_dict()}])], ignore_index=True)
    unknown = pn[family.isna()].replace("", "(blank)").value_counts().rename_axis("Product PN").reset_index(name="Rows")
    audit = {
        "Source rows": len(frame),
        "Rows in recognized families": int(family.notna().sum()),
        "Rows with unclassified PN": int(family.isna().sum()),
        "Rows in selected families": int(is_selected.sum()),
        "Rows outside selected recognized families": int((family.notna() & ~is_selected).sum()),
        "Blank SN rows in selected families": int((is_selected & sn.eq("")).sum()),
        "Counted Product SN rows": int(counted.sum()),
    }
    assert audit["Source rows"] == audit["Rows in recognized families"] + audit["Rows with unclassified PN"]
    assert audit["Rows in selected families"] == audit["Counted Product SN rows"] + audit["Blank SN rows in selected families"]
    assert int(pivot.iloc[-1]["Grand Total"]) == audit["Counted Product SN rows"]
    return pivot, unknown, audit



def family_breakdowns(pivot: pd.DataFrame) -> dict[str, pd.DataFrame]:
    """Turn the internal pivot into two-column tables, excluding zero-count stations."""
    result = {}
    for family in FAMILIES:
        if family not in pivot.columns:
            continue
        stations = pivot.iloc[:-1][["Workstation Name", family]].copy()
        stations = stations.loc[stations[family].gt(0)].rename(columns={family: "Count of Product SN"})
        if not stations.empty:
            total = int(stations["Count of Product SN"].sum())
            assert total == int(pivot.iloc[-1][family])
            stations = pd.concat([stations, pd.DataFrame([{
                "Workstation Name": "Grand Total", "Count of Product SN": total
            }])], ignore_index=True)
        result[family] = stations.reset_index(drop=True)
    return result


def make_workbook(summary, unmapped, duplicate_sns, audit, family_report=None) -> bytes:
    """Export a plain, editable workbook without embedded input data."""
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        summary.to_excel(writer, index=False, sheet_name="SXM Summary")
        pd.DataFrame(list(audit.items()), columns=["Check", "Result"]).to_excel(
            writer, index=False, sheet_name="Review")
        unmapped.to_excel(writer, index=False, sheet_name="Unmapped Stations")
        duplicate_sns.to_excel(writer, index=False, sheet_name="Duplicate SNs")
        if family_report is not None:
            pivot, unknown_pns, family_audit = family_report
            for family, table in family_breakdowns(pivot).items():
                table.to_excel(writer, index=False, sheet_name=family)
                if table.empty:
                    writer.book[family].cell(2, 1, "No records available")
            unknown_pns.to_excel(writer, index=False, sheet_name="Unclassified PNs")
            pd.DataFrame(list(family_audit.items()), columns=["Check", "Result"]).to_excel(
                writer, index=False, sheet_name="PG Review")
        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            if ws.title not in {"SXM Summary", *FAMILIES}:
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
        if family_report is not None:
            for family in FAMILIES:
                if family in writer.book.sheetnames:
                    ws = writer.book[family]
                    if ws.cell(ws.max_row, 1).value == "Grand Total":
                        for cell in ws[ws.max_row]:
                            cell.font = Font(bold=True)
    return output.getvalue()
