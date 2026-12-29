import streamlit as st
import pandas as pd
import numpy as np
from docx import Document
import hashlib
import os
import zipfile
from pathlib import Path
from copy import deepcopy
from io import BytesIO
from lxml import etree

# =========================================================
# PAGE CONFIG
# =========================================================
st.set_page_config(
    page_title="RDC orders - BOL Generator",
    page_icon="📦",
    layout="wide"
)

# =========================================================
# CONSTANTS / FILE PATHS
# =========================================================
BASE_DIR = Path(__file__).resolve().parent
ASSETS_DIR = BASE_DIR

LTL_QTY_PATH = ASSETS_DIR / "LTL_qty_updated_7.28.26.xlsx"
RDC_LIST_PATH = ASSETS_DIR / "RDC_list.xlsx"
CARRIER_MAP_PATH = ASSETS_DIR / "Carrier List 2026 Rev 11.12.26.xlsx"
CUBE_PATH = ASSETS_DIR / "Cube_mapping.xlsx"
BOL_TEMPLATE_PATH = ASSETS_DIR / "BOL_RDC_template.docx"
MANIFEST_TEMPLATE_PATH = ASSETS_DIR / "Master Manifest_template.docx"

MAX_TEMPLATE_ROWS = 5
MAX_TRUCK_WEIGHT_LBS = 44000
INT_TRUCK_WEIGHT_LBS = 42500
UNMAPPED_TRUCK_WEIGHT_LBS = 42500
MAX_FLOOR_UNITS_PER_TRUCK = 24
STACKABLE_MATERIALS = {"610010005394", "610010005396"}
MANUAL_WEIGHT_CUBE_REVIEW_MATERIALS = {"610110001491"}
STACKABLE_MATERIAL_INDEX = {
    material: index
    for index, material in enumerate(sorted(STACKABLE_MATERIALS))
}
TRUCK_ANALYSIS_VERSION = 16
TRUCK_SPLIT_COLUMNS = [
    "SID",
    "DN#",
    "Truck",
    "Carrier Code",
    "Truck Type",
    "Purchase Order No",
    "Customer",
    "Name 1",
    "Description",
    "Sales document",
    "Doc. Date",
    "Material",
    "Material Description",
    "Batch",
    "Sales unit",
    "Order Quantity",
    "Confirmed Qty",
    "Gross weight (lbs)",
    "Truck Total Quantity",
    "Truck Total Pallet Count",
    "Truck Total Weight (lbs)",
    "Truck Total Cube (cu ft)",
    "Floor Units"
]
TRUCK_SPLIT_INPUT_COLUMNS = [
    "Purchase order no.",
    "Customer",
    "Name 1",
    "Description",
    "Sales document",
    "Material",
    "Material Description",
    "Batch",
    "Sales unit",
    "Order Quantity",
    "Confirmed Qty",
    "Gross weight"
]

# =========================================================
# WORD DOCUMENT PROCESSING FUNCTIONS
# =========================================================
def _replace_in_paragraph(paragraph, replacements):
    full_text = "".join(run.text for run in paragraph.runs)
    if not full_text:
        return

    replaced = full_text
    for k, v in replacements.items():
        replaced = replaced.replace(k, str(v))

    if replaced != full_text and paragraph.runs:
        paragraph.runs[0].text = replaced
        for run in paragraph.runs[1:]:
            run.text = ""


def _replace_in_table(table, replacements):
    for row in table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                _replace_in_paragraph(p, replacements)
            for t in cell.tables:
                _replace_in_table(t, replacements)


def fill_template_doc(template_path, replacements):
    doc = Document(template_path)

    for p in doc.paragraphs:
        _replace_in_paragraph(p, replacements)

    for t in doc.tables:
        _replace_in_table(t, replacements)

    for section in doc.sections:
        for p in section.header.paragraphs:
            _replace_in_paragraph(p, replacements)
        for t in section.header.tables:
            _replace_in_table(t, replacements)

        for p in section.footer.paragraphs:
            _replace_in_paragraph(p, replacements)
        for t in section.footer.tables:
            _replace_in_table(t, replacements)

    return doc


def append_doc_content(master_doc, sub_doc):
    for element in sub_doc.element.body:
        if element.tag.endswith("sectPr"):
            continue
        master_doc.element.body.append(deepcopy(element))


def prepend_doc_content(main_doc, prefix_doc):
    body = main_doc.element.body

    to_insert = [
        deepcopy(el) for el in prefix_doc.element.body
        if not el.tag.endswith("sectPr")
    ]

    pgbrk_xml = (
        '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:r><w:br w:type="page"/></w:r></w:p>'
    )
    to_insert.append(etree.fromstring(pgbrk_xml))

    for el in reversed(to_insert):
        body.insert(0, el)


# =========================================================
# MANIFEST FUNCTIONS
# =========================================================
def build_po_summary(sid, upload_merged, truck=None):
    sid_df = upload_merged[upload_merged["SID"] == sid]
    if truck is not None and "Truck" in sid_df.columns:
        sid_df = sid_df[sid_df["Truck"] == truck]
    po_summary = (
        sid_df
        .groupby(["SID", "Purchase order no."], as_index=False)
        .agg({
            "Gross weight": "sum",
            "RDC names": "first",
            "Codice RDC": "first",
            "Carrier_mapped": "first",
            "SCAC Code": "first",
            "Cube_po": "sum",
            "Pallet_qty": "sum"
        })
    )
    # Convert from kg to lbs + add pallet weight
    po_summary["Gross weight"] = po_summary["Gross weight"]*2.205 + po_summary["Pallet_qty"]*46
    po_summary["Gross weight"] = po_summary["Gross weight"].astype(int)
    po_summary["Pallet_qty"] = po_summary["Pallet_qty"].fillna(0).astype(int)
    return po_summary


def build_manifest_replacements(sid, po_summary, carrier_name, scac, shipment_rows):
    pickup_date = pd.to_datetime(shipment_rows["Pickup Date"].iloc[0], errors="coerce")
    delivery_date = pickup_date + pd.Timedelta(days=1) if pd.notna(pickup_date) else pd.NaT

    # instead of using tot weight from VPX, sum the POs weight from SAP
    total_weight = po_summary["Gross weight"].sum()

    replacements = {
        "{{SID}}": sid,
        "{{CARRIER NAME}}": carrier_name,
        "{{SCAC}}": scac,
        "{{TOTWEIGHT}}": f"{int(total_weight):,}",
        "{{TOTCUBE}}": f"{int(shipment_rows['Cube'].iloc[0]):,}",
        "{{PICKUP}}": pickup_date.strftime("%m/%d/%Y") if pd.notna(pickup_date) else "",
        "{{DELIVERY}}": delivery_date.strftime("%m/%d/%Y") if pd.notna(delivery_date) else "",
        "{{RECEIVER}}": "MCDONOUGH IFC",
        **{f"{{{{PO_{i}}}}}": "" for i in range(1, MAX_TEMPLATE_ROWS + 1)},
        **{f"{{{{RDC_{i}}}}}": "" for i in range(1, MAX_TEMPLATE_ROWS + 1)},
        **{f"{{{{Weight_{i}}}}}": "" for i in range(1, MAX_TEMPLATE_ROWS + 1)},
        **{f"{{{{Cube_{i}}}}}": "" for i in range(1, MAX_TEMPLATE_ROWS + 1)},
    }
    return replacements


def _get_row_data_for_po(po_row):
    return {
        "stop": "FINAL",
        "sid": str(po_row["SID"]),
        "po": str(po_row["Purchase order no."]),
        "supplier": "ATLAS CONCORDE - MT PLEASANT",
        "dest": str(po_row["Codice RDC"]),
        "qty": "",
        "haz": "",
        "weight": f"{int(po_row['Gross weight']):,}",
        "cube": f"{int(po_row['Cube_po']):,}",
        "pct_truck": "",
        "case": "",
        "exp_pallets": str(int(po_row["Pallet_qty"])),
        "rec_pallets": ""
    }


def _fill_detail_row(table_row, rd):
    cell_values = [
        rd["stop"], rd["sid"], rd["po"], rd["supplier"], rd["dest"],
        rd["qty"], rd["haz"], rd["weight"], rd["cube"],
        rd["pct_truck"], rd["case"], rd["exp_pallets"], rd["rec_pallets"]
    ]

    cells = table_row.cells

    for j, val in enumerate(cell_values):
        if j < len(cells):
            cell = cells[j]

            if not cell.paragraphs:
                p = cell.add_paragraph()
            else:
                p = cell.paragraphs[0]

            p.text = str(val)

            for extra_p in cell.paragraphs[1:]:
                extra_p._element.getparent().remove(extra_p._element)


def _clear_detail_row(table_row):
    empty = {
        "stop": "", "sid": "", "po": "", "supplier": "", "dest": "",
        "qty": "", "haz": "", "weight": "", "cube": "",
        "pct_truck": "", "case": "", "exp_pallets": "", "rec_pallets": ""
    }
    _fill_detail_row(table_row, empty)


def fill_manifest_table_rows(doc, po_rows_list):
    detail_table = doc.tables[-1]
    data_rows = detail_table.rows[1:]
    n_pos = len(po_rows_list)
    n_template = len(data_rows)

    for i, tr in enumerate(data_rows):
        if i < n_pos:
            _fill_detail_row(tr, po_rows_list[i])
        else:
            _clear_detail_row(tr)

    if n_pos > n_template:
        last_tr = data_rows[-1]
        for i in range(n_template, n_pos):
            new_tr = deepcopy(last_tr._tr)
            detail_table._tbl.append(new_tr)
            new_row = detail_table.rows[-1]
            _fill_detail_row(new_row, po_rows_list[i])


def create_manifest_doc(manifest_template_path, sid, shipment_rows, upload_merged, truck=None):
    carrier_name = shipment_rows["Carrier_mapped"].iloc[0]
    scac = shipment_rows["SCAC Code"].iloc[0]

    po_summary = build_po_summary(sid, upload_merged, truck)
    replacements = build_manifest_replacements(sid, po_summary, carrier_name, scac, shipment_rows)

    doc = fill_template_doc(manifest_template_path, replacements)

    po_rows_list = [
        _get_row_data_for_po(po_row)
        for _, po_row in po_summary.iterrows()
    ]

    fill_manifest_table_rows(doc, po_rows_list)
    return doc


# =========================================================
# FILE READING HELPERS
# =========================================================
def read_multiple_planex_csv(planex_files, accepted_only=True):
    cols = {
        "Shipment ID": str,
        "Purchase Order(s)": str,
        "Destination ID": str,
        "Carrier Code": str,
        "Weight": float,
        "Cube": float,
        "Quantity": float
    }

    dfs = []
    for f in planex_files:
        f.seek(0)
        temp = pd.read_csv(f, dtype=cols)
        temp["source_file"] = f.name
        dfs.append(temp)

    df_upload_planex = pd.concat(dfs, ignore_index=True)
    if accepted_only:
        df_upload_planex = df_upload_planex[df_upload_planex["Shipment Status"] == "Accepted"].copy()
    for column in ["Shipment ID", "Destination ID", "Carrier Code"]:
        df_upload_planex[column] = df_upload_planex[column].map(
            _normalize_open_order_value
        )
    df_upload_planex["Weight"] = df_upload_planex["Weight"].fillna(0).astype(int)
    df_upload_planex["Cube"] = df_upload_planex["Cube"].fillna(0).astype(int)
    df_upload_planex["Quantity"] = df_upload_planex["Quantity"].fillna(0).astype(int)

    return df_upload_planex


def read_multiple_open_orders_excel(order_files, bol_rows_only=True):
    cols_as_str = {
        "Purchase order no.": str,
        "Customer": str,
        "SID": str,
        "DN#": str,
        "Material": str,
        "Carrier": str
    }

    dfs = []
    for f in order_files:
        f.seek(0)
        temp = pd.read_excel(f, dtype=cols_as_str)
        temp.columns = [
            str(column).strip().lstrip("\ufeff")
            for column in temp.columns
        ]
        temp = temp.rename(columns={
            "Sales Doc.": "Sales document",
            "SU": "Sales unit",
            "Confirmed Quantity": "Confirmed Qty",
            "Document Date": "Doc. Date"
        })
        for col in cols_as_str.keys():
            if col in temp.columns:
                temp[col] = temp[col].map(_normalize_open_order_value)
        temp["source_file"] = f.name
        dfs.append(temp)

    df_upload = pd.concat(dfs, ignore_index=True)

    cols_to_drop = [c for c in ["Unnamed: 31", "Unnamed: 32", "Unnamed: 33", "source_file"] if c in df_upload.columns]
    df_upload = df_upload.drop(columns=cols_to_drop, errors="ignore")
    df_upload = df_upload.drop_duplicates()

    if bol_rows_only:
        if "DN#" not in df_upload.columns:
            raise ValueError("The RDC Open Orders file is missing the required 'DN#' column.")
        df_upload = df_upload[df_upload["DN#"].notna()]
    for column in ["Purchase order no.", "Customer", "Material", "SID", "DN#"]:
        if column in df_upload.columns:
            df_upload[column] = df_upload[column].map(_normalize_open_order_value)
    df_upload = df_upload.reset_index(drop=True)

    return df_upload


def read_completed_truck_split_excel(uploaded_file):
    uploaded_file.seek(0)
    df_orders = pd.read_excel(uploaded_file)
    df_orders.columns = [
        str(column).strip().lstrip("\ufeff")
        for column in df_orders.columns
    ]
    df_orders = df_orders.rename(columns={
        "Purchase Order No": "Purchase order no.",
        "Gross weight (kg)": "Gross weight"
    })
    if "Gross weight" not in df_orders.columns and "Gross weight (lbs)" not in df_orders.columns:
        raise ValueError(
            "The completed truck split workbook must include either 'Gross weight (kg)' "
            "or 'Gross weight (lbs)'."
        )

    required_columns = [
        "DN#",
        "Truck",
        "Purchase order no.",
        "Customer",
        "Material",
        "Order Quantity"
    ]
    missing_columns = [
        column for column in required_columns
        if column not in df_orders.columns
    ]
    if missing_columns:
        raise ValueError(
            "The completed truck split workbook is missing required columns: "
            + ", ".join(missing_columns)
        )

    df_orders["Purchase order no."] = df_orders["Purchase order no."].map(
        _normalize_open_order_value
    )
    df_orders = df_orders[
        df_orders["Purchase order no."].notna()
        & df_orders["Purchase order no."].astype(str).str.strip().ne("")
    ].copy().reset_index(drop=True)
    if df_orders.empty:
        raise ValueError("The completed truck split workbook has no order lines.")

    for column in ["SID", "DN#", "Truck"]:
        if column not in df_orders.columns:
            df_orders[column] = pd.NA
        df_orders[column] = df_orders[column].map(_normalize_open_order_value)
        df_orders[column] = df_orders[column].mask(
            df_orders[column].astype("string").str.strip().str.lower().isin(
                {"", "nan", "none"}
            )
        )
    for column in ["Customer", "Material"]:
        df_orders[column] = df_orders[column].map(_normalize_open_order_value)
    if "Name 1" in df_orders.columns:
        df_orders["Name 1"] = df_orders["Name 1"].map(
            _normalize_open_order_value
        )

    missing_truck = (
        df_orders["Truck"].isna()
        | df_orders["Truck"].str.lower().str.startswith("unassigned", na=False)
    )
    missing_dn = df_orders["DN#"].isna()
    incomplete_rows = missing_truck | missing_dn
    issues = []
    for row_index in df_orders.index[incomplete_rows]:
        missing_fields = []
        if missing_truck.loc[row_index]:
            missing_fields.append("assigned Truck")
        if missing_dn.loc[row_index]:
            missing_fields.append("DN#")
        issues.append({
            "Order line": int(row_index) + 1,
            "Purchase Order No": df_orders.loc[row_index, "Purchase order no."],
            "SID": df_orders.loc[row_index, "SID"],
            "Truck": df_orders.loc[row_index, "Truck"],
            "Issue": "Missing " + ", ".join(missing_fields)
        })

    group_columns = ["SID", "Truck", "Customer"]
    if "Name 1" in df_orders.columns:
        group_columns.append("Name 1")
    df_orders["_truck_split_group"] = df_orders.groupby(
        group_columns,
        dropna=False,
        sort=False
    ).ngroup()

    matching_orders = df_orders.loc[~missing_truck].copy()
    matching_orders["Order Quantity"] = pd.to_numeric(
        matching_orders["Order Quantity"],
        errors="coerce"
    )
    valid_orders = df_orders.loc[~incomplete_rows].copy()
    valid_orders["Order Quantity"] = pd.to_numeric(
        valid_orders["Order Quantity"],
        errors="coerce"
    )
    if valid_orders["Order Quantity"].isna().any():
        raise ValueError(
            "The completed truck split workbook contains invalid order quantity values."
        )
    weight_column = (
        "Gross weight"
        if "Gross weight" in valid_orders.columns
        else "Gross weight (lbs)"
    )
    valid_orders[weight_column] = pd.to_numeric(
        valid_orders[weight_column],
        errors="coerce"
    )
    if valid_orders[weight_column].isna().any():
        raise ValueError(
            "The completed truck split workbook contains invalid gross weight values."
        )
    return (
        valid_orders.reset_index(drop=True),
        pd.DataFrame(
            issues,
            columns=["Order line", "Purchase Order No", "SID", "Truck", "Issue"]
        ),
        matching_orders.reset_index(drop=True)
    )


def _normalize_open_order_value(value):
    if pd.isna(value):
        return pd.NA
    if isinstance(value, (int, np.integer)):
        return str(value)
    if isinstance(value, (float, np.floating)) and np.isfinite(value) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _normalize_doc_date(value):
    if pd.isna(value) or (isinstance(value, str) and not value.strip()):
        return pd.NaT
    parsed_date = pd.to_datetime(value, errors="coerce")
    if pd.isna(parsed_date):
        raise ValueError(f"Invalid Doc. Date value: {value!r}")
    return parsed_date.date()


def build_planex_po_pairs(df_planex):
    pairs = []
    for shipment_id, purchase_orders in df_planex[
        ["Shipment ID", "Purchase Order(s)"]
    ].itertuples(index=False, name=None):
        shipment_id = "" if pd.isna(shipment_id) else str(shipment_id).strip()
        purchase_orders = "" if pd.isna(purchase_orders) else str(purchase_orders)
        if not shipment_id or shipment_id.lower() in {"nan", "none"}:
            continue

        for purchase_order in purchase_orders.split(","):
            purchase_order = purchase_order.strip()
            if purchase_order and purchase_order.lower() not in {"nan", "none"}:
                pairs.append({
                    "Shipment ID": shipment_id,
                    "Purchase order no.": purchase_order
                })

    return pd.DataFrame(
        pairs,
        columns=["Shipment ID", "Purchase order no."]
    ).drop_duplicates()


def build_planex_update_issues(
    original_planex,
    updated_planex,
    relevant_purchase_orders=None
):
    issue_columns = [
        "Record Type",
        "Purchase Order No",
        "Previous SID",
        "Current SID",
        "Issue"
    ]
    old_pairs = build_planex_po_pairs(original_planex)
    new_pairs = build_planex_po_pairs(updated_planex)
    if relevant_purchase_orders is not None:
        old_pairs = old_pairs[
            old_pairs["Purchase order no."].isin(relevant_purchase_orders)
        ]
    current_sids_by_po = new_pairs.groupby("Purchase order no.")[
        "Shipment ID"
    ].agg(lambda values: sorted(set(values)))

    issues = []
    for purchase_order in sorted(old_pairs["Purchase order no."].unique()):
        previous_sids = sorted(
            old_pairs.loc[
                old_pairs["Purchase order no."].eq(purchase_order),
                "Shipment ID"
            ].unique()
        )
        current_sids = current_sids_by_po.get(purchase_order, [])
        if not current_sids:
            issues.append({
                "Record Type": "PO association",
                "Purchase Order No": purchase_order,
                "Previous SID": ", ".join(previous_sids),
                "Current SID": "",
                "Issue": "Previously assigned PO has no SID in updated Vendor Planex"
            })
        elif len(current_sids) > 1 and set(current_sids) != set(previous_sids):
            issues.append({
                "Record Type": "PO association",
                "Purchase Order No": purchase_order,
                "Previous SID": ", ".join(previous_sids),
                "Current SID": ", ".join(current_sids),
                "Issue": "PO maps to multiple SIDs in updated Vendor Planex"
            })

    previously_accepted_sids = set(
        original_planex.loc[
            original_planex["Shipment Status"]
            .fillna("")
            .astype(str)
            .str.strip()
            .str.lower()
            .eq("accepted"),
            "Shipment ID"
        ].dropna().astype(str).str.strip()
    ) & set(old_pairs["Shipment ID"])
    updated_status = updated_planex.copy()
    updated_status["Shipment ID"] = updated_status["Shipment ID"].fillna("").astype(str).str.strip()
    updated_status["Shipment Status"] = (
        updated_status["Shipment Status"].fillna("").astype(str).str.strip()
    )
    for shipment_id in sorted(previously_accepted_sids):
        matching_rows = updated_status[
            updated_status["Shipment ID"].eq(shipment_id)
        ]
        statuses = sorted(
            set(matching_rows["Shipment Status"].tolist())
        )
        if not statuses:
            issue = "Previously Accepted SID is missing from updated Vendor Planex"
            current_status = ""
        elif any(status.lower() != "accepted" for status in statuses):
            current_status = ", ".join(status or "Blank status" for status in statuses)
            issue = "Previously Accepted SID is no longer Accepted"
        else:
            continue
        issues.append({
            "Record Type": "Shipment status",
            "Purchase Order No": "",
            "Previous SID": shipment_id,
            "Current SID": shipment_id if statuses else "",
            "Issue": issue + (f" (current status: {current_status})" if statuses else "")
        })

    return pd.DataFrame(issues, columns=issue_columns)


def build_current_planex_po_issues(completed_orders, updated_planex):
    issue_columns = ["Purchase Order No", "Shipment ID", "Issue"]
    all_pairs = build_planex_po_pairs(updated_planex)
    accepted_status = (
        updated_planex["Shipment Status"]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.lower()
        .eq("accepted")
    )
    accepted_pairs = build_planex_po_pairs(updated_planex.loc[accepted_status])
    accepted_sid_counts = accepted_pairs.groupby(
        "Purchase order no."
    )["Shipment ID"].nunique()
    all_sids_by_po = all_pairs.groupby("Purchase order no.")["Shipment ID"].agg(
        lambda values: sorted(set(values))
    )
    statuses_by_sid = updated_planex.assign(
        **{
            "Shipment Status": updated_planex["Shipment Status"]
            .fillna("")
            .astype(str)
            .str.strip()
        }
    ).groupby("Shipment ID")["Shipment Status"].agg(
        lambda values: sorted(set(values))
    )

    issues = []
    purchase_orders = sorted(
        completed_orders["Purchase order no."].dropna().astype(str).unique()
    )
    for purchase_order in purchase_orders:
        accepted_sid_count = int(accepted_sid_counts.get(purchase_order, 0))
        if accepted_sid_count > 1:
            issues.append({
                "Purchase Order No": purchase_order,
                "Shipment ID": ", ".join(
                    accepted_pairs.loc[
                        accepted_pairs["Purchase order no."].eq(purchase_order),
                        "Shipment ID"
                    ].unique()
                ),
                "Issue": "PO maps to multiple Accepted SIDs in updated Vendor Planex"
            })
            continue
        if accepted_sid_count == 1:
            continue

        current_sids = all_sids_by_po.get(purchase_order, [])
        if not current_sids:
            issue = "PO not found in updated Vendor Planex"
            shipment_ids = ""
        else:
            current_statuses = sorted({
                status
                for shipment_id in current_sids
                for status in statuses_by_sid.get(shipment_id, [])
            })
            issue = "PO has no Accepted SID in updated Vendor Planex"
            if current_statuses:
                issue += " (current status: " + ", ".join(
                    status or "Blank status"
                    for status in current_statuses
                ) + ")"
            shipment_ids = ", ".join(current_sids)
        issues.append({
            "Purchase Order No": purchase_order,
            "Shipment ID": shipment_ids,
            "Issue": issue
        })

    return pd.DataFrame(issues, columns=issue_columns)


def reconcile_truck_groups_to_planex(truck_rows, updated_planex):
    issue_columns = [
        "Truck",
        "Previous SID",
        "Purchase Order(s)",
        "Truck Total Quantity",
        "Candidate SID(s)",
        "Issue"
    ]

    def shipment_candidates(planex_rows):
        candidates = []
        for shipment_id, rows in planex_rows.groupby("Shipment ID", dropna=True):
            shipment_id = _normalize_open_order_value(shipment_id)
            if pd.isna(shipment_id) or not shipment_id:
                continue
            pairs = build_planex_po_pairs(rows)
            purchase_orders = frozenset(pairs["Purchase order no."].astype(str))
            if not purchase_orders:
                continue
            quantities = pd.to_numeric(rows["Quantity"], errors="coerce").dropna().unique()
            candidates.append({
                "Shipment ID": shipment_id,
                "Purchase Orders": purchase_orders,
                "Quantity": float(quantities[0]) if len(quantities) == 1 else None
            })
        return candidates

    all_candidates = shipment_candidates(updated_planex)
    accepted_status = (
        updated_planex["Shipment Status"]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.lower()
        .eq("accepted")
    )
    accepted_candidates = shipment_candidates(updated_planex.loc[accepted_status])
    statuses_by_sid = updated_planex.assign(
        **{
            "Shipment Status": updated_planex["Shipment Status"]
            .fillna("")
            .astype(str)
            .str.strip()
        }
    ).groupby("Shipment ID")["Shipment Status"].agg(
        lambda values: sorted(set(values))
    )
    ifc_sids = set(
        updated_planex.loc[
            updated_planex["Destination ID"]
            .fillna("")
            .astype(str)
            .str.strip()
            .eq("XD16"),
            "Shipment ID"
        ].map(_normalize_open_order_value)
    )
    ifc_sids.discard(pd.NA)

    reconciliation_groups = []
    for row_index, row in truck_rows.iterrows():
        sid = _normalize_open_order_value(row.get("SID"))
        truck = _normalize_open_order_value(row.get("Truck"))
        original_group = row.get("_truck_split_group")
        if (
            pd.notna(sid)
            and sid in ifc_sids
            and pd.notna(truck)
        ):
            reconciliation_group = ("IFC", sid, truck)
        else:
            reconciliation_group = ("ORIGINAL", original_group)
        reconciliation_groups.append(reconciliation_group)
    reconciliation_groups = pd.Series(
        reconciliation_groups,
        index=truck_rows.index,
        dtype="object"
    )

    group_matches = {}
    group_candidates = {}
    group_details = {}
    for reconciliation_group, rows in truck_rows.groupby(
        reconciliation_groups,
        sort=False
    ):
        original_group_ids = rows["_truck_split_group"].dropna().unique()
        purchase_orders = frozenset(
            rows["Purchase order no."].dropna().astype(str).str.strip()
        )
        quantities = pd.to_numeric(rows["Order Quantity"], errors="coerce")
        if quantities.isna().any():
            total_quantity = None
        else:
            total_quantity = float(quantities.sum())

        matching_candidates = []
        if total_quantity is not None:
            matching_candidates = [
                candidate
                for candidate in accepted_candidates
                if (
                    candidate["Purchase Orders"] == purchase_orders
                    and candidate["Quantity"] is not None
                    and np.isclose(
                        candidate["Quantity"],
                        total_quantity,
                        rtol=0,
                        atol=1e-9
                    )
                )
            ]
        matching_sids = sorted({
            candidate["Shipment ID"]
            for candidate in matching_candidates
        })
        group_candidates[reconciliation_group] = matching_sids
        group_details[reconciliation_group] = {
            "Original Group IDs": set(original_group_ids),
            "Truck": ", ".join(sorted(rows["Truck"].dropna().astype(str).unique())),
            "Previous SID": ", ".join(sorted(rows["SID"].dropna().astype(str).unique())),
            "Purchase Order(s)": ", ".join(sorted(purchase_orders)),
            "PO Set": purchase_orders,
            "Truck Total Quantity": total_quantity
        }

    groups_by_sid = {}
    for reconciliation_group, shipment_ids in group_candidates.items():
        for shipment_id in shipment_ids:
            groups_by_sid.setdefault(shipment_id, []).append(reconciliation_group)

    issues = []
    for reconciliation_group, shipment_ids in group_candidates.items():
        details = group_details[reconciliation_group]
        issue = None
        reported_sids = shipment_ids
        if details["Truck Total Quantity"] is None:
            issue = "Truck group has a missing or invalid Order Quantity"
        elif not shipment_ids:
            exact_po_candidates = [
                candidate
                for candidate in all_candidates
                if candidate["Purchase Orders"] == details["PO Set"]
            ]
            exact_po_sids = sorted({
                candidate["Shipment ID"]
                for candidate in exact_po_candidates
            })
            if exact_po_sids:
                reported_sids = exact_po_sids
                candidate_details = []
                for candidate in exact_po_candidates:
                    shipment_id = candidate["Shipment ID"]
                    statuses = ", ".join(
                        status or "Blank status"
                        for status in statuses_by_sid.get(shipment_id, [])
                    ) or "Blank status"
                    quantity = candidate["Quantity"]
                    quantity_text = (
                        f"{quantity:g}"
                        if quantity is not None
                        else "inconsistent"
                    )
                    candidate_details.append(
                        f"{shipment_id} (status: {statuses}; quantity: {quantity_text})"
                    )
                issue = (
                    "No Accepted shipment matches this truck group's PO set and total "
                    "quantity; VPX candidates: " + "; ".join(candidate_details)
                )
            else:
                issue = (
                    "No updated Vendor Planex shipment has the same PO set"
                )
        elif len(shipment_ids) > 1:
            issue = "Multiple Accepted Vendor Planex shipments match this truck group"
        elif len(groups_by_sid[shipment_ids[0]]) > 1:
            issue = "Accepted Vendor Planex shipment also matches another truck group"

        if issue is None:
            for original_group_id in details["Original Group IDs"]:
                group_matches[original_group_id] = shipment_ids[0]
            continue

        issues.append({
            "Truck": details["Truck"],
            "Previous SID": details["Previous SID"],
            "Purchase Order(s)": details["Purchase Order(s)"],
            "Truck Total Quantity": details["Truck Total Quantity"],
            "Candidate SID(s)": ", ".join(reported_sids),
            "Issue": issue
        })

    return (
        pd.DataFrame(
            [
                {"_truck_split_group": original_group_id, "Resolved SID": shipment_id}
                for original_group_id, shipment_id in group_matches.items()
            ],
            columns=["_truck_split_group", "Resolved SID"]
        ),
        pd.DataFrame(issues, columns=issue_columns)
    )


def _pack_order_lines(
    line_weights,
    materials,
    pallet_quantities,
    weight_limit,
    floor_unit_limit
):
    line_weights = [int(np.ceil(round(weight, 6))) for weight in line_weights]
    nodes = []
    reachable = {(0, 0): (0, None)}

    for line_index, (line_weight, material, pallet_quantity) in enumerate(
        zip(line_weights, materials, pallet_quantities)
    ):
        pallet_quantity = int(np.ceil(pallet_quantity))
        if line_weight < 0 or line_weight > weight_limit or pallet_quantity < 0:
            continue

        stackable_index = STACKABLE_MATERIAL_INDEX.get(str(material))
        for (current_weight, stackable_parity), (
            current_floor_units,
            previous_node
        ) in list(reachable.items()):
            new_weight = current_weight + line_weight
            if new_weight > weight_limit:
                continue

            if stackable_index is None:
                added_floor_units = pallet_quantity
                new_parity = stackable_parity
            else:
                bit = 1 << stackable_index
                current_parity = int(bool(stackable_parity & bit))
                next_parity = (current_parity + pallet_quantity) % 2
                added_floor_units = (
                    int(np.ceil((current_parity + pallet_quantity) / 2))
                    - current_parity
                )
                new_parity = (
                    stackable_parity & ~bit
                ) | (next_parity * bit)

            new_floor_units = current_floor_units + added_floor_units
            if new_floor_units > floor_unit_limit:
                continue

            state = (new_weight, new_parity)
            existing = reachable.get(state)
            if existing is None or new_floor_units < existing[0]:
                nodes.append((line_index, previous_node))
                reachable[state] = (new_floor_units, len(nodes) - 1)

    best_weight = max(weight for weight, _ in reachable)
    _, node_index = min(
        (
            (floor_units, node_index)
            for (weight, _), (floor_units, node_index) in reachable.items()
            if weight == best_weight
        ),
        key=lambda state: state[0]
    )
    selected_lines = set()
    while node_index is not None:
        line_index, node_index = nodes[node_index]
        selected_lines.add(line_index)

    if not selected_lines and line_weights:
        selected_lines.add(0)

    return selected_lines


def _assign_floor_units_by_truck(split_rows):
    floor_units = pd.Series(index=split_rows.index, dtype="Int64")
    group_identifier = (
        "_truck_group"
        if "_truck_group" in split_rows.columns
        else "Shipment ID"
    )
    group_columns = [group_identifier, "Truck", "Material"]
    for (_, _, material), rows in split_rows.groupby(
        group_columns,
        dropna=False,
        sort=False
    ):
        pallets = pd.to_numeric(rows["Pallet_qty"], errors="coerce")
        if pallets.isna().any():
            continue

        pallet_counts = pallets.astype(int)
        if str(material) in STACKABLE_MATERIALS:
            row_floor_units = pallet_counts // 2
            extra_floor_units = (
                int(np.ceil(pallet_counts.sum() / 2))
                - int(row_floor_units.sum())
            )
            rows_with_unpaired_pallets = pallet_counts[pallet_counts % 2 == 1]
            row_floor_units.loc[
                rows_with_unpaired_pallets.index[:extra_floor_units]
            ] += 1
        else:
            row_floor_units = pallet_counts
        floor_units.loc[rows.index] = row_floor_units.astype(int)

    return floor_units


def _split_order_line_by_pallets(order_row, weight_limit):
    order_quantity = pd.to_numeric(order_row.get("Order Quantity"), errors="coerce")
    confirmed_quantity = pd.to_numeric(
        order_row.get("Confirmed Qty"),
        errors="coerce"
    )
    case_pallet = pd.to_numeric(order_row.get("Case_Pallet"), errors="coerce")
    gross_weight_kg = pd.to_numeric(order_row.get("Gross weight"), errors="coerce")
    if (
        pd.isna(order_quantity)
        or pd.isna(case_pallet)
        or pd.isna(gross_weight_kg)
        or order_quantity <= 0
        or case_pallet <= 0
        or gross_weight_kg < 0
    ):
        return None

    original_pallets = int(np.ceil(order_quantity / case_pallet))
    if original_pallets < 2:
        return None

    material = str(order_row.get("Material", ""))
    max_pallets_per_truck = (
        MAX_FLOOR_UNITS_PER_TRUCK * 2
        if material in STACKABLE_MATERIALS
        else MAX_FLOOR_UNITS_PER_TRUCK
    )
    cube_per_pallet = pd.to_numeric(order_row.get("Cube_sku"), errors="coerce")
    if pd.isna(cube_per_pallet):
        cube_per_pallet = 0

    remaining_quantity = float(order_quantity)
    split_lines = []
    while remaining_quantity > 0:
        remaining_pallets = int(np.ceil(remaining_quantity / case_pallet))
        max_candidate_pallets = min(
            remaining_pallets,
            max_pallets_per_truck
        )
        selected_line = None
        for pallet_count in range(max_candidate_pallets, 0, -1):
            quantity = min(remaining_quantity, pallet_count * case_pallet)
            actual_pallets = int(np.ceil(quantity / case_pallet))
            gross_kg = gross_weight_kg * quantity / order_quantity
            weight_lbs = gross_kg * 2.205 + actual_pallets * 46
            floor_units = (
                int(np.ceil(actual_pallets / 2))
                if material in STACKABLE_MATERIALS
                else actual_pallets
            )
            if (
                weight_lbs <= weight_limit
                and floor_units <= MAX_FLOOR_UNITS_PER_TRUCK
            ):
                selected_line = {
                    "Order Quantity": quantity,
                    "Confirmed Qty": (
                        confirmed_quantity * quantity / order_quantity
                        if pd.notna(confirmed_quantity)
                        else confirmed_quantity
                    ),
                    "Gross weight": gross_kg,
                    "Pallet_qty": actual_pallets,
                    "Weight (lbs)": weight_lbs,
                    "Cube_po": int(round(cube_per_pallet * actual_pallets))
                }
                break

        if selected_line is None:
            return None
        split_lines.append(selected_line)
        remaining_quantity -= selected_line["Order Quantity"]
        if np.isclose(remaining_quantity, 0):
            remaining_quantity = 0

    return split_lines if len(split_lines) > 1 else None


def _truck_group_identifier(row):
    shipment_id = _normalize_open_order_value(row.get("Shipment ID"))
    if pd.notna(shipment_id) and shipment_id.lower() not in {"", "nan", "none"}:
        return "SID:" + shipment_id

    destination = _normalize_open_order_value(row.get("Name 1"))
    if pd.isna(destination) or destination.lower() in {"", "nan", "none"}:
        destination = _normalize_open_order_value(row.get("Customer"))
    if pd.notna(destination) and destination.lower() not in {"", "nan", "none"}:
        return "DEST:" + destination
    return "ORDER:" + str(row.name)


def build_truck_split_output(
    order_weights,
    planex_pairs,
    ambiguous_pos,
    truck_summary,
    rdc_list_df
):
    missing_columns = [
        column for column in TRUCK_SPLIT_INPUT_COLUMNS
        if column not in order_weights.columns
    ]
    if missing_columns:
        raise ValueError(
            "The RDC Open Orders file is missing required truck-split columns: "
            + ", ".join(missing_columns)
        )

    valid_pairs = planex_pairs[
        ~planex_pairs["Purchase order no."].isin(ambiguous_pos)
    ].drop_duplicates()
    split_rows = order_weights.merge(
        valid_pairs,
        on="Purchase order no.",
        how="left",
        sort=False
    )
    summary_by_sid = truck_summary.set_index("Shipment ID")
    split_rows["_truck_group"] = split_rows.apply(_truck_group_identifier, axis=1)

    group_order = {
        group: order
        for order, group in enumerate(split_rows["_truck_group"].drop_duplicates())
    }
    expanded_rows = []
    for group, group_rows in split_rows.groupby("_truck_group", sort=False):
        first_row = group_rows.iloc[0]
        shipment_id = first_row["Shipment ID"]
        weight_limit = UNMAPPED_TRUCK_WEIGHT_LBS
        weight_check_applicable = True
        if pd.notna(shipment_id) and shipment_id in summary_by_sid.index:
            shipment_summary = summary_by_sid.loc[shipment_id]
            mapped_limit = shipment_summary["Weight limit (lbs)"]
            if shipment_summary["Status"] == "Customer Service review: carrier type":
                weight_check_applicable = False
                weight_limit = MAX_TRUCK_WEIGHT_LBS
            elif pd.notna(mapped_limit):
                weight_limit = int(mapped_limit)

        group_items = []
        pallet_split_used = False
        for _, order_row in group_rows.iterrows():
            order_weight = pd.to_numeric(order_row.get("Weight (lbs)"), errors="coerce")
            pallet_quantity = pd.to_numeric(order_row.get("Pallet_qty"), errors="coerce")
            material = str(order_row.get("Material", ""))
            if pd.isna(order_weight) or pd.isna(pallet_quantity):
                group_items.append(order_row.copy())
                continue

            floor_units = (
                int(np.ceil(pallet_quantity / 2))
                if material in STACKABLE_MATERIALS
                else int(pallet_quantity)
            )
            individual_weight_over_limit = (
                weight_check_applicable and order_weight > weight_limit
            )
            if (
                individual_weight_over_limit
                or floor_units > MAX_FLOOR_UNITS_PER_TRUCK
            ):
                pallet_splits = _split_order_line_by_pallets(
                    order_row,
                    weight_limit
                )
                if pallet_splits:
                    pallet_split_used = True
                    for pallet_split in pallet_splits:
                        split_row = order_row.copy()
                        for column, value in pallet_split.items():
                            split_row[column] = value
                        group_items.append(split_row)
                    continue
            group_items.append(order_row.copy())

        group_rows = pd.DataFrame(group_items).reset_index(drop=True)
        group_weight = pd.to_numeric(
            group_rows["Weight (lbs)"],
            errors="coerce"
        )
        group_pallets = pd.to_numeric(group_rows["Pallet_qty"], errors="coerce")
        known_weights = group_weight.notna().all()
        known_pallets = group_pallets.notna().all()
        total_weight = group_weight.sum() if known_weights else np.nan
        floor_units = 0
        if known_pallets:
            for material, material_rows in group_rows.groupby(
                "Material",
                dropna=False,
                sort=False
            ):
                material_pallets = pd.to_numeric(
                    material_rows["Pallet_qty"],
                    errors="coerce"
                ).sum()
                floor_units += (
                    int(np.ceil(material_pallets / 2))
                    if str(material) in STACKABLE_MATERIALS
                    else int(material_pallets)
                )

        needs_split = (
            pallet_split_used
            or (
                weight_check_applicable
                and known_weights
                and total_weight > weight_limit
            )
            or (known_pallets and floor_units > MAX_FLOOR_UNITS_PER_TRUCK)
        )
        remaining_rows = list(group_rows.index)
        truck_number = 1
        truck_names = {}
        while remaining_rows and needs_split and known_weights and known_pallets:
            weights = pd.to_numeric(
                group_rows.loc[remaining_rows, "Weight (lbs)"],
                errors="coerce"
            )
            pallet_quantities = pd.to_numeric(
                group_rows.loc[remaining_rows, "Pallet_qty"],
                errors="coerce"
            )
            selected_positions = _pack_order_lines(
                weights.tolist(),
                group_rows.loc[remaining_rows, "Material"].tolist(),
                pallet_quantities.tolist(),
                weight_limit,
                MAX_FLOOR_UNITS_PER_TRUCK
            )
            selected_indices = [
                remaining_rows[position]
                for position in selected_positions
            ]
            for row_index in selected_indices:
                truck_names[row_index] = truck_number
            remaining_rows = [
                row_index
                for row_index in remaining_rows
                if row_index not in selected_indices
            ]
            truck_number += 1

        for row_index in group_rows.index:
            truck_number_for_row = truck_names.get(row_index, 1)
            original_row = group_rows.loc[row_index].copy()
            original_row["_truck_group"] = group
            original_row["_truck_group_order"] = group_order[group]
            original_row["_truck_number"] = truck_number_for_row
            sid_is_missing = pd.isna(original_row["Shipment ID"]) or (
                str(original_row["Shipment ID"]).strip().lower()
                in {"", "nan", "none"}
            )
            if sid_is_missing:
                original_row["Truck"] = (
                    f"Unassigned - Truck {truck_number_for_row}"
                    if needs_split
                    else "Unassigned"
                )
            else:
                original_row["Truck"] = f"Truck {truck_number_for_row}"
            expanded_rows.append(original_row)

    # Series names are reused across shipment groups, so discard them as row indices.
    split_rows = pd.DataFrame(expanded_rows).reset_index(drop=True)
    if "Doc. Date" in split_rows.columns:
        split_rows["Doc. Date"] = split_rows["Doc. Date"].map(
            _normalize_doc_date
        )
    split_rows["SID"] = split_rows["Shipment ID"].fillna("")
    split_rows["DN#"] = ""
    split_rows["Gross weight (lbs)"] = split_rows["Weight (lbs)"].round().astype("Int64")
    summary_by_sid = truck_summary.set_index("Shipment ID")
    split_rows["Carrier Code"] = split_rows["SID"].map(
        summary_by_sid["Carrier Code"]
    ).fillna("")
    split_rows["Destination ID"] = split_rows["SID"].map(
        summary_by_sid["Destination ID"]
    ).fillna("")
    dfc_destination_ids = set(
        rdc_list_df.loc[
            rdc_list_df["RDC names"].astype(str).str.contains(
                "DFC",
                case=False,
                na=False
            ),
            "Codice RDC"
        ].map(_normalize_open_order_value).dropna()
    )
    destination_ids = split_rows["Destination ID"].fillna("").astype(str).map(
        lambda value: {
            item.strip()
            for item in value.split(",")
            if item.strip()
        }
    )
    name_1 = split_rows["Name 1"].fillna("").astype(str).str.upper()
    split_rows["Truck Type"] = np.select(
        [
            destination_ids.map(lambda values: bool(values & dfc_destination_ids)),
            name_1.str.contains("IFC", regex=False),
            name_1.str.contains("RDC", regex=False)
        ],
        ["DFC", "IFC", "RDC"],
        default=""
    )
    split_rows["Truck Total Quantity"] = split_rows.groupby(
        ["_truck_group", "Truck"]
    )["Order Quantity"].transform("sum")
    split_rows["Truck Total Pallet Count"] = split_rows.groupby(
        ["_truck_group", "Truck"]
    )["Pallet_qty"].transform("sum").astype("Int64")
    truck_weight_totals = split_rows.groupby(
        ["_truck_group", "Truck"]
    )["Gross weight (lbs)"].transform(
        lambda weights: weights.sum() if weights.notna().all() else pd.NA
    )
    split_rows["Truck Total Weight (lbs)"] = truck_weight_totals.astype("Int64")
    split_rows["Truck Total Cube (cu ft)"] = split_rows.groupby(
        ["_truck_group", "Truck"]
    )["Cube_po"].transform("sum").astype("Int64")
    split_rows["Floor Units"] = _assign_floor_units_by_truck(split_rows)
    split_rows = split_rows.sort_values(
        ["_truck_group_order", "_truck_number"],
        kind="stable"
    )
    split_rows = split_rows.rename(columns={"Purchase order no.": "Purchase Order No"})
    return split_rows.reindex(columns=TRUCK_SPLIT_COLUMNS)


def build_truck_load_summary(
    df_planex,
    df_orders,
    ltl_qty_df,
    carrier_df,
    df_cube,
    rdc_list_df
):
    planex_pairs = build_planex_po_pairs(df_planex)

    orders = df_orders.copy()
    if "Material" in orders.columns:
        orders["Material"] = orders["Material"].map(_normalize_open_order_value)
    orders["Purchase order no."] = orders["Purchase order no."].fillna("").astype(str).str.strip()
    orders = orders[
        ~orders["Purchase order no."].str.lower().isin({"", "nan", "none"})
    ].copy()

    order_weights = pd.merge(
        orders,
        ltl_qty_df[["SAP Code", "Case_Pallet"]],
        left_on="Material",
        right_on="SAP Code",
        how="left"
    )
    order_weights = order_weights.merge(
        df_cube[["Cod_articolo", "Cube_sku"]],
        left_on="Material",
        right_on="Cod_articolo",
        how="left"
    )
    order_weights["Gross weight"] = pd.to_numeric(order_weights["Gross weight"], errors="coerce")
    order_weights["Order Quantity"] = pd.to_numeric(order_weights["Order Quantity"], errors="coerce")
    order_weights["Case_Pallet"] = pd.to_numeric(order_weights["Case_Pallet"], errors="coerce")
    order_weights["Pallet_qty"] = np.ceil(
        order_weights["Order Quantity"] / order_weights["Case_Pallet"]
    )
    order_weights["Cube_po"] = (
        pd.to_numeric(order_weights["Cube_sku"], errors="coerce")
        * order_weights["Pallet_qty"]
    ).fillna(0).round().astype(int)
    order_weights["Weight data issue"] = (
        order_weights["Gross weight"].isna()
        | order_weights["Order Quantity"].isna()
        | order_weights["Case_Pallet"].isna()
        | ~np.isfinite(order_weights["Gross weight"])
        | ~np.isfinite(order_weights["Order Quantity"])
        | ~np.isfinite(order_weights["Case_Pallet"])
        | order_weights["Case_Pallet"].le(0)
        | order_weights["Gross weight"].lt(0)
        | order_weights["Order Quantity"].lt(0)
    )
    order_weights["Weight (lbs)"] = (
        order_weights["Gross weight"] * 2.205 + order_weights["Pallet_qty"] * 46
    )
    order_weights.loc[order_weights["Weight data issue"], "Weight (lbs)"] = np.nan

    po_weights = (
        order_weights
        .groupby("Purchase order no.", as_index=False)
        .agg({
            "Weight (lbs)": lambda weights: weights.sum() if weights.notna().all() else np.nan,
            "Weight data issue": "any"
        })
    )

    sid_counts = planex_pairs.groupby("Purchase order no.")["Shipment ID"].nunique()
    ambiguous_pos = set(sid_counts[sid_counts > 1].index)
    mapped_pos = set(planex_pairs["Purchase order no."])
    open_order_pos = set(orders["Purchase order no."])
    unmatched_pos = sorted(open_order_pos - mapped_pos)

    unique_pairs = planex_pairs[
        ~planex_pairs["Purchase order no."].isin(ambiguous_pos)
    ]
    assignments = (
        unique_pairs[unique_pairs["Purchase order no."].isin(open_order_pos)]
        .merge(po_weights, on="Purchase order no.", how="left")
        .groupby(["Shipment ID", "Purchase order no."], as_index=False)
        .agg({
            "Weight (lbs)": "first",
            "Weight data issue": "max"
        })
    )
    floor_unit_rows = order_weights.merge(
        unique_pairs[unique_pairs["Purchase order no."].isin(open_order_pos)],
        on="Purchase order no.",
        how="inner"
    )
    floor_units_by_material = (
        floor_unit_rows
        .groupby(["Shipment ID", "Material"], as_index=False, dropna=False)
        .agg({
            "Pallet_qty": lambda pallets: pallets.sum(min_count=1),
            "Weight data issue": "any"
        })
    )
    floor_units_by_material["Floor Units"] = np.where(
        floor_units_by_material["Material"].astype(str).isin(STACKABLE_MATERIALS),
        np.ceil(floor_units_by_material["Pallet_qty"] / 2),
        floor_units_by_material["Pallet_qty"]
    )
    floor_units_by_material.loc[
        floor_units_by_material["Weight data issue"],
        "Floor Units"
    ] = np.nan
    shipment_floor_units = (
        floor_units_by_material
        .groupby("Shipment ID", as_index=False)
        .agg({
            "Floor Units": lambda values: (
                values.sum() if values.notna().all() else np.nan
            )
        })
        .rename(columns={"Floor Units": "Total FUs"})
    )

    shipment_carriers = df_planex[
        ["Shipment ID", "Carrier Code", "Destination ID"]
    ].copy()
    shipment_carriers["Shipment ID"] = shipment_carriers["Shipment ID"].astype(str).str.strip()
    shipment_carriers["Carrier Code"] = shipment_carriers["Carrier Code"].astype(str).str.strip()
    shipment_carriers["Destination ID"] = (
        shipment_carriers["Destination ID"].map(_normalize_open_order_value)
    )
    shipment_carriers = shipment_carriers[
        ~shipment_carriers["Shipment ID"].str.lower().isin({"", "nan", "none"})
    ].drop_duplicates()

    carrier_types = carrier_df[["SCAC Code", "Type of Carr"]].copy()
    carrier_types["SCAC Code"] = carrier_types["SCAC Code"].astype(str).str.strip()
    carrier_types["Type of Carr"] = carrier_types["Type of Carr"].fillna("").astype(str).str.strip()
    shipment_carriers = shipment_carriers.merge(
        carrier_types.drop_duplicates(),
        left_on="Carrier Code",
        right_on="SCAC Code",
        how="left"
    )

    def format_values(values, fallback):
        unique_values = sorted({
            str(value).strip()
            for value in values
            if pd.notna(value) and str(value).strip() and str(value).strip().lower() != "nan"
        })
        if not unique_values:
            return fallback
        return ", ".join(unique_values)

    shipment_carrier_summary = (
        shipment_carriers
        .groupby("Shipment ID", as_index=False)
        .agg({
            "Carrier Code": lambda values: format_values(values, "Unmapped"),
            "Type of Carr": lambda values: format_values(values, "Unmapped"),
            "Destination ID": lambda values: format_values(values, "")
        })
    )

    truck_summary = (
        assignments
        .groupby("Shipment ID", as_index=False)
        .agg({
            "Purchase order no.": "nunique",
            "Weight (lbs)": lambda weights: weights.sum() if weights.notna().all() else np.nan
        })
        .rename(columns={
            "Purchase order no.": "PO count",
            "Weight (lbs)": "Total weight (lbs)"
        })
    )
    truck_summary = truck_summary.merge(
        shipment_carrier_summary,
        on="Shipment ID",
        how="left"
    )
    truck_summary = truck_summary.merge(
        shipment_floor_units,
        on="Shipment ID",
        how="left"
    )
    truck_summary["Total FUs"] = truck_summary["Total FUs"].astype("Int64")
    truck_summary["FU status"] = np.select(
        [
            truck_summary["Total FUs"].isna(),
            truck_summary["Total FUs"].gt(MAX_FLOOR_UNITS_PER_TRUCK)
        ],
        ["Incomplete FU data", "Over 24 FUs"],
        default="Within limit"
    )
    truck_summary["FU limit"] = MAX_FLOOR_UNITS_PER_TRUCK
    truck_summary["Carrier Code"] = truck_summary["Carrier Code"].fillna("Unmapped")
    truck_summary["Type of Carr"] = truck_summary["Type of Carr"].fillna("Unmapped")

    both_tl_int = truck_summary["Type of Carr"].str.upper().str.contains(
        "BOTH TL/INT",
        regex=False
    )
    unmapped_carrier = truck_summary["Type of Carr"].str.upper().str.contains(
        "UNMAPPED|UNKNOWN",
        regex=True
    )
    truck_summary["Weight limit (lbs)"] = MAX_TRUCK_WEIGHT_LBS
    truck_summary.loc[
        truck_summary["Type of Carr"].str.upper().eq("INT"),
        "Weight limit (lbs)"
    ] = INT_TRUCK_WEIGHT_LBS
    truck_summary.loc[unmapped_carrier, "Weight limit (lbs)"] = (
        UNMAPPED_TRUCK_WEIGHT_LBS
    )
    truck_summary.loc[both_tl_int, "Weight limit (lbs)"] = pd.NA
    truck_summary["Weight limit (lbs)"] = truck_summary["Weight limit (lbs)"].astype("Int64")
    overweight_int = (
        truck_summary["Type of Carr"].str.upper().eq("INT")
        & truck_summary["Total weight (lbs)"].gt(INT_TRUCK_WEIGHT_LBS)
    )
    review_both = (
        both_tl_int
        & truck_summary["Total weight (lbs)"].gt(INT_TRUCK_WEIGHT_LBS)
    )
    overweight_other = (
        ~truck_summary["Type of Carr"].str.upper().eq("INT")
        & ~both_tl_int
        & truck_summary["Total weight (lbs)"].gt(
            truck_summary["Weight limit (lbs)"].fillna(MAX_TRUCK_WEIGHT_LBS)
        )
    )
    truck_summary["Status"] = np.select(
        [
            truck_summary["Total weight (lbs)"].isna(),
            review_both,
            overweight_int | overweight_other
        ],
        [
            "Incomplete weight data",
            "Customer Service review: carrier type",
            "Overweight"
        ],
        default="Within limit"
    )
    truck_summary.insert(
        0,
        "Approved",
        np.where(
            truck_summary["Status"].eq("Within limit")
            & truck_summary["FU status"].eq("Within limit"),
            "Yes",
            "No"
        )
    )

    truck_split_output = build_truck_split_output(
        order_weights,
        planex_pairs,
        ambiguous_pos,
        truck_summary,
        rdc_list_df
    )

    issues = [
        {
            "Purchase order no.": purchase_order,
            "Shipment ID": "",
            "Issue": "Open-order PO not found in Vendor Planex"
        }
        for purchase_order in unmatched_pos
    ]
    for purchase_order in sorted(ambiguous_pos):
        shipment_ids = sorted(
            planex_pairs.loc[
                planex_pairs["Purchase order no."] == purchase_order,
                "Shipment ID"
            ].unique()
        )
        issues.append({
            "Purchase order no.": purchase_order,
            "Shipment ID": ", ".join(shipment_ids),
            "Issue": "PO maps to multiple Shipment IDs"
        })
    for _, row in assignments[assignments["Weight data issue"]].iterrows():
        issues.append({
            "Purchase order no.": row["Purchase order no."],
            "Shipment ID": row["Shipment ID"],
            "Issue": "Missing or invalid gross weight, order quantity, or pallet mapping"
        })

    issues_df = pd.DataFrame(
        issues,
        columns=["Purchase order no.", "Shipment ID", "Issue"]
    )
    assignments = assignments.drop(columns=["Weight data issue"])
    assignments["Weight (lbs)"] = assignments["Weight (lbs)"].round().astype("Int64")
    truck_summary["Total weight (lbs)"] = (
        truck_summary["Total weight (lbs)"].round().astype("Int64")
    )
    return truck_summary, issues_df, truck_split_output


def uploaded_files_signature(files):
    return tuple(
        (uploaded_file.name, hashlib.sha256(uploaded_file.getvalue()).hexdigest())
        for uploaded_file in files
    )


def load_reference_files():
    ltl_qty_df = pd.read_excel(LTL_QTY_PATH)
    ltl_qty_df["SAP Code"] = ltl_qty_df["SAP Code"].map(_normalize_open_order_value)

    rdc_list_df = pd.read_excel(
        RDC_LIST_PATH,
        dtype={"Zip Code": str, "Cust.(StP)": str, "Codice RDC": str},
        engine="openpyxl"
    )
    rdc_list_df["Cust.(StP)"] = rdc_list_df["Cust.(StP)"].map(
        _normalize_open_order_value
    )
    for c in ["RDC list", "RDC names", "Adress", "City", "State"]:
        if c in rdc_list_df.columns:
            rdc_list_df[c] = rdc_list_df[c].astype(str).str.strip()

    carrier_df = pd.read_excel(CARRIER_MAP_PATH, dtype={"Code": str}, engine="openpyxl")
    carrier_df.columns = carrier_df.columns.str.strip()
    carrier_df = carrier_df[["SCAC Code", "Carrier", "Code", "Type of Carr"]]
    carrier_df["SCAC Code"] = carrier_df["SCAC Code"].map(_normalize_open_order_value)
    carrier_df["Carrier"] = carrier_df["Carrier"].astype(str).str.strip()
    carrier_df["Code"] = carrier_df["Code"].map(_normalize_open_order_value)
    carrier_df["Type of Carr"] = carrier_df["Type of Carr"].fillna("").astype(str).str.strip()
    carrier_df = carrier_df.dropna(subset=["SCAC Code"])

    df_cube = pd.read_excel(
        CUBE_PATH,
        dtype={"Cod_articolo": str},
        sheet_name="Mapping"
    )
    df_cube.columns = df_cube.columns.str.strip()
    required_cube_columns = {
        "Cod_articolo",
        "gross lbs + pallet",
        "Cube_ft_plt",
        "Cube_ft_truck"
    }
    missing_cube_columns = required_cube_columns - set(df_cube.columns)
    if missing_cube_columns:
        raise ValueError(
            "The cube mapping file is missing required columns: "
            + ", ".join(sorted(missing_cube_columns))
        )
    df_cube["Cod_articolo"] = df_cube["Cod_articolo"].map(_normalize_open_order_value)
    df_cube["gross lbs + pallet"] = df_cube["gross lbs + pallet"].round().astype(int)
    for column in ["Cube_ft_plt", "Cube_ft_truck"]:
        df_cube[column] = pd.to_numeric(df_cube[column], errors="coerce")
    df_cube["Cube_sku"] = np.where(
        df_cube["Cod_articolo"].isin(STACKABLE_MATERIALS),
        df_cube["Cube_ft_plt"],
        df_cube["Cube_ft_truck"]
    )

    return ltl_qty_df, rdc_list_df, carrier_df, df_cube


# =========================================================
# CORE PROCESSING
# =========================================================
def process_bol_files(
    planex_files,
    order_files=None,
    completed_orders=None,
    original_planex_files=None,
    split_rows_for_matching=None
):
    ltl_qty_df, rdc_list_df, carrier_df, df_cube = load_reference_files()

    updated_planex_all = read_multiple_planex_csv(
        planex_files,
        accepted_only=False
    )
    df_upload_planex = updated_planex_all[
        updated_planex_all["Shipment Status"]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.lower()
        .eq("accepted")
    ].copy()
    original_planex_all = None
    if original_planex_files:
        original_planex_all = read_multiple_planex_csv(
            original_planex_files,
            accepted_only=False
        )

    if completed_orders is not None:
        df_upload = completed_orders.copy()
    else:
        df_upload = read_multiple_open_orders_excel(order_files)
    for column in ["Purchase order no.", "Customer", "Material"]:
        df_upload[column] = df_upload[column].map(_normalize_open_order_value)
    planex_update_issues = pd.DataFrame()
    matching_rows = split_rows_for_matching
    if matching_rows is None:
        matching_rows = df_upload
    else:
        matching_rows = matching_rows.copy()
        for column in ["Purchase order no.", "Customer", "Material"]:
            matching_rows[column] = matching_rows[column].map(
                _normalize_open_order_value
            )
    if original_planex_all is not None:
        planex_update_issues = build_planex_update_issues(
            original_planex_all,
            updated_planex_all,
            set(matching_rows["Purchase order no."].dropna())
        )

    if "SID" not in df_upload.columns:
        df_upload["SID"] = pd.NA
    df_upload["SID"] = df_upload["SID"].astype("string").str.strip()
    df_upload["SID"] = df_upload["SID"].mask(
        df_upload["SID"].str.lower().isin({"", "nan", "none"})
    )

    if completed_orders is not None:
        if "_truck_split_group" not in df_upload.columns:
            raise ValueError(
                "The completed truck split is missing its truck group identifiers."
            )
        if "_truck_split_group" not in matching_rows.columns:
            raise ValueError(
                "The truck split reconciliation rows are missing their group identifiers."
            )
        group_matches, planex_po_issues = reconcile_truck_groups_to_planex(
            matching_rows,
            updated_planex_all
        )
        df_upload = df_upload.merge(
            group_matches,
            on="_truck_split_group",
            how="left"
        )
        df_upload["SID"] = df_upload["Resolved SID"]
        df_upload = df_upload.drop(
            columns=["Resolved SID", "_truck_split_group"],
            errors="ignore"
        )
    else:
        planex_po_issues = build_current_planex_po_issues(
            df_upload,
            updated_planex_all
        )
        planex_pairs = build_planex_po_pairs(df_upload_planex)
        sid_counts = planex_pairs.groupby("Purchase order no.")["Shipment ID"].nunique()
        ambiguous_pos = set(sid_counts[sid_counts > 1].index)
        sid_by_po = (
            planex_pairs[
                ~planex_pairs["Purchase order no."].isin(ambiguous_pos)
            ]
            .drop_duplicates(subset=["Purchase order no."])
            .rename(columns={"Shipment ID": "Planex SID"})
        )
        df_upload = df_upload.merge(
            sid_by_po,
            on="Purchase order no.",
            how="left"
        )
        df_upload["SID"] = df_upload["Planex SID"]
        df_upload.loc[
            df_upload["Purchase order no."].isin(ambiguous_pos),
            "SID"
        ] = pd.NA
        df_upload = df_upload.drop(columns=["Planex SID"])
    df_upload = df_upload[df_upload["SID"].notna()].reset_index(drop=True)

    df_copy = pd.merge(
        df_upload.copy(),
        ltl_qty_df[["SAP Code", "LTL Qty", "Case_Pallet"]],
        left_on="Material",
        right_on="SAP Code",
        how="inner"
    )
    # pallet quantity
    df_copy["Pallet_qty"] = np.ceil(df_copy["Order Quantity"] / df_copy["Case_Pallet"])
    if "Gross weight" not in df_copy.columns:
        gross_weight_lbs = pd.to_numeric(
            df_copy["Gross weight (lbs)"],
            errors="coerce"
        )
        df_copy["Gross weight"] = (
            gross_weight_lbs - df_copy["Pallet_qty"] * 46
        ) / 2.205

    merged_df = pd.merge(
        df_copy,
        rdc_list_df,
        left_on="Customer",
        right_on="Cust.(StP)",
        how="left"
    )

    df_dest = df_upload_planex[["Shipment ID", "Destination ID", "Pickup Date", "Carrier Code", "Weight", "Cube", "Quantity"]].copy()
    df_dest = df_dest.rename(columns={"Carrier Code": "SCAC Code"})
    df_dest["SCAC Code"] = df_dest["SCAC Code"].map(_normalize_open_order_value)

    # Deduplicate to one row per SID — Weight/Cube/Carrier are shipment-level, not PO-level
    df_dest = df_dest.drop_duplicates(subset=["Shipment ID", "Destination ID"])

    upload_merged = pd.merge(
        merged_df,
        df_dest,
        left_on="SID",
        right_on="Shipment ID",
        how="left"
    )
    
    upload_merged = upload_merged.drop(columns=["Carrier"], errors="ignore")

    upload_merged = pd.merge(
        upload_merged,
        carrier_df[["SCAC Code", "Carrier"]],
        on="SCAC Code",
        how="left"
    )
    upload_merged = upload_merged.rename(columns={"Carrier": "Carrier_mapped"})

    upload_merged = pd.merge(
        upload_merged,
        df_cube[["Cod_articolo", "Cube_sku"]],
        left_on="Material",
        right_on="Cod_articolo",
        how="left"
    )
    upload_merged = upload_merged.drop(columns=["Cod_articolo"], errors="ignore")

    upload_merged["Cube_po"] = upload_merged["Cube_sku"] * upload_merged["Pallet_qty"]
    upload_merged["Cube_po"] = upload_merged["Cube_po"].fillna(0).round().astype(int)

    upload_merged = upload_merged.drop_duplicates()

    bol_group_columns = ["SID", "RDC names", "Destination ID"]
    if "Truck" in upload_merged.columns:
        bol_group_columns.append("Truck")

    df_bol = (
        upload_merged
        .groupby(bol_group_columns, as_index=False)
        .agg({
            "Carrier_mapped": "first",
            "Adress": "first",
            "City": "first",
            "State": "first",
            "Zip Code": "first",
            "SCAC Code": "first",
            "Order Quantity": "sum",
            "Gross weight": "sum", # in kg
            "Pallet_qty": "sum",
            "Weight": "first",
            "Cube": "first",
            "Pickup Date": "first",
            "Quantity": "first",
            "Purchase order no.": lambda s: ", ".join(pd.unique(s.astype(str))),
            "DN#": lambda s: ", ".join([x for x in pd.unique(s.astype(str)) if x and x.lower() != "nan"]),
        })
    )
    
    # convert weight in lbs - i do it here and not before the grouping to avoid rounding issues that might slightly change the actual total
    df_bol["Gross weight"] = df_bol["Gross weight"] * 2.205 + df_bol["Pallet_qty"]*46 ## pallet weight times count of pallets
    df_bol["Gross weight"] = df_bol["Gross weight"].fillna(0).round().astype(int)
    
    df_bol["Order Quantity"] = df_bol["Order Quantity"].astype(int)
    df_bol["Pallet_qty"] = df_bol["Pallet_qty"].astype(int)

    return (
        df_bol,
        upload_merged,
        df_upload,
        df_upload_planex,
        df_copy,
        merged_df,
        planex_update_issues,
        planex_po_issues
    )


# =========================================================
# DOCX/ZIP OUTPUT
# =========================================================
def generate_documents(df_bol, upload_merged):
    output_buffers = {}

    group_columns = ["SID"]
    if "Truck" in df_bol.columns:
        group_columns.append("Truck")

    for group_key, shipment_rows in df_bol.groupby(group_columns, sort=False):
        if len(group_columns) == 1:
            shipment_id = group_key
            truck = None
        else:
            shipment_id, truck = group_key
        sid = str(shipment_id).strip()
        bol_doc = None

        for _, row in shipment_rows.iterrows():
            replacements = {
                "{{SHIPMENT ID}}": sid,
                "{{PICKUP}}": row.get("Pickup Date", ""),
                "{{CARRIER NAME}}": row.get("Carrier_mapped", ""),
                "{{RDC NAME}}": row.get("RDC names", ""),
                "{{ADRESS}}": row.get("Adress", ""),
                "{{CITY}}": row.get("City", ""),
                "{{STATE}}": row.get("State", ""),
                "{{ZIP CODE}}": row.get("Zip Code", ""),
                "{{SCAC}}": row.get("SCAC Code", ""),
                "{{PO_LIST}}": row.get("Purchase order no.", ""),
                "{{DN_LIST}}": row.get("DN#", ""),
                "{{NUM_PACKAGES}}": row.get("Order Quantity", ""),
                "{{WEIGHT}}": row.get("Gross weight", ""),
                "{{QTY_1}}": row.get("Pallet_qty", ""),
                "{{QTY_PACK}}": row.get("Order Quantity", ""),
            }

            filled_doc = fill_template_doc(BOL_TEMPLATE_PATH, replacements)

            if bol_doc is None:
                bol_doc = filled_doc
            else:
                append_doc_content(bol_doc, filled_doc)

        if shipment_rows["Destination ID"].iloc[0] == "XD16":
            manifest_doc = create_manifest_doc(
                MANIFEST_TEMPLATE_PATH,
                sid,
                shipment_rows,
                upload_merged,
                truck
            )
            prepend_doc_content(bol_doc, manifest_doc)

        bio = BytesIO()
        bol_doc.save(bio)
        bio.seek(0)

        truck_suffix = f"_{str(truck).replace(' ', '_')}" if truck is not None else ""
        filename = f"Shipment_{sid}{truck_suffix}.docx"
        output_buffers[filename] = bio.getvalue()

    return output_buffers


def create_zip_from_docs(doc_buffers):
    zip_buffer = BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zipf:
        for filename, content in doc_buffers.items():
            zipf.writestr(filename, content)
    zip_buffer.seek(0)
    return zip_buffer


def create_excel_report(df_bol, upload_merged):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_bol.to_excel(writer, index=False, sheet_name="BOL Summary")
        upload_merged.to_excel(writer, index=False, sheet_name="Merged Detail")
    output.seek(0)
    return output


def create_truck_split_excel(truck_split_output):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        truck_split_output.to_excel(writer, index=False, sheet_name="Truck Splits")
        worksheet = writer.sheets["Truck Splits"]
        group_keys = truck_split_output[
            ["SID", "Name 1", "Customer", "Truck"]
        ].reset_index(drop=True)
        spacer_rows = [
            row_number + 3
            for row_number in range(len(group_keys) - 1)
            if tuple(group_keys.iloc[row_number]) != tuple(group_keys.iloc[row_number + 1])
        ]
        for row_number in reversed(spacer_rows):
            worksheet.insert_rows(row_number)
        if "Doc. Date" in truck_split_output.columns:
            date_column = truck_split_output.columns.get_loc("Doc. Date") + 1
            for cell in worksheet.iter_cols(
                min_col=date_column,
                max_col=date_column,
                min_row=2
            ):
                for date_cell in cell:
                    date_cell.number_format = "mm/dd/yyyy"
    output.seek(0)
    return output


def build_missing_bol_reason_table(
    df_upload_planex,
    df_upload,
    df_copy,
    merged_df,
    upload_merged,
    df_bol
):
    accepted_sids = set(df_upload_planex["Shipment ID"].dropna().astype(str).str.strip().unique())
    generated_sids = set(df_bol["SID"].dropna().astype(str).str.strip().unique())
    missing_sids = sorted(accepted_sids - generated_sids)

    open_order_sids = set(df_upload["SID"].dropna().astype(str).str.strip().unique())
    after_ltl_merge_sids = set(df_copy["SID"].dropna().astype(str).str.strip().unique())
    after_planex_merge_sids = set(upload_merged["SID"].dropna().astype(str).str.strip().unique())

    rows = []

    for sid in missing_sids:
        if sid not in open_order_sids:
            reason = "No matching SID in RDC Open Orders"
        elif sid not in after_ltl_merge_sids:
            reason = "Dropped in LTL qty merge (missing material mapping)"
        elif sid not in after_planex_merge_sids:
            reason = "Missing in Planex merge"
        elif sid in after_planex_merge_sids:
            sid_subset = upload_merged[upload_merged["SID"].astype(str).str.strip() == sid]
            if sid_subset["Carrier_mapped"].isna().all():
                reason = "Missing carrier mapping (SCAC not found)"
            else:
                reason = "Present in merged data but no BOL created"
        else:
            reason = "Present in merged data but no BOL created"

        planex_subset = df_upload_planex[
            df_upload_planex["Shipment ID"].astype(str).str.strip() == sid
        ]

        destination_id = ""
        shipment_status = ""
        pickup_date = ""

        if not planex_subset.empty:
            destination_id = planex_subset["Destination ID"].iloc[0] if "Destination ID" in planex_subset.columns else ""
            shipment_status = planex_subset["Shipment Status"].iloc[0] if "Shipment Status" in planex_subset.columns else ""
            pickup_date = planex_subset["Pickup Date"].iloc[0] if "Pickup Date" in planex_subset.columns else ""

        rows.append({
            "Shipment ID": sid,
            "Reason BOL not created": reason,
            "Destination ID": destination_id,
            "Shipment Status": shipment_status,
            "Pickup Date": pickup_date
        })

    return pd.DataFrame(rows)


# =========================================================
# STREAMLIT UI
# =========================================================
st.title("📦 BOL Generator - DEV")
st.caption("Generate BOL Word documents and Master Manifests from uploaded files.")

with st.sidebar:
    st.header("Instructions")
    st.markdown("""
    **Upload these files:**
    1. Vendor Planex export CSV file(s)
    2. RDC Open Orders Excel file(s)
    3. Updated Vendor Planex CSV file(s) before BOL generation

    **Bundled in the app:**
    - LTL qty mapping
    - RDC list
    - Carrier mapping
    - Cube mapping
    - Word templates
    """)

st.subheader("Upload input files")

col1, col2 = st.columns(2)

with col1:
    planex_files = st.file_uploader(
        "Vendor Planex CSV files",
        type=["csv"],
        accept_multiple_files=True
    )

with col2:
    order_files = st.file_uploader(
        "RDC Open Orders Excel files",
        type=["xlsx", "xls"],
        accept_multiple_files=True
    )

required_assets = [
    LTL_QTY_PATH,
    RDC_LIST_PATH,
    CARRIER_MAP_PATH,
    CUBE_PATH,
    BOL_TEMPLATE_PATH,
    MANIFEST_TEMPLATE_PATH
]

missing_assets = [p.name for p in required_assets if not p.exists()]

if missing_assets:
    st.error("Missing required files in the app folder:")
    for f in missing_assets:
        st.write(f"- {f}")
    st.stop()

st.subheader("Step 1: Analyze truck loads")
st.caption(
    "Match each open-order PO to its Vendor Planex Shipment ID where possible. "
    "Orders without an SID are grouped by destination (Name 1, or Customer if Name 1 "
    "is blank). Check each load against the mapped carrier weight rule and 24-FU limit. "
    "Only Unico Pearl 12x24 and Impero Black 12x24 pallets may be stacked. "
    "Shipment status is not used."
)

input_signature = (
    TRUCK_ANALYSIS_VERSION,
    uploaded_files_signature(planex_files or []),
    uploaded_files_signature(order_files or [])
)
if st.session_state.get("truck_analysis_signature") != input_signature:
    st.session_state.pop("truck_analysis_signature", None)
    st.session_state.pop("truck_analysis_result", None)

analyze = st.button("Analyze Truck Loads", type="primary")
if analyze:
    if not planex_files:
        st.warning("Please upload at least one Vendor Planex CSV.")
    elif not order_files:
        st.warning("Please upload at least one RDC Open Orders Excel file.")
    else:
        try:
            with st.spinner("Matching POs and calculating truck weights and Floor Units..."):
                ltl_qty_df, rdc_list_df, carrier_df, df_cube = load_reference_files()
                df_all_planex = read_multiple_planex_csv(planex_files, accepted_only=False)
                df_all_orders = read_multiple_open_orders_excel(
                    order_files,
                    bol_rows_only=False
                )
                (
                    truck_summary,
                    truck_issues,
                    truck_split_output
                ) = build_truck_load_summary(
                    df_all_planex,
                    df_all_orders,
                    ltl_qty_df,
                    carrier_df,
                    df_cube,
                    rdc_list_df
                )

            st.session_state["truck_analysis_signature"] = input_signature
            st.session_state["truck_analysis_result"] = (
                truck_summary,
                truck_issues,
                truck_split_output
            )
        except ValueError as e:
            st.error(str(e))
        except Exception as e:
            st.exception(e)

truck_analysis_result = st.session_state.get("truck_analysis_result")
has_current_analysis = (
    st.session_state.get("truck_analysis_signature") == input_signature
    and isinstance(truck_analysis_result, tuple)
    and len(truck_analysis_result) == 3
)
if (
    st.session_state.get("truck_analysis_signature") == input_signature
    and not has_current_analysis
):
    st.session_state.pop("truck_analysis_signature", None)
    st.session_state.pop("truck_analysis_result", None)
    st.info("Please click Analyze Truck Loads to refresh the truck analysis.")

if has_current_analysis:
    (
        truck_summary,
        truck_issues,
        truck_split_output
    ) = truck_analysis_result
    if truck_summary.empty:
        st.info("No open-order POs could be assigned to a truck.")
    else:
        overweight_count = truck_summary["Status"].eq("Overweight").sum()
        carrier_review_count = truck_summary["Status"].eq(
            "Customer Service review: carrier type"
        ).sum()
        incomplete_count = truck_summary["Status"].eq("Incomplete weight data").sum()
        over_floor_unit_count = truck_summary["FU status"].eq("Over 24 FUs").sum()
        incomplete_floor_unit_count = truck_summary["FU status"].eq(
            "Incomplete FU data"
        ).sum()
        if overweight_count:
            st.warning(f"{overweight_count} truck(s) exceed their carrier weight limit.")
        if carrier_review_count:
            st.warning(
                f"{carrier_review_count} truck(s) exceed {INT_TRUCK_WEIGHT_LBS:,} lbs "
                "with a BOTH TL/INT carrier; Customer Service should review the carrier type."
            )
        if incomplete_count:
            st.warning(
                f"{incomplete_count} truck(s) have incomplete weight data; review the PO issues."
            )
        if over_floor_unit_count:
            st.warning(
                f"{over_floor_unit_count} truck(s) exceed the limit of "
                f"{MAX_FLOOR_UNITS_PER_TRUCK} Floor Units and will be split."
            )
        if incomplete_floor_unit_count:
            st.warning("Floor Unit data is incomplete for one or more trucks.")
        if (
            not overweight_count
            and not carrier_review_count
            and not incomplete_count
            and not over_floor_unit_count
            and not incomplete_floor_unit_count
        ):
            if truck_issues.empty:
                st.success("All assigned trucks are within the weight and Floor Unit limits.")
            else:
                st.info(
                    "Calculated truck loads are within the weight and Floor Unit limits; "
                    "review the PO issues "
                    "before generating BOLs."
                )
        st.dataframe(truck_summary, use_container_width=True)

    st.subheader("Truck split order lines")
    st.caption(
        "Loads that exceed their weight limit or 24 Floor Units are repacked from whole "
        "order lines. A single overweight order line is split by pallet quantities when "
        "possible. The split prioritizes maximizing truck weight without exceeding either "
        "limit. Missing-SID loads are grouped by destination and labeled Unassigned by "
        "truck number. BOTH TL/INT weight reviews remain flagged for Customer Service."
    )
    if not truck_split_output.empty:
        unassigned_rows = truck_split_output["SID"].eq("").sum()
        if unassigned_rows:
            st.warning(
                f"{unassigned_rows} order line(s) have no Shipment ID. They are split "
                "by destination using Name 1, or Customer when Name 1 is blank."
            )
        manual_review_rows = truck_split_output[
            truck_split_output["Material"]
            .map(_normalize_open_order_value)
            .isin(MANUAL_WEIGHT_CUBE_REVIEW_MATERIALS)
            & truck_split_output["SID"].ne("")
            & truck_split_output["Truck"].ne("Unassigned")
        ]
        if not manual_review_rows.empty:
            manual_review_trucks = (
                manual_review_rows
                .groupby(["SID", "Truck"], as_index=False)
                .agg({
                    "Purchase Order No": lambda values: ", ".join(
                        pd.unique(values.astype(str))
                    )
                })
            )
            st.warning(
                "Manually review weight and cube for every listed truck containing "
                "material 610110001491. Its weight and cube calculations are temporary."
            )
            st.dataframe(manual_review_trucks, use_container_width=True)
        truck_weight_limits = truck_summary.set_index("Shipment ID")["Weight limit (lbs)"]
        split_truck_weights = (
            truck_split_output
            .groupby(
                ["SID", "Name 1", "Customer", "Truck"],
                as_index=False,
                dropna=False
            )
            .agg({"Truck Total Weight (lbs)": "first"})
            .rename(columns={"SID": "Shipment ID"})
        )
        split_truck_weights["Weight limit (lbs)"] = (
            split_truck_weights["Shipment ID"]
            .map(truck_weight_limits)
            .fillna(MAX_TRUCK_WEIGHT_LBS)
        )
        split_truck_weights.loc[
            split_truck_weights["Shipment ID"].eq(""),
            "Weight limit (lbs)"
        ] = UNMAPPED_TRUCK_WEIGHT_LBS
        remaining_overweight = split_truck_weights[
            split_truck_weights["Truck Total Weight (lbs)"].notna()
            & split_truck_weights["Truck Total Weight (lbs)"].gt(
                split_truck_weights["Weight limit (lbs)"]
            )
        ]
        if not remaining_overweight.empty:
            st.warning(
                "Some split trucks still exceed the limit because at least one order line "
                "is too heavy to fit on a compliant truck."
            )
            st.dataframe(remaining_overweight, use_container_width=True)
        split_truck_floor_units = (
            truck_split_output
            .groupby(
                ["SID", "Name 1", "Customer", "Truck"],
                as_index=False,
                dropna=False
            )
            .agg({"Floor Units": "sum"})
        )
        remaining_over_floor_units = split_truck_floor_units[
            split_truck_floor_units["Floor Units"].gt(
                MAX_FLOOR_UNITS_PER_TRUCK
            )
        ]
        if not remaining_over_floor_units.empty:
            st.warning(
                "Some split trucks still exceed 24 Floor Units because an order line "
                "cannot be split."
            )
            st.dataframe(remaining_over_floor_units, use_container_width=True)
        st.dataframe(truck_split_output, use_container_width=True)
        truck_split_excel = create_truck_split_excel(truck_split_output)
        st.download_button(
            label="Download truck split table",
            data=truck_split_excel,
            file_name="Truck_splits.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="download_truck_splits"
        )
    else:
        st.info("No open-order lines were available for the truck split table.")

    if not truck_issues.empty:
        st.warning(f"{len(truck_issues)} PO-level issue(s) need review.")
        with st.expander("PO matching and weight issues"):
            st.dataframe(truck_issues, use_container_width=True)

st.subheader("Step 2: Complete and upload DN# values")
st.caption(
    "Download the truck split workbook, fill in DN# for every order line, then upload "
    "the completed workbook here. You may add new PO rows and assign them to new trucks; "
    "their SID will be matched from the updated Vendor Planex upload in Step 3."
)
completed_truck_file = st.file_uploader(
    "Completed truck split workbook",
    type=["xlsx"],
    accept_multiple_files=False,
    key="completed_truck_split_file"
)

completed_orders = None
completed_order_issues = pd.DataFrame()
split_rows_for_matching = None
completed_workbook_ready = False
if completed_truck_file is not None:
    try:
        (
            completed_orders,
            completed_order_issues,
            split_rows_for_matching
        ) = read_completed_truck_split_excel(completed_truck_file)
        completed_workbook_ready = not completed_orders.empty
        if not completed_order_issues.empty:
            st.warning(
                f"{len(completed_order_issues)} incomplete order line(s) will be excluded "
                "from BOLs. Lines with a Truck but no DN# are still included in truck "
                "quantity matching."
            )
            st.dataframe(completed_order_issues, use_container_width=True)
        if completed_workbook_ready:
            st.success(
                f"{len(completed_orders)} order line(s) with a truck and DN# are ready "
                "for Vendor Planex matching."
            )
        else:
            st.warning(
                "No order lines with an assigned Truck and DN# are available."
            )
    except ValueError as e:
        st.warning(str(e))
    except Exception as e:
        st.exception(e)

st.subheader("Step 3: Generate BOL files")
st.caption(
    "Upload the latest Vendor Planex export. Each completed truck group is matched by "
    "its PO set and total quantity to a current Accepted shipment; the updated Vendor "
    "Planex supplies shipment details for the documents."
)
generation_planex_files = st.file_uploader(
    "Updated Vendor Planex CSV files for BOL generation",
    type=["csv"],
    accept_multiple_files=True,
    key="generation_planex_files"
)
run = st.button(
    "Generate BOL Files",
    disabled=(
        not has_current_analysis
        or not completed_workbook_ready
        or not generation_planex_files
    )
)

if run:
    if not generation_planex_files:
        st.warning("Please upload the updated Vendor Planex CSV file(s) for BOL generation.")
        st.stop()

    if not order_files:
        st.warning("Please upload at least one RDC Open Orders Excel file.")
        st.stop()

    try:
        with st.spinner("Processing files and generating BOLs..."):
            if not completed_order_issues.empty:
                st.warning(
                    f"Skipping {len(completed_order_issues)} incomplete order line(s); "
                    "generating BOLs for the remaining complete lines."
                )
            (
                df_bol,
                upload_merged,
                df_upload,
                df_upload_planex,
                df_copy,
                merged_df,
                planex_update_issues,
                planex_po_issues
            ) = process_bol_files(
                generation_planex_files,
                completed_orders=completed_orders,
                original_planex_files=planex_files,
                split_rows_for_matching=split_rows_for_matching
            )
            doc_buffers = generate_documents(df_bol, upload_merged)
            zip_buffer = create_zip_from_docs(doc_buffers)
            excel_report = create_excel_report(df_bol, upload_merged)

        st.success(f"Done. Generated {len(doc_buffers)} shipment document(s).")
        if not planex_po_issues.empty:
            st.warning(
                f"{len(planex_po_issues)} truck group(s) could not be matched uniquely "
                "to an Accepted shipment in the updated Vendor Planex and were excluded "
                "from BOL generation."
            )
            st.dataframe(planex_po_issues, use_container_width=True)
        if not planex_update_issues.empty:
            st.warning(
                f"{len(planex_update_issues)} change(s) from the original Vendor Planex "
                "need review. BOLs use current Accepted shipments and truck-group "
                "PO/quantity matches."
            )
            st.dataframe(planex_update_issues, use_container_width=True)

        docx_generated = len(doc_buffers)
        unique_sids = df_upload["SID"].dropna().nunique()
        unique_pos = df_upload["Purchase order no."].dropna().nunique()
        unique_dns = df_upload["DN#"].dropna().nunique()

        ifc_pos = (
            upload_merged.loc[upload_merged["Destination ID"] == "XD16", "Purchase order no."]
            .dropna()
            .nunique()
        )

        k1, k2, k3, k4, k5 = st.columns(5)
        k1.metric("DOCX generated", docx_generated)
        k2.metric("Unique SIDs", unique_sids)
        k3.metric("Unique POs", unique_pos)
        k4.metric("Unique Deliveries", unique_dns)
        k5.metric("IFC POs", ifc_pos)

        warning_df = build_missing_bol_reason_table(
            df_upload_planex=df_upload_planex,
            df_upload=df_upload,
            df_copy=df_copy,
            merged_df=merged_df,
            upload_merged=upload_merged,
            df_bol=df_bol
        )

        if not warning_df.empty:
            st.warning(f"{len(warning_df)} accepted Shipment ID(s) did not generate a BOL.")
            st.dataframe(warning_df, use_container_width=True)
        else:
            st.info("All accepted Shipment IDs generated a BOL.")

        ## Warning if Destination ID is different than known ones
        valid_dest = df_bol["Destination ID"].astype(str).str.strip()
        unexpected_dest = df_bol[
            ~valid_dest.eq("XD16") & ~valid_dest.str.match(r"^\d+$")
        ][["SID", "Destination ID", "Carrier_mapped", "RDC names", "Purchase order no."]]

        if not unexpected_dest.empty:
            st.warning(
                f"⚠️ {len(unexpected_dest)} shipment(s) have an unexpected Destination ID "
                f"(neither 'XD16' nor a numeric RDC code):"
            )
            st.dataframe(unexpected_dest, use_container_width=True)

        with st.expander("BOL Summary"):
            st.dataframe(df_bol, use_container_width=True)

        st.download_button(
            label="Download ZIP of BOL files",
            data=zip_buffer,
            file_name="BOL_created.zip",
            mime="application/zip"
        )

        st.download_button(
            label="Download Excel report",
            data=excel_report,
            file_name="BOL_report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        st.exception(e)
