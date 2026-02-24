"""
Full Data Pipeline
Reads CSV → Generates Excel Report + PPT Presentation
"""

import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import subprocess
import json
import os
import sys

# ─────────────────────────────────────────────
# CONFIG — sesuaikan dengan datamu
# ─────────────────────────────────────────────
CONFIG = {
    "input_file": "data/sample_data.csv",
    "date_column": "date",
    "category_column": "category",
    "region_column": "region",
    "value_column": "value",
    "quantity_column": "quantity",
    "status_column": "status",
    "output_excel": "outputs/report.xlsx",
    "output_ppt": "outputs/report.pptx",
    "report_title": "Data Analysis Report",
}

# ─────────────────────────────────────────────
# LOAD & CLEAN DATA
# ─────────────────────────────────────────────
def load_data(path):
    df = pd.read_csv(path, parse_dates=[CONFIG["date_column"]])
    df["month"] = df[CONFIG["date_column"]].dt.to_period("M").astype(str)
    df["month_num"] = df[CONFIG["date_column"]].dt.month
    df["quarter"] = "Q" + df[CONFIG["date_column"]].dt.quarter.astype(str)
    return df


# ─────────────────────────────────────────────
# ANALYTICS
# ─────────────────────────────────────────────
def compute_summaries(df):
    vc = CONFIG["value_column"]
    qc = CONFIG["quantity_column"]
    cc = CONFIG["category_column"]
    rc = CONFIG["region_column"]

    by_category = (
        df.groupby(cc)[[vc, qc]]
        .agg({vc: "sum", qc: "sum"})
        .rename(columns={vc: "total_value", qc: "total_quantity"})
        .reset_index()
    )

    by_region = (
        df.groupby(rc)[[vc, qc]]
        .agg({vc: "sum", qc: "sum"})
        .rename(columns={vc: "total_value", qc: "total_quantity"})
        .reset_index()
    )

    by_month = (
        df.groupby("month")[vc]
        .sum()
        .reset_index()
        .rename(columns={vc: "total_value"})
    )

    by_quarter = (
        df.groupby("quarter")[vc]
        .sum()
        .reset_index()
        .rename(columns={vc: "total_value"})
    )

    total_value = df[vc].sum()
    total_qty = df[qc].sum()
    top_category = by_category.sort_values("total_value", ascending=False).iloc[0]
    top_region = by_region.sort_values("total_value", ascending=False).iloc[0]

    kpi = {
        "total_value": total_value,
        "total_quantity": total_qty,
        "avg_value": df[vc].mean(),
        "total_records": len(df),
        "top_category": top_category[cc],
        "top_category_value": top_category["total_value"],
        "top_region": top_region[rc],
        "top_region_value": top_region["total_value"],
    }

    return by_category, by_region, by_month, by_quarter, kpi


# ─────────────────────────────────────────────
# EXCEL OUTPUT
# ─────────────────────────────────────────────
DARK = "1E2761"
ACCENT = "4472C4"
LIGHT_BG = "EEF2FF"
WHITE = "FFFFFF"
GRAY = "F5F5F5"
BORDER_COLOR = "CCCCCC"


def _border(color=BORDER_COLOR):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)


def _header_style(cell, bg=DARK, fg=WHITE, size=11):
    cell.font = Font(bold=True, color=fg, size=size, name="Calibri")
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = _border()


def _data_style(cell, bg=WHITE, bold=False, align="center"):
    cell.font = Font(color="333333", size=10, name="Calibri", bold=bold)
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal=align, vertical="center")
    cell.border = _border()


def write_excel(df, by_category, by_region, by_month, by_quarter, kpi, path):
    wb = Workbook()

    # ── Sheet 1: Summary / KPI ──────────────────
    ws = wb.active
    ws.title = "Summary"
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:F1")
    title_cell = ws["A1"]
    title_cell.value = CONFIG["report_title"]
    title_cell.font = Font(bold=True, size=16, color=WHITE, name="Calibri")
    title_cell.fill = PatternFill("solid", fgColor=DARK)
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 36

    kpi_labels = [
        ("Total Value", f"{kpi['total_value']:,.0f}"),
        ("Total Quantity", f"{kpi['total_quantity']:,.0f}"),
        ("Avg Value / Record", f"{kpi['avg_value']:,.0f}"),
        ("Total Records", f"{kpi['total_records']:,}"),
        ("Top Category", kpi["top_category"]),
        ("Top Region", kpi["top_region"]),
    ]

    ws.row_dimensions[2].height = 14
    for i, (label, val) in enumerate(kpi_labels):
        col = (i % 3) * 2 + 1
        row = 3 + (i // 3) * 3
        lc = ws.cell(row=row, column=col, value=label)
        vc = ws.cell(row=row + 1, column=col, value=val)
        _header_style(lc, bg=ACCENT)
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + 1)
        ws.merge_cells(start_row=row + 1, start_column=col, end_row=row + 1, end_column=col + 1)
        vc.font = Font(bold=True, size=14, color=DARK, name="Calibri")
        vc.fill = PatternFill("solid", fgColor=LIGHT_BG)
        vc.alignment = Alignment(horizontal="center", vertical="center")
        vc.border = _border()
        ws.row_dimensions[row].height = 20
        ws.row_dimensions[row + 1].height = 28

    for col in range(1, 7):
        ws.column_dimensions[get_column_letter(col)].width = 18

    # ── Sheet 2: Raw Data ───────────────────────
    ws2 = wb.create_sheet("Raw Data")
    ws2.sheet_view.showGridLines = False

    headers = list(df.columns)
    for ci, h in enumerate(headers, 1):
        c = ws2.cell(1, ci, h.replace("_", " ").title())
        _header_style(c, bg=DARK)
        ws2.column_dimensions[get_column_letter(ci)].width = 16

    ws2.row_dimensions[1].height = 22
    for ri, row in enumerate(df.itertuples(index=False), 2):
        bg = GRAY if ri % 2 == 0 else WHITE
        for ci, val in enumerate(row, 1):
            c = ws2.cell(ri, ci, val)
            _data_style(c, bg=bg, align="left" if ci <= 2 else "center")

    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"

    # ── Sheet 3: By Category ────────────────────
    ws3 = wb.create_sheet("By Category")
    ws3.sheet_view.showGridLines = False
    _write_summary_table(ws3, by_category, "Performance by Category")

    # ── Sheet 4: By Region ──────────────────────
    ws4 = wb.create_sheet("By Region")
    ws4.sheet_view.showGridLines = False
    _write_summary_table(ws4, by_region, "Performance by Region")

    # ── Sheet 5: Monthly Trend ──────────────────
    ws5 = wb.create_sheet("Monthly Trend")
    ws5.sheet_view.showGridLines = False
    _write_summary_table(ws5, by_month, "Monthly Value Trend")

    wb.save(path)
    print(f"✅  Excel saved → {path}")


def _write_summary_table(ws, df, title):
    ws.merge_cells(f"A1:{get_column_letter(len(df.columns))}1")
    tc = ws["A1"]
    tc.value = title
    tc.font = Font(bold=True, size=13, color=WHITE, name="Calibri")
    tc.fill = PatternFill("solid", fgColor=DARK)
    tc.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    for ci, col in enumerate(df.columns, 1):
        c = ws.cell(2, ci, col.replace("_", " ").title())
        _header_style(c, bg=ACCENT)
        ws.column_dimensions[get_column_letter(ci)].width = 20

    for ri, row in enumerate(df.itertuples(index=False), 3):
        bg = LIGHT_BG if ri % 2 == 0 else WHITE
        for ci, val in enumerate(row, 1):
            c = ws.cell(ri, ci, val)
            _data_style(c, bg=bg)


# ─────────────────────────────────────────────
# PPT OUTPUT  (via pptxgenjs Node script)
# ─────────────────────────────────────────────
def write_pptx(by_category, by_region, by_month, by_quarter, kpi, path):
    data_payload = {
        "title": CONFIG["report_title"],
        "kpi": {
            k: (float(v) if isinstance(v, (int, float, np.integer, np.floating)) else str(v))
            for k, v in kpi.items()
        },
        "by_category": [
            {
                "name": str(r[CONFIG["category_column"]]),
                "value": float(r["total_value"]),
                "quantity": int(r["total_quantity"]),
            }
            for _, r in by_category.iterrows()
        ],
        "by_region": [
            {
                "name": str(r[CONFIG["region_column"]]),
                "value": float(r["total_value"]),
                "quantity": int(r["total_quantity"]),
            }
            for _, r in by_region.iterrows()
        ],
        "by_month": [
            {"month": str(r["month"]), "value": float(r["total_value"])}
            for _, r in by_month.iterrows()
        ],
        "by_quarter": [
            {"quarter": str(r["quarter"]), "value": float(r["total_value"])}
            for _, r in by_quarter.iterrows()
        ],
        "output_path": path,
    }

    json_path = "outputs/_pptdata.json"
    with open(json_path, "w") as f:
        json.dump(data_payload, f, indent=2)

    result = subprocess.run(
        ["node", "scripts/generate_ppt.js"],
        capture_output=True, text=True
    )
    if result.returncode != 0:
        print("PPT Error:", result.stderr)
    else:
        print(f"✅  PPT saved → {path}")


# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────
if __name__ == "__main__":
    print("🔄  Loading data…")
    df = load_data(CONFIG["input_file"])
    print(f"   {len(df)} rows loaded")

    print("🔄  Computing summaries…")
    by_category, by_region, by_month, by_quarter, kpi = compute_summaries(df)

    print("🔄  Writing Excel…")
    write_excel(df, by_category, by_region, by_month, by_quarter, kpi, CONFIG["output_excel"])

    print("🔄  Generating PPT…")
    write_pptx(by_category, by_region, by_month, by_quarter, kpi, CONFIG["output_ppt"])

    print("\n🎉  Pipeline complete! Outputs:")
    print(f"   📊  {CONFIG['output_excel']}")
    print(f"   🎞️   {CONFIG['output_ppt']}")


# ─────────────────────────────────────────────
# STANDARD-COLUMN VERSIONS (called from app.py)
# ─────────────────────────────────────────────
def compute_summaries_from_std(df):
    """Compute summaries from a df already renamed to standard column names."""
    vc = "value"
    qc = "quantity" if "quantity" in df.columns else None
    cc = "category" if "category" in df.columns else None
    rc = "region"   if "region"   in df.columns else None

    agg = {vc: "sum"}
    if qc: agg[qc] = "sum"

    def safe_groupby(col):
        if col and col in df.columns:
            return df.groupby(col)[list(agg.keys())].agg(agg).reset_index()
        return pd.DataFrame()

    by_category = safe_groupby(cc)
    by_region   = safe_groupby(rc)

    by_month   = df.groupby("month")[vc].sum().reset_index().rename(columns={vc:"total_value"}) if "month" in df.columns else pd.DataFrame()
    by_quarter = df.groupby("quarter")[vc].sum().reset_index().rename(columns={vc:"total_value"}) if "quarter" in df.columns else pd.DataFrame()

    top_cat = by_category.sort_values(vc, ascending=False).iloc[0] if len(by_category) else None
    top_reg = by_region.sort_values(vc, ascending=False).iloc[0]   if len(by_region)   else None

    kpi = {
        "total_value":       float(df[vc].sum()),
        "total_quantity":    float(df[qc].sum()) if qc else 0,
        "avg_value":         float(df[vc].mean()),
        "total_records":     len(df),
        "top_category":      str(top_cat[cc])  if top_cat is not None else "—",
        "top_category_value":float(top_cat[vc]) if top_cat is not None else 0,
        "top_region":        str(top_reg[rc])  if top_reg is not None else "—",
        "top_region_value":  float(top_reg[vc]) if top_reg is not None else 0,
    }
    return by_category, by_region, by_month, by_quarter, kpi


def write_excel_std(df, by_category, by_region, by_month, by_quarter, kpi, path):
    """Write Excel using standard column names (after mapping)."""
    import openpyxl
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()

    # Sheet 1: Summary
    ws = wb.active
    ws.title = "Summary"
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:F1")
    c = ws["A1"]
    c.value = "Data Analysis Report"
    c.font = Font(bold=True, size=16, color="FFFFFF", name="Calibri")
    c.fill = PatternFill("solid", fgColor="1E2761")
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 36

    items = [
        ("Total Value", f"{kpi['total_value']:,.0f}"),
        ("Total Quantity", f"{kpi['total_quantity']:,.0f}"),
        ("Avg Value", f"{kpi['avg_value']:,.0f}"),
        ("Records", f"{kpi['total_records']:,}"),
        ("Top Category", kpi["top_category"]),
        ("Top Region", kpi["top_region"]),
    ]
    s = Side(style="thin", color="CCCCCC")
    bdr = Border(left=s, right=s, top=s, bottom=s)
    for i, (lbl, val) in enumerate(items):
        col = (i%3)*2 + 1
        row = 3 + (i//3)*3
        lc = ws.cell(row, col, lbl)
        vc = ws.cell(row+1, col, val)
        lc.font = Font(bold=True, color="FFFFFF", name="Calibri")
        lc.fill = PatternFill("solid", fgColor="4472C4")
        lc.alignment = Alignment(horizontal="center", vertical="center")
        lc.border = bdr
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col+1)
        ws.merge_cells(start_row=row+1, start_column=col, end_row=row+1, end_column=col+1)
        vc.font = Font(bold=True, size=14, color="1E2761", name="Calibri")
        vc.fill = PatternFill("solid", fgColor="EEF2FF")
        vc.alignment = Alignment(horizontal="center", vertical="center")
        vc.border = bdr
        ws.row_dimensions[row].height = 20
        ws.row_dimensions[row+1].height = 28
    for col in range(1, 7):
        ws.column_dimensions[get_column_letter(col)].width = 18

    # Sheet 2: Raw Data
    ws2 = wb.create_sheet("Raw Data")
    ws2.sheet_view.showGridLines = False
    hdrs = list(df.columns)
    for ci, h in enumerate(hdrs, 1):
        c = ws2.cell(1, ci, h.replace("_"," ").title())
        c.font = Font(bold=True, color="FFFFFF", name="Calibri")
        c.fill = PatternFill("solid", fgColor="1E2761")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = bdr
        ws2.column_dimensions[get_column_letter(ci)].width = 16
    ws2.row_dimensions[1].height = 22
    for ri, row_data in enumerate(df.itertuples(index=False), 2):
        bg = "F5F5F5" if ri%2==0 else "FFFFFF"
        for ci, val in enumerate(row_data, 1):
            c = ws2.cell(ri, ci, val)
            c.font = Font(color="333333", size=10, name="Calibri")
            c.fill = PatternFill("solid", fgColor=bg)
            c.alignment = Alignment(horizontal="left" if ci<=2 else "center", vertical="center")
            c.border = bdr
    ws2.freeze_panes = "A2"

    def write_tbl(ws_t, dframe, title):
        ws_t.sheet_view.showGridLines = False
        cols_t = list(dframe.columns)
        ws_t.merge_cells(f"A1:{get_column_letter(len(cols_t))}1")
        tc = ws_t["A1"]
        tc.value = title
        tc.font = Font(bold=True, size=13, color="FFFFFF", name="Calibri")
        tc.fill = PatternFill("solid", fgColor="1E2761")
        tc.alignment = Alignment(horizontal="center", vertical="center")
        ws_t.row_dimensions[1].height = 28
        for ci, col_name in enumerate(cols_t, 1):
            c = ws_t.cell(2, ci, col_name.replace("_"," ").title())
            c.font = Font(bold=True, color="FFFFFF", name="Calibri")
            c.fill = PatternFill("solid", fgColor="4472C4")
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = bdr
            ws_t.column_dimensions[get_column_letter(ci)].width = 20
        for ri, row_d in enumerate(dframe.itertuples(index=False), 3):
            bg = "EEF2FF" if ri%2==0 else "FFFFFF"
            for ci, val in enumerate(row_d, 1):
                c = ws_t.cell(ri, ci, val)
                c.font = Font(color="333333", size=10, name="Calibri")
                c.fill = PatternFill("solid", fgColor=bg)
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.border = bdr

    if len(by_category): write_tbl(wb.create_sheet("By Category"), by_category, "Performance by Category")
    if len(by_region):   write_tbl(wb.create_sheet("By Region"),   by_region,   "Performance by Region")
    if len(by_month):    write_tbl(wb.create_sheet("Monthly Trend"), by_month,  "Monthly Value Trend")

    wb.save(path)


def write_pptx_std(by_category, by_region, by_month, by_quarter, kpi, path):
    """Write PPT using standard summaries (standard column names)."""
    # Re-use existing write_pptx by temporarily patching CONFIG
    orig_cat = CONFIG.get("category_column", "category")
    orig_reg = CONFIG.get("region_column", "region")
    CONFIG["category_column"] = "category"
    CONFIG["region_column"]   = "region"
    CONFIG["report_title"] = "Data Analysis Report"
    write_pptx(by_category, by_region, by_month, by_quarter, kpi, path)
    CONFIG["category_column"] = orig_cat
    CONFIG["region_column"]   = orig_reg
