"""Formatted multi-sheet Excel (.xlsx) reconciliation report generator matching Reco.csv."""

from __future__ import annotations

import io
from typing import Any

import openpyxl
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


_HEADER_FILL = PatternFill("solid", fgColor="1E293B")
_AIPL_FILL = PatternFill("solid", fgColor="1D4ED8")
_VEN_FILL = PatternFill("solid", fgColor="047857")
_DIFF_FILL = PatternFill("solid", fgColor="B45309")
_RECO_FILL = PatternFill("solid", fgColor="334155")
_SUBHEADER_FILL = PatternFill("solid", fgColor="E2E8F0")
_TOTAL_FILL = PatternFill("solid", fgColor="F1F5F9")
_WARN_CELL_FILL = PatternFill("solid", fgColor="FEF3C7")

_HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_SUBHDR_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
_BOLD_FONT = Font(name="Calibri", size=11, bold=True, color="0F172A")
_STATUS_FONT = Font(name="Calibri", size=10, bold=True, color="0F172A")
_BASE_FONT = Font(name="Calibri", size=10, color="1E293B")
_TITLE_FONT = Font(name="Calibri", size=15, bold=True, color="0F172A")
_SECTION_FONT = Font(name="Calibri", size=12, bold=True)

_ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
_ALIGN_CENTER_WRAP = Alignment(horizontal="center", vertical="center", wrap_text=True)
_ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")
_ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
_ALIGN_LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
_THIN_BORDER = Border(
    left=Side(style="thin", color="CBD5E1"),
    right=Side(style="thin", color="CBD5E1"),
    top=Side(style="thin", color="CBD5E1"),
    bottom=Side(style="thin", color="CBD5E1"),
)
_CURR_FMT = "#,##0.00;(#,##0.00);\"-\""
_BLANK_ZERO_FMT = "#,##0.00;(#,##0.00);\"\""

_STATUS_FILLS = {
    "Matched": PatternFill("solid", fgColor="DCFCE7"),
    "Matched (TDS Rectified)": PatternFill("solid", fgColor="DCFCE7"),
    "Matched (Grouped Batch)": PatternFill("solid", fgColor="DCFCE7"),
    "Matched (Round-Off)": PatternFill("solid", fgColor="FEF9C3"),
    "Matched (Payment TDS Diff)": PatternFill("solid", fgColor="FFEDD5"),
    "Amount / TDS Mismatch": PatternFill("solid", fgColor="FEE2E2"),
    "Only in Our Books": PatternFill("solid", fgColor="FEE2E2"),
    "Only in Vendor Books": PatternFill("solid", fgColor="FEE2E2"),
    "Post-Period (After Cutoff)": PatternFill("solid", fgColor="E0E7FF"),
    "Internal Contra (Net ₹0)": PatternFill("solid", fgColor="F1F5F9"),
}


def _make_cell(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    value: Any,
    *,
    font: Font | None = None,
    fill: PatternFill | None = None,
    border: Border | None = _THIN_BORDER,
    alignment: Alignment | None = None,
    number_format: str | None = None,
) -> WriteOnlyCell:
    c = WriteOnlyCell(ws, value=value)
    if font is not None:
        c.font = font
    if fill is not None:
        c.fill = fill
    if border is not None:
        c.border = border
    if alignment is not None:
        c.alignment = alignment
    if number_format is not None:
        c.number_format = number_format
    return c


def _style_table_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    headers: list[str],
    rows: list[list[Any]],
    currency_cols: set[int],
    status_col: int | None = None,
    add_totals_row: bool = False,
) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(1, len(rows) + 1)}"

    col_widths = [len(str(h)) for h in headers]
    for r in rows[:200]:
        for idx, val in enumerate(r):
            if val is not None:
                col_widths[idx] = max(col_widths[idx], min(len(str(val)), 48))
    for col_idx, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = max(w + 4, 12)

    ws.row_dimensions[1].height = 24
    ws.append(
        [
            _make_cell(ws, h, font=_HEADER_FONT, fill=_HEADER_FILL, alignment=_ALIGN_CENTER_WRAP)
            for h in headers
        ]
    )

    for row_vals in rows:
        status_val = str(row_vals[status_col]) if status_col is not None else ""
        row_status_fill = _STATUS_FILLS.get(status_val)
        cells: list[WriteOnlyCell] = []
        for idx, val in enumerate(row_vals):
            is_curr = idx in currency_cols
            is_stat = status_col is not None and idx == status_col and row_status_fill is not None
            cells.append(
                _make_cell(
                    ws,
                    val,
                    font=_STATUS_FONT if is_stat else _BASE_FONT,
                    fill=row_status_fill if is_stat else None,
                    alignment=_ALIGN_RIGHT if is_curr else _ALIGN_LEFT_WRAP,
                    number_format=_CURR_FMT if is_curr else None,
                )
            )
        ws.append(cells)

    if add_totals_row and rows:
        tot_row: list[Any] = [""] * len(headers)
        tot_row[0] = "TOTAL"
        for c_idx in currency_cols:
            tot_row[c_idx] = round(
                sum(float(r[c_idx]) for r in rows if isinstance(r[c_idx], (int, float))), 2
            )
        ws.append(
            [
                _make_cell(
                    ws,
                    val,
                    font=_BOLD_FONT,
                    fill=_TOTAL_FILL,
                    alignment=_ALIGN_RIGHT if idx in currency_cols else _ALIGN_LEFT,
                    number_format=_CURR_FMT if idx in currency_cols else None,
                )
                for idx, val in enumerate(tot_row)
            ]
        )


def _populate_reco_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    reco_sheet: dict[str, Any],
) -> None:
    """Populate Sheet 1 ('Reco') matching the exact 33-column grouped header template."""
    ws.views.sheetView[0].showGridLines = True
    our_lbl = reco_sheet["our_label"]
    ven_lbl = reco_sheet["vendor_label"]
    act_cols = reco_sheet["action_columns"]
    total_cols = 21 + len(act_cols)  # 33
    n_rows = len(reco_sheet["rows"])

    ws.freeze_panes = "D4"
    ws.auto_filter.ref = f"A3:{get_column_letter(total_cols)}{max(3, 3 + n_rows)}"
    widths = [11, 14, 20] + [15] * 16 + [18] * len(act_cols)
    for idx, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = w

    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 28

    ws.merged_cells.ranges.add(f"V1:{get_column_letter(total_cols)}1")
    sections = [
        (1, 3, "Particulars", _HEADER_FILL),
        (4, 9, f"As Per {our_lbl}", _AIPL_FILL),
        (10, 15, f"As per {ven_lbl}", _VEN_FILL),
        (16, 20, "Difference", _DIFF_FILL),
        (21, 21, "Offset", _HEADER_FILL),
        (22, total_cols, "Reco Action Items", _RECO_FILL),
    ]
    for start_c, end_c, _, _ in sections:
        if end_c > start_c:
            ws.merged_cells.ranges.add(f"{get_column_letter(start_c)}2:{get_column_letter(end_c)}2")

    # Row 1: Reco super-header over cols 22..33
    row1 = [
        _make_cell(
            ws,
            "Reco" if c == 22 else None,
            font=_HEADER_FONT if c >= 22 else None,
            fill=_RECO_FILL if c >= 22 else None,
            alignment=_ALIGN_CENTER if c >= 22 else None,
        )
        for c in range(1, total_cols + 1)
    ]
    ws.append(row1)

    # Row 2: Section headers
    row2: list[WriteOnlyCell] = []
    for start_c, end_c, title, fill in sections:
        for c in range(start_c, end_c + 1):
            row2.append(
                _make_cell(
                    ws,
                    title if c == start_c else None,
                    font=_HEADER_FONT,
                    fill=fill,
                    alignment=_ALIGN_CENTER,
                )
            )
    ws.append(row2)

    # Row 3: Column headers
    col_headers = [
        "Type",
        "Voucher Type",
        "Invoice No.",
        "ID",
        "Invoice Value",
        "Payment",
        "Credit note",
        "TDS With Held",
        "Net Amount",
        "ID",
        "Invoice Value",
        "Payments",
        "Credit note",
        "TDS With Held",
        "Net Amount",
        "Invoice Value",
        "Payments",
        "Credit note",
        "TDS With Held",
        "Net Amount",
        "Offset",
    ] + act_cols

    row3: list[WriteOnlyCell] = []
    for c_idx, h in enumerate(col_headers, 1):
        if c_idx <= 3:
            fill = _HEADER_FILL
        elif c_idx <= 9:
            fill = _AIPL_FILL
        elif c_idx <= 15:
            fill = _VEN_FILL
        elif c_idx <= 20:
            fill = _DIFF_FILL
        elif c_idx == 21:
            fill = _HEADER_FILL
        else:
            fill = _RECO_FILL
        row3.append(_make_cell(ws, h, font=_SUBHDR_FONT, fill=fill, alignment=_ALIGN_CENTER_WRAP))
    ws.append(row3)

    # Data rows starting at row 4
    def _val_or_none(v: float) -> float | None:
        return None if abs(v) <= 0.005 else round(v, 2)

    always_curr_cols = {9, 15, 16, 17, 18, 19, 20, 21}
    for r in reco_sheet["rows"]:
        row_vals = [
            "Dynamic" if r["type"] == "Dynamics" else r["type"],
            r["voucher_type"],
            r["invoice_no"],
            r.get("our_id"),
            _val_or_none(r["our_inv"]),
            _val_or_none(r["our_pay"]),
            _val_or_none(r["our_cn"]),
            _val_or_none(r["our_tds"]),
            round(r["our_net"], 2),
            r.get("ven_id"),
            _val_or_none(r["ven_inv"]),
            _val_or_none(r["ven_pay"]),
            _val_or_none(r["ven_cn"]),
            _val_or_none(r["ven_tds"]),
            round(r["ven_net"], 2),
            round(r["diff_inv"], 2),
            round(r["diff_pay"], 2),
            round(r["diff_cn"], 2),
            round(r["diff_tds"], 2),
            round(r["diff_net"], 2),
            round(r["offset"], 2),
        ] + [_val_or_none(r["actions"][c]) for c in act_cols]

        row_cells: list[WriteOnlyCell] = []
        for c_idx, val in enumerate(row_vals, 1):
            if c_idx in {4, 10}:
                row_cells.append(_make_cell(ws, val, font=_BASE_FONT, alignment=_ALIGN_CENTER, number_format="0"))
            elif c_idx >= 5:
                is_warn = c_idx >= 22 and val is not None
                row_cells.append(
                    _make_cell(
                        ws,
                        val,
                        font=_BOLD_FONT if is_warn else _BASE_FONT,
                        fill=_WARN_CELL_FILL if is_warn else None,
                        alignment=_ALIGN_RIGHT,
                        number_format=_CURR_FMT if c_idx in always_curr_cols else _BLANK_ZERO_FMT,
                    )
                )
            else:
                row_cells.append(_make_cell(ws, val, font=_BASE_FONT, alignment=_ALIGN_LEFT))
        ws.append(row_cells)

    # Totals row
    t = reco_sheet["totals"]
    tot_vals = [
        "TOTAL",
        "",
        "",
        "",
        t["our_inv"],
        t["our_pay"],
        t["our_cn"],
        t["our_tds"],
        t["our_net"],
        "",
        t["ven_inv"],
        t["ven_pay"],
        t["ven_cn"],
        t["ven_tds"],
        t["ven_net"],
        t["diff_inv"],
        t["diff_pay"],
        t["diff_cn"],
        t["diff_tds"],
        t["diff_net"],
        t["offset"],
    ] + [t["actions"][c] for c in act_cols]

    ws.append(
        [
            _make_cell(
                ws,
                val,
                font=_BOLD_FONT,
                fill=_TOTAL_FILL,
                alignment=_ALIGN_CENTER if c_idx in {4, 10} else (_ALIGN_RIGHT if c_idx >= 5 else _ALIGN_LEFT),
                number_format=_CURR_FMT if c_idx >= 5 else None,
            )
            for c_idx, val in enumerate(tot_vals, 1)
        ]
    )


def _group_rows(groups: list[dict[str, Any]]) -> list[list[Any]]:
    return [
        [
            g["group_id"],
            g["status"],
            g["reference"],
            g["our_date"],
            g["ven_date"],
            g["our_sources"],
            g["our_docs"],
            g["ven_docs"],
            g["our_net"],
            g["ven_net"],
            g["diff"],
            g["our_tds"],
            g["ven_tds"],
            g["tds_diff"],
            g["match_rule"],
            g["remark"],
        ]
        for g in groups
    ]


def export_reconciliation_excel(
    combined_books: dict[str, Any],
    vendor_parsed: dict[str, Any],
    reco: dict[str, Any],
    reco_sheet: dict[str, Any] | None = None,
) -> bytes:
    """Build a multi-sheet styled Excel reconciliation workbook and return bytes."""
    wb = openpyxl.Workbook(write_only=True)

    # Sheet 1: Exact Reco Template Sheet (matching Reco.csv)
    if reco_sheet is not None:
        ws_reco = wb.create_sheet("Reco")
        _populate_reco_sheet(ws_reco, reco_sheet)
    ws_sum = wb.create_sheet("Summary & Bridge")

    ws_sum.views.sheetView[0].showGridLines = True
    ws_sum.column_dimensions["A"].width = 52
    ws_sum.column_dimensions["B"].width = 20
    ws_sum.column_dimensions["C"].width = 56
    ws_sum.merged_cells.ranges.add("A1:D1")

    v_meta = vendor_parsed["metadata"]
    v_sum = vendor_parsed["summary"]
    c_sum = combined_books["summary"]
    r_sum = reco["summary"]

    meta_pairs = [
        ("Vendor Name", v_meta.get("vendor_name") or ", ".join(c_sum.get("vendor_names", []))),
        ("Party / Company", v_meta.get("party_name") or "Our Books"),
        ("Vendor Period", v_meta.get("period_text") or f"{v_meta.get('effective_period_start')} to {v_meta.get('effective_period_end')}"),
        ("Reco Cutoff Date", reco.get("cutoff_date") or "No Cutoff"),
        ("Match Rate (In-Period)", f"{r_sum['match_rate_pct']}%"),
        ("SAP Raw Rows / Excluded (UK & Not-Consider) / Kept", f"{c_sum['sap_raw_count']} / {c_sum['sap_excluded_count']} / {c_sum['sap_kept_count']}"),
        ("Dynamics Rows / Combined Total Rows", f"{c_sum['dynamic_count']} / {c_sum['combined_count']}"),
        ("Vendor Rows Parsed / Self-Balance Check", f"{v_sum['count']} / {'PASS (0.00 diff)' if v_sum.get('balance_check_ok') else ('N/A' if v_sum.get('balance_check_ok') is None else 'CHECK DIFF')}"),
        ("In-Period TDS (Our Books vs Vendor)", f"{r_sum['our_total_tds']:,.2f} vs {r_sum['vendor_total_tds']:,.2f}"),
    ]

    for idx in range(3, 3 + len(meta_pairs)):
        ws_sum.merged_cells.ranges.add(f"B{idx}:C{idx}")

    ws_sum.append([_make_cell(ws_sum, "Vendor Reconciliation Summary & Audit Bridge", font=_TITLE_FONT, border=None)])
    ws_sum.append([])
    for k, v in meta_pairs:
        ws_sum.append([
            _make_cell(ws_sum, k, font=_BOLD_FONT, fill=_TOTAL_FILL),
            _make_cell(ws_sum, v, font=_BASE_FONT),
            _make_cell(ws_sum, None),
        ])

    ws_sum.append([])
    ws_sum.append([_make_cell(ws_sum, "Reconciliation Bridge", font=_SECTION_FONT, border=None)])

    bridge_hdrs = ["Bridge Step", "Amount (INR)", "Explanation / Notes"]
    ws_sum.append([_make_cell(ws_sum, h, font=_HEADER_FONT, fill=_HEADER_FILL) for h in bridge_hdrs])

    _FINAL_OK_FILL = PatternFill("solid", fgColor="DCFCE7")
    _FINAL_ERR_FILL = PatternFill("solid", fgColor="FEE2E2")
    for b in reco["bridge"]:
        if b.get("is_final"):
            fill = _FINAL_OK_FILL if abs(b["amount"]) <= 0.01 else _FINAL_ERR_FILL
            font = _BOLD_FONT
        elif b.get("is_subtotal"):
            fill = _SUBHEADER_FILL
            font = _BOLD_FONT
        else:
            fill = None
            font = _BASE_FONT
        ws_sum.append([
            _make_cell(ws_sum, b["step"], font=font, fill=fill),
            _make_cell(ws_sum, b["amount"], font=font, fill=fill, alignment=_ALIGN_RIGHT, number_format=_CURR_FMT),
            _make_cell(ws_sum, b["note"], font=font, fill=fill),
        ])

    # Sheet 3: Detailed Match Groups
    reco_headers = [
        "Group ID",
        "Status",
        "Reference / Key",
        "Our Date",
        "Vendor Date",
        "Our Source",
        "Our Documents",
        "Vendor Documents",
        "Our Net (INR)",
        "Vendor Net (INR)",
        "Difference (INR)",
        "Our TDS (INR)",
        "Vendor TDS (INR)",
        "TDS Diff (INR)",
        "Match Rule",
        "Remarks",
    ]
    ws_all = wb.create_sheet("Match Audit Groups")
    _style_table_sheet(
        ws_all,
        reco_headers,
        _group_rows(reco["groups"]),
        currency_cols={8, 9, 10, 11, 12, 13},
        status_col=1,
        add_totals_row=True,
    )

    # Sheet 4: Combined Ledger (Our Books)
    comb_headers = [
        "Source",
        "Doc Type",
        "Category",
        "Doc No.",
        "External Ref",
        "Posting Date",
        "Doc Date",
        "Net Amount (INR)",
        "TDS / WHT (INR)",
        "Clearing Doc",
        "Text / Description",
    ]
    comb_rows = [
        [
            e["source"],
            e["doc_type"],
            e["category"],
            e["doc_no"],
            e["ext_ref"],
            e["posting_date"],
            e["doc_date"],
            e["net_amount"],
            e["tds_amount"],
            e["clearing_doc"],
            e["text"],
        ]
        for e in combined_books["entries"]
    ]
    ws_comb = wb.create_sheet("Combined Our Books")
    _style_table_sheet(
        ws_comb,
        comb_headers,
        comb_rows,
        currency_cols={7, 8},
        add_totals_row=True,
    )

    # Sheet 5: Excluded SAP Duplicates
    excl_headers = [
        "Source",
        "Filter Reason",
        "Doc Type",
        "For IT",
        "Doc No.",
        "Reference",
        "Posting Date",
        "Doc Date",
        "Amount (INR)",
        "Clearing Doc",
        "Text",
    ]
    excl_rows = [
        [
            e["source"],
            e["filter_reason"],
            e["doc_type"],
            e["for_it"],
            e["doc_no"],
            e["ext_ref"],
            e["posting_date"],
            e["doc_date"],
            e["net_amount"],
            e["clearing_doc"],
            e["text"],
        ]
        for e in combined_books["excluded_duplicates"]
    ]
    ws_excl = wb.create_sheet("Excluded Duplicates")
    _style_table_sheet(
        ws_excl,
        excl_headers,
        excl_rows,
        currency_cols={8},
        add_totals_row=True,
    )

    # Sheet 6: Parsed Vendor Ledger
    ven_headers = [
        "Row #",
        "Date",
        "Vch Type",
        "Category",
        "Vch No.",
        "Reference",
        "Particulars",
        "Debit",
        "Credit",
        "Inline TDS",
        "Net (Our Sign)",
        "Sub-Details",
    ]
    ven_rows = [
        [
            e["row_number"],
            e["date"],
            e["vch_type"],
            e["category"],
            e["vch_no"],
            e["ref"],
            e["particulars"],
            e["debit"],
            e["credit"],
            e["inline_tds"],
            e["net_amount"],
            "; ".join(f"{s['particulars']}: {s['amount']:,.2f} {s['side']}".strip() for s in e["sub_details"]),
        ]
        for e in vendor_parsed["entries"]
    ]
    ws_ven = wb.create_sheet("Parsed Vendor Ledger")
    _style_table_sheet(
        ws_ven,
        ven_headers,
        ven_rows,
        currency_cols={7, 8, 9, 10},
        add_totals_row=True,
    )

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
