"""SAP, Microsoft Dynamics, Combine+Dedupe, and Universal Adaptive Vendor Ledger Parsers."""

from __future__ import annotations

import datetime as dt
import re
from typing import Any

from rapidfuzz import fuzz

from .utils import (
    extract_invoice_tokens,
    format_date_iso,
    load_raw_grid,
    normalize_ref_key,
    normalize_ref_strict,
    pad_grid,
    parse_date_column,
    parse_number,
    parse_number_with_tag,
    parse_single_date,
)


def _norm_header(h: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", (h or "").lower()).strip()


def _find_col(headers: list[str], candidates: list[str]) -> int | None:
    normed = [_norm_header(h) for h in headers]
    # Pass 1: exact normalized match in candidate priority order
    for cand in candidates:
        c = _norm_header(cand)
        for idx, h in enumerate(normed):
            if h == c:
                return idx
    # Pass 2: substring match
    for cand in candidates:
        c = _norm_header(cand)
        if len(c) < 3:
            continue
        for idx, h in enumerate(normed):
            if c in h:
                return idx
    return None


def _detect_header_row(
    grid: list[list[str]], signature_sets: list[list[str]], max_scan: int = 50
) -> int:
    best_idx = 0
    best_score = (-1, -1)
    limit = min(len(grid), max_scan)
    for i in range(limit):
        row_norm = {_norm_header(c) for c in grid[i] if c.strip()}
        if not row_norm:
            continue
        score = 0
        for group in signature_sets:
            if any(
                (_norm_header(kw) in row_norm)
                or (len(_norm_header(kw)) >= 4 and any(_norm_header(kw) in cell for cell in row_norm))
                for kw in group
            ):
                score += 1
        score_tuple = (score, len(row_norm))
        if score_tuple > best_score:
            best_score = score_tuple
            best_idx = i
    return best_idx


# ==============================================================================
# 1. SAP PARSER & MASTER DOCUMENT TYPE TABLE
# ==============================================================================

SAP_DOC_TYPE_MASTER: dict[str, str] = {
    "AA": "Asset Posting",
    "AB": "Accounting Document",
    "AF": "Depreciation Posting",
    "AN": "Net Asset Posting",
    "CH": "Contract Settlement",
    "DA": "Customer Document",
    "DG": "Customer Credit Memo",
    "DN": "Debit Note",
    "DR": "Customer Invoice",
    "DS": "Credit Note - Sales",
    "DZ": "Customer Receipt",
    "DE": "Expression of Interest",
    "EU": "Euro Rounding Diff.",
    "EX": "External Number",
    "FA": "Financial Charges",
    "KA": "Vendor Document",
    "KG": "Vendor Credit Memo",
    "KN": "Net Vendors",
    "KP": "Account Maintenance",
    "KR": "Vendor Invoice",
    "KZ": "Vendor Payment",
    "ML": "ML Settlement",
    "PR": "Price Change",
    "RA": "Sub.Cred.Memo Stlmt",
    "RB": "Reserve for Bad Debt",
    "RE": "Invoice - Gross",
    "RN": "Invoice - Net",
    "RT": "Vendor Retention",
    "RV": "Billing Doc.Transfer",
    "SA": "G/L Account Document",
    "SB": "G/L Account Posting",
    "SK": "Cash Document",
    "SU": "Adjustment Document",
    "TR": "Treasury Management",
    "WA": "Goods Issue",
    "WE": "Goods Receipt",
    "WI": "Inventory Document",
    "WL": "Goods Issue/Delivery",
    "WN": "Net Goods Receipt",
    "ZR": "Bank Reconciliation",
    "AJ": "Ledger Specific JV",
    "DF": "Customer Refund payment",
    "RG": "Customer Credit memo-Sales",
    "TD": "TDS Payment",
    "PL": "Project Settlement",
    "RF": "Invoice Reduction DN",
    "BT": "BANK TRANSFERS",
    "X1": "Recurring",
    "UA": "Upload Asset items",
    "UD": "Upload Cust items",
    "UK": "Upload Vendor items",
    "US": "Upload GL Items",
    "UM": "Upload Materials",
}

_SAP_INVOICE_TYPES = {"RE", "RN", "KR", "DR", "RV", "KN", "KA", "DA"}
_SAP_PAYMENT_TYPES = {"KZ", "DZ", "ZR", "BT", "DF"}
_SAP_CREDIT_NOTE_TYPES = {"KG", "KC", "DG", "DS", "RG", "RA", "RF", "DN", "TD"}

_VALID_OVERRIDE_CATS = {"Invoice", "Payment", "Credit/TDS Note", "TDS Journal", "Ignore"}


def _build_our_books_doc_type_breakdown(entries: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Build per-Document-Type summary rows compatible with the Column & Type Mapper UI."""
    buckets: dict[str, dict[str, Any]] = {}
    for e in entries:
        dt_label = str(e.get("doc_type") or "(Blank)").strip() or "(Blank)"
        b = buckets.setdefault(
            dt_label,
            {
                "doc_type": dt_label,
                "count": 0,
                "total_dr": 0.0,
                "total_cr": 0.0,
                "detected_category": e.get("category") or "Invoice",
            },
        )
        b["count"] += 1
        amt = float(e.get("net_amount") or 0.0)
        if amt >= 0:
            b["total_dr"] = round(b["total_dr"] + amt, 2)
        else:
            b["total_cr"] = round(b["total_cr"] + abs(amt), 2)
    return sorted(buckets.values(), key=lambda x: (-x["count"], x["doc_type"]))


def parse_sap_file(
    file_bytes: bytes,
    filename: str,
    sheet_name: str | None = None,
    exclude_doc_types: list[str] | None = None,
    exclude_filter_col: str | None = None,
    exclude_filter_values: list[str] | None = None,
    exclude_clearing_ab: bool = True,
    header_row_override: int | None = None,
    column_map_override: dict[str, int | None] | None = None,
    doc_type_overrides: dict[str, str] | None = None,
    sign_mode: str = "our_ap",
    cn_keywords: list[str] | None = None,
) -> dict[str, Any]:
    """Parse SAP vendor line-item export, drop footer totals, and apply duplicate/clearing filters."""
    grid, sheets, selected_sheet, fmt = load_raw_grid(file_bytes, filename, sheet_name)
    grid = pad_grid(grid)
    if not grid:
        raise ValueError("SAP file appears to be empty.")

    excl_types = {
        x.strip().upper()
        for x in (exclude_doc_types if exclude_doc_types is not None else ["UK"])
        if x.strip()
    }
    excl_vals = {
        re.sub(r"[\s\-_]+", "", x.strip().lower())
        for x in (
            exclude_filter_values
            if exclude_filter_values is not None
            else ["not consider", "not-consider", "not_consider"]
        )
        if x.strip()
    }

    if header_row_override is not None and header_row_override >= 1:
        hdr_idx = max(0, min(len(grid) - 1, header_row_override - 1))
    else:
        hdr_idx = _detect_header_row(
            grid,
            [
                ["document type", "doc type"],
                ["document number", "doc no", "document no"],
                ["posting date"],
                ["amount in local currency", "amount in lc", "local currency amount", "amount"],
                ["reference", "ref"],
                ["for it"],
            ],
        )
    headers = grid[hdr_idx]

    col_doc_type = _find_col(headers, ["Document Type", "Doc Type", "Doc. Type", "Type"])
    col_doc_no = _find_col(headers, ["Document Number", "Doc Number", "Document No", "Doc No"])
    col_inv_ref = _find_col(headers, ["Invoice Reference", "Inv Ref", "Invoice Ref"])
    col_post_dt = _find_col(headers, ["Posting Date", "Post Date"])
    col_doc_dt = _find_col(headers, ["Document Date", "Doc Date"])
    col_ref = _find_col(headers, ["Reference", "Ref No", "XBLNR"])
    col_amt = _find_col(
        headers,
        ["Amount in Local Currency", "Amount in LC", "Local Currency Amount", "General Ledger Amount", "Amount"],
    )
    col_wht = _find_col(headers, ["Withholding Tax Amt", "Withholding Tax", "WHT", "TDS"])
    col_clr_doc = _find_col(headers, ["Clearing Document", "Clearing Doc"])
    col_clr_dt = _find_col(headers, ["Clearing Date"])
    col_text = _find_col(headers, ["Text", "Item Text", "Narration", "Description"])
    col_pay_ref = _find_col(headers, ["Payment Reference", "Payment Ref"])
    col_vendor_name = _find_col(headers, ["Vendor Name", "Full Name", "Name"])
    col_supplier = _find_col(headers, ["Supplier", "Vendor", "Account"])
    col_offset_name = _find_col(
        headers, ["Offsetting Account name", "Offsetting Account Name", "G/L Account Name", "Offsetting Acct Name"]
    )
    col_bplace = _find_col(headers, ["Business place", "Business Place"])

    if exclude_filter_col:
        col_for_it = _find_col(headers, [exclude_filter_col])
    else:
        col_for_it = _find_col(headers, ["For IT", "Filter", "Remark", "Remarks", "Status"])

    # Wrong-file detection & essential column validation for SAP
    hdr_norm = {_norm_header(h) for h in headers if h.strip()}
    if (
        (
            "external document no" in hdr_norm
            or "external doc no" in hdr_norm
            or (("customer no" in hdr_norm or "vendor no" in hdr_norm) and "document no" in hdr_norm)
        )
        and "amount in local currency" not in hdr_norm
        and "for it" not in hdr_norm
    ):
        raise ValueError(
            f"Wrong file uploaded for SAP ('{filename}'): detected Microsoft Dynamics columns "
            f"('External Document No.' / 'Customer No.' / 'Document No.'). Please upload this file in the Dynamic slot."
        )
    if (
        ("vch type" in hdr_norm or "particulars" in hdr_norm)
        and ("debit" in hdr_norm or "credit" in hdr_norm)
        and "document number" not in hdr_norm
        and "amount in local currency" not in hdr_norm
    ):
        tally_res = parse_our_tally_file(
            file_bytes,
            filename,
            sheet_name=sheet_name,
            header_row_override=header_row_override,
            column_map_override=column_map_override,
            sign_mode=sign_mode or "our_ap",
            doc_type_overrides=doc_type_overrides,
            cn_keywords=cn_keywords,
        )
        kept = tally_res["entries"]
        warnings = list(tally_res.get("warnings", []))
        warnings.insert(
            0,
            f"Detected Tally ledger format in '{filename}' — parsed as Our Books (Tally).",
        )
        return {
            "filename": filename,
            "filenames": [filename],
            "source_type": "Tally",
            "format": tally_res["format"],
            "sheets": tally_res["sheets"],
            "selected_sheet": tally_res["selected_sheet"],
            "header_row": tally_res["header_row"],
            "headers": tally_res.get("headers", []),
            "column_map": tally_res.get("column_map", {}),
            "sign_mode": tally_res.get("sign_mode", "our_ap"),
            "doc_type_breakdown": tally_res.get("doc_type_breakdown", []),
            "raw_preview": tally_res.get("raw_preview", []),
            "raw_valid_count": len(kept),
            "excluded_count": 0,
            "kept_count": len(kept),
            "kept_total": tally_res["total"],
            "excluded_total": 0.0,
            "kept": kept,
            "excluded": [],
            "footer_notes": tally_res.get("footer_notes", []),
            "warnings": warnings,
            "filter_breakdown": {
                "uk_count": 0,
                "ab_count": 0,
                "not_consider_count": 0,
                "cross_sap_dupe_count": 0,
                "footer_rows_skipped": len(tally_res.get("footer_notes", [])),
            },
        }

    if column_map_override:
        def _ov(role: str, default: int | None) -> int | None:
            if role in column_map_override:
                v = column_map_override[role]
                return v if (isinstance(v, int) and 0 <= v < len(headers)) else None
            return default

        col_post_dt = _ov("date", col_post_dt)
        col_doc_type = _ov("vch_type", col_doc_type)
        col_doc_no = _ov("vch_no", col_doc_no)
        col_ref = _ov("ref", col_ref)
        col_pay_ref = _ov("alt_ref", col_pay_ref)
        col_text = _ov("particulars", col_text)
        col_amt = _ov("amount", col_amt)
        col_wht = _ov("tds", col_wht)

    norm_sap_overrides = {
        str(k).strip().upper(): str(v).strip()
        for k, v in (doc_type_overrides or {}).items()
        if str(k).strip() and str(v).strip()
    }

    missing_sap: list[str] = []
    if col_doc_type is None:
        missing_sap.append("Document Type")
    if col_doc_no is None and col_ref is None:
        missing_sap.append("Document Number or Reference")
    if col_post_dt is None and col_doc_dt is None:
        missing_sap.append("Posting Date or Document Date")
    if col_amt is None:
        missing_sap.append("Amount (e.g. Amount in Local Currency)")
    if missing_sap:
        raise ValueError(
            f"SAP file '{filename}' is missing required column(s): {', '.join(missing_sap)}. "
            f"Detected headers: {[h for h in headers if h][:12]}"
        )

    warnings: list[str] = []
    if exclude_filter_col and col_for_it is None:
        warnings.append(
            f"Filter column '{exclude_filter_col}' not found in SAP — duplicate filtering will use Document Type ({', '.join(sorted(excl_types)) or 'none'}) only."
        )
    if col_wht is None:
        warnings.append("Withholding Tax / TDS column not found in SAP — WHT will default to 0.00.")

    data_rows = grid[hdr_idx + 1 :]
    post_dates = parse_date_column(
        [r[col_post_dt] if col_post_dt is not None else "" for r in data_rows]
    )
    doc_dates = parse_date_column(
        [r[col_doc_dt] if col_doc_dt is not None else "" for r in data_rows]
    )

    kept: list[dict[str, Any]] = []
    excluded: list[dict[str, Any]] = []
    footer_notes: list[dict[str, Any]] = []

    def _get(row: list[str], idx: int | None) -> str:
        return row[idx].strip() if idx is not None and idx < len(row) else ""

    for offset, row in enumerate(data_rows):
        row_num = hdr_idx + 2 + offset
        doc_no = _get(row, col_doc_no)
        doc_type = _get(row, col_doc_type).upper()
        p_date = post_dates[offset]
        d_date = doc_dates[offset]

        # Skip trailing blank or summary/scratch footer rows
        is_total_label = doc_no.lower() in {"total", "grand total", "sum", "*"} or doc_type in {
            "TOTAL",
            "SUM",
        }
        has_valid_identity = bool(doc_no and not is_total_label) or bool(doc_type and p_date)
        if not has_valid_identity:
            non_empty = {
                (headers[c] or f"Col{c+1}"): row[c]
                for c in range(len(row))
                if row[c].strip()
            }
            if non_empty:
                footer_notes.append({"row_number": row_num, "values": non_empty})
            continue

        amt = parse_number(_get(row, col_amt))
        wht = parse_number(_get(row, col_wht))
        for_it_raw = _get(row, col_for_it)
        for_it_norm = re.sub(r"[\s\-_]+", "", for_it_raw.lower())

        ext_ref = _get(row, col_ref)
        inv_ref = _get(row, col_inv_ref)
        text = _get(row, col_text)
        pay_ref = _get(row, col_pay_ref)
        offset_name = _get(row, col_offset_name)
        bplace = _get(row, col_bplace)
        supplier_code = _get(row, col_supplier)

        reasons: list[str] = []
        if doc_type in excl_types:
            reasons.append(f"Document Type = {doc_type}")
        if exclude_clearing_ab and doc_type == "AB" and doc_type not in excl_types:
            reasons.append("SAP Clearing / Rounding document (AB)")
        if for_it_norm and for_it_norm in excl_vals:
            reasons.append(f"Filter ({headers[col_for_it] if col_for_it is not None else 'For IT'}) = {for_it_raw}")

        # Detect manual KR TDS adjustment/rectification rows (e.g. UPAGR*-TDS or Offsetting TDS Payable)
        is_manual_tds_kr = (
            doc_type == "KR"
            and wht == 0
            and (
                "tds" in offset_name.lower()
                or "tds" in text.lower()
                or ext_ref.upper().endswith("-TDS")
                or ext_ref.upper().endswith("TDS")
            )
        )

        # Categorize transaction type using SAP Master Document Type table (with optional GUI override)
        ov_cat = norm_sap_overrides.get(doc_type.upper()) or norm_sap_overrides.get("(BLANK)" if not doc_type else "")
        if ov_cat in _VALID_OVERRIDE_CATS:
            if ov_cat == "Ignore":
                reasons.append(f"Ignored Document Type ({doc_type or 'Blank'}) via Mapper")
                category = "Ignore"
            elif ov_cat == "TDS Journal":
                category = "Credit/TDS Note"
            else:
                category = ov_cat
        elif is_manual_tds_kr:
            category = "Credit/TDS Note"
        elif doc_type in _SAP_CREDIT_NOTE_TYPES or ("credit" in for_it_raw.lower()) or ("tds" in for_it_raw.lower()):
            category = "Credit/TDS Note"
        elif doc_type in _SAP_INVOICE_TYPES or ("invoice" in for_it_raw.lower()):
            category = "Invoice"
        elif doc_type in _SAP_PAYMENT_TYPES or ("payment" in for_it_raw.lower()):
            category = "Payment"
        elif amt < 0:
            category = "Invoice"
        else:
            category = "Payment"

        # Preserve WHT sign on Invoices (e.g. MR8M reversal RE has amt > 0 and wht > 0 so it cancels -wht!)
        # For Payments (e.g. KZ advance WHT +30503), keep +abs(wht) on Payment (>0) and -abs(wht) on reversal.
        # For Credit/TDS Notes (e.g. KG reversal of an invoice), do not double-count inline WHT.
        if category == "Invoice":
            tds_signed = round(-wht, 2)
        elif category == "Payment":
            tds_signed = round(abs(wht) if amt >= 0 else -abs(wht), 2)
        else:
            tds_signed = 0.0

        eff_text = text or (offset_name if is_manual_tds_kr else "")
        eff_for_it = for_it_raw or ("TDS Adjustment" if is_manual_tds_kr else "")

        p_iso = format_date_iso(p_date)
        d_iso = format_date_iso(d_date or p_date)

        entry = {
            "id": f"SAP-{row_num}",
            "source": "SAP",
            "source_file": filename,
            "business_place": bplace,
            "row_number": row_num,
            "doc_type": doc_type,
            "doc_type_desc": SAP_DOC_TYPE_MASTER.get(doc_type, ""),
            "category": category,
            "doc_no": doc_no,
            "invoice_ref": inv_ref,
            "ext_ref": normalize_ref_strict(ext_ref),
            "ext_ref_key": normalize_ref_key(ext_ref),
            "posting_date": p_iso,
            "doc_date": d_iso,
            "net_amount": round(amt, 2),
            "wht_raw": round(wht, 2),
            "wht_signed": round(wht, 2) if category == "Invoice" else round(-tds_signed, 2),
            "tds_amount": tds_signed,
            "gross_amount": round(amt - tds_signed, 2) if amt < 0 else round(amt, 2),
            "clearing_doc": _get(row, col_clr_doc),
            "clearing_date": _get(row, col_clr_dt),
            "payment_ref": pay_ref,
            "text": eff_text,
            "for_it": eff_for_it,
            "offsetting_account": offset_name,
            "vendor_name": _get(row, col_vendor_name),
            "supplier_code": supplier_code,
            "tokens": extract_invoice_tokens(f"{ext_ref} {inv_ref} {eff_text}"),
            "filter_reason": " & ".join(reasons),
        }

        if reasons:
            excluded.append(entry)
        else:
            kept.append(entry)

    all_sap = kept + excluded
    if not all_sap:
        raise ValueError(
            f"SAP file '{filename}' contains no valid transaction rows (missing Document Number / Document Type / Dates)."
        )
    if not any(e["doc_date"] or e["posting_date"] for e in all_sap):
        raise ValueError(
            f"SAP file '{filename}' contains no valid parseable dates in Posting Date / Document Date."
        )
    if not any(abs(e["net_amount"]) > 0.005 for e in all_sap):
        raise ValueError(
            f"SAP file '{filename}' has all 0.00 amounts — please verify the Amount column."
        )
    if not kept and excluded:
        warnings.append(
            f"All {len(excluded)} SAP rows matched your exclusion filters ({', '.join(sorted(excl_types))}) — 0 active SAP rows remain."
        )

    ab_excluded_count = sum(1 for x in excluded if x["doc_type"] == "AB")
    if ab_excluded_count:
        warnings.append(
            f"Excluded {ab_excluded_count} internal SAP clearing / rounding-off (AB) rows automatically."
        )

    return {
        "filename": filename,
        "filenames": [filename],
        "source_type": "SAP",
        "format": fmt,
        "sheets": sheets,
        "selected_sheet": selected_sheet,
        "header_row": hdr_idx + 1,
        "headers": [h if h else f"Col {i + 1}" for i, h in enumerate(headers)],
        "column_map": {
            "date": col_post_dt if col_post_dt is not None else col_doc_dt,
            "vch_type": col_doc_type,
            "vch_no": col_doc_no,
            "ref": col_ref,
            "alt_ref": col_pay_ref,
            "particulars": col_text,
            "amount": col_amt,
            "tds": col_wht,
            "debit": None,
            "credit": None,
            "drcr": None,
            "credit_note": None,
            "credit_note_ref": None,
        },
        "sign_mode": "our_ap",
        "doc_type_breakdown": _build_our_books_doc_type_breakdown(kept + excluded),
        "raw_preview": [r[:18] for r in grid[:15]],
        "raw_valid_count": len(kept) + len(excluded),
        "excluded_count": len(excluded),
        "kept_count": len(kept),
        "kept_total": round(sum(x["net_amount"] for x in kept), 2),
        "excluded_total": round(sum(x["net_amount"] for x in excluded), 2),
        "kept": kept,
        "excluded": excluded,
        "footer_notes": footer_notes,
        "warnings": warnings,
        "filter_breakdown": {
            "uk_count": sum(1 for x in excluded if x["doc_type"] in excl_types),
            "ab_count": ab_excluded_count,
            "not_consider_count": sum(
                1
                for x in excluded
                if re.sub(r"[\s\-_]+", "", x["for_it"].lower()) in excl_vals
            ),
            "cross_sap_dupe_count": 0,
            "footer_rows_skipped": len(footer_notes),
        },
    }


def parse_sap_files(
    file_items: list[tuple[bytes, str]],
    sheet_name: str | None = None,
    exclude_doc_types: list[str] | None = None,
    exclude_filter_col: str | None = None,
    exclude_filter_values: list[str] | None = None,
    exclude_clearing_ab: bool = True,
    dedupe_across_sap: bool = True,
    header_row_override: int | None = None,
    column_map_override: dict[str, int | None] | None = None,
    doc_type_overrides: dict[str, str] | None = None,
    sign_mode: str = "our_ap",
    cn_keywords: list[str] | None = None,
) -> dict[str, Any]:
    """Parse one or more SAP files, merge them, and eliminate exact duplicate rows across SAP exports."""
    if not file_items:
        raise ValueError("At least one SAP file is required.")

    if len(file_items) == 1:
        b, fname = file_items[0]
        return parse_sap_file(
            b,
            fname,
            sheet_name=sheet_name,
            exclude_doc_types=exclude_doc_types,
            exclude_filter_col=exclude_filter_col,
            exclude_filter_values=exclude_filter_values,
            exclude_clearing_ab=exclude_clearing_ab,
            header_row_override=header_row_override,
            column_map_override=column_map_override,
            doc_type_overrides=doc_type_overrides,
            sign_mode=sign_mode,
            cn_keywords=cn_keywords,
        )

    from collections import Counter

    parsed_list = [
        parse_sap_file(
            b,
            fname,
            sheet_name=sheet_name if idx == 0 else None,
            exclude_doc_types=exclude_doc_types,
            exclude_filter_col=exclude_filter_col,
            exclude_filter_values=exclude_filter_values,
            exclude_clearing_ab=exclude_clearing_ab,
            header_row_override=header_row_override if idx == 0 else None,
            column_map_override=column_map_override,
            doc_type_overrides=doc_type_overrides,
            sign_mode=sign_mode,
            cn_keywords=cn_keywords,
        )
        for idx, (b, fname) in enumerate(file_items)
    ]

    def _sap_sig(entry: dict[str, Any]) -> tuple[Any, ...]:
        return (
            entry.get("supplier_code", ""),
            entry.get("doc_type", ""),
            entry.get("doc_no", ""),
            entry.get("posting_date", ""),
            round(entry.get("net_amount", 0.0), 2),
            entry.get("ext_ref_key", ""),
        )

    all_kept: list[dict[str, Any]] = []
    all_excluded: list[dict[str, Any]] = []
    footer_notes: list[dict[str, Any]] = []
    warnings: list[str] = []
    seen_counts: Counter[tuple[Any, ...]] = Counter()
    cross_sap_dupes = 0

    for f_idx, p in enumerate(parsed_list):
        fname = p["filename"]
        file_counts: Counter[tuple[Any, ...]] = Counter()

        # Re-prefix IDs so multi-file entries never collide
        for e in p["kept"]:
            e_copy = dict(e)
            e_copy["id"] = f"SAP{f_idx + 1}-{e['row_number']}"
            sig = _sap_sig(e_copy)
            file_counts[sig] += 1
            if dedupe_across_sap and f_idx > 0 and file_counts[sig] <= seen_counts[sig]:
                e_copy["filter_reason"] = f"Duplicate SAP entry already present in earlier file"
                all_excluded.append(e_copy)
                cross_sap_dupes += 1
            else:
                all_kept.append(e_copy)

        for e in p["excluded"]:
            e_copy = dict(e)
            e_copy["id"] = f"SAP{f_idx + 1}-{e['row_number']}"
            all_excluded.append(e_copy)

        for sig, cnt in file_counts.items():
            if cnt > seen_counts[sig]:
                seen_counts[sig] = cnt

        for fn in p.get("footer_notes", []):
            footer_notes.append({"file": fname, **fn})
        for w in p.get("warnings", []):
            warnings.append(f"[{fname}] {w}")

    if cross_sap_dupes:
        warnings.append(
            f"Deduplicated {cross_sap_dupes} overlapping SAP row(s) across the {len(parsed_list)} SAP files (already present in earlier file)."
        )

    # Deduplicate warning messages while preserving order
    warnings = list(dict.fromkeys(warnings))
    excl_types = {
        x.strip().upper()
        for x in (exclude_doc_types if exclude_doc_types is not None else ["UK"])
        if x.strip()
    }
    excl_vals = {
        re.sub(r"[\s\-_]+", "", x.strip().lower())
        for x in (
            exclude_filter_values
            if exclude_filter_values is not None
            else ["not consider", "not-consider", "not_consider"]
        )
        if x.strip()
    }

    return {
        "filename": " + ".join(p["filename"] for p in parsed_list),
        "filenames": [p["filename"] for p in parsed_list],
        "file_count": len(parsed_list),
        "format": parsed_list[0]["format"],
        "sheets": parsed_list[0]["sheets"],
        "selected_sheet": parsed_list[0]["selected_sheet"],
        "header_row": parsed_list[0]["header_row"],
        "headers": parsed_list[0]["headers"],
        "raw_valid_count": sum(p["raw_valid_count"] for p in parsed_list),
        "excluded_count": len(all_excluded),
        "kept_count": len(all_kept),
        "kept_total": round(sum(x["net_amount"] for x in all_kept), 2),
        "excluded_total": round(sum(x["net_amount"] for x in all_excluded), 2),
        "kept": all_kept,
        "excluded": all_excluded,
        "footer_notes": footer_notes,
        "warnings": warnings,
        "filter_breakdown": {
            "uk_count": sum(1 for x in all_excluded if x["doc_type"] in excl_types),
            "ab_count": sum(1 for x in all_excluded if x["doc_type"] == "AB"),
            "not_consider_count": sum(
                1
                for x in all_excluded
                if re.sub(r"[\s\-_]+", "", x["for_it"].lower()) in excl_vals
            ),
            "cross_sap_dupe_count": cross_sap_dupes,
            "footer_rows_skipped": len(footer_notes),
        },
    }


# ==============================================================================
# 2. MICROSOFT DYNAMICS PARSER
# ==============================================================================

_GENERIC_COL_RE = re.compile(r"^(?:column|col|unnamed|field|f)[\s_]*\d+$", re.IGNORECASE)


def _detect_unnamed_tds_col(
    headers: list[str],
    data_rows: list[list[str]],
    col_amt: int | None,
    excluded_cols: set[int],
) -> tuple[int | None, str]:
    """Detect unnamed/generic trailing columns (like Excel VLOOKUP 'Column1') holding TDS values."""
    if col_amt is None:
        return None, ""
    best_col: int | None = None
    best_count = 0
    for c_idx, h in enumerate(headers):
        if c_idx in excluded_cols:
            continue
        h_clean = (h or "").strip()
        if h_clean and not _GENERIC_COL_RE.match(h_clean):
            continue
        valid_tds_rows = 0
        out_of_range_rows = 0
        for row in data_rows:
            if c_idx >= len(row) or col_amt >= len(row):
                continue
            raw_v = row[c_idx].strip()
            if not raw_v or raw_v.upper() in {"#N/A", "N/A", "-", "NA", "NULL"}:
                continue
            val = parse_number(raw_v)
            amt = abs(parse_number(row[col_amt]))
            if val == 0:
                continue
            if amt > 1.0 and 0 < abs(val) <= 0.20 * amt:
                valid_tds_rows += 1
            else:
                out_of_range_rows += 1
        total_pop = valid_tds_rows + out_of_range_rows
        min_valid = max(1, min(3, total_pop // 2))  # scale threshold for small datasets
        if valid_tds_rows >= min_valid and total_pop > 0 and (valid_tds_rows / total_pop) >= 0.85:
            if valid_tds_rows > best_count:
                best_count = valid_tds_rows
                best_col = c_idx
    if best_col is not None:
        return best_col, (headers[best_col].strip() or f"Col {best_col + 1}")
    return None, ""


def parse_dynamic_file(
    file_bytes: bytes,
    filename: str,
    sheet_name: str | None = None,
    dynamic_tds_col: str | int | None = None,
    header_row_override: int | None = None,
    column_map_override: dict[str, int | None] | None = None,
    doc_type_overrides: dict[str, str] | None = None,
) -> dict[str, Any]:
    """Parse Microsoft Dynamics (NAV/BC) vendor ledger export."""
    grid, sheets, selected_sheet, fmt = load_raw_grid(file_bytes, filename, sheet_name)
    grid = pad_grid(grid)
    if not grid:
        raise ValueError("Dynamic file appears to be empty.")

    if header_row_override is not None and header_row_override >= 1:
        hdr_idx = max(0, min(len(grid) - 1, header_row_override - 1))
    else:
        hdr_idx = _detect_header_row(
            grid,
            [
                ["document no", "doc no", "invoice no", "invoice number"],
                ["external document no", "external doc no", "ext doc no"],
                ["document type", "doc type"],
                ["posting date"],
                ["amount", "amount (lcy)", "original amount"],
                ["tds"],
            ],
        )
    headers = grid[hdr_idx]

    col_post_dt = _find_col(headers, ["Posting Date", "Post Date"])
    col_doc_dt = _find_col(headers, ["Document Date", "Doc Date"])
    col_doc_type = _find_col(headers, ["Document Type", "Doc Type"])
    col_doc_no = _find_col(headers, ["Document No.", "Document No", "Document Number", "Doc No", "Invoice No.", "Invoice No", "Invoice Number"])
    col_ext_ref = _find_col(
        headers, ["External Document No.", "External Document No", "External Doc No", "Reference"]
    )
    col_vendor_no = _find_col(headers, ["Vendor No.", "Vendor No", "Customer No.", "Customer No"])
    col_vendor_name = _find_col(headers, ["Vendor Name", "Customer Name", "Name"])
    col_desc = _find_col(headers, ["Description", "Narration", "Particulars"])
    col_amt = _find_col(headers, ["Amount", "Amount (LCY)", "Original Amount"])
    col_rem_amt = _find_col(headers, ["Remaining Amount", "Remaining Amt. (LCY)"])
    col_open = _find_col(headers, ["Open"])
    col_tds = None
    if isinstance(dynamic_tds_col, int) and 0 <= dynamic_tds_col < len(headers):
        col_tds = dynamic_tds_col
    elif isinstance(dynamic_tds_col, str) and dynamic_tds_col.strip():
        col_tds = _find_col(headers, [dynamic_tds_col.strip()])
    if col_tds is None:
        cand_tds = _find_col(headers, ["tds", "TDS Amount", "TDS Amt", "Withholding Tax Amt", "Withholding Tax Amount"])
        if cand_tds is not None:
            norm_tds_hdr = _norm_header(headers[cand_tds])
            # Do not mistake metadata/date columns like "TDS Section Code", "TDS Type", or "TDS Certificate Rcpt Date" for monetary TDS!
            if not any(bad in norm_tds_hdr.split() for bad in ("code", "section", "type", "rate", "category", "date", "no", "number")):
                col_tds = cand_tds
    col_pay_ref = _find_col(headers, ["Payment Reference", "Payment Ref"])
    col_entry_no = _find_col(headers, ["Entry No.", "Entry No"])

    # Wrong-file detection & essential column validation for Microsoft Dynamics
    hdr_norm = {_norm_header(h) for h in headers if h.strip()}
    is_customer_ledger = (
        ("customer no" in hdr_norm or "customer name" in hdr_norm)
        and "vendor no" not in hdr_norm
        and "vendor name" not in hdr_norm
    )
    if col_ext_ref is None and is_customer_ledger and col_doc_no is not None:
        # Dynamics Customer Ledger Entries store the invoice key in Document No. (no External Document No. column)
        col_ext_ref = col_doc_no
    if (
        "amount in local currency" in hdr_norm
        or "for it" in hdr_norm
        or ("clearing document" in hdr_norm and "document number" in hdr_norm)
    ):
        raise ValueError(
            f"Wrong file uploaded for Dynamic ('{filename}'): detected SAP columns "
            f"('Amount in Local Currency' / 'For IT' / 'Clearing Document'). Please upload this file in the SAP slot."
        )
    if (
        ("vch type" in hdr_norm or "particulars" in hdr_norm)
        and ("debit" in hdr_norm or "credit" in hdr_norm)
        and "document no" not in hdr_norm
        and not ("customer no" in hdr_norm and "original amount" in hdr_norm)
    ):
        raise ValueError(
            f"Wrong file uploaded for Dynamic ('{filename}'): this looks like a Vendor Statement / Tally ledger. "
            f"Please upload this file in the Vendor slot."
        )

    if column_map_override:
        def _ov_dyn(role: str, default: int | None) -> int | None:
            if role in column_map_override:
                v = column_map_override[role]
                return v if (isinstance(v, int) and 0 <= v < len(headers)) else None
            return default

        col_post_dt = _ov_dyn("date", col_post_dt)
        col_doc_type = _ov_dyn("vch_type", col_doc_type)
        col_doc_no = _ov_dyn("vch_no", col_doc_no)
        col_ext_ref = _ov_dyn("ref", col_ext_ref)
        col_pay_ref = _ov_dyn("alt_ref", col_pay_ref)
        col_desc = _ov_dyn("particulars", col_desc)
        col_amt = _ov_dyn("amount", col_amt)
        col_tds = _ov_dyn("tds", col_tds)

    norm_dyn_overrides = {
        str(k).strip().upper(): str(v).strip()
        for k, v in (doc_type_overrides or {}).items()
        if str(k).strip() and str(v).strip()
    }

    missing_dyn: list[str] = []
    if col_doc_type is None:
        missing_dyn.append("Document Type")
    if col_doc_no is None:
        missing_dyn.append("Document No.")
    if col_ext_ref is None:
        missing_dyn.append("External Document No. or Reference")
    if col_post_dt is None and col_doc_dt is None:
        missing_dyn.append("Posting Date or Document Date")
    if col_amt is None:
        missing_dyn.append("Amount")
    if missing_dyn:
        raise ValueError(
            f"Dynamic file '{filename}' is missing required column(s): {', '.join(missing_dyn)}. "
            f"Detected headers: {[h for h in headers if h][:12]}"
        )

    data_rows = grid[hdr_idx + 1 :]
    dyn_warnings: list[str] = []
    tds_col_source = headers[col_tds].strip() if col_tds is not None else ""
    if col_tds is None:
        used_cols = {
            c
            for c in (
                col_post_dt,
                col_doc_dt,
                col_doc_type,
                col_doc_no,
                col_ext_ref,
                col_vendor_no,
                col_vendor_name,
                col_desc,
                col_amt,
                col_rem_amt,
                col_open,
                col_pay_ref,
                col_entry_no,
            )
            if c is not None
        }
        auto_tds_col, auto_tds_name = _detect_unnamed_tds_col(headers, data_rows, col_amt, used_cols)
        if auto_tds_col is not None:
            col_tds = auto_tds_col
            tds_col_source = auto_tds_name
        else:
            dyn_warnings.append("TDS column not found in Dynamic file — TDS will default to 0.00.")

    post_dates = parse_date_column(
        [r[col_post_dt] if col_post_dt is not None else "" for r in data_rows]
    )
    doc_dates = parse_date_column(
        [r[col_doc_dt] if col_doc_dt is not None else "" for r in data_rows]
    )

    entries: list[dict[str, Any]] = []
    footer_notes: list[dict[str, Any]] = []

    def _get(row: list[str], idx: int | None) -> str:
        return row[idx].strip() if idx is not None and idx < len(row) else ""

    # Pre-scan JV / blank Document Type totals so balanced 0-sum JV pairs split cleanly
    jv_sums: dict[str, float] = {}
    jv_counts: dict[str, int] = {}
    for row in data_rows:
        dn = _get(row, col_doc_no)
        dt_val = _get(row, col_doc_type).lower()
        if dn and (not dt_val or dt_val in {"jv", "journal", "general journal"}):
            raw_jv_amt = parse_number(_get(row, col_amt))
            if is_customer_ledger:
                raw_jv_amt = -raw_jv_amt
            jv_sums[dn] = round(jv_sums.get(dn, 0.0) + raw_jv_amt, 2)
            jv_counts[dn] = jv_counts.get(dn, 0) + 1

    blank_jv_count = 0

    for offset, row in enumerate(data_rows):
        row_num = hdr_idx + 2 + offset
        doc_no = _get(row, col_doc_no)
        doc_type = _get(row, col_doc_type)
        p_date = post_dates[offset]
        d_date = doc_dates[offset]

        if not doc_no or doc_no.lower() in {"total", "grand total"}:
            non_empty = {
                (headers[c] or f"Col{c+1}"): row[c]
                for c in range(len(row))
                if row[c].strip()
            }
            if non_empty:
                footer_notes.append({"row_number": row_num, "values": non_empty})
            continue

        amt = parse_number(_get(row, col_amt))
        tds_val = abs(parse_number(_get(row, col_tds)))
        rem_amt = parse_number(_get(row, col_rem_amt))
        if is_customer_ledger:
            # Customer Ledger (AR) uses positive amounts for Invoices and negative for Payments/Credit Memos;
            # normalize to canonical AP polarity (Invoice < 0, Payment/Credit Note > 0) for reconciliation.
            amt = -amt
            rem_amt = -rem_amt
        ext_ref = _get(row, col_ext_ref)
        desc = _get(row, col_desc)

        dt_lower = doc_type.lower()
        is_blank_or_jv = not dt_lower or dt_lower in {"jv", "journal", "general journal"}
        if is_blank_or_jv:
            blank_jv_count += 1

        ov_cat = norm_dyn_overrides.get(doc_type.upper()) or norm_dyn_overrides.get(
            "(BLANK)" if not doc_type else ""
        )
        if ov_cat in _VALID_OVERRIDE_CATS:
            if ov_cat == "Ignore":
                continue
            category = "Credit/TDS Note" if ov_cat == "TDS Journal" else ov_cat
        elif "invoice" in dt_lower:
            category = "Invoice"
        elif "payment" in dt_lower:
            category = "Payment"
        elif "credit" in dt_lower:
            category = "Credit/TDS Note"
        elif is_blank_or_jv and "tds" in desc.lower():
            category = "Credit/TDS Note"
        elif is_blank_or_jv and jv_counts.get(doc_no, 0) >= 2 and abs(jv_sums.get(doc_no, 1.0)) <= 0.01:
            # Paired zero-sum JV entry: debit/negative leg is Invoice, credit/positive leg is Credit Note
            category = "Invoice" if amt < 0 else "Credit/TDS Note"
        elif amt < 0:
            category = "Invoice"
        else:
            category = "Payment"

        entries.append(
            {
                "id": f"DYN-{row_num}",
                "source": "Dynamics",
                "row_number": row_num,
                "doc_type": doc_type or ("JV" if is_blank_or_jv else ""),
                "category": category,
                "doc_no": doc_no,
                "invoice_ref": _get(row, col_entry_no),
                "ext_ref": normalize_ref_strict(ext_ref),
                "ext_ref_key": normalize_ref_key(ext_ref),
                "posting_date": format_date_iso(p_date),
                "doc_date": format_date_iso(d_date or p_date),
                "net_amount": round(amt, 2),
                "wht_raw": round(-tds_val if amt < 0 else tds_val, 2),
                "tds_amount": round(tds_val, 2),
                "gross_amount": round(amt - tds_val, 2) if amt < 0 else round(amt, 2),
                "clearing_doc": "",
                "clearing_date": "",
                "payment_ref": _get(row, col_pay_ref),
                "text": desc,
                "for_it": doc_type or ("JV" if is_blank_or_jv else ""),
                "vendor_name": _get(row, col_vendor_name),
                "supplier_code": _get(row, col_vendor_no),
                "open_flag": _get(row, col_open),
                "remaining_amount": round(rem_amt, 2),
                "tokens": extract_invoice_tokens(f"{ext_ref} {desc}"),
                "filter_reason": "",
            }
        )

    if not entries:
        raise ValueError(
            f"Dynamic file '{filename}' contains 0 valid transaction rows (missing Document No.)."
        )
    if not any(e["doc_date"] or e["posting_date"] for e in entries):
        raise ValueError(
            f"Dynamic file '{filename}' contains no valid parseable dates in Posting Date / Document Date."
        )
    if not any(abs(e["net_amount"]) > 0.005 for e in entries):
        raise ValueError(
            f"Dynamic file '{filename}' has all 0.00 amounts — please verify the Amount column."
        )

    dyn_tds_total = round(sum(x["tds_amount"] for x in entries), 2)
    if col_tds is not None and tds_col_source and _GENERIC_COL_RE.match(tds_col_source):
        dyn_warnings.append(
            f"TDS header was unnamed — auto-detected TDS (₹{dyn_tds_total:,.2f}) in '{tds_col_source}'."
        )
    if blank_jv_count:
        dyn_warnings.append(
            f"Found {blank_jv_count} row(s) with blank/JV Document Type — classified TDS/CN JVs automatically."
        )

    return {
        "filename": filename,
        "source_type": "Dynamics",
        "format": fmt,
        "sheets": sheets,
        "selected_sheet": selected_sheet,
        "header_row": hdr_idx + 1,
        "headers": [h if h else f"Col {i + 1}" for i, h in enumerate(headers)],
        "column_map": {
            "date": col_post_dt if col_post_dt is not None else col_doc_dt,
            "vch_type": col_doc_type,
            "vch_no": col_doc_no,
            "ref": col_ext_ref,
            "alt_ref": col_pay_ref,
            "particulars": col_desc,
            "amount": col_amt,
            "tds": col_tds,
            "debit": None,
            "credit": None,
            "drcr": None,
            "credit_note": None,
            "credit_note_ref": None,
        },
        "sign_mode": "our_ap",
        "doc_type_breakdown": _build_our_books_doc_type_breakdown(entries),
        "raw_preview": [r[:18] for r in grid[:15]],
        "tds_column": tds_col_source or None,
        "tds_total": dyn_tds_total,
        "blank_jv_count": blank_jv_count,
        "count": len(entries),
        "total": round(sum(x["net_amount"] for x in entries), 2),
        "entries": entries,
        "footer_notes": footer_notes,
        "warnings": dyn_warnings,
    }


# ==============================================================================
# 3. COMBINE + SECONDARY DEDUPE
# ==============================================================================

def parse_our_tally_file(
    file_bytes: bytes,
    filename: str,
    sheet_name: str | None = None,
    header_row_override: int | None = None,
    column_map_override: dict[str, int | None] | None = None,
    sign_mode: str = "our_ap",
    doc_type_overrides: dict[str, str] | None = None,
    cn_keywords: list[str] | None = None,
    strict: bool = True,
) -> dict[str, Any]:
    """Parse an internal Tally ledger (Our Books perspective) into canonical Our Books entries."""
    parsed = parse_vendor_file(
        file_bytes,
        filename,
        sheet_name=sheet_name,
        header_row_override=header_row_override,
        column_map_override=column_map_override,
        sign_mode=sign_mode or "our_ap",
        strict=strict,
        doc_type_overrides=doc_type_overrides,
        cn_keywords=cn_keywords,
    )
    entries: list[dict[str, Any]] = []
    for idx, e in enumerate(parsed["entries"], 1):
        cat = e["category"]
        if cat == "TDS Journal":
            cat = "Credit/TDS Note"
        net_amt = round(e["net_amount"], 2)
        tds_amt = round(e.get("inline_tds", 0.0), 2)
        if e["category"] == "TDS Journal" and tds_amt == 0:
            tds_amt = round(abs(net_amt), 2)
        ext_ref = e.get("ref") or e.get("vch_no") or ""
        entries.append(
            {
                "id": f"TALLY-{e.get('row_number', idx)}",
                "source": "Tally",
                "row_number": e.get("row_number", idx),
                "doc_type": e.get("vch_type") or cat,
                "category": cat,
                "doc_no": e.get("vch_no") or f"TALLY-{idx}",
                "invoice_ref": e.get("vch_no") or "",
                "ext_ref": ext_ref,
                "ext_ref_key": normalize_ref_key(ext_ref),
                "posting_date": e.get("date") or "",
                "doc_date": e.get("date") or "",
                "net_amount": net_amt,
                "wht_raw": round(-tds_amt if net_amt < 0 else tds_amt, 2),
                "tds_amount": tds_amt,
                "gross_amount": round(net_amt - tds_amt, 2) if net_amt < 0 else net_amt,
                "clearing_doc": "",
                "clearing_date": "",
                "payment_ref": e.get("alt_ref") or "",
                "text": e.get("particulars") or "",
                "for_it": e.get("vch_type") or "",
                "vendor_name": parsed["metadata"].get("vendor_name") or "",
                "supplier_code": "",
                "open_flag": "",
                "remaining_amount": 0.0,
                "tokens": e.get("tokens", []),
                "filter_reason": "",
            }
        )
    return {
        "filename": filename,
        "format": parsed["format"],
        "source_type": "Tally",
        "sheets": parsed["sheets"],
        "selected_sheet": parsed["selected_sheet"],
        "header_row": parsed["header_row"],
        "headers": parsed.get("headers", []),
        "column_map": parsed.get("column_map", {}),
        "sign_mode": parsed.get("sign_mode", "our_ap"),
        "doc_type_breakdown": parsed.get("doc_type_breakdown", []),
        "raw_preview": parsed.get("raw_preview", []),
        "validation_errors": parsed.get("validation_errors", []),
        "entries": entries,
        "count": len(entries),
        "total": round(sum(x["net_amount"] for x in entries), 2),
        "footer_notes": parsed.get("skipped_footer_rows", []),
        "tds_column": "TDS" if any(x["tds_amount"] != 0 for x in entries) else None,
        "tds_total": round(sum(x["tds_amount"] for x in entries), 2),
        "blank_jv_count": 0,
        "warnings": parsed.get("warnings", []),
    }


def parse_dynamic_or_tally_file(
    file_bytes: bytes,
    filename: str,
    sheet_name: str | None = None,
    dynamic_tds_col: str | int | None = None,
    header_row_override: int | None = None,
    column_map_override: dict[str, int | None] | None = None,
    doc_type_overrides: dict[str, str] | None = None,
    sign_mode: str = "our_ap",
    cn_keywords: list[str] | None = None,
) -> dict[str, Any]:
    """Parse either a Microsoft Dynamics export or an internal Tally ledger (Our Books)."""
    grid, _, _, _ = load_raw_grid(file_bytes, filename, sheet_name)
    grid = pad_grid(grid)
    if grid:
        if header_row_override is not None and header_row_override >= 1:
            hdr_idx = max(0, min(len(grid) - 1, header_row_override - 1))
        else:
            hdr_idx = _detect_header_row(
                grid,
                [
                    ["document no", "doc no", "vch no", "voucher no"],
                    ["external document no", "particulars", "narration"],
                    ["document type", "vch type", "voucher type"],
                    ["posting date", "date"],
                    ["amount", "debit", "credit"],
                ],
            )
        hdr_norm = {_norm_header(h) for h in grid[hdr_idx] if h.strip()}
        looks_like_tally = (
            ("vch type" in hdr_norm or "particulars" in hdr_norm or "voucher type" in hdr_norm)
            and ("debit" in hdr_norm or "credit" in hdr_norm or "vch no" in hdr_norm)
            and "external document no" not in hdr_norm
            and "document no" not in hdr_norm
        and not ("customer no" in hdr_norm and "original amount" in hdr_norm)
        )
        if looks_like_tally:
            return parse_our_tally_file(
                file_bytes,
                filename,
                sheet_name=sheet_name,
                header_row_override=header_row_override,
                column_map_override=column_map_override,
                sign_mode=sign_mode,
                doc_type_overrides=doc_type_overrides,
                cn_keywords=cn_keywords,
            )

    res = parse_dynamic_file(
        file_bytes,
        filename,
        sheet_name=sheet_name,
        dynamic_tds_col=dynamic_tds_col,
        header_row_override=header_row_override,
        column_map_override=column_map_override,
        doc_type_overrides=doc_type_overrides,
    )
    res.setdefault("source_type", "Dynamics")
    return res


def combine_our_books(
    sap_parsed: dict[str, Any] | None = None,
    dyn_parsed: dict[str, Any] | None = None,
    dedupe_cross_file_exact: bool = True,
    zoho_parsed: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Combine Dynamic/Tally + Zoho + Filtered SAP (any subset) into a single clean ledger."""
    dyn_entries = list(dyn_parsed["entries"]) if dyn_parsed else []
    zoho_entries = list(zoho_parsed["entries"]) if zoho_parsed else []
    other_our_entries = dyn_entries + zoho_entries
    sap_kept = list(sap_parsed["kept"]) if sap_parsed else []
    sap_excl = list(sap_parsed["excluded"]) if sap_parsed else []
    sap_fb = sap_parsed["filter_breakdown"] if sap_parsed else {}

    cross_dupes: list[dict[str, Any]] = []
    final_sap: list[dict[str, Any]] = []

    if dedupe_cross_file_exact and other_our_entries:
        # Index Dynamics/Zoho invoices/docs with non-empty ext_ref_key
        other_sigs = {
            (e["ext_ref_key"], round(e["net_amount"], 2), e["doc_date"])
            for e in other_our_entries
            if e["ext_ref_key"]
        }
        for s in sap_kept:
            sig = (s["ext_ref_key"], round(s["net_amount"], 2), s["doc_date"])
            if s["ext_ref_key"] and sig in other_sigs:
                s_copy = dict(s)
                s_copy["filter_reason"] = "Exact match already in Dynamic/Zoho file"
                cross_dupes.append(s_copy)
            else:
                final_sap.append(s)
    else:
        final_sap = sap_kept

    combined = other_our_entries + final_sap
    combined.sort(key=lambda x: (x["doc_date"] or x["posting_date"] or "9999-99-99", x["source"], x["doc_no"]))

    all_excluded = sap_excl + cross_dupes
    vendor_names = list(
        dict.fromkeys(
            x["vendor_name"]
            for x in combined
            if x.get("vendor_name")
        )
    )

    return {
        "entries": combined,
        "excluded_duplicates": all_excluded,
        "summary": {
            "vendor_names": vendor_names,
            "sap_file_count": sap_parsed.get("file_count", 1) if sap_parsed else 0,
            "dynamic_count": len(dyn_entries),
            "dynamic_total": round(sum(x["net_amount"] for x in dyn_entries), 2),
            "zoho_count": len(zoho_entries),
            "zoho_total": round(sum(x["net_amount"] for x in zoho_entries), 2),
            "sap_raw_count": sap_parsed["raw_valid_count"] if sap_parsed else 0,
            "sap_excluded_count": len(all_excluded),
            "sap_kept_count": len(final_sap),
            "sap_kept_total": round(sum(x["net_amount"] for x in final_sap), 2),
            "combined_count": len(combined),
            "combined_total": round(sum(x["net_amount"] for x in combined), 2),
            "uk_count": sap_fb.get("uk_count", 0),
            "ab_count": sap_fb.get("ab_count", 0),
            "not_consider_count": sap_fb.get("not_consider_count", 0),
            "cross_sap_dupe_count": sap_fb.get("cross_sap_dupe_count", 0),
            "cross_file_dupe_count": len(cross_dupes),
        },
    }


# ==============================================================================
# 4. UNIVERSAL ADAPTIVE VENDOR LEDGER PARSER
# ==============================================================================

_PERIOD_RE = re.compile(
    r"(\d{1,2}[-/\s][A-Za-z]{3,}[-/\s]\d{2,4}|\d{1,2}[-/]\d{1,2}[-/]\d{2,4})\s*(?:to|-|–)\s*"
    r"(\d{1,2}[-/\s][A-Za-z]{3,}[-/\s]\d{2,4}|\d{1,2}[-/]\d{1,2}[-/]\d{2,4})",
    re.IGNORECASE,
)


def _extract_vendor_metadata(top_rows: list[list[str]]) -> dict[str, Any]:
    lines = [" ".join(c for c in r if c.strip()).strip() for r in top_rows]
    lines = [l for l in lines if l]
    vendor_name = ""
    party_name = ""
    period_text = ""
    period_start = None
    period_end = None
    gstin = ""
    pan = ""
    statement_kind = ""

    for idx, line in enumerate(lines):
        low = line.lower()
        if idx == 0 and not any(k in low for k in ("ledger", "statement", "date", "from date", "to date")):
            vendor_name = line
        if any(k in low for k in ("debtor's statement", "debtors statement", "customer statement", "receivable")):
            statement_kind = "vendor_ar"
        elif any(k in low for k in ("creditor's statement", "creditors statement", "payable ledger")):
            statement_kind = "our_ap"

        m_ent = re.match(r"^(?:entity|vendor\s*name|supplier\s*name|company)\s*[:\-]?\s*(.+)$", line, re.IGNORECASE)
        if m_ent and not vendor_name:
            vendor_name = m_ent.group(1).strip()
        m_cust = re.match(r"^(?:customer\s*name|party\s*name|account\s*name)\s*[:\-]?\s*(.+)$", line, re.IGNORECASE)
        if m_cust and not party_name:
            party_name = m_cust.group(1).strip()
        if "ledger account" in low and idx > 0 and not party_name:
            party_name = lines[idx - 1]

        m_per = _PERIOD_RE.search(line)
        if m_per and not period_start:
            period_text = m_per.group(0)
            period_start = parse_single_date(m_per.group(1))
            period_end = parse_single_date(m_per.group(2))
        else:
            m_from = re.match(r"^from\s*(?:date)?\s*[:\-]?\s*(.+)$", line, re.IGNORECASE)
            if m_from and not period_start:
                period_start = parse_single_date(m_from.group(1))
            m_to = re.match(r"^to\s*(?:date)?\s*[:\-]?\s*(.+)$", line, re.IGNORECASE)
            if m_to and not period_end:
                period_end = parse_single_date(m_to.group(1))

        m_gst = re.search(r"\b\d{2}[A-Z]{5}\d{4}[A-Z]\d[A-Z0-9]{2}\b", line.upper())
        if m_gst and not gstin:
            gstin = m_gst.group(0)
        m_pan = re.search(r"\b[A-Z]{5}\d{4}[A-Z]\b", line.upper())
        if m_pan and not pan:
            pan = m_pan.group(0)

    if not period_text and period_start and period_end:
        period_text = f"{format_date_iso(period_start)} to {format_date_iso(period_end)}"

    return {
        "vendor_name": vendor_name,
        "party_name": party_name,
        "period_text": period_text,
        "period_start": format_date_iso(period_start),
        "period_end": format_date_iso(period_end),
        "gstin": gstin,
        "pan": pan,
        "statement_kind": statement_kind,
        "header_notes": lines[:12],
    }


def _find_drcr_indicator_col(
    headers: list[str], data_rows: list[list[str]], date_col: int | None
) -> int | None:
    # First check explicit header names
    explicit = _find_col(headers, ["Dr/Cr", "Cr/Dr", "Dr Cr", "Cr Dr", "D/C", "Sign"])
    if explicit is not None:
        return explicit

    # Look for blank-header column (like col 1 in Tally CSV) containing Dr/Cr markers
    sample = data_rows[:80]
    for col_idx, h in enumerate(headers):
        if h.strip():
            continue
        vals = [r[col_idx].strip().upper() for r in sample if col_idx < len(r) and r[col_idx].strip()]
        if vals and sum(1 for v in vals if v in {"DR", "CR"}) >= max(2, int(len(vals) * 0.6)):
            return col_idx
    # Check adjacent column to date_col just in case
    if date_col is not None and date_col + 1 < len(headers):
        vals = [
            r[date_col + 1].strip().upper()
            for r in sample
            if date_col + 1 < len(r) and r[date_col + 1].strip()
        ]
        if vals and all(v in {"DR", "CR"} for v in vals):
            return date_col + 1
    return None


def _auto_detect_vendor_columns(headers: list[str], data_rows: list[list[str]]) -> dict[str, int | None]:
    col_date = _find_col(
        headers,
        ["Date", "Txn Date", "Voucher Date", "Vch Date", "Bill Date", "Invoice Date", "Posting Date", "Doc Date", "Transaction Date", "Accounting Date"],
    )
    col_part = _find_col(
        headers,
        ["Particulars", "Narration", "Description", "Details", "Details / Narration", "Ledger", "Account", "Remarks", "Memo"],
    )
    col_vch_type = _find_col(
        headers,
        ["Vch Type", "Voucher Type", "Document Type", "Transaction Type", "Txn Type", "Transactions", "Doc Type", "Type"],
    )
    col_vch_no = _find_col(
        headers,
        [
            "Vch No.",
            "Vch No",
            "Voucher No",
            "Voucher Number",
            "Invoice No",
            "Invoice Number",
            "Inv No",
            "Bill No",
            "Document Number",
            "Document No",
            "Doc No",
            "Chq/Ref No",
        ],
    )
    col_ref = _find_col(
        headers,
        [
            "Common COLUMNS",
            "Common Column",
            "Reference",
            "Ref No",
            "Ref",
            "Bill Ref",
            "Invoice Ref",
            "External Ref",
            "UTR / Cheque No",
            "UTR",
            "Cheque No",
        ],
    )
    if col_ref is None:
        for cand in ("Invoice No", "Invoice Number", "Inv No", "Bill No"):
            c_idx = _find_col(headers, [cand])
            if c_idx is not None and c_idx != col_vch_no:
                col_ref = c_idx
                break
    col_alt_ref = None
    for cand in ("UTR / Cheque No", "UTR", "Reference", "Ref No", "Common COLUMNS"):
        c_idx = _find_col(headers, [cand])
        if c_idx is not None and c_idx != col_ref and c_idx != col_vch_no:
            col_alt_ref = c_idx
            break

    col_debit = _find_col(
        headers,
        ["Debit", "Debit Amount", "Dr Amount", "Dr", "Sales", "Bill Amount", "Invoice Amount", "Dr Amt"],
    )
    col_credit = _find_col(
        headers,
        ["Credit", "Credit Amount", "Cr Amount", "Cr", "Receipt", "Payment", "Paid Amount", "Cr Amt"],
    )
    col_amount = None
    if col_debit is None and col_credit is None:
        col_amount = _find_col(headers, ["Amount", "Net Amount", "Value", "Total", "Txn Amount"])
    elif col_debit is None and col_credit is not None:
        # Handle statements with "Amount" (billed/invoices) + "Payments" (receipts/TDS)
        cand_amt = _find_col(headers, ["Amount", "Billed Amount", "Invoice Value", "Bill Value"])
        if cand_amt is not None and cand_amt != col_credit:
            col_debit = cand_amt
    col_tds = _find_col(headers, ["TDS", "WHT", "TDS Amount", "Withholding Tax"])
    col_cn = _find_col(
        headers,
        ["Credit Note", "Credit Note Amt", "Credit Note Amount", "CN Amt", "CN Amount", "Credit Memo Amt", "Credit Memo Amount", "Sales Return"],
    )
    if col_cn in {col_debit, col_credit, col_amount, col_tds, col_vch_type, col_vch_no, col_ref, col_alt_ref}:
        col_cn = None
    col_cn_ref = _find_col(
        headers,
        ["Credit Note No", "Credit Note ID", "Credit Note Ref", "CN No", "CN Ref", "CN ID", "Credit Memo No"],
    )
    if col_cn_ref in {col_debit, col_credit, col_amount, col_tds, col_cn, col_vch_type, col_vch_no, col_ref, col_alt_ref}:
        col_cn_ref = None
    col_drcr = _find_drcr_indicator_col(headers, data_rows, col_date)

    # Heuristic fallback if header detection missed Date or numeric columns
    if col_date is None and data_rows:
        for c in range(len(headers)):
            sample = [r[c] for r in data_rows[:25] if c < len(r) and r[c].strip()]
            parsed = [parse_single_date(v) for v in sample]
            if sample and sum(1 for p in parsed if p is not None) >= max(2, len(sample) // 2):
                col_date = c
                break

    return {
        "date": col_date,
        "drcr": col_drcr,
        "particulars": col_part,
        "vch_type": col_vch_type,
        "vch_no": col_vch_no,
        "ref": col_ref,
        "alt_ref": col_alt_ref,
        "debit": col_debit,
        "credit": col_credit,
        "amount": col_amount,
        "tds": col_tds,
        "credit_note": col_cn,
        "credit_note_ref": col_cn_ref,
    }


def _row_has_drcr_suffix(row: list[str], cols: list[int | None]) -> bool:
    for idx in cols:
        if idx is not None and idx < len(row):
            _, tag = parse_number_with_tag(row[idx])
            if tag in {"Dr", "Cr"}:
                return True
    return False


def _determine_sign_mode(
    raw_txns: list[dict[str, Any]],
    requested_mode: str,
    our_invoices_refs: set[str] | None = None,
    statement_kind: str = "",
) -> tuple[str, list[str]]:
    """
    Determine how Vendor signs map to Our Books perspective (Invoice = -, Payment = +):
    - 'vendor_ar': Vendor Debit = Invoice (-), Vendor Credit = Payment/CN/TDS (+) [Standard Vendor AR Ledger]
    - 'our_ap':    Vendor Credit = Invoice (-), Vendor Debit = Payment (+) [Mirror of Our AP]
    Returns (sign_mode, sanity_warnings).
    """
    warnings: list[str] = []
    if requested_mode in {"vendor_ar", "our_ap"}:
        return requested_mode, warnings

    sales_dr, sales_cr = 0, 0
    rcpt_dr, rcpt_cr = 0, 0
    ref_dr, ref_cr = 0, 0

    for t in raw_txns:
        vt_raw = t["vch_type"].lower()
        vt = (t["vch_type"] + " " + t["particulars"]).lower()
        dr, cr = t["debit"], t["credit"]

        is_non_invoice_type = any(
            k in vt_raw
            for k in (
                "receipt", "rcpt", "payment", "credit", "debit note", "debit memo",
                "reversal", "return", "adjust", "tds", "withheld", "withholding", "journal", "jv",
            )
        )
        is_invoice_type = (
            any(k in vt for k in ("sales", "sale", "invoice", "bill"))
            and "receipt" not in vt
            and "credit" not in vt_raw
            and "adjust" not in vt_raw
            and "withheld" not in vt_raw
        )
        if is_invoice_type:
            if dr > 0 and cr == 0:
                sales_dr += 1
            elif cr > 0 and dr == 0:
                sales_cr += 1

        if any(
            k in vt
            for k in (
                "receipt", "rcpt", "payment", "bank", "tds", "withheld", "withholding", "neft", "rtgs",
                "credit memo", "credit note", "reversal",
            )
        ) or vt_raw.strip() in {"credit", "credits"}:
            if cr > 0 and dr == 0:
                rcpt_cr += 1
            elif dr > 0 and cr == 0:
                rcpt_dr += 1

        # Only let invoice ref hits vote if the row itself isn't a Receipt/Credit Memo/TDS Adjustment!
        if our_invoices_refs and not is_non_invoice_type:
            rk = normalize_ref_key(t["vch_no"] or t["ref"])
            if rk and rk in our_invoices_refs:
                if dr > 0 and cr == 0:
                    ref_dr += 1
                elif cr > 0 and dr == 0:
                    ref_cr += 1

    ar_votes = sales_dr + rcpt_cr
    ap_votes = sales_cr + rcpt_dr

    # Strong Voucher-Type polarity check takes priority over noisy ref overlaps!
    if ar_votes > ap_votes and sales_dr >= sales_cr:
        chosen = "vendor_ar"
    elif ap_votes > ar_votes and sales_cr >= sales_dr:
        chosen = "our_ap"
    elif ref_dr > ref_cr:
        chosen = "vendor_ar"
    elif ref_cr > ref_dr:
        chosen = "our_ap"
    elif statement_kind in {"vendor_ar", "our_ap"}:
        chosen = statement_kind
    else:
        chosen = "vendor_ar"

    if (sales_dr > 0 and sales_cr > 0) or (ar_votes > 0 and ap_votes > 0 and abs(ar_votes - ap_votes) <= 2):
        warnings.append(
            f"Mixed/contradictory Debit & Credit polarity detected on Sales/Receipts "
            f"(AR evidence={ar_votes}, AP evidence={ap_votes}) — please confirm Sign Mode in Inspector."
        )

    return chosen, warnings


_CN_EXACT_TOKENS = {
    "credit", "credits", "credit note", "credit memo", "cr note", "cr memo", "cn",
    "debit note", "debit memo", "dr note", "dn", "sales return", "reversal", "rebate",
}
_CN_FUZZY_PROTOS = ("credit note", "credit memo", "credit", "debit note", "debit memo", "sales return", "reversal", "rebate")
_INV_FUZZY_PROTOS = ("invoice", "tax invoice", "sales invoice", "purchase invoice", "sales", "bill")
_PAY_FUZZY_PROTOS = ("receipt", "payment", "bank receipt", "cash receipt", "remittance", "collection")


def _fuzzy_classify_vendor_vtype(vtype_raw: str, particulars: str) -> str | None:
    """Fuzzy + keyword classification for vendor Document/Voucher Types."""
    vt_norm = _norm_header(vtype_raw)
    vt_words = set(vt_norm.split())
    combined = f"{vt_norm} {_norm_header(particulars)}".strip()

    # 0. TDS / Tax Withheld (Zoho uses "Tax Withheld")
    if any(k in vt_norm for k in ("tax withheld", "withholding", "tds")):
        return "TDS Journal"

    # 1. Credit / Debit Note / Reversal (check standalone 'credit' or phrases before Invoice/Payment!)
    if (
        vt_norm in _CN_EXACT_TOKENS
        or any(k in vt_norm for k in ("credit memo", "debit memo", "credit note", "debit note", "sales return", "reversal", "rebate"))
        or "credit" in vt_words
        or any(k in combined for k in ("credit memo", "debit memo", "credit note", "debit note", "sales return"))
    ):
        return "Credit/TDS Note"
    if vt_norm and max(fuzz.ratio(vt_norm, p) for p in _CN_FUZZY_PROTOS) >= 80:
        return "Credit/TDS Note"

    # 2. Invoice (exclude receipt/payment)
    if (
        any(k in combined for k in ("sales", "invoice", "bill"))
        and not any(k in combined for k in ("receipt", "payment"))
    ) or (vt_norm and max(fuzz.ratio(vt_norm, p) for p in _INV_FUZZY_PROTOS) >= 82):
        return "Invoice"

    # 3. Payment / Receipt
    if (
        any(k in combined for k in ("receipt", "rcpt", "payment", "bank", "kotak", "hdfc", "icici", "sbi", "cash", "neft", "rtgs", "imps", "upi"))
        or (vt_norm and max(fuzz.ratio(vt_norm, p) for p in _PAY_FUZZY_PROTOS) >= 80)
    ):
        return "Payment"

    return None


def parse_vendor_file(
    file_bytes: bytes,
    filename: str,
    sheet_name: str | None = None,
    header_row_override: int | None = None,  # 1-based row number
    column_map_override: dict[str, int | str | None] | None = None,
    sign_mode: str = "auto",
    our_invoice_ref_keys: set[str] | None = None,
    strict: bool = True,
    doc_type_overrides: dict[str, str] | None = None,
    cn_keywords: list[str] | None = None,
) -> dict[str, Any]:
    """
    Adaptive vendor statement parser capable of handling Tally detailed/condensed exports,
    arbitrary Excel/CSV statements, HTML-xls, and PDF tables.
    """
    grid, sheets, selected_sheet, fmt = load_raw_grid(file_bytes, filename, sheet_name)
    grid = pad_grid(grid)
    if not grid:
        raise ValueError("Vendor file appears to be empty.")

    if header_row_override is not None and 1 <= header_row_override <= len(grid):
        hdr_idx = header_row_override - 1
    else:
        hdr_idx = _detect_header_row(
            grid,
            [
                ["date", "dt", "txn date", "voucher date", "bill date", "inv date"],
                ["particulars", "narration", "description", "details", "remarks"],
                ["vch type", "voucher type", "document type", "transactions", "type", "doc type"],
                ["vch no", "voucher no", "invoice no", "inv no", "bill no", "reference", "ref"],
                ["debit", "dr", "sales", "bill amount", "amount"],
                ["credit", "cr", "receipt", "payment", "payments", "amount"],
            ],
            max_scan=60,
        )

    metadata = _extract_vendor_metadata(grid[:hdr_idx])
    headers = grid[hdr_idx]
    data_rows = grid[hdr_idx + 1 :]

    # Wrong-file detection when auto-parsing Vendor file
    hdr_norm = {_norm_header(h) for h in headers if h.strip()}
    if header_row_override is None and column_map_override is None:
        if "amount in local currency" in hdr_norm and (
            "document number" in hdr_norm or "clearing document" in hdr_norm
        ):
            raise ValueError(
                f"Wrong file uploaded for Vendor ('{filename}'): this looks like a SAP export "
                f"('Amount in Local Currency'). Please upload this file in the SAP slot."
            )
        if (
            "original amount" in hdr_norm
            and "vendor no" in hdr_norm
            and ("external document no" in hdr_norm or "external doc no" in hdr_norm)
        ):
            raise ValueError(
                f"Wrong file uploaded for Vendor ('{filename}'): this looks like a Microsoft Dynamics export "
                f"('External Document No.', 'Original Amount'). Please upload this file in the Dynamic slot."
            )

    col_map = _auto_detect_vendor_columns(headers, data_rows)
    if column_map_override:
        for role, val in column_map_override.items():
            if role in col_map:
                if val is None or val == "":
                    col_map[role] = None
                elif isinstance(val, int):
                    col_map[role] = val
                elif isinstance(val, str) and val.isdigit():
                    col_map[role] = int(val)
                elif isinstance(val, str):
                    col_map[role] = _find_col(headers, [val])

    validation_errors: list[str] = []
    if col_map["debit"] is None and col_map["credit"] is None and col_map["amount"] is None:
        validation_errors.append(
            f"Missing Amount column(s) in Vendor file '{filename}' (could not detect Debit, Credit, or Amount)."
        )
    if col_map["date"] is None:
        validation_errors.append(
            f"Missing Date column in Vendor file '{filename}' (needed to match periods and monthly payments)."
        )
    if col_map["vch_no"] is None and col_map["ref"] is None and col_map["particulars"] is None:
        validation_errors.append(
            f"Missing Invoice / Reference / Particulars column in Vendor file '{filename}' (needed to match invoices)."
        )

    if strict and validation_errors:
        raise ValueError(
            " ".join(validation_errors) + " Click 'Inspect / Map' to map columns manually."
        )

    date_col = col_map["date"]
    raw_dates = [r[date_col] if date_col is not None and date_col < len(r) else "" for r in data_rows]
    parsed_dates = parse_date_column(raw_dates)

    def _get(row: list[str], role: str) -> str:
        idx = col_map.get(role)
        return row[idx].strip() if idx is not None and idx < len(row) else ""

    has_vch_type_col = col_map["vch_type"] is not None
    # Detect if Tally style (rows with Vch Type followed by sub-rows without Vch Type)
    vch_type_populated = sum(1 for r in data_rows if _get(r, "vch_type"))
    is_tally_style = has_vch_type_col and vch_type_populated > 0

    # Tally CSV exports often put "By"/"To" in Particulars and the actual ledger name / New Ref / Opening Balance in the next unnamed column
    part_col = col_map.get("particulars")
    part_extra_col = (
        part_col + 1
        if part_col is not None and part_col + 1 < len(headers) and not headers[part_col + 1].strip()
        else None
    )

    raw_txns: list[dict[str, Any]] = []
    opening_raw: tuple[float, float, float, str] | None = None
    closing_balance_reported: float | None = None
    closing_balance_tag: str = ""
    reported_total_debit: float | None = None
    reported_total_credit: float | None = None
    skipped_footer_rows: list[dict[str, Any]] = []

    in_details_block = False

    for offset, row in enumerate(data_rows):
        row_num = hdr_idx + 2 + offset
        row_date = parsed_dates[offset]
        drcr_tag = _get(row, "drcr").upper()
        part_raw = _get(row, "particulars")
        part_extra = (
            row[part_extra_col].strip()
            if part_extra_col is not None and part_extra_col < len(row)
            else ""
        )
        if part_extra:
            if part_raw.lower() in {"by", "to", "dr", "cr", ""}:
                part = part_extra
            else:
                part = f"{part_raw} {part_extra}".strip()
        else:
            part = part_raw
        if "<" in part and ">" in part:
            part = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", part)).strip()
        vtype = _get(row, "vch_type")
        vtype_lower = vtype.lower()
        vno = _get(row, "vch_no")
        ref = _get(row, "ref")
        alt_ref = _get(row, "alt_ref")
        cn_ref_raw = _get(row, "credit_note_ref")

        # Zoho Vendor Statement embeds invoice/payment/credit refs inside Details when no Vch No/Ref column exists
        if not vno and not ref and part and vtype_lower:
            m_due = re.sub(r"\s*-\s*due on\s+\d{1,2}[/-]\d{1,2}[/-]\d{2,4}.*$", "", part, flags=re.IGNORECASE).strip()
            m_bill_num = re.match(r"^(?:bill|debit note|credit note)\s*number\s*[-:]\s*(.+)$", part.strip(), flags=re.IGNORECASE)
            if m_bill_num:
                ref = m_bill_num.group(1).strip()
            elif vtype_lower in {"bill", "invoice"}:
                bill_toks = extract_invoice_tokens(m_due)
                non_po = [tk for tk in bill_toks if not tk.upper().startswith(("PO-", "PO/"))]
                if non_po:
                    vno = non_po[-1]
                    po_toks = [tk for tk in bill_toks if tk.upper().startswith(("PO-", "PO/"))]
                    if po_toks:
                        ref = po_toks[0]
                elif bill_toks:
                    vno = bill_toks[-1]
            elif vtype_lower in {"credits", "credit", "credit note", "payment made", "payment"}:
                first_line = part.splitlines()[0].strip()
                first_toks = extract_invoice_tokens(first_line)
                if first_toks:
                    vno = first_toks[0]
                rest_lines = " ".join(part.splitlines()[1:]).strip()
                if rest_lines:
                    rest_toks = extract_invoice_tokens(rest_lines)
                    if len(rest_toks) == 1:
                        ref = rest_toks[0]

        dr_val, dr_tag = parse_number_with_tag(_get(row, "debit"))
        cr_val, cr_tag = parse_number_with_tag(_get(row, "credit"))
        amt_val, amt_tag = parse_number_with_tag(_get(row, "amount"))
        tds_col_val = abs(parse_number(_get(row, "tds")))
        cn_col_val = parse_number(_get(row, "credit_note"))

        part_lower = part.lower()
        row_join_lower = " ".join(c for c in row if c.strip()).lower()

        # 1. Detect Opening Balance row (check Particulars or Document/Vch Type)
        if (
            "opening balance" in part_lower
            or "opening bal" in part_lower
            or "b/f" in part_lower
            or "opening balance" in vtype_lower
            or "opening bal" in vtype_lower
        ):
            opening_raw = (dr_val, cr_val, amt_val, drcr_tag or dr_tag or cr_tag or amt_tag)
            in_details_block = False
            continue

        # 2. Detect Closing Balance / Balance Due row
        if (
            "closing balance" in part_lower
            or "closing bal" in part_lower
            or "c/f" in part_lower
            or (not row_date and not vtype and "balance due" in row_join_lower)
        ):
            raw_bal = max(abs(dr_val), abs(cr_val), abs(amt_val))
            if raw_bal == 0 and ref:
                raw_bal = abs(parse_number(ref))
            if raw_bal == 0 and "balance due" in row_join_lower:
                for c_idx, cell_v in enumerate(row):
                    if "balance due" in cell_v.lower():
                        for nxt in row[c_idx + 1 :]:
                            nv = abs(parse_number(nxt))
                            if nv > 0:
                                raw_bal = nv
                                break
                        break
            # In Tally T-account, Dr closing balance sits in Credit column with "Dr" indicator
            if drcr_tag == "DR" or (cr_val > 0 and dr_val == 0 and drcr_tag != "CR"):
                closing_balance_reported = raw_bal
                closing_balance_tag = drcr_tag or "Dr"
            elif drcr_tag == "CR":
                closing_balance_reported = raw_bal
                closing_balance_tag = "Cr"
            else:
                closing_balance_reported = raw_bal
                closing_balance_tag = drcr_tag
            in_details_block = False
            continue

        # 3. Detect Totals / Grand Total / Scratch footer rows
        # Note: in Tally CSV, total debit sometimes shifts into Particulars column!
        if not row_date and not vtype and not vno and not drcr_tag:
            # Check if Particulars itself is a pure number (shifted Tally total)
            part_num, _ = parse_number_with_tag(part)
            is_sub_row_marker = bool(dr_tag or cr_tag or amt_tag) or (
                in_details_block and bool(part) and not part_num
            )
            if not is_sub_row_marker:
                if part_num > 0 and cr_val > 0 and reported_total_debit is None:
                    reported_total_debit = part_num
                    reported_total_credit = cr_val
                elif dr_val > 0 and cr_val > 0 and not part and reported_total_debit is None:
                    reported_total_debit = dr_val
                    reported_total_credit = cr_val
                elif any(c.strip() for c in row):
                    skipped_footer_rows.append({"row_number": row_num, "row": [c for c in row if c.strip()]})
                continue

        if any(k in row_join_lower for k in ("total :", "grand total", "sub total", "subtotal")) and not vno:
            in_details_block = False
            continue

        # 4. Determine if this is a Tally sub-detail line vs primary transaction row
        has_inline_drcr_suffix = _row_has_drcr_suffix(
            row, [col_map["debit"], col_map["credit"], col_map["amount"]]
        )
        is_bill_ref_sub = part_lower in {
            "new ref",
            "agst ref",
            "against ref",
            "on account",
            "advance",
        } or part_lower.startswith(("new ref ", "agst ref ", "against ref "))

        is_sub_detail = False
        if is_tally_style:
            if not vtype and not drcr_tag:
                # Even if Date or Reference is filled (like Row 47 TDS FY 2025-26),
                # missing Vch Type + missing Vch No in Tally style means sub-detail line!
                if is_bill_ref_sub or not vno or has_inline_drcr_suffix or in_details_block:
                    is_sub_detail = True
        else:
            # Non-Tally generic format: sub-detail only if no date AND no ref/vno AND inside details block
            if not row_date and not vno and not ref and (in_details_block or has_inline_drcr_suffix):
                is_sub_detail = True

        if is_sub_detail and raw_txns:
            parent = raw_txns[-1]
            sub_amt = dr_val if dr_val else (cr_val if cr_val else amt_val)
            if sub_amt == 0 and is_bill_ref_sub and vno:
                sub_amt = abs(parse_number(vno))
            sub_side = dr_tag or cr_tag or amt_tag or ("Dr" if dr_val else ("Cr" if cr_val else ""))
            if not sub_side and is_bill_ref_sub:
                raw_dr_cell = _get(row, "debit").strip().upper()
                raw_cr_cell = _get(row, "credit").strip().upper()
                if raw_dr_cell in {"DR", "CR"}:
                    sub_side = raw_dr_cell.title()
                elif raw_cr_cell in {"DR", "CR"}:
                    sub_side = raw_cr_cell.title()
            parent["sub_details"].append(
                {
                    "row_number": row_num,
                    "particulars": part,
                    "amount": sub_amt,
                    "side": sub_side,
                    "ref": ref,
                }
            )
            if is_bill_ref_sub:
                if ref:
                    norm_bill_ref = normalize_ref_strict(ref)
                    if not parent["ref"]:
                        parent["ref"] = norm_bill_ref
                    elif not parent["alt_ref"] and norm_bill_ref != parent["ref"]:
                        parent["alt_ref"] = norm_bill_ref
            elif "tds" in part_lower:
                parent["sub_tds"] = round(parent["sub_tds"] + sub_amt, 2)
                if not parent["ref"] and ref:
                    parent["ref"] = ref
            elif "round" in part_lower:
                signed_ro = sub_amt if sub_side.lower() == "cr" else -sub_amt
                parent["sub_roundoff"] = round(parent["sub_roundoff"] + signed_ro, 2)
            elif any(b in part_lower for b in ("bank", "kotak", "hdfc", "icici", "sbi", "axis", "cash")):
                parent["sub_bank"] = round(parent["sub_bank"] + sub_amt, 2)
            elif "discount" in part_lower:
                parent["sub_discount"] = round(parent["sub_discount"] + sub_amt, 2)
            else:
                parent["sub_sales_tax"] = round(parent["sub_sales_tax"] + sub_amt, 2)
            continue

        # 5. Primary Transaction Row!
        # Handle single Amount column if separate Debit/Credit not used
        if col_map["debit"] is None and col_map["credit"] is None and col_map["amount"] is not None:
            tag = (drcr_tag or amt_tag).upper()
            if tag == "DR":
                dr_val, cr_val = abs(amt_val), 0.0
            elif tag == "CR":
                dr_val, cr_val = 0.0, abs(amt_val)
            else:
                if amt_val >= 0:
                    dr_val, cr_val = amt_val, 0.0
                else:
                    dr_val, cr_val = 0.0, abs(amt_val)

        if dr_val == 0 and cr_val == 0 and tds_col_val == 0 and cn_col_val == 0:
            # Empty spacer row
            continue

        in_details_block = "as per details" in part_lower
        raw_txns.append(
            {
                "id": f"VEN-{row_num}",
                "source": "Vendor",
                "row_number": row_num,
                "date": format_date_iso(row_date),
                "drcr_tag": drcr_tag,
                "particulars": part,
                "vch_type": vtype,
                "vch_no": normalize_ref_strict(vno),
                "ref": normalize_ref_strict(ref),
                "alt_ref": normalize_ref_strict(alt_ref),
                "cn_ref": normalize_ref_strict(cn_ref_raw),
                "debit": round(dr_val, 2),
                "credit": round(cr_val, 2),
                "tds_col": round(tds_col_val, 2),
                "cn_col": round(cn_col_val, 2),
                "sub_tds": 0.0,
                "sub_roundoff": 0.0,
                "sub_bank": 0.0,
                "sub_discount": 0.0,
                "sub_sales_tax": 0.0,
                "sub_details": [],
            }
        )

    effective_sign_mode, sign_warnings = _determine_sign_mode(
        raw_txns,
        sign_mode,
        our_invoice_ref_keys,
        statement_kind=metadata.get("statement_kind", ""),
    )

    opening_balance: float | None = None
    if opening_raw is not None:
        odr, ocr, oamt, otag = opening_raw
        otag_u = (otag or "").upper()
        if otag_u == "DR":
            raw_dr, raw_cr = abs(odr or ocr or oamt), 0.0
        elif otag_u == "CR":
            raw_dr, raw_cr = 0.0, abs(odr or ocr or oamt)
        elif odr or ocr:
            raw_dr, raw_cr = odr, ocr
        else:
            raw_dr, raw_cr = (oamt, 0.0) if oamt >= 0 else (0.0, abs(oamt))
        opening_balance = round(
            (raw_cr - raw_dr) if effective_sign_mode == "vendor_ar" else (raw_dr - raw_cr),
            2,
        )

    # Identify adjustment voucher types whose rows predominantly carry TDS
    vtype_stats: dict[str, dict[str, int]] = {}
    for t in raw_txns:
        vt_key = (t["vch_type"] or "").strip().upper()
        st = vtype_stats.setdefault(vt_key, {"count": 0, "tds_match": 0})
        st["count"] += 1
        row_amt = max(t["debit"], t["credit"])
        if t["tds_col"] > 0 and row_amt > 0 and abs(t["tds_col"] - row_amt) <= 1.0:
            st["tds_match"] += 1

    tds_adj_vtypes = {
        vt_key
        for vt_key, st in vtype_stats.items()
        if vt_key
        and (
            "tds" in vt_key.lower()
            or "withheld" in vt_key.lower()
            or "withholding" in vt_key.lower()
            or ("adjust" in vt_key.lower() and st["tds_match"] >= max(1, st["count"] // 4))
        )
    }

    norm_doc_overrides = {
        str(k).strip().upper(): str(v).strip()
        for k, v in (doc_type_overrides or {}).items()
        if str(k).strip() and str(v).strip()
    }
    norm_cn_kw = [str(k).strip().lower() for k in (cn_keywords or []) if str(k).strip()]
    valid_override_cats = {"Invoice", "Payment", "Credit/TDS Note", "TDS Journal", "Ignore"}

    doc_type_breakdown: dict[str, dict[str, Any]] = {}
    unclassified_vtypes: set[str] = set()

    # Normalize into canonical reconciliation entries
    entries: list[dict[str, Any]] = []
    for t in raw_txns:
        if effective_sign_mode == "vendor_ar":
            # Vendor Debit = Invoice (- in our books); Vendor Credit = Receipt/CN/TDS (+ in our books)
            net_amt = round(t["credit"] - t["debit"], 2)
        else:
            net_amt = round(t["debit"] - t["credit"], 2)

        vtype_raw_str = (t["vch_type"] or "").strip()
        vt_up = vtype_raw_str.upper()
        vt_lower = (vtype_raw_str + " " + t["particulars"]).lower()
        override_cat = norm_doc_overrides.get(vt_up)

        if override_cat in valid_override_cats:
            if override_cat == "Ignore":
                bd = doc_type_breakdown.setdefault(
                    vtype_raw_str or "(Blank)",
                    {"vch_type": vtype_raw_str or "(Blank)", "count": 0, "total_dr": 0.0, "total_cr": 0.0, "category": "Ignore", "overridden": True},
                )
                bd["count"] += 1
                bd["total_dr"] = round(bd["total_dr"] + t["debit"], 2)
                bd["total_cr"] = round(bd["total_cr"] + t["credit"], 2)
                continue
            category = override_cat
        elif (
            vt_up in tds_adj_vtypes
            and not any(k in t["particulars"].lower() for k in ("receipt", "bank", "kotak", "hdfc", "icici", "sbi", "cash"))
        ) or ("tds" in vt_lower and vtype_raw_str.lower() in {"journal", "jv", "tds", ""}):
            category = "TDS Journal"
        elif t.get("cn_ref"):
            category = "Credit/TDS Note"
        elif norm_cn_kw and any(
            kw in f"{t['vch_no']} {t['ref']} {t['alt_ref']} {t['particulars']} {vtype_raw_str}".lower()
            for kw in norm_cn_kw
        ):
            category = "Credit/TDS Note"
        elif t["debit"] == 0 and t["credit"] == 0 and t.get("cn_col", 0.0) != 0:
            category = "Credit/TDS Note"
        else:
            fuzzy_cat = _fuzzy_classify_vendor_vtype(vtype_raw_str, t["particulars"])
            if fuzzy_cat is not None:
                category = fuzzy_cat
            else:
                if vtype_raw_str:
                    unclassified_vtypes.add(vtype_raw_str)
                category = "Invoice" if net_amt < 0 else "Payment"

        bd = doc_type_breakdown.setdefault(
            vtype_raw_str or "(Blank)",
            {
                "vch_type": vtype_raw_str or "(Blank)",
                "count": 0,
                "total_dr": 0.0,
                "total_cr": 0.0,
                "category": category,
                "overridden": bool(override_cat in valid_override_cats),
            },
        )
        bd["count"] += 1
        bd["total_dr"] = round(bd["total_dr"] + t["debit"], 2)
        bd["total_cr"] = round(bd["total_cr"] + t["credit"], 2)

        # Handle user-selected Credit Note column:
        # 1) Standalone Credit Note row (no Dr/Cr, value only in Credit Note column) -> net_amt = +abs(cn_col)
        # 2) Inline Credit Note on an Invoice row -> reduce payable by inline_cn (net_amt += inline_cn)
        cn_col = round(t.get("cn_col", 0.0), 2)
        inline_cn = 0.0
        if category == "Credit/TDS Note" and net_amt == 0 and cn_col != 0:
            net_amt = round(abs(cn_col), 2)
        elif category == "Invoice" and cn_col != 0:
            inline_cn = round(abs(cn_col), 2)
            net_amt = round(net_amt + inline_cn, 2)

        # Primary matching key for invoices: Vch No. (e.g. Document Number / Sales Vch No) or Ref
        eff_vch_no = t["vch_no"] or t.get("cn_ref", "")
        eff_ref = t["ref"] or t["alt_ref"]
        primary_ref = eff_vch_no if category == "Invoice" and eff_vch_no else (eff_ref or eff_vch_no)
        # Do NOT double-count TDS column on TDS Journal rows (their net_amount already IS the TDS!)
        inline_tds = 0.0 if category == "TDS Journal" else round(t["sub_tds"] or t["tds_col"], 2)
        gross_amt = round(net_amt - inline_tds, 2) if (category == "Invoice" and inline_tds > 0) else net_amt

        # If Receipt has Round Off (e.g. Receipt 72 = 36.64, Bank = 37.00, Round Off = 0.36)
        bank_amt = round(t["sub_bank"], 2) if t["sub_bank"] > 0 else round(abs(net_amt), 2)

        entries.append(
            {
                **t,
                "vch_no": eff_vch_no,
                "ref": eff_ref,
                "category": category,
                "net_amount": net_amt,
                "inline_tds": inline_tds,
                "inline_cn": inline_cn,
                "gross_amount": gross_amt,
                "bank_amount": bank_amt,
                "primary_ref": primary_ref,
                "primary_ref_key": normalize_ref_key(primary_ref),
                "vch_no_key": normalize_ref_key(eff_vch_no),
                "ref_key": normalize_ref_key(eff_ref),
                "alt_ref_key": normalize_ref_key(t["alt_ref"]),
                "tokens": extract_invoice_tokens(f"{eff_vch_no} {t['ref']} {t['alt_ref']} {t.get('cn_ref', '')} {t['particulars']}"),
            }
        )

    # Determine effective period end date (from metadata or max transaction date)
    valid_dates = [e["date"] for e in entries if e["date"]]
    inferred_end = metadata["period_end"] or (max(valid_dates) if valid_dates else "")
    inferred_start = metadata["period_start"] or (min(valid_dates) if valid_dates else "")

    total_dr = round(sum(e["debit"] for e in entries), 2)
    total_cr = round(sum(e["credit"] for e in entries), 2)
    computed_net = round(sum(e["net_amount"] for e in entries) + (opening_balance or 0.0), 2)

    # Verify against closing balance if present in file
    closing_our_sign = None
    balance_check_ok = None
    balance_check_diff = None
    if closing_balance_reported is not None:
        if effective_sign_mode == "vendor_ar":
            # Dr closing balance in Vendor's books = Payable (-) in Our Books
            closing_our_sign = (
                -closing_balance_reported
                if closing_balance_tag.lower() in {"dr", ""}
                else closing_balance_reported
            )
        else:
            closing_our_sign = (
                closing_balance_reported
                if closing_balance_tag.lower() in {"dr", ""}
                else -closing_balance_reported
            )
        balance_check_diff = round(computed_net - closing_our_sign, 2)
        balance_check_ok = abs(balance_check_diff) <= 1.0

    # Accounting Sign Polarity Invariant Check on parsed Invoice vs Payment categories
    inv_entries = [e for e in entries if e["category"] == "Invoice"]
    pay_entries = [e for e in entries if e["category"] == "Payment"]
    inv_net_sum = round(sum(e["net_amount"] for e in inv_entries), 2)
    pay_net_sum = round(sum(e["net_amount"] for e in pay_entries), 2)
    sign_polarity_ok = True
    if inv_entries and pay_entries:
        # In internal AP representation, Invoices total <= 0 and Payments total >= 0
        if inv_net_sum > 0 and pay_net_sum < 0:
            sign_polarity_ok = False

    inv_with_key = sum(1 for e in inv_entries if e.get("primary_ref_key"))
    inv_ref_coverage_pct = round((inv_with_key / len(inv_entries)) * 100, 1) if inv_entries else 100.0

    # Essential post-parse validation for Vendor statement
    if not validation_errors:
        if not entries:
            validation_errors.append(
                f"No valid transactions with amounts were found in Vendor file '{filename}' "
                f"(detected header at row {hdr_idx + 1})."
            )
        elif not valid_dates:
            validation_errors.append(
                f"No parseable dates found in Vendor file '{filename}' under the detected Date column."
            )
        elif not any(e["debit"] != 0 or e["credit"] != 0 or e.get("net_amount", 0) != 0 for e in entries):
            validation_errors.append(
                f"All parsed amounts in Vendor file '{filename}' are 0.00."
            )

    if strict and validation_errors:
        raise ValueError(
            " ".join(validation_errors) + " Click 'Inspect / Map' to adjust Header Row or Columns."
        )

    ven_warnings: list[str] = list(sign_warnings)
    if col_map["vch_no"] is None and col_map["ref"] is None:
        ven_warnings.append(
            "No separate Voucher/Invoice No. column detected — invoice matching will use Particulars and Amounts."
        )
    if balance_check_ok is False:
        ven_warnings.append(
            f"Parsed Debit/Credit differs from file's Closing Balance by ₹{abs(balance_check_diff):,.2f} — click 'Inspect / Map' to verify Header Row or Sign Orientation."
        )
    if not sign_polarity_ok:
        ven_warnings.append(
            "Invoice totals and Payment totals appear inverted relative to selected Sign Mode — check Sign Orientation in 'Inspect / Map'."
        )
    if unclassified_vtypes:
        ven_warnings.append(
            f"Unrecognized Document Type(s) classified by sign only: {', '.join(sorted(unclassified_vtypes))} — verify or override in Inspector."
        )

    # Prepare raw preview of first 45 rows for UI Format Inspector
    preview_rows = grid[: min(45, len(grid))]

    return {
        "filename": filename,
        "format": fmt,
        "sheets": sheets,
        "selected_sheet": selected_sheet,
        "header_row": hdr_idx + 1,
        "headers": headers,
        "column_map": col_map,
        "sign_mode": effective_sign_mode,
        "metadata": {
            **metadata,
            "effective_period_start": inferred_start,
            "effective_period_end": inferred_end,
        },
        "summary": {
            "count": len(entries),
            "total_debit": total_dr,
            "total_credit": total_cr,
            "reported_total_debit": reported_total_debit,
            "reported_total_credit": reported_total_credit,
            "opening_balance": opening_balance or 0.0,
            "closing_balance_reported": closing_balance_reported,
            "closing_balance_tag": closing_balance_tag,
            "closing_balance_our_sign": closing_our_sign,
            "computed_net_our_sign": computed_net,
            "total_inline_tds": round(sum(e["inline_tds"] for e in entries), 2),
            "total_journal_tds": round(
                sum(e["net_amount"] for e in entries if e["category"] == "TDS Journal"), 2
            ),
            "balance_check_ok": balance_check_ok,
            "balance_check_diff": balance_check_diff,
            "sign_polarity_ok": sign_polarity_ok,
            "invoice_ref_coverage_pct": inv_ref_coverage_pct,
        },
        "doc_type_breakdown": list(doc_type_breakdown.values()),
        "entries": entries,
        "skipped_footer_rows": skipped_footer_rows,
        "raw_preview": preview_rows,
        "warnings": ven_warnings,
        "validation_errors": validation_errors,
    }


def parse_zoho_as_our_books(
    file_bytes: bytes,
    filename: str = "zoho.xlsx",
    sheet_name: str | None = None,
    header_row_override: int | None = None,
    column_map_override: dict[str, int | None] | None = None,
    doc_type_overrides: dict[str, str] | None = None,
    sign_mode: str = "auto",
    cn_keywords: list[str] | None = None,
) -> dict[str, Any]:
    """Parse a Zoho Vendor Statement export as Our Books (AP ledger) in canonical format."""
    parsed = parse_vendor_file(
        file_bytes,
        filename,
        sheet_name=sheet_name,
        header_row_override=header_row_override,
        column_map_override=column_map_override,
        sign_mode=sign_mode or "auto",
        strict=False,
        doc_type_overrides=doc_type_overrides,
        cn_keywords=cn_keywords,
    )
    meta = parsed.get("metadata", {})
    vsum = parsed.get("summary", {})
    party_lbl = meta.get("party_name") or meta.get("vendor_name") or ""

    our_entries: list[dict[str, Any]] = []
    for v in parsed["entries"]:
        cat = "Credit/TDS Note" if v["category"] in {"TDS Journal", "Credit/TDS Note"} else v["category"]
        ext_ref_raw = v.get("vch_no") or v.get("ref") or ""
        ext_ref_key = v.get("primary_ref_key") or normalize_ref_key(ext_ref_raw)
        doc_no = v.get("vch_no") or f"ZOHO-{v['row_number']}"
        amt = round(float(v["net_amount"]), 2)
        tds_amt = amt if v["category"] == "TDS Journal" and amt > 0 else 0.0
        our_entries.append(
            {
                "id": f"ZOHO-{v['row_number']}",
                "source": "Zoho",
                "row_number": v["row_number"],
                "doc_type": v.get("vch_type") or "",
                "category": cat,
                "doc_no": doc_no,
                "invoice_ref": v.get("vch_no") or "",
                "ext_ref": normalize_ref_strict(ext_ref_raw),
                "ext_ref_key": ext_ref_key,
                "posting_date": v.get("date") or "",
                "doc_date": v.get("date") or "",
                "net_amount": amt,
                "wht_raw": tds_amt,
                "tds_amount": tds_amt,
                "gross_amount": amt,
                "clearing_doc": "",
                "clearing_date": "",
                "payment_ref": v.get("ref") or "",
                "text": v.get("particulars") or "",
                "for_it": v.get("vch_type") or "",
                "vendor_name": party_lbl,
                "supplier_code": "",
                "open_flag": "",
                "remaining_amount": amt,
                "tokens": v.get("tokens") or extract_invoice_tokens(f"{ext_ref_raw} {v.get('particulars') or ''}"),
                "filter_reason": "",
            }
        )

    return {
        "filename": parsed["filename"],
        "source_type": "Zoho",
        "format": parsed["format"],
        "sheets": parsed["sheets"],
        "selected_sheet": parsed["selected_sheet"],
        "header_row": parsed["header_row"],
        "headers": parsed["headers"],
        "column_map": parsed["column_map"],
        "sign_mode": "our_ap",
        "doc_type_breakdown": _build_our_books_doc_type_breakdown(our_entries),
        "raw_preview": parsed["raw_preview"],
        "entries": our_entries,
        "count": len(our_entries),
        "total": round(sum(x["net_amount"] for x in our_entries), 2),
        "tds_column": None,
        "tds_total": round(sum(x["tds_amount"] for x in our_entries), 2),
        "blank_jv_count": 0,
        "metadata": meta,
        "opening_balance": vsum.get("opening_balance", 0.0),
        "closing_balance_our_sign": vsum.get("closing_balance_our_sign"),
        "balance_check_ok": vsum.get("balance_check_ok"),
        "balance_check_diff": vsum.get("balance_check_diff"),
        "validation_errors": parsed.get("validation_errors", []),
        "warnings": parsed.get("warnings", []),
    }
