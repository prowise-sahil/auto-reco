"""Command-line interface for fast headless vendor reconciliation."""

from __future__ import annotations

import argparse
from pathlib import Path

from backend.exporter import export_reconciliation_excel
from backend.parsers import (
    combine_our_books,
    parse_dynamic_file,
    parse_sap_files,
    parse_vendor_file,
)
from backend.reco_sheet import build_reco_statement, export_reco_statement_csv
from backend.reconciler import reconcile_ledgers


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Combine SAP(s) + Dynamic ERP files, eliminate UK/AB/Not-consider duplicates, and reconcile with Vendor statement."
    )
    parser.add_argument("--sap", required=True, nargs="+", help="One or more SAP export paths (.xlsx / .csv / .xls)")
    parser.add_argument("--dynamic", default="", help="Optional path to Microsoft Dynamics export (.xlsx / .csv)")
    parser.add_argument("--vendor", required=True, help="Path to Vendor ledger / statement (any format)")
    parser.add_argument("--out", default="Vendor_Reconciliation_Report.xlsx", help="Output Excel workbook path")
    parser.add_argument("--csv-out", default="", help="Optional output Reco CSV path matching Reco.csv template")
    parser.add_argument("--exclude-doc-types", default="UK", help="Comma-separated SAP Document Types to exclude")
    parser.add_argument("--keep-ab", action="store_true", help="Keep SAP AB clearing documents instead of excluding them")
    parser.add_argument("--exclude-col", default="For IT", help="SAP filter column name")
    parser.add_argument("--exclude-vals", default="not consider,not-consider", help="Comma-separated values to exclude")
    parser.add_argument("--cutoff", default=None, help="Cutoff YYYY-MM-DD (default: auto-detect from vendor period)")
    parser.add_argument("--no-cutoff", action="store_true", help="Disable post-period cutoff filtering")
    parser.add_argument("--date-tol", type=int, default=15, help="Payment date matching tolerance in days")
    parser.add_argument("--round-tol", type=float, default=5.0, help="Round-off tolerance in INR")
    args = parser.parse_args()

    sap_items = [(Path(p).read_bytes(), Path(p).name) for p in args.sap]
    ven_path = Path(args.vendor)
    dyn_path = Path(args.dynamic) if args.dynamic else None

    excl_types = [x.strip() for x in args.exclude_doc_types.split(",") if x.strip()]
    excl_vals = [x.strip() for x in args.exclude_vals.split(",") if x.strip()]

    sap_parsed = parse_sap_files(
        sap_items,
        exclude_doc_types=excl_types,
        exclude_filter_col=args.exclude_col or None,
        exclude_filter_values=excl_vals,
        exclude_clearing_ab=not args.keep_ab,
    )
    dyn_parsed = parse_dynamic_file(dyn_path.read_bytes(), dyn_path.name) if dyn_path else None
    combined = combine_our_books(sap_parsed, dyn_parsed)

    inv_refs = {
        e["ext_ref_key"] for e in combined["entries"] if e["category"] == "Invoice" and e.get("ext_ref_key")
    }
    ven_parsed = parse_vendor_file(
        ven_path.read_bytes(),
        ven_path.name,
        our_invoice_ref_keys=inv_refs,
    )

    cutoff = "" if args.no_cutoff else args.cutoff
    reco = reconcile_ledgers(
        combined,
        ven_parsed,
        cutoff_date=cutoff,
        payment_date_tolerance_days=args.date_tol,
        roundoff_tolerance=args.round_tol,
    )
    reco_sheet = build_reco_statement(
        combined,
        ven_parsed,
        roundoff_tolerance=args.round_tol,
        payment_date_tolerance_days=args.date_tol,
    )

    xlsx_bytes = export_reconciliation_excel(combined, ven_parsed, reco, reco_sheet=reco_sheet)
    out_path = Path(args.out)
    out_path.write_bytes(xlsx_bytes)
    if args.csv_out:
        Path(args.csv_out).write_bytes(export_reco_statement_csv(reco_sheet))

    cs = combined["summary"]
    rs = reco["summary"]
    print(f"Report written: {out_path.resolve()}")
    print(f"Combined Our Books: {cs['combined_count']} rows (Dynamic: {cs['dynamic_count']}, SAP kept: {cs['sap_kept_count']}, Excluded dupes: {cs['sap_excluded_count']})")
    print(f"Our Combined Net: {rs['our_combined_total']:,.2f} | As-Of Cutoff ({reco['cutoff_date']}): {rs['our_asof_total']:,.2f}")
    print(f"Vendor Closing (Our Sign): {rs['vendor_closing_our_sign']:,.2f} | Unexplained Variance: {rs['unexplained_variance']:,.2f}")
    print(f"Match Rate: {rs['match_rate_pct']}% | Action Items: {rs['discrepancy_count']}")


if __name__ == "__main__":
    main()
