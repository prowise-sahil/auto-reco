"""Comprehensive unit & integration tests for Vendor Reconciliation Studio."""

from __future__ import annotations

import io
import sys
import unittest
from pathlib import Path

import openpyxl
from fastapi.testclient import TestClient

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from backend.app import app
from backend.exporter import export_reconciliation_excel
from backend.parsers import (
    combine_our_books,
    parse_dynamic_file,
    parse_sap_file,
    parse_vendor_file,
)
from backend.reco_sheet import build_reco_statement
from backend.reconciler import reconcile_ledgers


def _to_xlsx_bytes(sheets: dict[str, list[list[object]]]) -> bytes:
    wb = openpyxl.Workbook()
    first = True
    for name, rows in sheets.items():
        ws = wb.active if first else wb.create_sheet(name)
        ws.title = name
        first = False
        for r in rows:
            ws.append(r)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


class TestVendorRecoFormats(unittest.TestCase):
    def setUp(self) -> None:
        self.sap_rows = [
            ["Document Type", "Document Number", "Invoice Reference", "Posting Date", "Reference", "Document Date", "Amount in Local Currency", "Withholding Tax Amt", "Clearing Document", "Text", "For IT"],
            ["UK", "97000530", "97000530", "31-Aug-25", "INV/001", "7/23/2025", "-100,000.00", "0", "", "Vendor Balance Upload", "Not consider"],
            ["RE", "35000100", "35000100", "15-Oct-25", "INV/002", "10/1/2025", "-196,000.00", "-4,000.00", "30000100", "Oct invoice", "Invoice"],
            ["KZ", "30000100", "35000100", "20-Oct-25", "UTR-100", "10/20/2025", "296,000.00", "0", "30000100", "Payment for 001 & 002", "Payment"],
            ["RE", "35000101", "35000101", "10-Nov-25", "INV/003", "11/5/2025", "-49,000.00", "-1,000.00", "", "Nov invoice", "Invoice"],
            ["KZ", "30000200", "35000101", "05-Apr-26", "UTR-200", "4/5/2026", "49,000.00", "0", "", "Next FY payment", "Payment"],
            ["", "", "", "", "", "", "-100,000.00", "", "", "", ""],  # SAP footer scratch row
        ]
        self.dyn_rows = [
            ["Posting Date", "Document Date", "Document Type", "Document No.", "External Document No.", "Vendor Name", "Description", "Amount", "tds"],
            ["8/31/2025", "7/23/2025", "Invoice", "PPI-001", "INV/001", "ACME LTD", "July invoice", "-100,000.00", "2000"],
        ]
        self.sap_xlsx = _to_xlsx_bytes({"SAP_Data": self.sap_rows})
        self.dyn_xlsx = _to_xlsx_bytes({"Dynamics": self.dyn_rows})

    def test_generic_5col_vendor_excel_multisheet(self) -> None:
        # Vendor sends an arbitrary Excel workbook with junk cover sheet + letterhead rows + Bill Amt / Paid Amt
        vendor_xlsx = _to_xlsx_bytes(
            {
                "Cover": [["Statement of Account"], ["Prepared for Audit"]],
                "Ledger_25_26": [
                    ["ACME SERVICES PVT LTD"],
                    ["Period: 01-Apr-2025 to 31-Mar-2026"],
                    [""],
                    ["Bill Date", "Bill No", "Narration", "Bill Amount", "Receipt", "TDS"],
                    ["23/07/2025", "INV/001", "Consultancy", 100000, 0, 2000],
                    ["01/10/2025", "INV/002", "Retainer", 196000, 0, 4000],
                    ["21/10/2025", "RCT-100", "NEFT Received", 0, 296000, 0],
                    ["05/11/2025", "INV/003", "Missing in Our? No, matched!", 49000, 0, 1000],
                ],
            }
        )

        sap = parse_sap_file(self.sap_xlsx, "sap.xlsx")
        dyn = parse_dynamic_file(self.dyn_xlsx, "dyn.xlsx")
        comb = combine_our_books(sap, dyn)
        self.assertEqual(comb["summary"]["sap_excluded_count"], 1)
        self.assertEqual(comb["summary"]["combined_count"], 5)
        self.assertEqual(comb["summary"]["combined_total"], 0.0)

        inv_refs = {e["ext_ref_key"] for e in comb["entries"] if e["category"] == "Invoice"}
        ven = parse_vendor_file(vendor_xlsx, "vendor.xlsx", our_invoice_ref_keys=inv_refs)
        self.assertEqual(ven["selected_sheet"], "Ledger_25_26")
        self.assertEqual(ven["summary"]["count"], 4)

        reco = reconcile_ledgers(comb, ven)
        self.assertEqual(reco["summary"]["unexplained_variance"], 0.0)
        self.assertEqual(reco["summary"]["our_post_period_total"], 49000.0)
        self.assertEqual(reco["summary"]["our_asof_total"], -49000.0)
        self.assertEqual(reco["summary"]["vendor_closing_our_sign"], -49000.0)

        reco_sheet = build_reco_statement(comb, ven)
        self.assertEqual(reco_sheet["variance_check"], 0.0)

        # Verify Excel export builds valid workbook with Reco as Sheet 1 + 5 audit sheets
        xlsx_bytes = export_reconciliation_excel(comb, ven, reco, reco_sheet=reco_sheet)
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
        self.assertEqual(
            wb.sheetnames,
            [
                "Reco",
                "Summary & Bridge",
                "Match Audit Groups",
                "Combined Our Books",
                "Excluded Duplicates",
                "Parsed Vendor Ledger",
            ],
        )

    def test_single_amount_with_drcr_and_opening_balance(self) -> None:
        vendor_csv = "\n".join(
            [
                "ACME SERVICES,,",
                "01-Apr-2025 to 31-Mar-2026,,",
                "Date,Particulars,Ref No,Amount,Dr/Cr",
                ",Opening Balance,,50000.00,Dr",
                "23-Jul-25,Sales INV/001,INV/001,100000.00,Dr",
                "01-Oct-25,Sales INV/002,INV/002,196000.00,Dr",
                "20-Oct-25,Bank Receipt,UTR-100,296000.00,Cr",
                "05-Nov-25,Sales INV/003,INV/003,49000.00,Dr",
                ",Closing Balance,,99000.00,Dr",
            ]
        ).encode("utf-8")

        sap = parse_sap_file(self.sap_xlsx, "sap.xlsx")
        dyn = parse_dynamic_file(self.dyn_xlsx, "dyn.xlsx")
        comb = combine_our_books(sap, dyn)
        inv_refs = {e["ext_ref_key"] for e in comb["entries"] if e["category"] == "Invoice"}
        ven = parse_vendor_file(vendor_csv, "vendor.csv", our_invoice_ref_keys=inv_refs)

        self.assertEqual(ven["summary"]["opening_balance"], -50000.0)
        self.assertTrue(ven["summary"]["balance_check_ok"])
        self.assertEqual(ven["summary"]["balance_check_diff"], 0.0)

        reco = reconcile_ledgers(comb, ven)
        self.assertEqual(reco["summary"]["unexplained_variance"], 0.0)
        self.assertEqual(reco["summary"]["vendor_closing_our_sign"], -99000.0)

    def test_html_xls_and_reversed_sign_perspective(self) -> None:
        html_xls = (
            "<html><body><table>"
            "<tr><th colspan='5'>Vendor AP-Mirror Statement 01-Apr-25 to 31-Mar-26</th></tr>"
            "<tr><th>Date</th><th>Ref</th><th>Type</th><th>Debit</th><th>Credit</th></tr>"
            "<tr><td>23-07-2025</td><td>INV/001</td><td>Invoice</td><td>0</td><td>100000</td></tr>"
            "<tr><td>01-10-2025</td><td>INV/002</td><td>Invoice</td><td>0</td><td>196000</td></tr>"
            "<tr><td>20-10-2025</td><td>UTR-100</td><td>Payment</td><td>296000</td><td>0</td></tr>"
            "<tr><td>05-11-2025</td><td>INV/003</td><td>Invoice</td><td>0</td><td>49000</td></tr>"
            "</table></body></html>"
        ).encode("utf-8")

        sap = parse_sap_file(self.sap_xlsx, "sap.xlsx")
        dyn = parse_dynamic_file(self.dyn_xlsx, "dyn.xlsx")
        comb = combine_our_books(sap, dyn)
        inv_refs = {e["ext_ref_key"] for e in comb["entries"] if e["category"] == "Invoice"}
        ven = parse_vendor_file(html_xls, "vendor_export.xls", our_invoice_ref_keys=inv_refs)

        self.assertEqual(ven["format"], "html-xls")
        self.assertEqual(ven["sign_mode"], "our_ap")
        reco = reconcile_ledgers(comb, ven)
        self.assertEqual(reco["summary"]["unexplained_variance"], 0.0)
        self.assertEqual(reco["summary"]["match_rate_pct"], 100.0)

    def test_fastapi_endpoints(self) -> None:
        client = TestClient(app)
        h = client.get("/api/health")
        self.assertEqual(h.status_code, 200)

        vendor_csv = "\n".join(
            [
                "Date,Vch Type,Vch No.,Debit,Credit",
                "23-Jul-25,Sales,INV/001,100000,",
                "01-Oct-25,Sales,INV/002,196000,",
                "20-Oct-25,Receipt,UTR-100,,296000",
                "05-Nov-25,Sales,INV/003,49000,",
            ]
        ).encode("utf-8")

        insp = client.post(
            "/api/inspect-vendor",
            files={"vendor_file": ("vendor.csv", vendor_csv, "text/csv")},
        )
        self.assertEqual(insp.status_code, 200)
        self.assertEqual(insp.json()["summary"]["count"], 4)

        resp = client.post(
            "/api/reconcile",
            files={
                "sap_file": ("sap.xlsx", self.sap_xlsx, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                "dynamic_file": ("dyn.xlsx", self.dyn_xlsx, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                "vendor_file": ("vendor.csv", vendor_csv, "text/csv"),
            },
            data={"config_json": '{"cutoff_date":"2026-03-31"}'},
        )
        self.assertEqual(resp.status_code, 200)
        body = resp.json()
        self.assertEqual(body["reco_summary"]["unexplained_variance"], 0.0)

        dl = client.get(f"/api/export/{body['report_id']}")
        self.assertEqual(dl.status_code, 200)
        self.assertIn("spreadsheetml", dl.headers["content-type"])

    def test_tally_complex_features_and_sap_only(self) -> None:
        sap_csv = "\n".join(
            [
                "Document Type,Document Number,Invoice Reference,Posting Date,Reference,Document Date,Amount in Local Currency,Withholding Tax Amt,Clearing Document,Text,For IT",
                "UK,970001,970001,31-Aug-25,INV-1,8/1/2025,-50000,0,,Legacy,Not consider",
                "RE,35001,35001,15-Oct-25,INV-10,10/1/2025,-162000,-15000,,Inv 10,Invoice",
                "KG,26001,26001,01-Mar-26,35001,3/1/2026,-12000,0,,TDS rectification for INV-10,TDS/credit note",
                "RE,35002,35002,17-Nov-25,INV-11,10/29/2025,-255200,-4400,,Inv 11,Invoice",
                "KZ,30001,35001,11-Sep-25,FCM-BATCH,9/11/2025,100000,0,,Batch 1,Payment",
                "KZ,30002,35002,12-Sep-25,FCM-BATCH,9/12/2025,50000,0,,Batch 2,Payment",
                "KZ,30003,30003,17-Feb-26,,2/17/2026,305030,30503,,Advance,Payment",
                "KZ,30004,30004,17-Sep-25,,9/17/2025,37,0,,Penny,Payment",
            ]
        ).encode("utf-8")

        tally_csv = "\n".join(
            [
                "Demo Vendor Pvt Ltd,,,,,,,,,,",
                "Anika Industries,,,,,,,,,,",
                "Ledger Account,,,,,,,,,,",
                "1-Apr-25 to 31-Mar-26,,,,,,,,,,",
                "Date,,Particulars,,,Vch Type,Vch No.,Debit,Credit,month,Reference",
                "1-Oct-25,Cr,(as per details),,,Sales,INV-10,174000.00,,,",
                ",,GST Sales,,,,,,150000.00 Cr,,",
                ",,IGST,,,,,,27000.00 Cr,,",
                "1-Oct-25,,TDS FY 25-26,,,,,3000.00 Dr,,,INV-10",
                "29-Oct-25,Cr,(as per details),,,Sales,INV-11,259600.00,,,",
                ",,GST Sales,,,,,,259600.00 Cr,,",
                "21-Nov-25,Dr,TDS FY 25-26,,,Journal,203,,4400.00,Nov-25,Nov-25",
                "11-Sep-25,Dr,Kotak Bank,,,Receipt,64,,150000.00,,",
                "17-Sep-25,Dr,(as per details),,,Receipt,72,,36.64,,",
                ",,Kotak Bank,,,,,37.00 Dr,,,",
                ",,Round Off,,,,,,0.36 Cr,,",
                "18-Feb-26,Dr,Kotak Bank,,,Receipt,275,,274527.00,,",
                ",Dr,Closing Balance,,,,,,4636.36,,",
            ]
        ).encode("utf-8")

        client = TestClient(app)
        resp = client.post(
            "/api/reconcile",
            files={
                "sap_file": ("sap.csv", sap_csv, "text/csv"),
                "vendor_file": ("vendor.csv", tally_csv, "text/csv"),
            },
            data={"config_json": "{}"},
        )
        self.assertEqual(resp.status_code, 200)
        body = resp.json()
        self.assertEqual(body["combine_summary"]["sap_excluded_count"], 1)
        self.assertEqual(body["combine_summary"]["dynamic_count"], 0)
        self.assertTrue(body["vendor_info"]["summary"]["balance_check_ok"])
        self.assertEqual(body["reco_summary"]["unexplained_variance"], 0.0)
        statuses = body["reco_summary"]["status_counts"]
        self.assertEqual(statuses.get("Matched (TDS Rectified)"), 1)
        self.assertEqual(statuses.get("Matched (Grouped Batch)"), 1)
        self.assertEqual(statuses.get("Matched (Payment TDS Diff)"), 1)
        self.assertEqual(statuses.get("Matched (Round-Off)"), 1)
        self.assertEqual(body["reco_sheet"]["variance_check"], 0.0)

        csv_dl = client.get(f"/api/export-reco-csv/{body['report_id']}")
        self.assertEqual(csv_dl.status_code, 200)
        self.assertIn("Invoice to be recorded in Anika", csv_dl.text)

    def test_essential_upload_validation(self) -> None:
        client = TestClient(app)

        # 1. Empty file rejected cleanly
        r_empty = client.post(
            "/api/validate-file",
            data={"role": "sap"},
            files={"file": ("empty.csv", b"   ", "text/csv")},
        )
        self.assertEqual(r_empty.status_code, 400)
        self.assertIn("empty", r_empty.json()["detail"].lower())

        # 2. Wrong file in SAP slot (Dynamic file uploaded as SAP)
        r_wrong_sap = client.post(
            "/api/validate-file",
            data={"role": "sap"},
            files={"file": ("dyn.xlsx", self.dyn_xlsx, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
        )
        self.assertEqual(r_wrong_sap.status_code, 400)
        self.assertIn("dynamic", r_wrong_sap.json()["detail"].lower())

        # 3. Wrong file in Dynamic slot (SAP uploaded as Dynamic)
        r_wrong_dyn = client.post(
            "/api/validate-file",
            data={"role": "dynamic"},
            files={"file": ("sap.xlsx", self.sap_xlsx, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
        )
        self.assertEqual(r_wrong_dyn.status_code, 400)
        self.assertIn("sap", r_wrong_dyn.json()["detail"].lower())

        # 4. Wrong file in Vendor slot (SAP uploaded as Vendor)
        r_wrong_ven = client.post(
            "/api/validate-file",
            data={"role": "vendor"},
            files={"file": ("sap.xlsx", self.sap_xlsx, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
        )
        self.assertEqual(r_wrong_ven.status_code, 400)
        self.assertIn("sap", r_wrong_ven.json()["detail"].lower())
        self.assertFalse(r_wrong_ven.json()["can_map"])

        # 5. SAP missing required Document Type -> rejected; SAP missing optional WHT/For IT -> passes with warnings
        sap_missing_type = b"Document Number,Posting Date,Reference,Amount in Local Currency\n35001,15-Oct-25,INV-1,-1000\n"
        r_miss_type = client.post(
            "/api/validate-file",
            data={"role": "sap"},
            files={"file": ("sap_bad.csv", sap_missing_type, "text/csv")},
        )
        self.assertEqual(r_miss_type.status_code, 400)
        self.assertIn("Document Type", r_miss_type.json()["detail"])

        sap_minimal_ok = b"Document Type,Document Number,Posting Date,Reference,Amount in Local Currency\nRE,35001,15-Oct-25,INV-1,-1000\n"
        r_min_sap = client.post(
            "/api/validate-file",
            data={"role": "sap", "config_json": '{"exclude_filter_col":"For IT"}'},
            files={"file": ("sap_min.csv", sap_minimal_ok, "text/csv")},
        )
        self.assertEqual(r_min_sap.status_code, 200)
        self.assertTrue(r_min_sap.json()["valid"])
        self.assertGreaterEqual(len(r_min_sap.json()["warnings"]), 1)

        # 6. Dynamic missing External Document No. -> rejected
        dyn_bad = b"Posting Date,Document Type,Document No.,Amount\n8/31/2025,Invoice,PPI-1,-1000\n"
        r_dyn_bad = client.post(
            "/api/validate-file",
            data={"role": "dynamic"},
            files={"file": ("dyn_bad.csv", dyn_bad, "text/csv")},
        )
        self.assertEqual(r_dyn_bad.status_code, 400)
        self.assertIn("External Document No.", r_dyn_bad.json()["detail"])

        # 7. Unusual Vendor file without detectable Date -> rejected on validate with can_map=True,
        # while /api/inspect-vendor still opens cleanly so user can map columns
        ven_weird = b"ColA,ColB,ColC\nRow1,INV-1,5000\n"
        r_ven_bad = client.post(
            "/api/validate-file",
            data={"role": "vendor"},
            files={"file": ("weird.csv", ven_weird, "text/csv")},
        )
        self.assertEqual(r_ven_bad.status_code, 400)
        self.assertTrue(r_ven_bad.json()["can_map"])
        r_insp = client.post(
            "/api/inspect-vendor",
            files={"vendor_file": ("weird.csv", ven_weird, "text/csv")},
        )
        self.assertEqual(r_insp.status_code, 200)
        self.assertTrue(len(r_insp.json()["validation_errors"]) >= 1)

        # 8. Minimal Vendor file with Date + Particulars + Debit + Credit (no Vch No.) passes with warning
        ven_min = b"Date,Particulars,Debit,Credit\n15-Oct-25,Sales INV-1,1000,0\n"
        r_ven_min = client.post(
            "/api/validate-file",
            data={"role": "vendor"},
            files={"file": ("ven_min.csv", ven_min, "text/csv")},
        )
        self.assertEqual(r_ven_min.status_code, 200)
        self.assertTrue(r_ven_min.json()["valid"])

    def test_multi_sap_dedupe_ab_clearing_and_signed_wht(self) -> None:
        sap1 = "\n".join(
            [
                "Document Type,Supplier,Document Number,Posting Date,Reference,Amount in Local Currency,Withholding Tax Amt,Text,Offsetting Account name",
                "UK,1200,97001,31-Aug-25,INV-A,-1000.00,0,,Upload Balance",
                "RE,1200,35001,10-Sep-25,INV-1,-1180.00,-20.00,,SR/IR Clearing",
                "RE,1200,35002,11-Sep-25,INV-2,-590.00,-10.00,,SR/IR Clearing",
                "RE,1200,35003,11-Sep-25,INV-2,590.00,10.00,MR8M,SR/IR Clearing",
                "AB,1200,11001,12-Sep-25,,-999.00,0,,Rounding Off",
                "AB,1200,11001,12-Sep-25,,1000.00,0,,Rounding Off",
                "KR,1200,29001,15-Sep-25,INV-1-TDS,-10.00,0,,TDS Payable 194C",
                "RE,1201,35099,20-Sep-25,INV-UP,-500.00,-5.00,,SR/IR Clearing",
            ]
        ).encode("utf-8")
        # SAP2 contains overlapping INV-UP plus one new row INV-UP2
        sap2 = "\n".join(
            [
                "Document Type,Supplier,Document Number,Posting Date,Reference,Amount in Local Currency,Withholding Tax Amt,Text,Offsetting Account name",
                "RE,1201,35099,20-Sep-25,INV-UP,-500.00,-5.00,,SR/IR Clearing",
                "RE,1201,35100,21-Sep-25,INV-UP2,-200.00,-2.00,,SR/IR Clearing",
            ]
        ).encode("utf-8")
        ven = "\n".join(
            [
                "Date,Vch Type,Document Number,Reference,Dr,Cr,TDS",
                "10-Sep-25,INVOICE,INV-1,INV-1,1200.00,0,0",
                "10-Sep-25,ADJUSTMENTS,901,INV-1,0,20.00,20.00",
                "10-Sep-25,ADJUSTMENTS,902,INV-1,10.00,0,0",
                "20-Sep-25,INVOICE,INV-UP,INV-UP,505.00,0,0",
                "20-Sep-25,ADJUSTMENTS,903,INV-UP,0,5.00,5.00",
                "21-Sep-25,INVOICE,INV-UP2,INV-UP2,202.00,0,0",
                "21-Sep-25,ADJUSTMENTS,904,INV-UP2,0,2.00,2.00",
            ]
        ).encode("utf-8")

        client = TestClient(app)
        resp = client.post(
            "/api/reconcile",
            files=[
                ("sap_file", ("sap1.csv", sap1, "text/csv")),
                ("sap_file", ("sap2.csv", sap2, "text/csv")),
                ("vendor_file", ("ven.csv", ven, "text/csv")),
            ],
            data={"config_json": "{}"},
        )
        self.assertEqual(resp.status_code, 200)
        body = resp.json()
        cs = body["combine_summary"]
        self.assertEqual(cs["cross_sap_dupe_count"], 1)
        self.assertEqual(cs["ab_count"], 2)
        self.assertEqual(cs["uk_count"], 1)
        # Active SAP: INV-1 (-1180) + INV-2 (-590+590) + KR-TDS (-10) + INV-UP (-500) + INV-UP2 (-200) = -1890
        self.assertAlmostEqual(cs["sap_kept_total"], -1890.00, places=2)
        totals = body["reco_sheet"]["totals"]
        # Signed WHT: INV-1 (-20) + INV-2 (-10+10=0) + INV-UP (-5) + INV-UP2 (-2) + KR-TDS (+10) = -17.00
        self.assertAlmostEqual(totals["our_tds"], -17.00, places=2)
        # Vendor ADJUSTMENTS net: -20 + 10 - 5 - 2 = -17.00
        self.assertAlmostEqual(totals["ven_tds"], -17.00, places=2)
        self.assertAlmostEqual(totals["our_net"], 1890.00, places=2)
        self.assertAlmostEqual(totals["ven_net"], 1890.00, places=2)
        self.assertEqual(body["reco_sheet"]["variance_check"], 0.0)
        self.assertEqual(body["reco_summary"]["unexplained_variance"], 0.0)

    def test_dynamic_unnamed_column_tds_and_blank_jv(self) -> None:
        dyn = "\n".join(
            [
                "Posting Date,Document Type,Document No.,External Document No.,Amount,Description,TDS Section Code,Double,Column1",
                "8/10/2025,Invoice,PPI-1,BN-100,-10000.00,Inv 100,194C,FALSE,100.00",
                "8/15/2025,Payment,BP-1,,5000.00,Pay 1,,FALSE,50.00",
                "8/20/2025, ,AI-JV-1,,-40.00,TDS Payable - Contractor,,FALSE,#N/A",
                "8/21/2025, ,AI-JV-2,,-200.00,Vendor JV,,FALSE,#N/A",
                "8/21/2025, ,AI-JV-2,,200.00,Vendor JV,,FALSE,#N/A",
            ]
        ).encode("utf-8")
        from backend.parsers import parse_dynamic_file

        parsed = parse_dynamic_file(dyn, "dyn.csv")
        self.assertEqual(parsed["tds_column"], "Column1")
        self.assertAlmostEqual(parsed["tds_total"], 150.00, places=2)
        self.assertEqual(parsed["blank_jv_count"], 3)
        cats = {e["doc_no"]: e["category"] for e in parsed["entries"] if e["doc_no"] == "AI-JV-1"}
        self.assertEqual(cats["AI-JV-1"], "Credit/TDS Note")
        jv2_cats = [e["category"] for e in parsed["entries"] if e["doc_no"] == "AI-JV-2"]
        self.assertEqual(sorted(jv2_cats), ["Credit/TDS Note", "Invoice"])

    def test_oracle_debtor_soa_preflight_and_profiles(self) -> None:
        from pathlib import Path
        import tempfile
        from backend.profiles import delete_profile, find_matching_profile, save_profile

        sap = "\n".join(
            [
                "Document Type,Document Number,Posting Date,Reference,Amount in Local Currency,Withholding Tax Amt",
                "RE,3501,05-Oct-25,BNMHPAN001,-990.00,-10.00",
                "KZ,3001,10-Oct-25,3001,990.00,0",
            ]
        ).encode("utf-8")
        oracle_ven = "\n".join(
            [
                "Debtor's Statement of Accounts,,,,,,,,,,,,,",
                "From Date 01-OCT-2025,,,,,,,,,,,,,",
                "To Date 31-OCT-2025,,,,,,,,,,,,,",
                "Entity Vendor Corp,,,,,,,,,,,,,",
                "Customer Name Buyer Private Limited,,,,,,,,,,,,,",
                "Document Type,Site Name,Site Num,Document Number,UTR / Cheque No,Instrument Amount,TDS,Transaction Date,Accounting Date,Details / Narration,Dr,Cr,Net,Common COLUMNS",
                "INVOICE ,Site1,1,BNMHPAN001,31888399361DC/AN,0.00,0.00,10/5/2025,05-10-2025, ,1000.00,0.00,1000.00,BNMHPAN001",
                "ADJUSTMENTS ,Site1,1,2456446,BNMHPAN001,0.00,10.00,10/5/2025,05-10-2025, ,0.00,10.00,990.00,BNMHPAN001",
                "RECEIPTS ,Site1,1,60123,31888399361DC/AN,-990.00,0.00,10/10/2025,10-10-2025, ,0.00,990.00,0.00,",
                "INVOICE ,Site1,1,BNMHPAN002,99999999DC/AN,0.00,0.00,10/12/2025,12-10-2025, ,500.00,0.00,500.00,BNMHPAN002",
                "CREDIT MEMO ,Site1,1,CNMH002,BNMHPAN002,0.00,0.00,10/15/2025,15-10-2025, ,0.00,500.00,0.00,BNMHPAN002",
                ",,,,,,,,,Closing Balance:-,0.00,0.00,,",
            ]
        ).encode("utf-8")

        client = TestClient(app)
        # Stage 1 Preflight succeeds cleanly with auto vendor_ar polarity & balance tie-out
        r_pf = client.post(
            "/api/preflight",
            files=[
                ("sap_file", ("sap.csv", sap, "text/csv")),
                ("vendor_file", ("vendor.csv", oracle_ven, "text/csv")),
            ],
            data={"config_json": "{}"},
        )
        self.assertEqual(r_pf.status_code, 200)
        pf = r_pf.json()
        self.assertTrue(pf["ready_to_reconcile"])
        self.assertEqual(pf["vendor_check"]["sign_mode"], "vendor_ar")
        self.assertTrue(pf["vendor_check"]["balance_check_ok"])
        self.assertTrue(pf["vendor_check"]["sign_polarity_ok"])
        self.assertEqual(pf["vendor_check"]["direct_invoice_key_overlap"], 1)

        # Inverted Sign Mode must fail preflight & reconcile gate cleanly!
        r_bad_pf = client.post(
            "/api/preflight",
            files=[
                ("sap_file", ("sap.csv", sap, "text/csv")),
                ("vendor_file", ("vendor.csv", oracle_ven, "text/csv")),
            ],
            data={"config_json": '{"vendor_sign_mode":"our_ap"}'},
        )
        self.assertEqual(r_bad_pf.status_code, 200)
        bad_pf = r_bad_pf.json()
        self.assertFalse(bad_pf["ready_to_reconcile"])
        self.assertTrue(any("inverted" in x.lower() for x in bad_pf["blocking_issues"]))

        r_bad_reco = client.post(
            "/api/reconcile",
            files=[
                ("sap_file", ("sap.csv", sap, "text/csv")),
                ("vendor_file", ("vendor.csv", oracle_ven, "text/csv")),
            ],
            data={"config_json": '{"vendor_sign_mode":"our_ap"}'},
        )
        self.assertEqual(r_bad_reco.status_code, 400)

        # Full Reconcile succeeds with 0.00 variance and links CREDIT MEMO onto BNMHPAN002
        r_ok = client.post(
            "/api/reconcile",
            files=[
                ("sap_file", ("sap.csv", sap, "text/csv")),
                ("vendor_file", ("vendor.csv", oracle_ven, "text/csv")),
            ],
            data={"config_json": "{}"},
        )
        self.assertEqual(r_ok.status_code, 200)
        body = r_ok.json()
        self.assertEqual(body["reco_summary"]["unexplained_variance"], 0.0)
        self.assertEqual(body["reco_sheet"]["variance_check"], 0.0)
        self.assertAlmostEqual(body["reco_sheet"]["totals"]["ven_cn"], -500.0, places=2)
        self.assertAlmostEqual(body["reco_sheet"]["totals"]["ven_tds"], -10.0, places=2)
        self.assertAlmostEqual(body["reco_sheet"]["totals"]["ven_net"], 0.0, places=2)

        # Profile save/lookup/delete using temporary file path
        with tempfile.TemporaryDirectory() as tmpd:
            pp = Path(tmpd) / "profiles.json"
            hdrs = body["vendor_info"]["headers"]
            saved = save_profile(
                {
                    "label": "Vendor Corp SOA",
                    "header_fingerprint": pf["vendor_check"]["header_fingerprint"],
                    "sign_mode": "vendor_ar",
                    "doc_type_overrides": {"ADJUSTMENTS": "TDS Journal"},
                },
                profiles_path=pp,
            )
            found = find_matching_profile(hdrs, profiles_path=pp)
            self.assertIsNotNone(found)
            self.assertEqual(found["label"], "Vendor Corp SOA")
            self.assertTrue(delete_profile(saved["id"], profiles_path=pp))
            self.assertIsNone(find_matching_profile(hdrs, profiles_path=pp))

    def test_sap_master_doc_types_and_vendor_credit_note_col(self) -> None:
        import json
        from backend.parsers import parse_sap_file

        # 1) Verify SAP master document types (DG, DS, RG, RA, RF, DN, RN, DZ, BT)
        sap_bytes = "\n".join(
            [
                "Document Type,Document Number,Posting Date,Reference,Amount in Local Currency,Withholding Tax Amt",
                "RE,1001,01-Oct-25,INV-101,-1000.00,0",
                "RN,1002,02-Oct-25,INV-102,-2000.00,0",
                "RG,2001,03-Oct-25,INV-101,200.00,0",
                "RF,2002,04-Oct-25,INV-102,300.00,0",
                "DZ,3001,05-Oct-25,3001,800.00,0",
                "BT,3002,06-Oct-25,3002,1700.00,0",
            ]
        ).encode("utf-8")

        sap_parsed = parse_sap_file(sap_bytes, "sap_master.csv")
        cats = {e["doc_no"]: (e["category"], e["doc_type_desc"]) for e in sap_parsed["kept"]}
        self.assertEqual(cats["1001"], ("Invoice", "Invoice - Gross"))
        self.assertEqual(cats["1002"], ("Invoice", "Invoice - Net"))
        self.assertEqual(cats["2001"], ("Credit/TDS Note", "Customer Credit memo-Sales"))
        self.assertEqual(cats["2002"], ("Credit/TDS Note", "Invoice Reduction DN"))
        self.assertEqual(cats["3001"], ("Payment", "Customer Receipt"))
        self.assertEqual(cats["3002"], ("Payment", "BANK TRANSFERS"))

        # 2) Vendor statement with custom Credit Note column ("Rebate CN Col") mapped interactively
        ven_bytes = "\n".join(
            [
                "Date,Vch Type,Vch No.,Reference,Debit,Credit,Rebate CN Col",
                # Inline CN on INV-101: gross 1000 - inline CN 200 = net 800
                "01-Oct-25,Sales,INV-101,INV-101,1000.00,0.00,200.00",
                # Separate invoice INV-102: 2000
                "02-Oct-25,Sales,INV-102,INV-102,2000.00,0.00,0.00",
                # Standalone CN row using only the custom CN column (no Dr/Cr)
                "04-Oct-25,Journal,CN-2002,INV-102,0.00,0.00,300.00",
                "05-Oct-25,Receipt,REC-1,REC-1,0.00,800.00,0.00",
                "06-Oct-25,Receipt,REC-2,REC-2,0.00,1700.00,0.00",
            ]
        ).encode("utf-8")

        # User inspects columns and maps col 6 ("Rebate CN Col") as credit_note
        client = TestClient(app)
        insp = client.post(
            "/api/inspect-vendor",
            files={"vendor_file": ("ven_cn.csv", ven_bytes, "text/csv")},
        )
        self.assertEqual(insp.status_code, 200)
        self.assertIn("Rebate CN Col", insp.json()["headers"])

        cfg = {"vendor_column_map": {"credit_note": 6}, "vendor_sign_mode": "vendor_ar"}
        resp = client.post(
            "/api/reconcile",
            files=[
                ("sap_file", ("sap_master.csv", sap_bytes, "text/csv")),
                ("vendor_file", ("ven_cn.csv", ven_bytes, "text/csv")),
            ],
            data={"config_json": json.dumps(cfg)},
        )
        self.assertEqual(resp.status_code, 200, resp.text)
        body = resp.json()
        totals = body["reco_sheet"]["totals"]
        self.assertAlmostEqual(totals["our_inv"], 3000.00, places=2)
        self.assertAlmostEqual(totals["our_cn"], -500.00, places=2)
        self.assertAlmostEqual(totals["ven_inv"], 3000.00, places=2)
        self.assertAlmostEqual(totals["ven_cn"], -500.00, places=2)
        self.assertAlmostEqual(totals["our_net"], 0.00, places=2)
        self.assertAlmostEqual(totals["ven_net"], 0.00, places=2)
        self.assertEqual(body["reco_sheet"]["variance_check"], 0.0)
        self.assertEqual(body["reco_summary"]["unexplained_variance"], 0.0)

    def test_cn_id_col_keywords_and_interactive_adjust(self) -> None:
        import json

        sap_bytes = "\n".join(
            [
                "Document Type,Document Number,Posting Date,Reference,Amount in Local Currency,Withholding Tax Amt",
                "RE,1001,01-Oct-25,INV-101,-1000.00,0",
                "KZ,3001,05-Oct-25,3001,700.00,0",
            ]
        ).encode("utf-8")

        # Vendor has a CN ID column ("CN No") + a JV row identified by keyword "REBATE-"
        # Notice CN-999 has NO reference to INV-101, so it starts unlinked (-300 in Vendor CN).
        ven_bytes = "\n".join(
            [
                "Date,Vch Type,Vch No.,Reference,Debit,Credit,CN No",
                "01-Oct-25,Sales,INV-101,INV-101,1000.00,0.00,",
                "03-Oct-25,Journal,REBATE-999,,0.00,300.00,CN-999",
                "05-Oct-25,Receipt,REC-1,REC-1,0.00,700.00,",
            ]
        ).encode("utf-8")

        client = TestClient(app)
        cfg = {
            "vendor_column_map": {"credit_note_ref": 6},
            "vendor_cn_keywords": ["REBATE-"],
            "vendor_sign_mode": "vendor_ar",
        }
        resp = client.post(
            "/api/reconcile",
            files=[
                ("sap_file", ("sap.csv", sap_bytes, "text/csv")),
                ("vendor_file", ("ven.csv", ven_bytes, "text/csv")),
            ],
            data={"config_json": json.dumps(cfg)},
        )
        self.assertEqual(resp.status_code, 200, resp.text)
        body = resp.json()
        report_id = body["report_id"]
        rows = body["reco_sheet"]["rows"]

        # CN-999 was classified as Credit Note and INV-101 has +300 diff? Wait:
        # INV-101: our_net = 1000, ven_net = 1000 -> diff_net = 0!
        # Wait: let's check rows! Actually if INV-101 diff_net = 0, let's test an unlinked CN + Invoice with opposite diff!
        # Here our_net = 300 (1000 - 700), ven_net = 0 (1000 - 300 - 700), so CN-999 is +300 diff?
        # Wait: CN-999 has our_cn=0, ven_cn=-300 -> diff_net = +300!
        cn_idx = next(i for i, r in enumerate(rows) if r["voucher_type"] == "Credit Note")
        self.assertAlmostEqual(rows[cn_idx]["ven_cn"], -300.00, places=2)
        self.assertEqual(body["reco_sheet"]["variance_check"], 0.0)

        # Now test interactive adjustment endpoint on an unlinked CN (-300) vs Vendor-only Invoice (+300? No, Our-only Invoice +300!)
        sap2 = "\n".join(
            [
                "Document Type,Document Number,Posting Date,Reference,Amount in Local Currency,Withholding Tax Amt",
                "RE,1001,01-Oct-25,INV-101,-1000.00,0",
                "RE,1002,02-Oct-25,INV-102,-300.00,0",
            ]
        ).encode("utf-8")
        ven2 = "\n".join(
            [
                "Date,Vch Type,Vch No.,Reference,Debit,Credit,CN No",
                "01-Oct-25,Sales,INV-101,INV-101,1000.00,0.00,",
                "03-Oct-25,Journal,REBATE-999,,0.00,300.00,CN-999",
            ]
        ).encode("utf-8")
        resp2 = client.post(
            "/api/reconcile",
            files=[
                ("sap_file", ("sap2.csv", sap2, "text/csv")),
                ("vendor_file", ("ven2.csv", ven2, "text/csv")),
            ],
            data={"config_json": json.dumps(cfg)},
        )
        self.assertEqual(resp2.status_code, 200, resp2.text)
        b2 = resp2.json()
        rid2 = b2["report_id"]
        r2 = b2["reco_sheet"]["rows"]
        inv102_idx = next(i for i, r in enumerate(r2) if r["invoice_no"] == "INV-102")
        cn_idx2 = next(i for i, r in enumerate(r2) if r["voucher_type"] == "Credit Note")
        # Before adjust: INV-102 diff_net = +300, CN-999 diff_net = +300 (same sign? Wait: ven_cn = -300 -> ven_net = -300 -> diff_net = 0 - (-300) = +300!)
        # Wait: SAP KG Credit Note has our_cn = -300 -> diff_net = -300, which offsets INV-102 (+300)!
        # Let's test SAP KG Credit Note (-300) offsetting Our-only Invoice (+300)!
        sap3 = "\n".join(
            [
                "Document Type,Document Number,Posting Date,Reference,Amount in Local Currency,Withholding Tax Amt",
                "RE,1001,01-Oct-25,INV-101,-1000.00,0",
                "RE,1002,02-Oct-25,INV-102,-300.00,0",
                "KG,2001,03-Oct-25,CN-NO-REF,300.00,0",
            ]
        ).encode("utf-8")
        ven3 = "\n".join(
            [
                "Date,Vch Type,Vch No.,Reference,Debit,Credit,CN No",
                "01-Oct-25,Sales,INV-101,INV-101,1000.00,0.00,",
            ]
        ).encode("utf-8")
        resp3 = client.post(
            "/api/reconcile",
            files=[
                ("sap_file", ("sap3.csv", sap3, "text/csv")),
                ("vendor_file", ("ven3.csv", ven3, "text/csv")),
            ],
            data={"config_json": json.dumps({"vendor_sign_mode": "vendor_ar"})},
        )
        self.assertEqual(resp3.status_code, 200, resp3.text)
        b3 = resp3.json()
        rid3 = b3["report_id"]
        r3 = b3["reco_sheet"]["rows"]
        inv102_i = next(i for i, r in enumerate(r3) if r["invoice_no"] == "INV-102")
        cn_i = next(i for i, r in enumerate(r3) if r["voucher_type"] == "Credit Note")
        adj = client.post(
            f"/api/adjust-reco/{rid3}",
            json={"adjustments": [{"cn_row_idx": cn_i, "target_row_idx": inv102_i}]},
        )
        self.assertEqual(adj.status_code, 200, adj.text)
        adj_sheet = adj.json()["reco_sheet"]
        self.assertEqual(adj_sheet["variance_check"], 0.0)
        self.assertAlmostEqual(adj_sheet["totals"]["offset"], 0.0, places=2)
        self.assertAlmostEqual(adj_sheet["rows"][inv102_i]["offset"], -300.0, places=2)
        self.assertAlmostEqual(adj_sheet["rows"][cn_i]["offset"], 300.0, places=2)
        self.assertAlmostEqual(adj_sheet["action_grand_total"], 0.0, places=2)

        # Verify ID columns start from 1 on both sides & regenerated Excel/CSV reflect Offset (col 21) & TOTAL
        self.assertEqual([r.get("our_id") for r in adj_sheet["rows"]], [1, 2, 3])
        self.assertEqual([r.get("ven_id") for r in adj_sheet["rows"]], [1, None, None])

        xlsx_resp = client.get(f"/api/export/{rid3}")
        self.assertEqual(xlsx_resp.status_code, 200)
        import io, openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_resp.content), data_only=True)
        ws = wb["Reco"]
        self.assertEqual(ws.cell(row=3, column=4).value, "ID")
        self.assertEqual(ws.cell(row=3, column=10).value, "ID")
        self.assertEqual(ws.cell(row=4, column=4).value, 1)
        self.assertEqual(ws.cell(row=4, column=10).value, 1)
        # Row 4.. are data rows; col 21 is Offset
        offsets = [ws.cell(row=r, column=21).value for r in range(4, ws.max_row)]
        self.assertIn(-300.0, offsets)
        self.assertIn(300.0, offsets)
        self.assertAlmostEqual(float(ws.cell(row=ws.max_row, column=21).value or 0.0), 0.0, places=2)

        csv_resp = client.get(f"/api/export-reco-csv/{rid3}")
        self.assertEqual(csv_resp.status_code, 200)
        self.assertIn("Total", csv_resp.text)

    def test_fuzzy_vendor_doc_type_credit_and_reversal(self) -> None:
        from backend.parsers import parse_vendor_file

        ven_bytes = "\n".join(
            [
                "Date,Vch Type,Vch No.,Reference,Debit,Credit",
                "01-Oct-25,Invoice,INV-1,INV-1,1000.00,0.00",
                "02-Oct-25,Credit,CR-1,INV-1,0.00,200.00",
                "03-Oct-25,reversal,REV-1,INV-1,0.00,100.00",
                "04-Oct-25,Credt Note,CN-1,INV-1,0.00,50.00",
                "05-Oct-25,Receipt,REC-1,REC-1,0.00,650.00",
            ]
        ).encode("utf-8")

        parsed = parse_vendor_file(ven_bytes, "fuzzy_vtypes.csv")
        cats = {e["vch_type"]: e["category"] for e in parsed["entries"]}
        self.assertEqual(cats["Invoice"], "Invoice")
        self.assertEqual(cats["Credit"], "Credit/TDS Note")
        self.assertEqual(cats["reversal"], "Credit/TDS Note")
        self.assertEqual(cats["Credt Note"], "Credit/TDS Note")
        self.assertEqual(cats["Receipt"], "Payment")

    def test_tally_vs_vendor_without_sap_and_missing_our_books_error(self) -> None:
        import json

        # Our Tally ledger (AP perspective: Credit=Purchase/Invoice, Debit=Payment)
        our_tally = "\n".join(
            [
                "Date,Vch Type,Vch No.,Reference,Particulars,Debit,Credit",
                "01-Oct-25,Purchase,PUR-1,INV-501,Vendor A,0.00,1000.00",
                "05-Oct-25,Payment,PAY-1,INV-501,Bank HDFC,1000.00,0.00",
            ]
        ).encode("utf-8")

        # Vendor Statement (AR perspective: Debit=Sales/Invoice, Credit=Receipt)
        ven_stmt = "\n".join(
            [
                "Date,Vch Type,Vch No.,Reference,Particulars,Debit,Credit",
                "01-Oct-25,Sales,INV-501,INV-501,Buyer Co,1000.00,0.00",
                "05-Oct-25,Receipt,REC-1,REC-1,Bank,0.00,1000.00",
            ]
        ).encode("utf-8")

        client = TestClient(app)

        # 1) Missing both SAP and Dynamic/Tally -> clear 400 error
        bad = client.post(
            "/api/reconcile",
            files=[("vendor_file", ("ven.csv", ven_stmt, "text/csv"))],
            data={"config_json": "{}"},
        )
        self.assertEqual(bad.status_code, 400)
        self.assertIn("Our Books", bad.json()["detail"])

        # 2) Validate Our Tally in dynamic slot
        val = client.post(
            "/api/validate-file",
            files=[("file", ("our_tally.csv", our_tally, "text/csv"))],
            data={"role": "dynamic", "config_json": "{}"},
        )
        self.assertEqual(val.status_code, 200, val.text)
        self.assertEqual(val.json()["details"]["source_type"], "Tally")

        # 3) Reconcile Our Tally vs Vendor with NO SAP file
        resp = client.post(
            "/api/reconcile",
            files=[
                ("dynamic_file", ("our_tally.csv", our_tally, "text/csv")),
                ("vendor_file", ("ven.csv", ven_stmt, "text/csv")),
            ],
            data={"config_json": json.dumps({"vendor_sign_mode": "vendor_ar"})},
        )
        self.assertEqual(resp.status_code, 200, resp.text)
        body = resp.json()
        self.assertFalse(body["preflight"]["sap_check"]["present"])
        self.assertEqual(body["preflight"]["dynamic_check"]["source_type"], "Tally")
        self.assertEqual(body["reco_sheet"]["variance_check"], 0.0)
        self.assertEqual(body["reco_summary"]["unexplained_variance"], 0.0)

    def test_tally_by_to_billwise_csv_in_sap_and_dynamic_slots(self) -> None:
        tally_csv = "\n".join(
            [
                "Play Panda,,,,,,,",
                "1-Apr-26 to 31-Mar-27,,,,,,,",
                "Date,Particulars,,invoice no,Vch Type,Vch No.,Debit,Credit",
                "2026-04-01,By,Opening Balance,,,,,177985",
                "2026-04-01,By,GST Purchase @18%,,Purchase,PUR/0006/26-27,,1510",
                ",,New Ref,2/26-27,,1510,Cr,",
                "2026-07-23,To,SBI bank A/c # 43052996293,,Payment,1154,70845,",
                ",,Agst Ref,2315/25-26,,16959,Dr,",
                "112753,,,,,,,377380",
                ",To,Closing Balance,264627,,,,",
                "377380,,,,,,,377380",
            ]
        ).encode("utf-8")

        client = TestClient(app)

        # Accepted in SAP/Tally slot
        r_sap = client.post(
            "/api/validate-file",
            files=[("file", ("tally.csv", tally_csv, "text/csv"))],
            data={"role": "sap", "config_json": "{}"},
        )
        self.assertEqual(r_sap.status_code, 200, r_sap.text)
        self.assertIn("2 active", r_sap.json()["summary"])

        # Accepted in Tally/Dynamics slot with bill-wise invoice no extracted
        r_dyn = client.post(
            "/api/validate-file",
            files=[("file", ("tally.csv", tally_csv, "text/csv"))],
            data={"role": "dynamic", "config_json": "{}"},
        )
        self.assertEqual(r_dyn.status_code, 200, r_dyn.text)
        self.assertEqual(r_dyn.json()["details"]["source_type"], "Tally")

        from backend.parsers import parse_our_tally_file
        parsed = parse_our_tally_file(tally_csv, "tally.csv")
        self.assertEqual(parsed["count"], 2)
        self.assertEqual(parsed["entries"][0]["ext_ref"], "2/26-27")
        self.assertEqual(parsed["entries"][0]["text"], "GST Purchase @18%")
        self.assertEqual(parsed["entries"][1]["net_amount"], 70845.0)
        self.assertEqual(parsed["entries"][1]["ext_ref"], "2315/25-26")

        # Unified /api/inspect-file works for SAP, Dynamic/Tally, and Vendor
        ins_sap = client.post(
            "/api/inspect-file",
            files=[("file", ("sap.xlsx", self.sap_xlsx, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))],
            data={"role": "sap"},
        )
        self.assertEqual(ins_sap.status_code, 200, ins_sap.text)
        self.assertEqual(ins_sap.json()["source_type"], "SAP")
        self.assertIn("doc_type_breakdown", ins_sap.json())

        ins_dyn = client.post(
            "/api/inspect-file",
            files=[("file", ("dyn.xlsx", self.dyn_xlsx, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))],
            data={"role": "dynamic"},
        )
        self.assertEqual(ins_dyn.status_code, 200, ins_dyn.text)
        self.assertEqual(ins_dyn.json()["source_type"], "Dynamics")
        self.assertIsNotNone(ins_dyn.json()["column_map"]["vch_no"])

        ins_tally = client.post(
            "/api/inspect-file",
            files=[("file", ("tally.csv", tally_csv, "text/csv"))],
            data={"role": "sap"},
        )
        self.assertEqual(ins_tally.status_code, 200, ins_tally.text)
        self.assertEqual(ins_tally.json()["source_type"], "Tally")
        self.assertEqual(ins_tally.json()["column_map"]["ref"], 3)

    def test_individual_payment_entries_use_sap_posting_date(self) -> None:
        # Sep-25 has NO difference (two SAP payments = 3000, two Vendor receipts = 3000) -> stays monthly "Sep-25".
        # Oct-25 HAS a difference (SAP 4500 vs Vendor 3500) -> expands individual-wise using SAP Posting Date.
        sap_csv = "\n".join(
            [
                "Document Type,Document Number,Posting Date,Reference,Document Date,Amount in Local Currency,Withholding Tax Amt",
                "RE,1001,01-Sep-25,INV-1,9/1/2025,-8000.00,0",
                "KZ,2001,05-Sep-25,PAY-S1,9/5/2025,1200.00,0",
                "KZ,2002,20-Sep-25,PAY-S2,9/20/2025,1800.00,0",
                "KZ,3001,10-Oct-25,PAY-A,09/28/2025,1000.00,0",
                "KZ,3002,10-Oct-25,PAY-B,10/10/2025,2000.00,0",
                "KZ,3003,18-Oct-25,PAY-C,10/18/2025,1500.00,0",
            ]
        ).encode("utf-8")
        ven_csv = "\n".join(
            [
                "Date,Vch Type,Vch No.,Reference,Debit,Credit",
                "01-Sep-25,Sales,INV-1,INV-1,8000.00,0.00",
                "06-Sep-25,Receipt,RCPT-S1,RCPT-S1,0.00,1200.00",
                "21-Sep-25,Receipt,RCPT-S2,RCPT-S2,0.00,1800.00",
                "11-Oct-25,Receipt,RCPT-1,RCPT-1,0.00,1000.00",
                "12-Oct-25,Receipt,RCPT-2,RCPT-2,0.00,2000.00",
                "20-Oct-25,Receipt,RCPT-3,RCPT-3,0.00,500.00",
            ]
        ).encode("utf-8")

        sap = parse_sap_file(sap_csv, "sap.csv")
        comb = combine_our_books(sap, None)
        ven = parse_vendor_file(ven_csv, "ven.csv", our_invoice_ref_keys={"INV1"})
        rs = build_reco_statement(comb, ven)

        self.assertEqual(rs["variance_check"], 0.0)
        pay_rows = [r for r in rs["rows"] if r["voucher_type"] == "Payment"]
        self.assertEqual(len(pay_rows), 5)
        self.assertEqual(
            [r["invoice_no"] for r in pay_rows],
            ["Sep-25", "10-Oct-25 | 3001", "10-Oct-25 | 3002", "18-Oct-25 | 3003", "20-Oct-25 | RCPT-3"],
        )
        # Sep-25 stayed monthly with 0 diff; Oct-25 expanded individually by Posting Date
        self.assertEqual(pay_rows[0]["our_pay"], -3000.0)
        self.assertEqual(pay_rows[0]["ven_pay"], -3000.0)
        self.assertEqual(pay_rows[0]["diff_net"], 0.0)
        self.assertEqual(pay_rows[1]["diff_net"], 0.0)
        self.assertEqual(pay_rows[2]["diff_net"], 0.0)
        self.assertEqual(pay_rows[3]["our_pay"], -1500.0)
        self.assertEqual(pay_rows[3]["ven_pay"], 0.0)
        self.assertEqual(pay_rows[4]["our_pay"], 0.0)
        self.assertEqual(pay_rows[4]["ven_pay"], -500.0)

    def test_zoho_amount_payments_vendor_statement_format(self) -> None:
        # Matches statements with Account Summary header, "Amount" + "Payments" columns,
        # Excel serial dates, HTML <div> in Details, negative Credit note & TDS reversal,
        # Opening Balance in Document type, and "Balance Due" footer.
        ven_xlsx = _to_xlsx_bytes(
            {
                "Sheet1": [
                    ["Vendor Statement From 01/04/2024 To 26/11/2026"],
                    ["", "", "Account Summary"],
                    ["Opening Balance", "₹ 210.00"],
                    ["Billed Amount", "₹ 10,51,840.00"],
                    ["Amount Paid", "₹ 10,52,050.00"],
                    ["Balance Due", "₹ 0.00"],
                    [],
                    ["Date", "Document type", "Details", "Amount", "Payments", "Balance", "TYPE", "invoice no."],
                    ["", "Opening Balance", "", 210, "", 210, "", ""],
                    ["28/06/2024", "Invoice", "PO-00344<div>PSI-04-2425-0029 - due on 28/06/2024</div>", 1816976, "", 1817186, "INVOICE", "PSI-04-2425-0029"],
                    ["28/06/2024", "TDS", "Bill Number - PSI-04-2425-0029", "", 36340, 1780846, "TDS", ""],
                    [45514, "Payment", "VPY-01623\n₹210.00 for payment of PSI-02-2324-0747", "", 1000000, 780846, "PAYMENT", ""],
                    ["19/02/2025", "Credit note", "PSM-09-2425-0037\n₹7,51,859.00 for payment of PSI-04-2425-0029", -765136, "", 15710, "CR NOTE", ""],
                    ["19/02/2025", "TDS", "Debit Note Number - PSM-09-2425-0037", "", -13277, 28987, "TDS", ""],
                    ["", "", "", "", "Balance Due", "₹ 28,987.00", "", ""],
                ]
            }
        )

        parsed = parse_vendor_file(ven_xlsx, "zoho_vendor.xlsx")
        self.assertEqual(parsed["summary"]["count"], 5)
        self.assertEqual(parsed["sign_mode"], "vendor_ar")
        self.assertAlmostEqual(parsed["summary"]["opening_balance"], -210.0, places=2)
        self.assertTrue(parsed["summary"]["balance_check_ok"])
        self.assertAlmostEqual(parsed["summary"]["closing_balance_reported"], 28987.0, places=2)

        cats = [e["category"] for e in parsed["entries"]]
        self.assertEqual(cats, ["Invoice", "TDS Journal", "Payment", "Credit/TDS Note", "TDS Journal"])
        self.assertEqual(parsed["entries"][0]["vch_no"], "PSI-04-2425-0029")
        self.assertNotIn("<div>", parsed["entries"][0]["particulars"])
        self.assertEqual(parsed["entries"][2]["date"], "2024-08-10")  # Excel serial 45514

    def test_dynamics_customer_ledger_and_zoho_vendor_reconciliation(self) -> None:
        # Dynamics Customer Ledger Entries: uses Customer No./Customer Name, Document No. (no External Document No.),
        # and positive AR Invoice amounts, matched against a Zoho-style Vendor Statement.
        dyn_xlsx = _to_xlsx_bytes(
            {
                "Sheet1": [
                    ["Posting Date", "Document Date", "Document Type", "Document No.", "Customer No.", "Customer Name", "Description", "Original Amount", "Amount", "Remaining Amount"],
                    ["28-06-24", "28-06-24", "Invoice", "PSI-04-2425-0029", "C00122", "HOABL Impactum Land Private Limited", "Invoice SI-04-2425-0027", "1,816,976.00", "1,816,976.00", "1,816,976.00"],
                    ["28-06-24", "28-06-24", "Invoice", "PSI-04-2425-0706", "C00122", "HOABL Impactum Land Private Limited", "Invoice SI-04-2425-0680", "64,321.00", "64,321.00", "64,321.00"],
                    ["31-07-24", "31-07-24", "Invoice", "PSI-07-2425-0517", "C00122", "HOABL Impactum Land Private Limited", "Invoice SI-07-2425-0501", "68,440.00", "68,440.00", "68,440.00"],
                    ["31-07-24", "31-07-24", "Invoice", "PSI-07-2425-0577", "C00122", "HOABL Impactum Land Private Limited", "Invoice SI-07-2425-0560", "47,200.00", "47,200.00", "47,200.00"],
                ]
            }
        )
        ven_xlsx = _to_xlsx_bytes(
            {
                "Sheet1": [
                    ["Vendor Statement From 01/04/2024 To 31/03/2025"],
                    ["Date", "Document type", "Details", "Amount", "Payments", "Balance", "TYPE", "invoice no."],
                    ["28/06/2024", "Invoice", "PO-00344<div>PSI-04-2425-0029</div>", 1816976, "", 1816976, "INVOICE", "PSI-04-2425-0029"],
                    ["28/06/2024", "Invoice", "PSI-04-2425-0706", 64321, "", 1881297, "INVOICE", "PSI-04-2425-0706"],
                    ["31/07/2024", "Invoice", "PSI-07-2425-0517", 68440, "", 1949737, "INVOICE", "PSI-07-2425-0517"],
                    ["31/07/2024", "Invoice", "PSI-07-2425-0577", 47200, "", 1996937, "INVOICE", "PSI-07-2425-0577"],
                    ["10/08/2024", "Payment", "VPY-01623", "", 1000000, 996937, "PAYMENT", ""],
                    ["19/02/2025", "Credit note", "PSM-09-2425-0037", -765136, "", 231801, "CR NOTE", ""],
                    ["", "", "", "", "Balance Due", "₹ 2,31,801.00", "", ""],
                ]
            }
        )

        dyn = parse_dynamic_file(dyn_xlsx, "vendor_customer_ledger.xlsx")
        self.assertEqual(len(dyn["entries"]), 4)
        self.assertEqual(dyn["entries"][0]["vendor_name"], "HOABL Impactum Land Private Limited")
        self.assertEqual(dyn["entries"][0]["ext_ref_key"], "PSI0424250029")
        self.assertEqual(dyn["entries"][0]["net_amount"], -1816976.0)

        keys = {e["ext_ref_key"] for e in dyn["entries"] if e.get("ext_ref_key")}
        ven = parse_vendor_file(ven_xlsx, "hoabl_zoho.xlsx", our_invoice_ref_keys=keys)
        our = combine_our_books(None, dyn)
        reco = reconcile_ledgers(our, ven)

        self.assertEqual(reco["summary"]["status_counts"].get("Matched"), 4)
        self.assertEqual(reco["summary"]["unexplained_variance"], 0.0)

        rs = build_reco_statement(our, ven)
        self.assertEqual(rs["variance_check"], 0.0)

    def test_raw_6col_zoho_hoabl_vendor_statement_and_ui_slot(self):
        # Dynamics Customer Ledger (Anika Industries / Seller books)
        dyn_xlsx = _to_xlsx_bytes(
            {
                "Sheet1": [
                    [
                        "Posting Date", "Document Date", "Document Type", "Document No.",
                        "Customer No.", "Customer Name", "Description", "Original Amount", "Amount",
                    ],
                    [
                        "28-06-24", "28-06-24", "Invoice", "PSI-04-2425-0029",
                        "C00122", "HOABL Impactum Land Private Limited", "Invoice PSI-04-2425-0029",
                        1816976.0, 1816976.0,
                    ],
                    [
                        "08-10-24", "08-10-24", "Payment", "PAY-001",
                        "C00122", "HOABL Impactum Land Private Limited", "Bank Receipt",
                        -1780636.0, -1780636.0,
                    ],
                    [
                        "28-06-24", "28-06-24", "Credit Memo", "TDS-001",
                        "C00122", "HOABL Impactum Land Private Limited", "TDS on PSI-04-2425-0029",
                        -36340.0, -36340.0,
                    ],
                    [
                        "19-02-25", "19-02-25", "Credit Memo", "PSM-09-2425-0037",
                        "C00122", "HOABL Impactum Land Private Limited", "Credit Note",
                        -765136.0, -765136.0,
                    ],
                    [
                        "19-02-25", "19-02-25", "", "TDS-REV-001",
                        "C00122", "HOABL Impactum Land Private Limited", "TDS Reversal PSM-09-2425-0037",
                        13277.0, 13277.0,
                    ],
                    [
                        "20-02-25", "20-02-25", "Invoice", "PSI-02-2425-0999",
                        "C00122", "HOABL Impactum Land Private Limited", "Invoice PSI-02-2425-0999",
                        1000000.0, 1000000.0,
                    ],
                ]
            }
        )

        # Raw 6-column Zoho Books Vendor Statement (NO manual TYPE / invoice no. columns)
        ven_xlsx = _to_xlsx_bytes(
            {
                "vendor_statement": [
                    ["HOABL Impactum Lands\nAnika Industries Private Limited\nVendor Statement", None, None, None, None, None],
                    ["", "", "Account Summary", "", "", ""],
                    ["Opening Balance", "₹ 210.00", None, None, None, None],
                    ["Billed Amount", "₹ 20,51,840.00", None, None, None, None],
                    ["Amount Paid", "₹ 18,03,699.00", None, None, None, None],
                    ["Balance Due", "₹ 2,48,351.00", None, None, None, None],
                    [None, None, None, None, None, None],
                    ["Date", "Transactions", "Details", "Amount", "Payments", "Balance"],
                    ["", "Opening Balance", "", 210, "", 210],
                    ["28/06/2024", "Bill", "PO-00344<div>PSI-04-2425-0029 - due on 28/06/2024</div>\n", 1816976, None, 1817186],
                    ["28/06/2024", "Tax Withheld", "Bill Number - PSI-04-2425-0029", None, 36340, 1780846],
                    ["08/10/2024", "Payment Made", "VPY-01623\n₹17,80,636.00 for payment of PSI-04-2425-0029", None, 1780636, 210],
                    ["19/02/2025", "Credits", "PSM-09-2425-0037\n₹7,51,859.00 for payment of PSI-04-2425-0029", -765136, None, -764926],
                    ["19/02/2025", "Tax Withheld", "Debit Note Number - PSM-09-2425-0037", None, -13277, -751649],
                    ["20/02/2025", "Bill", "PSI-02-2425-0999 - due on 20/02/2025\n", 1000000, None, 248351],
                    ["", "", "", "", "Balance Due", "₹ 2,48,351.00"],
                ]
            }
        )

        dyn = parse_dynamic_file(dyn_xlsx, "vendor_anika.xlsx")
        keys = {e["ext_ref_key"] for e in dyn["entries"] if e.get("ext_ref_key")}
        ven = parse_vendor_file(ven_xlsx, "P002_HOABL.xlsx", our_invoice_ref_keys=keys)

        self.assertTrue(ven["summary"]["balance_check_ok"])
        self.assertEqual(ven["summary"]["opening_balance"], -210.0)
        cats = {e["vch_type"]: e["category"] for e in ven["entries"]}
        self.assertEqual(cats["Bill"], "Invoice")
        self.assertEqual(cats["Tax Withheld"], "TDS Journal")
        self.assertEqual(cats["Payment Made"], "Payment")
        self.assertEqual(cats["Credits"], "Credit/TDS Note")
        bill_entry = next(e for e in ven["entries"] if e["vch_type"] == "Bill")
        self.assertEqual(bill_entry["primary_ref"], "PSI-04-2425-0029")

        our = combine_our_books(None, dyn)
        reco = reconcile_ledgers(our, ven)
        self.assertEqual(reco["summary"]["unexplained_variance"], 0.0)
        rs = build_reco_statement(our, ven)
        self.assertEqual(rs["variance_check"], 0.0)

        # Verify dedicated Zoho UI upload slot exists in static/index.html without HOABL branding
        with open("static/index.html", "r", encoding="utf-8") as fh:
            html = fh.read()
        self.assertIn('id="dzZoho"', html)
        self.assertIn('id="fileZoho"', html)
        self.assertIn('setupDropzone("zoho")', html)
        self.assertIn("Your Books &bull; Zoho", html)
        self.assertNotIn("hoabl", html.lower())

    def test_zoho_as_our_books_and_customer_ledger_as_vendor_api(self):
        client = TestClient(app)

        zoho_our_xlsx = _to_xlsx_bytes(
            {
                "Statement": [
                    ["Vendor Statement", None, None, None, None, None],
                    ["Date", "Transactions", "Details", "Amount", "Payments", "Balance"],
                    ["28/06/2024", "Bill", "PO-00344<div>PSI-04-2425-0029 - due on 28/06/2024</div>\n", 1816976, None, 1816976],
                    ["28/06/2024", "Tax Withheld", "Bill Number - PSI-04-2425-0029", None, 36340, 1780636],
                    ["08/10/2024", "Payment Made", "VPY-01623\n₹17,80,636.00 for payment of PSI-04-2425-0029", None, 1780636, 0],
                    ["20/02/2025", "Bill", "PSI-02-2425-0999 - due on 20/02/2025\n", 100000, None, 100000],
                ]
            }
        )
        cust_ledger_xlsx = _to_xlsx_bytes(
            {
                "Customer Ledger": [
                    ["Posting Date", "Document Date", "Document Type", "Document No.", "Customer No.", "Customer Name", "Description", "Original Amount", "Amount", "Remaining Amount"],
                    ["28-06-24", "28-06-24", "Invoice", "PSI-04-2425-0029", "C00122", "Customer A", "Invoice SI-04-0029", 1816976, 1816976, 0],
                    ["08-10-24", "08-10-24", "Payment", "VPY-01623", "C00122", "Customer A", "Payment against PSI-04-2425-0029", -1780636, -1780636, 0],
                    ["21-02-25", "21-02-25", "Invoice", "PSI-02-2425-0888", "C00122", "Customer A", "Extra vendor invoice", 50000, 50000, 50000],
                ]
            }
        )

        # Validate Zoho in Our Books role and Customer Ledger in Vendor role
        r_zoho = client.post(
            "/api/validate-file",
            data={"role": "zoho", "config_json": "{}"},
            files=[("file", ("zoho_books.xlsx", zoho_our_xlsx, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))],
        )
        self.assertEqual(r_zoho.status_code, 200, r_zoho.text)
        self.assertTrue(r_zoho.json()["valid"])
        self.assertEqual(r_zoho.json()["role"], "zoho")

        r_ven = client.post(
            "/api/validate-file",
            data={"role": "vendor", "config_json": "{}"},
            files=[("file", ("vendor_customer_ledger.xlsx", cust_ledger_xlsx, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))],
        )
        self.assertEqual(r_ven.status_code, 200, r_ven.text)
        self.assertTrue(r_ven.json()["valid"])
        self.assertEqual(r_ven.json()["role"], "vendor")

        # Preflight and Reconcile with zoho_file as Our Books and vendor_file as Party Books
        r_pf = client.post(
            "/api/preflight",
            data={"config_json": "{}"},
            files={
                "zoho_file": ("zoho_books.xlsx", zoho_our_xlsx, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                "vendor_file": ("vendor_customer_ledger.xlsx", cust_ledger_xlsx, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
            },
        )
        self.assertEqual(r_pf.status_code, 200, r_pf.text)
        pf = r_pf.json()
        self.assertTrue(pf["ready_to_reconcile"])
        self.assertTrue(pf["zoho_check"]["present"])
        self.assertEqual(pf["zoho_check"]["count"], 4)

        r_rec = client.post(
            "/api/reconcile",
            data={"config_json": "{}"},
            files={
                "zoho_file": ("zoho_books.xlsx", zoho_our_xlsx, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                "vendor_file": ("vendor_customer_ledger.xlsx", cust_ledger_xlsx, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
            },
        )
        self.assertEqual(r_rec.status_code, 200, r_rec.text)
        rec = r_rec.json()
        self.assertEqual(rec["reco_summary"]["unexplained_variance"], 0.0)
        self.assertEqual(rec["reco_sheet"]["variance_check"], 0.0)
        self.assertTrue(all(e["source"] == "Zoho" for e in rec["combined_entries"]))
        self.assertEqual(rec["reco_summary"]["status_counts"].get("Only in Our Books"), 1)
        self.assertEqual(rec["reco_summary"]["status_counts"].get("Only in Vendor Books"), 1)


if __name__ == "__main__":
    unittest.main()
