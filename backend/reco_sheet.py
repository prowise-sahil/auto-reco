"""Builds the standardized 31-column Statement Reconciliation Matrix matching the Reco.csv format."""

from __future__ import annotations

import csv
import datetime as dt
import io
from typing import Any

from rapidfuzz import fuzz

from .utils import normalize_ref_key, parse_single_date


ACTION_COLUMNS = [
    "Invoice to be recorded in Anika",
    "Invoice to be recorded in Vendor",
    "Payment to be recorded in Vendor",
    "Invoice excess booked in Anika",
    "TDS to be booked in anika",
    "TDS to be booked in vendor",
    "Invoice less booked in Anika",
    "Credit note to be recoreded in vendor",
    "Aditional entry in anika",
    "Aditional entry in vendor",
    "Payment to be recoreded in anika",
    "Credit note to be recoreded in Anika",
]


def _month_label(date_str: str) -> str:
    d = parse_single_date(date_str)
    if not d:
        return "Undated"
    return d.strftime("%b-%y")


def _month_date_key(label: str) -> tuple[int, int, int]:
    if not label or label == "Undated":
        return (9999, 12, 0)
    try:
        d = dt.datetime.strptime(label, "%b-%y").date()
        return (d.year, d.month, 0)
    except ValueError:
        return (9999, 11, 0)


def _date_label(date_str: str) -> str:
    d = parse_single_date(date_str)
    if not d:
        return "Undated"
    return d.strftime("%d-%b-%y")


def _payment_label(date_str: str, doc_no: str) -> str:
    d_lbl = _date_label(date_str)
    doc = (doc_no or "").strip()
    if d_lbl != "Undated" and doc:
        return f"{d_lbl} | {doc}"
    return doc or d_lbl


def _date_sort_key(date_str: str) -> tuple[int, int, int]:
    d = parse_single_date(date_str)
    if not d:
        return (9999, 12, 31)
    return (d.year, d.month, d.day)


def _derive_initials(name: str, fallback: str) -> str:
    cleaned = "".join(ch if ch.isalnum() or ch.isspace() else " " for ch in (name or ""))
    words = [w for w in cleaned.split() if w]
    if not words:
        return fallback
    # Strip trailing location code tokens like "09"
    words = [w for w in words if not w.isdigit()]
    if len(words) >= 2:
        return "".join(w[0].upper() for w in words[:5])
    return words[0][:8].upper()


def build_reco_statement(
    combined_books: dict[str, Any],
    vendor_parsed: dict[str, Any],
    roundoff_tolerance: float = 5.0,
    enable_fuzzy_ref: bool = True,
    our_label: str | None = None,
    vendor_label: str | None = None,
    payment_date_tolerance_days: int = 15,
) -> dict[str, Any]:
    """
    Build the exact 31-column Reconciliation Sheet:
    - Particulars: Type, Voucher Type, Invoice No.
    - As Per <Our>: Invoice Value, Payment, Credit note, TDS With Held, Net Amount
    - As per <Vendor>: Invoice Value, Payments, Credit note, TDS With Held, Net Amount
    - Difference: Invoice Value, Payments, Credit note, TDS With Held, Net Amount
    - Offset: Cross-row / TDS timing offset (sums to 0.00)
    - Reco: 12 exact action-bucket columns summing to Diff Net Amount
    """
    v_meta = vendor_parsed["metadata"]
    resolved_our_label = (our_label or "").strip() or _derive_initials(v_meta.get("party_name", ""), "AIPL")
    resolved_ven_label = (vendor_label or "").strip() or _derive_initials(
        v_meta.get("vendor_name", "")
        or (combined_books["summary"]["vendor_names"][0] if combined_books["summary"]["vendor_names"] else ""),
        "VENDOR",
    )

    our_entries = list(combined_books["entries"])
    ven_entries = list(vendor_parsed["entries"])

    # Separate Our entries by category
    our_invoices = [e for e in our_entries if e["category"] == "Invoice"]
    our_notes = [e for e in our_entries if e["category"] == "Credit/TDS Note"]
    our_payments = [e for e in our_entries if e["category"] == "Payment"]

    # Separate Vendor entries by category
    ven_invoices = [e for e in ven_entries if e["category"] == "Invoice"]
    ven_tds_journals = [e for e in ven_entries if e["category"] == "TDS Journal"]
    ven_notes = [e for e in ven_entries if e["category"] == "Credit/TDS Note"]
    ven_payments = [e for e in ven_entries if e["category"] == "Payment"]

    # Pre-link Vendor TDS Journals & Credit Notes that reference a Vendor Invoice
    ven_inv_by_key: dict[str, list[dict[str, Any]]] = {}
    for vi in ven_invoices:
        rk = vi.get("primary_ref_key") or vi.get("vch_no_key") or ""
        if rk:
            ven_inv_by_key.setdefault(rk, []).append(vi)

    def _find_ven_inv_for_item(item: dict[str, Any]) -> dict[str, Any] | None:
        for k_field in ("ref_key", "alt_ref_key", "vch_no_key"):
            k = item.get(k_field) or ""
            if k and k in ven_inv_by_key:
                return ven_inv_by_key[k][0]
        for tok in item.get("tokens", []):
            tk = normalize_ref_key(tok)
            if tk in ven_inv_by_key:
                return ven_inv_by_key[tk][0]
        return None

    linked_tds_by_ven_inv: dict[str, list[dict[str, Any]]] = {}
    unlinked_ven_tds_journals: list[dict[str, Any]] = []
    for tj in ven_tds_journals:
        hit = _find_ven_inv_for_item(tj)
        if hit is not None:
            linked_tds_by_ven_inv.setdefault(hit["id"], []).append(tj)
        else:
            unlinked_ven_tds_journals.append(tj)

    linked_cn_by_ven_inv: dict[str, list[dict[str, Any]]] = {}
    unlinked_ven_notes: list[dict[str, Any]] = []
    for vn in ven_notes:
        hit = _find_ven_inv_for_item(vn)
        if hit is not None:
            linked_cn_by_ven_inv.setdefault(hit["id"], []).append(vn)
        else:
            unlinked_ven_notes.append(vn)

    # Match Our Invoices to Vendor Invoices (1 row per Invoice)
    used_ven_inv: set[str] = set()
    rows: list[dict[str, Any]] = []

    def _new_row(
        src_type: str,
        vch_type: str,
        inv_no: str,
        our_inv: float = 0.0,
        our_pay: float = 0.0,
        our_cn: float = 0.0,
        our_tds: float = 0.0,
        our_net: float = 0.0,
        ven_inv: float = 0.0,
        ven_pay: float = 0.0,
        ven_cn: float = 0.0,
        ven_tds: float = 0.0,
        ven_net: float = 0.0,
        meta: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        return {
            "type": src_type,
            "voucher_type": vch_type,
            "invoice_no": inv_no,
            "our_inv": round(our_inv, 2),
            "our_pay": round(our_pay, 2),
            "our_cn": round(our_cn, 2),
            "our_tds": round(our_tds, 2),
            "our_net": round(our_net, 2),
            "ven_inv": round(ven_inv, 2),
            "ven_pay": round(ven_pay, 2),
            "ven_cn": round(ven_cn, 2),
            "ven_tds": round(ven_tds, 2),
            "ven_net": round(ven_net, 2),
            "diff_inv": round(our_inv - ven_inv, 2),
            "diff_pay": round(our_pay - ven_pay, 2),
            "diff_cn": round(our_cn - ven_cn, 2),
            "diff_tds": round(our_tds - ven_tds, 2),
            "diff_net": round(our_net - ven_net, 2),
            "offset": 0.0,
            "actions": {col: 0.0 for col in ACTION_COLUMNS},
            "_meta": meta or {},
        }

    # Optional Vendor Opening Balance row if present
    ven_opening = vendor_parsed["summary"].get("opening_balance", 0.0)
    if abs(ven_opening) > 0.005:
        # In statement perspective, payable is +
        ven_open_stmt = round(-ven_opening, 2)
        rows.append(
            _new_row(
                "Vendor",
                "Opening",
                "Opening Bal",
                ven_inv=ven_open_stmt if ven_open_stmt > 0 else 0.0,
                ven_pay=ven_open_stmt if ven_open_stmt < 0 else 0.0,
                ven_net=ven_open_stmt,
                meta={"kind": "opening"},
            )
        )

    def _ven_invoice_amounts(v_list: list[dict[str, Any]]) -> tuple[float, float, float, float]:
        # v["net_amount"] already includes inline_cn adjustment (+inline_cn), so gross invoice = -v["net_amount"] + inline_cn
        v_inline_cn = round(sum(v.get("inline_cn", 0.0) for v in v_list), 2)
        v_inv_val = round(sum(-v["net_amount"] for v in v_list) + v_inline_cn, 2)
        v_cn_val = round(
            sum(-cn["net_amount"] for v in v_list for cn in linked_cn_by_ven_inv.get(v["id"], [])) - v_inline_cn,
            2,
        )
        v_inline_tds = round(sum(v.get("inline_tds", 0.0) for v in v_list), 2)
        # Preserve signed TDS Journal net_amount: Cr deduction (+net_amount) subtracts TDS, Dr reversal (-net_amount) adds back
        v_journal_tds = round(
            sum(tj["net_amount"] for v in v_list for tj in linked_tds_by_ven_inv.get(v["id"], [])),
            2,
        )
        v_tds_val = round(-(v_inline_tds + v_journal_tds), 2)
        # Tally detailed invoices already have inline_tds subtracted in v["net_amount"];
        # separate Journal TDS & Credit Notes must be applied to Debit to get Net.
        v_net_val = round(v_inv_val + v_cn_val - v_journal_tds, 2)
        return v_inv_val, v_cn_val, v_tds_val, v_net_val

    def _trailing_digits(s: str) -> str:
        digits = "".join(ch for ch in s if ch.isdigit())
        return digits[-4:] if len(digits) >= 3 else digits

    # Pass 1: Exact normalized reference match across all invoices first
    matched_by_our_id: dict[str, list[dict[str, Any]]] = {}
    for oi in our_invoices:
        rk = oi.get("ext_ref_key") or ""
        if rk and rk in ven_inv_by_key:
            hits = [v for v in ven_inv_by_key[rk] if v["id"] not in used_ven_inv]
            if hits:
                matched_by_our_id[oi["id"]] = hits
                for v in hits:
                    used_ven_inv.add(v["id"])

    # Pass 2: Safe fuzzy reference match only on remaining unmatched invoices
    if enable_fuzzy_ref:
        ven_by_tail: dict[str, list[tuple[int, dict[str, Any]]]] = {}
        ven_no_tail: list[tuple[int, dict[str, Any]]] = []
        for idx, vi in enumerate(ven_invoices):
            if vi["id"] in used_ven_inv or not vi.get("primary_ref_key"):
                continue
            v_tail = _trailing_digits(vi.get("primary_ref", "") or vi["primary_ref_key"])
            if v_tail:
                ven_by_tail.setdefault(v_tail, []).append((idx, vi))
            else:
                ven_no_tail.append((idx, vi))

        for oi in our_invoices:
            if oi["id"] in matched_by_our_id:
                continue
            rk = oi.get("ext_ref_key") or ""
            if not rk:
                continue
            our_tail = _trailing_digits(oi.get("ext_ref", "") or rk)
            cands = (
                ven_by_tail.get(our_tail, []) + ven_no_tail
                if our_tail
                else [(idx, vi) for idx, vi in enumerate(ven_invoices) if vi["id"] not in used_ven_inv and vi.get("primary_ref_key")]
            )
            if our_tail and len(cands) > 1:
                cands = sorted(cands, key=lambda x: x[0])
            best_v = None
            best_score = 0.0
            for _, vi in cands:
                if vi["id"] in used_ven_inv:
                    continue
                vrk = vi["primary_ref_key"]
                sc = fuzz.ratio(rk, vrk)
                if sc >= 88 and sc > best_score:
                    best_score = sc
                    best_v = vi
            if best_v is not None:
                matched_by_our_id[oi["id"]] = [best_v]
                used_ven_inv.add(best_v["id"])

    # Emit invoice rows preserving Our Books order (Dynamics then SAP)
    for oi in our_invoices:
        rk = oi.get("ext_ref_key") or ""
        matched_v = matched_by_our_id.get(oi["id"], [])

        our_inv_val = round(-oi["net_amount"], 2)
        our_tds_val = round(-oi.get("tds_amount", 0.0), 2)
        our_net_val = our_inv_val
        v_inv_val, v_cn_val, v_tds_val, v_net_val = (
            _ven_invoice_amounts(matched_v) if matched_v else (0.0, 0.0, 0.0, 0.0)
        )

        rows.append(
            _new_row(
                oi["source"],
                "Invoice",
                oi.get("ext_ref") or oi["doc_no"],
                our_inv=our_inv_val,
                our_tds=our_tds_val,
                our_net=our_net_val,
                ven_inv=v_inv_val,
                ven_cn=v_cn_val,
                ven_tds=v_tds_val,
                ven_net=v_net_val,
                meta={
                    "kind": "invoice",
                    "our_docs": [oi["doc_no"]],
                    "our_ref_key": rk,
                    "tokens": oi.get("tokens", []),
                    "ven_ids": [v["id"] for v in matched_v],
                },
            )
        )

    # Any Vendor Invoices not matched to Our Books
    for vi in ven_invoices:
        if vi["id"] in used_ven_inv:
            continue
        v_inv_val, v_cn_val, v_tds_val, v_net_val = _ven_invoice_amounts([vi])
        rows.append(
            _new_row(
                "Vendor",
                "Invoice",
                vi.get("vch_no") or vi.get("ref") or vi["id"],
                ven_inv=v_inv_val,
                ven_cn=v_cn_val,
                ven_tds=v_tds_val,
                ven_net=v_net_val,
                meta={"kind": "invoice", "ven_ids": [vi["id"]]},
            )
        )

    # Our Credit / TDS Notes (e.g. SAP KG / KR -TDS / Dynamic Credit Memo)
    for note in our_notes:
        note_tag = f"{note.get('text', '')} {note.get('for_it', '')} {note.get('ext_ref', '')}".lower()
        is_tds = "tds" in note_tag
        amt = round(-note["net_amount"], 2)  # -(-36000) = +36000
        if is_tds:
            rows.append(
                _new_row(
                    note["source"],
                    "TDS",
                    note.get("ext_ref") or "",
                    our_tds=amt,
                    our_net=amt,
                    meta={
                        "kind": "tds_note",
                        "doc_no": note["doc_no"],
                        "ext_ref_key": note.get("ext_ref_key", ""),
                        "tokens": note.get("tokens", []),
                        "text": note.get("text", ""),
                    },
                )
            )
        else:
            rows.append(
                _new_row(
                    note["source"],
                    "Credit Note",
                    note.get("ext_ref") or note["doc_no"],
                    our_cn=amt,
                    our_net=amt,
                    meta={
                        "kind": "credit_note",
                        "doc_no": note["doc_no"],
                        "ext_ref_key": note.get("ext_ref_key", ""),
                        "tokens": note.get("tokens", []),
                        "text": note.get("text", ""),
                    },
                )
            )

    # Unlinked Vendor non-TDS Credit/Debit Notes
    for vn in unlinked_ven_notes:
        amt = round(-vn["net_amount"], 2)
        rows.append(
            _new_row(
                "Vendor",
                "Credit Note",
                vn.get("vch_no") or vn.get("ref") or vn["id"],
                ven_cn=amt,
                ven_net=amt,
                meta={"kind": "credit_note"},
            )
        )

    # Payments: keep Monthly summary row when month has NO difference,
    # and expand to individual-wise Payment entries (using SAP Posting Date) when month HAS a difference.
    def _our_pay_date(op: dict[str, Any]) -> str:
        return (op.get("posting_date") or op.get("doc_date") or "").strip()

    def _our_pay_vals(op: dict[str, Any]) -> tuple[float, float]:
        pay_val = round(-op["net_amount"], 2)
        tds_abs = abs(op.get("tds_amount", 0.0))
        if tds_abs > 0:
            signed_tds = round(-tds_abs if op["net_amount"] >= 0 else tds_abs, 2)
        else:
            signed_tds = 0.0
        return pay_val, signed_tds

    def _day_gap(d1_str: str, d2_str: str) -> int | None:
        d1 = parse_single_date(d1_str)
        d2 = parse_single_date(d2_str)
        if not d1 or not d2:
            return None
        return abs((d1 - d2).days)

    our_by_month: dict[str, list[dict[str, Any]]] = {}
    for op in our_payments:
        our_by_month.setdefault(_month_label(_our_pay_date(op)), []).append(op)

    ven_by_month: dict[str, list[dict[str, Any]]] = {}
    for vp in ven_payments:
        ven_by_month.setdefault(_month_label(vp.get("date") or ""), []).append(vp)

    tj_by_month: dict[str, list[dict[str, Any]]] = {}
    for tj in unlinked_ven_tds_journals:
        tj_by_month.setdefault(_month_label(tj.get("date") or ""), []).append(tj)

    all_months_order = sorted(
        set(our_by_month) | set(ven_by_month) | set(tj_by_month),
        key=_month_date_key,
    )

    pay_rows_with_sort: list[tuple[tuple[tuple[int, int, int], int, int], dict[str, Any]]] = []
    diff_our_payments: list[dict[str, Any]] = []
    diff_ven_payments: list[dict[str, Any]] = []
    diff_ven_tds_journals: list[dict[str, Any]] = []

    for m_lbl in all_months_order:
        m_our = our_by_month.get(m_lbl, [])
        m_ven = ven_by_month.get(m_lbl, [])
        m_tj = tj_by_month.get(m_lbl, [])

        m_our_pay = round(sum(_our_pay_vals(op)[0] for op in m_our), 2)
        m_our_tds = round(sum(_our_pay_vals(op)[1] for op in m_our), 2)
        m_ven_pay = round(sum(-vp["net_amount"] for vp in m_ven), 2)
        m_ven_tds = round(sum(-tj["net_amount"] for tj in m_tj), 2)
        m_ven_net = round(m_ven_pay + m_ven_tds, 2)

        if abs(m_our_pay - m_ven_net) <= 0.01 and abs(m_our_tds - m_ven_tds) <= 0.01:
            # Month matches cleanly -> keep monthly summary row(s) as before
            by_src: dict[str, dict[str, float]] = {}
            for op in m_our:
                p_v, t_v = _our_pay_vals(op)
                sb = by_src.setdefault(op["source"], {"pay": 0.0, "tds": 0.0})
                sb["pay"] = round(sb["pay"] + p_v, 2)
                sb["tds"] = round(sb["tds"] + t_v, 2)
            src_list = sorted(by_src.keys(), key=lambda s: 0 if s == "Dynamics" else 1)
            m_sort = _month_date_key(m_lbl)
            m_roundoff = round(sum(vp.get("sub_roundoff", 0.0) for vp in m_ven), 2)

            if src_list:
                for idx, src in enumerate(src_list):
                    sb = by_src[src]
                    attach_ven = idx == len(src_list) - 1
                    v_p = m_ven_pay if attach_ven else 0.0
                    v_t = m_ven_tds if attach_ven else 0.0
                    v_n = m_ven_net if attach_ven else 0.0
                    src_rank = 0 if src == "Dynamics" else 1
                    row = _new_row(
                        src,
                        "Payment",
                        m_lbl,
                        our_pay=sb["pay"],
                        our_tds=sb["tds"],
                        our_net=sb["pay"],
                        ven_pay=v_p,
                        ven_tds=v_t,
                        ven_net=v_n,
                        meta={
                            "kind": "payment",
                            "month": m_lbl,
                            "ven_tds_journal": v_t,
                            "ven_roundoff": m_roundoff if attach_ven else 0.0,
                        },
                    )
                    pay_rows_with_sort.append(((m_sort, src_rank, idx), row))
            elif m_ven or m_tj:
                row = _new_row(
                    "Vendor",
                    "Payment",
                    m_lbl,
                    ven_pay=m_ven_pay,
                    ven_tds=m_ven_tds,
                    ven_net=m_ven_net,
                    meta={"kind": "payment", "month": m_lbl, "ven_tds_journal": m_ven_tds},
                )
                pay_rows_with_sort.append(((m_sort, 2, 0), row))
        else:
            diff_our_payments.extend(m_our)
            diff_ven_payments.extend(m_ven)
            diff_ven_tds_journals.extend(m_tj)

    # Unlinked Vendor TDS Journals from months with differences
    for tj in diff_ven_tds_journals:
        tj_dt = tj.get("date") or ""
        tj_amt = round(-tj["net_amount"], 2)
        rows.append(
            _new_row(
                "Vendor",
                "TDS",
                _payment_label(tj_dt, tj.get("vch_no") or tj["id"]),
                ven_tds=tj_amt,
                ven_net=tj_amt,
                meta={"kind": "tds_journal", "ven_tds_journal": tj_amt, "date": tj_dt},
            )
        )

    used_our_pay: set[str] = set()
    used_ven_pay: set[str] = set()
    matched_pay_pairs: list[tuple[dict[str, Any], dict[str, Any]]] = []

    # Pass P1: 1-to-1 Exact Amount match within payment date tolerance (closest date first)
    ven_by_paise: dict[int, list[dict[str, Any]]] = {}
    for vp in diff_ven_payments:
        ven_by_paise.setdefault(int(round(vp["net_amount"] * 100)), []).append(vp)

    p1_cands: list[tuple[int, int, int, dict[str, Any], dict[str, Any]]] = []
    for o_idx, op in enumerate(diff_our_payments):
        op_dt = _our_pay_date(op)
        tgt = int(round(op["net_amount"] * 100))
        for b in (tgt - 1, tgt, tgt + 1):
            for vp in ven_by_paise.get(b, ()):
                if abs(op["net_amount"] - vp["net_amount"]) <= 0.01:
                    gap = _day_gap(op_dt, vp.get("date") or "")
                    if gap is None or gap <= payment_date_tolerance_days:
                        p1_cands.append((gap if gap is not None else 999, o_idx, vp.get("row_number", 0), op, vp))
    p1_cands.sort(key=lambda x: (x[0], x[1], x[2]))
    for _, _, _, op, vp in p1_cands:
        if op["id"] in used_our_pay or vp["id"] in used_ven_pay:
            continue
        used_our_pay.add(op["id"])
        used_ven_pay.add(vp["id"])
        matched_pay_pairs.append((op, vp))

    # Pass P2: 1-to-1 Payment Gross vs Net-of-WHT / TDS match
    rem_ven_by_int: dict[int, list[tuple[int, dict[str, Any]]]] = {}
    for v_idx, vp in enumerate(diff_ven_payments):
        if vp["id"] not in used_ven_pay:
            rem_ven_by_int.setdefault(int(round(vp["net_amount"])), []).append((v_idx, vp))

    p2_cands: list[tuple[float, int, int, dict[str, Any], dict[str, Any]]] = []
    for o_idx, op in enumerate(diff_our_payments):
        if op["id"] in used_our_pay or abs(op.get("tds_amount", 0.0)) <= 0.0:
            continue
        op_dt = _our_pay_date(op)
        net_after_wht = round(op["net_amount"] - op["tds_amount"], 2)
        lo_b = int(round(net_after_wht - roundoff_tolerance)) - 1
        hi_b = int(round(net_after_wht + roundoff_tolerance)) + 1
        for b in range(lo_b, hi_b + 1):
            for v_idx, vp in rem_ven_by_int.get(b, ()):
                if vp["id"] in used_ven_pay:
                    continue
                diff_wht = abs(net_after_wht - vp["net_amount"])
                if diff_wht <= roundoff_tolerance:
                    gap = _day_gap(op_dt, vp.get("date") or "")
                    if gap is None or gap <= payment_date_tolerance_days:
                        p2_cands.append((round(diff_wht, 2), gap if gap is not None else 999, o_idx * 100000 + v_idx, op, vp))
    p2_cands.sort(key=lambda x: (x[0], x[1], x[2]))
    for _, _, _, op, vp in p2_cands:
        if op["id"] in used_our_pay or vp["id"] in used_ven_pay:
            continue
        used_our_pay.add(op["id"])
        used_ven_pay.add(vp["id"])
        matched_pay_pairs.append((op, vp))

    # Pass P3: 1-to-1 Bank Amount / Round-Off tolerance match
    p3_ven_by_int: dict[int, list[tuple[int, dict[str, Any]]]] = {}
    p3_ven_by_bank: dict[int, list[tuple[int, dict[str, Any]]]] = {}
    for v_idx, vp in enumerate(diff_ven_payments):
        if vp["id"] not in used_ven_pay:
            p3_ven_by_int.setdefault(int(round(vp["net_amount"])), []).append((v_idx, vp))
            p3_ven_by_bank.setdefault(int(round(vp.get("bank_amount", vp["net_amount"]))), []).append((v_idx, vp))

    p3_cands: list[tuple[float, int, int, dict[str, Any], dict[str, Any]]] = []
    for o_idx, op in enumerate(diff_our_payments):
        if op["id"] in used_our_pay:
            continue
        op_dt = _our_pay_date(op)
        amt = op["net_amount"]
        seen_vi: set[int] = set()
        hits_vi: list[tuple[int, dict[str, Any]]] = []
        lo_b = int(round(amt - roundoff_tolerance)) - 1
        hi_b = int(round(amt + roundoff_tolerance)) + 1
        for b in range(lo_b, hi_b + 1):
            for v_idx, vp in p3_ven_by_int.get(b, ()):
                if v_idx not in seen_vi and vp["id"] not in used_ven_pay:
                    seen_vi.add(v_idx)
                    hits_vi.append((v_idx, vp))
        b_int = int(round(amt))
        for b in (b_int - 1, b_int, b_int + 1):
            for v_idx, vp in p3_ven_by_bank.get(b, ()):
                if v_idx not in seen_vi and vp["id"] not in used_ven_pay:
                    seen_vi.add(v_idx)
                    hits_vi.append((v_idx, vp))
        for v_idx, vp in hits_vi:
            gap = _day_gap(op_dt, vp.get("date") or "")
            if gap is not None and gap > payment_date_tolerance_days:
                continue
            bank_ok = abs(amt - vp.get("bank_amount", amt)) <= 0.05
            tol_ok = abs(amt - vp["net_amount"]) <= roundoff_tolerance
            if bank_ok or tol_ok:
                diff_r = 0.0 if bank_ok else round(abs(amt - vp["net_amount"]), 2)
                p3_cands.append((diff_r, gap if gap is not None else 999, o_idx * 100000 + v_idx, op, vp))
    p3_cands.sort(key=lambda x: (x[0], x[1], x[2]))
    for _, _, _, op, vp in p3_cands:
        if op["id"] in used_our_pay or vp["id"] in used_ven_pay:
            continue
        used_our_pay.add(op["id"])
        used_ven_pay.add(vp["id"])
        matched_pay_pairs.append((op, vp))

    for seq_i, (op, vp) in enumerate(matched_pay_pairs):
        op_dt = _our_pay_date(op)
        o_pay, o_tds = _our_pay_vals(op)
        v_pay = round(-vp["net_amount"], 2)
        src_rank = 0 if op["source"] == "Dynamics" else 1
        row = _new_row(
            op["source"],
            "Payment",
            _payment_label(op_dt, op.get("doc_no", "")),
            our_pay=o_pay,
            our_tds=o_tds,
            our_net=o_pay,
            ven_pay=v_pay,
            ven_tds=0.0,
            ven_net=v_pay,
            meta={
                "kind": "payment",
                "date": op_dt,
                "ven_date": vp.get("date") or "",
                "ven_roundoff": vp.get("sub_roundoff", 0.0),
                "matched": True,
            },
        )
        pay_rows_with_sort.append(((_date_sort_key(op_dt), src_rank, seq_i), row))

    for seq_i, op in enumerate(diff_our_payments):
        if op["id"] in used_our_pay:
            continue
        op_dt = _our_pay_date(op)
        o_pay, o_tds = _our_pay_vals(op)
        src_rank = 0 if op["source"] == "Dynamics" else 1
        row = _new_row(
            op["source"],
            "Payment",
            _payment_label(op_dt, op.get("doc_no", "")),
            our_pay=o_pay,
            our_tds=o_tds,
            our_net=o_pay,
            meta={
                "kind": "payment",
                "date": op_dt,
                "ext_ref_key": op.get("ext_ref_key") or "",
                "clearing_doc": op.get("clearing_doc") or "",
                "doc_no": op.get("doc_no") or "",
            },
        )
        pay_rows_with_sort.append(((_date_sort_key(op_dt), src_rank, 100000 + seq_i), row))

    for seq_i, vp in enumerate(diff_ven_payments):
        if vp["id"] in used_ven_pay:
            continue
        vp_dt = vp.get("date") or ""
        v_pay = round(-vp["net_amount"], 2)
        row = _new_row(
            "Vendor",
            "Payment",
            _payment_label(vp_dt, vp.get("vch_no") or vp["id"]),
            ven_pay=v_pay,
            ven_tds=0.0,
            ven_net=v_pay,
            meta={
                "kind": "payment",
                "date": vp_dt,
                "ven_roundoff": vp.get("sub_roundoff", 0.0),
            },
        )
        pay_rows_with_sort.append(((_date_sort_key(vp_dt), 2, 200000 + seq_i), row))

    pay_rows_with_sort.sort(key=lambda x: x[0])
    for _, row in pay_rows_with_sort:
        rows.append(row)

    # ------------------------------------------------------------------
    # CROSS-ROW OFFSET RESOLUTION (Col 18, always sums to 0.00)
    # ------------------------------------------------------------------
    import re as _re

    # 1. Link SAP TDS notes to referenced Invoice rows
    for note_idx, r in enumerate(rows):
        if r["voucher_type"] != "TDS" or abs(r["diff_net"]) <= 0.01:
            continue
        meta = r["_meta"]
        note_keys = set()
        if meta.get("ext_ref_key"):
            ek = meta["ext_ref_key"]
            note_keys.add(ek)
            for trim in ("TDS",):
                if ek.endswith(trim) and len(ek) > len(trim) + 4:
                    note_keys.add(ek[: -len(trim)])
        for tok in meta.get("tokens", []):
            tk = normalize_ref_key(tok)
            if tk:
                note_keys.add(tk)
        text_upper = (meta.get("text") or "").upper()
        ref_digits = "".join(ch for ch in (r["invoice_no"] or "") if ch.isdigit())

        ref_inv_indices: list[int] = []
        for idx, ir in enumerate(rows):
            if ir["voucher_type"] != "Invoice":
                continue
            imeta = ir["_meta"]
            cand_keys = {normalize_ref_key(d) for d in imeta.get("our_docs", [])}
            if imeta.get("our_ref_key"):
                cand_keys.add(imeta["our_ref_key"])
            if cand_keys & note_keys or (any(len(nk) >= 6 and nk in ck for nk in note_keys for ck in cand_keys)):
                ref_inv_indices.append(idx)
                continue
            if len(ref_digits) >= 5:
                inv_digits = "".join(ch for ch in (ir["invoice_no"] or "") if ch.isdigit())
                if inv_digits.endswith(ref_digits[-4:]) and (ir["diff_tds"] * r["diff_net"] < 0):
                    # Also verify common alpha prefix when digits share 4-char suffix
                    alpha_r = "".join(ch for ch in (r["invoice_no"] or "").upper() if ch.isalpha())[:4]
                    alpha_i = "".join(ch for ch in (ir["invoice_no"] or "").upper() if ch.isalpha())
                    if alpha_r and alpha_r in alpha_i:
                        ref_inv_indices.append(idx)
                        continue
            inv_no = ir["invoice_no"].upper()
            tail = inv_no.split("/")[-1] if "/" in inv_no else ""
            prefix = inv_no.split("/")[0] if "/" in inv_no else ""
            if (
                tail
                and len(tail) >= 3
                and len(prefix) >= 3
                and prefix[:4] in text_upper
                and any(ch.isdigit() for ch in tail)
            ):
                if _re.search(rf"\b{_re.escape(tail)}\b", text_upper):
                    ref_inv_indices.append(idx)

        if ref_inv_indices:
            inv_diff_sum = round(sum(rows[idx]["diff_net"] + rows[idx]["offset"] for idx in ref_inv_indices), 2)
            if abs(inv_diff_sum + r["diff_net"]) <= roundoff_tolerance:
                applied = 0.0
                for idx in ref_inv_indices:
                    rem = round(-(rows[idx]["diff_net"] + rows[idx]["offset"]), 2)
                    rows[idx]["offset"] = round(rows[idx]["offset"] + rem, 2)
                    applied = round(applied + rem, 2)
                r["offset"] = round(r["offset"] - applied, 2)

    # 1B. Link Our Reversal Credit Notes (e.g. '...(R)', 'REVERSE -000351', 'BNMHPAN25000355R')
    # to their cancelled/unmatched Invoice rows via zero-sum Offset
    for cn_idx, cr in enumerate(rows):
        if cr["voucher_type"] != "Credit Note" or cr["ven_cn"] != 0 or cr["our_cn"] >= 0:
            continue
        cn_rem = round(cr["diff_net"] + cr["offset"], 2)
        if abs(cn_rem) <= 0.01:
            continue
        inv_txt = (cr["invoice_no"] or "").upper().strip()
        is_explicit_rev = "(R)" in inv_txt or inv_txt.startswith("REV") or inv_txt.endswith("R")
        if not is_explicit_rev:
            continue

        base_clean = _re.sub(r"\(R\)$", "", inv_txt).strip()
        if base_clean.endswith("R") and len(base_clean) > 6 and base_clean[-2].isdigit():
            base_clean = base_clean[:-1]
        base_key = normalize_ref_key(base_clean)
        rev_digits = "".join(ch for ch in base_clean if ch.isdigit())

        cands: list[tuple[float, int]] = []
        for i_idx, ir in enumerate(rows):
            if ir["voucher_type"] != "Invoice":
                continue
            rem_i = round(ir["diff_net"] + ir["offset"], 2)
            if rem_i <= 0.01:
                continue
            ir_key = normalize_ref_key(ir["invoice_no"])
            matched = False
            if base_key and len(base_key) >= 6 and (ir_key == base_key or base_key in ir_key):
                matched = True
            elif "REV" in inv_txt and len(rev_digits) >= 5 and ir_key.endswith(rev_digits):
                matched = True
            if matched:
                # Prefer unmatched or closest cancelling amount
                score = abs(rem_i + cn_rem) + (0.0 if ir["ven_inv"] == 0 else 10000.0)
                cands.append((score, i_idx))

        if cands:
            cands.sort(key=lambda x: x[0])
            best_i = cands[0][1]
            rem_i = round(rows[best_i]["diff_net"] + rows[best_i]["offset"], 2)
            off_amt = round(min(rem_i, -cn_rem), 2)
            if off_amt > 0.005:
                rows[best_i]["offset"] = round(rows[best_i]["offset"] - off_amt, 2)
                cr["offset"] = round(cr["offset"] + off_amt, 2)

    # 2. Link Unreferenced Vendor TDS Journal (on TDS or Payment row) to matching Invoice Diff
    inv_by_rem_int: dict[int, list[int]] = {}
    for i_idx, ir in enumerate(rows):
        if ir["voucher_type"] == "Invoice":
            rem_i = round(ir["diff_net"] + ir["offset"], 2)
            inv_by_rem_int.setdefault(int(round(rem_i)), []).append(i_idx)

    for p_idx, pr in enumerate(rows):
        if pr["voucher_type"] not in {"Payment", "TDS"}:
            continue
        jv_tds = pr["_meta"].get("ven_tds_journal", 0.0)  # negative, e.g. -4400.00
        if jv_tds == 0:
            continue
        rem_p = round(pr["diff_net"] + pr["offset"], 2)  # +4400.00
        if abs(rem_p + jv_tds) <= 0.05 and rem_p != 0:
            # Find an Invoice row whose remaining diff_net equals -rem_p (e.g. -4400.00)
            tgt_int = int(round(-rem_p))
            cands_i: list[int] = []
            for b in (tgt_int - 1, tgt_int, tgt_int + 1):
                cands_i.extend(inv_by_rem_int.get(b, ()))
            if len(cands_i) > 1:
                cands_i.sort()
            for i_idx in cands_i:
                ir = rows[i_idx]
                rem_i = round(ir["diff_net"] + ir["offset"], 2)
                if abs(rem_i + rem_p) <= 0.05:
                    ir["offset"] = round(ir["offset"] - rem_i, 2)
                    pr["offset"] = round(pr["offset"] - rem_p, 2)
                    break

    # 3. Link balancing minor Round-Off pairs (e.g. +0.36 on Inv 120 and -0.36 on Sep-25 Payment)
    small_indices = [
        idx
        for idx, r in enumerate(rows)
        if 0.005 < abs(r["diff_net"] + r["offset"]) <= roundoff_tolerance
    ]
    small_by_paise: dict[int, list[int]] = {}
    for idx in small_indices:
        d_val = round(rows[idx]["diff_net"] + rows[idx]["offset"], 2)
        small_by_paise.setdefault(int(round(d_val * 100)), []).append(idx)

    used_small: set[int] = set()
    for i in small_indices:
        if i in used_small:
            continue
        di = round(rows[i]["diff_net"] + rows[i]["offset"], 2)
        tgt_p = int(round(-di * 100))
        cands_j: list[int] = []
        for b in (tgt_p - 1, tgt_p, tgt_p + 1):
            for j in small_by_paise.get(b, ()):
                if j > i and j not in used_small:
                    cands_j.append(j)
        if len(cands_j) > 1:
            cands_j.sort()
        for j in cands_j:
            dj = round(rows[j]["diff_net"] + rows[j]["offset"], 2)
            if abs(di + dj) <= 0.01:
                rows[i]["offset"] = round(rows[i]["offset"] - di, 2)
                rows[j]["offset"] = round(rows[j]["offset"] + di, 2)
                used_small.add(i)
                used_small.add(j)
                break

    # 3B. Link grouped batch payments (multiple individual Our payments sharing ext_ref/clearing_doc = 1 Vendor payment)
    # and same-side payment reversals via zero-sum Offset while preserving every individual payment row
    pay_batch_buckets: dict[str, list[int]] = {}
    for p_idx, pr in enumerate(rows):
        if pr["voucher_type"] != "Payment":
            continue
        rem_p = round(pr["diff_net"] + pr["offset"], 2)
        if abs(rem_p) <= 0.005 or pr["ven_pay"] != 0:
            continue
        pmeta = pr["_meta"]
        if pmeta.get("ext_ref_key"):
            pay_batch_buckets.setdefault(f"REF:{pmeta['ext_ref_key']}", []).append(p_idx)
        if pmeta.get("clearing_doc"):
            pay_batch_buckets.setdefault(f"CLR:{pmeta['clearing_doc']}", []).append(p_idx)

    for b_indices in pay_batch_buckets.values():
        if len(b_indices) < 2:
            continue
        rems = [round(rows[idx]["diff_net"] + rows[idx]["offset"], 2) for idx in b_indices]
        if any(abs(r) <= 0.005 for r in rems):
            continue
        b_sum = round(sum(rems), 2)
        # Same-side payment contra reversal summing to 0
        if abs(b_sum) <= 0.01:
            for idx, r_val in zip(b_indices, rems):
                rows[idx]["offset"] = round(rows[idx]["offset"] - r_val, 2)
            continue
        # Match against a single Vendor-only Payment row within date tolerance
        b_dates = [rows[idx]["_meta"].get("date", "") for idx in b_indices]
        for v_idx, vr in enumerate(rows):
            if vr["voucher_type"] != "Payment" or vr["our_pay"] != 0:
                continue
            rem_v = round(vr["diff_net"] + vr["offset"], 2)
            if abs(b_sum + rem_v) <= 0.01:
                v_dt = vr["_meta"].get("date", "")
                gaps = [_day_gap(bd, v_dt) for bd in b_dates]
                valid_gaps = [g for g in gaps if g is not None]
                if not valid_gaps or min(valid_gaps) <= payment_date_tolerance_days:
                    for idx, r_val in zip(b_indices, rems):
                        rows[idx]["offset"] = round(rows[idx]["offset"] - r_val, 2)
                    vr["offset"] = round(vr["offset"] - rem_v, 2)
                    break


    # ------------------------------------------------------------------
    # CLASSIFY REMAINING DIFF (diff_net + offset) INTO 12 RECO ACTION COLUMNS
    # ------------------------------------------------------------------
    totals, action_grand_total = _recompute_actions_and_totals(rows, roundoff_tolerance)

    # Assign sequential 1-based IDs independently for Our Books and Vendor sides
    our_seq = 0
    ven_seq = 0
    for r in rows:
        has_our = (
            r["type"] in {"Dynamics", "Dynamic", "SAP"}
            or abs(r["our_inv"]) > 0.005
            or abs(r["our_pay"]) > 0.005
            or abs(r["our_cn"]) > 0.005
            or abs(r["our_tds"]) > 0.005
        )
        has_ven = (
            r["type"] == "Vendor"
            or abs(r["ven_inv"]) > 0.005
            or abs(r["ven_pay"]) > 0.005
            or abs(r["ven_cn"]) > 0.005
            or abs(r["ven_tds"]) > 0.005
            or abs(r["ven_net"]) > 0.005
        )
        if has_our:
            our_seq += 1
            r["our_id"] = our_seq
        else:
            r["our_id"] = None
        if has_ven:
            ven_seq += 1
            r["ven_id"] = ven_seq
        else:
            r["ven_id"] = None

    # Strip internal _meta before JSON serialization
    clean_rows = [{k: v for k, v in r.items() if k != "_meta"} for r in rows]

    return {
        "our_label": resolved_our_label,
        "vendor_label": resolved_ven_label,
        "action_columns": ACTION_COLUMNS,
        "rows": clean_rows,
        "totals": totals,
        "action_grand_total": action_grand_total,
        "variance_check": round(totals["diff_net"] - action_grand_total, 2),
    }


def _recompute_actions_and_totals(
    rows: list[dict[str, Any]],
    roundoff_tolerance: float = 5.0,
) -> tuple[dict[str, Any], float]:
    """Classify each row's remaining (diff_net + offset) into the 12 action columns and compute totals."""
    for r in rows:
        r["actions"] = {col: 0.0 for col in ACTION_COLUMNS}
        eff = round(r["diff_net"] + r["offset"], 2)
        if abs(eff) <= 0.005:
            continue

        vt = r["voucher_type"]
        acts = r["actions"]

        if vt == "Invoice":
            if r["ven_inv"] == 0 and r["our_inv"] > 0:
                acts["Invoice to be recorded in Vendor"] = eff
            elif r["our_inv"] == 0 and r["ven_inv"] > 0:
                # Decompose vendor-only invoice + attached CN/TDS when exact (preserves sum == eff)
                if (
                    abs(r["offset"]) <= 0.005
                    and (r["ven_cn"] != 0 or r["ven_tds"] != 0)
                    and abs((r["diff_inv"] + r["diff_cn"] + r["diff_tds"]) - eff) <= 0.02
                ):
                    acts["Invoice to be recorded in Anika"] = r["diff_inv"]
                    if abs(r["diff_tds"]) > 0.005:
                        if r["diff_tds"] < 0:
                            acts["TDS to be booked in vendor"] = r["diff_tds"]
                        else:
                            acts["TDS to be booked in anika"] = r["diff_tds"]
                    if abs(r["diff_cn"]) > 0.005:
                        if r["diff_cn"] > 0:
                            acts["Credit note to be recoreded in Anika"] = r["diff_cn"]
                        else:
                            acts["Credit note to be recoreded in vendor"] = r["diff_cn"]
                    rem_fix = round(eff - sum(acts.values()), 2)
                    if abs(rem_fix) > 0.005:
                        acts["Aditional entry in vendor"] = round(acts["Aditional entry in vendor"] + rem_fix, 2)
                else:
                    acts["Invoice to be recorded in Anika"] = eff
            elif abs(eff - r["diff_tds"]) <= 0.05 and r["diff_tds"] != 0:
                if eff < 0:
                    acts["TDS to be booked in vendor"] = eff
                else:
                    acts["TDS to be booked in anika"] = eff
            elif r["diff_cn"] != 0 and (eff * r["diff_cn"] > 0) and abs(r["diff_cn"]) <= abs(eff) + roundoff_tolerance:
                if r["diff_cn"] > 0:
                    acts["Credit note to be recoreded in Anika"] = r["diff_cn"]
                else:
                    acts["Credit note to be recoreded in vendor"] = r["diff_cn"]
                rem_after_cn = round(eff - r["diff_cn"], 2)
                if abs(rem_after_cn) > 0.005:
                    if r["diff_tds"] != 0 and abs(rem_after_cn - r["diff_tds"]) <= 1.0:
                        if rem_after_cn < 0:
                            acts["TDS to be booked in vendor"] = rem_after_cn
                        else:
                            acts["TDS to be booked in anika"] = rem_after_cn
                    elif rem_after_cn > 0:
                        acts["Invoice excess booked in Anika"] = rem_after_cn
                    else:
                        acts["Invoice less booked in Anika"] = rem_after_cn
            elif eff > 0:
                acts["Invoice excess booked in Anika"] = eff
            else:
                acts["Invoice less booked in Anika"] = eff

        elif vt == "Payment":
            # Check if payment variance combines both unbooked TDS and unbooked bank payment
            dt_val = r["diff_tds"]
            if dt_val != 0 and ((eff < 0 and dt_val < 0 and dt_val > eff) or (eff > 0 and dt_val > 0 and dt_val < eff)):
                if dt_val < 0:
                    acts["TDS to be booked in vendor"] = dt_val
                else:
                    acts["TDS to be booked in anika"] = dt_val
                rem_pay = round(eff - dt_val, 2)
                if rem_pay < 0:
                    acts["Payment to be recorded in Vendor"] = rem_pay
                else:
                    acts["Payment to be recoreded in anika"] = rem_pay
            elif dt_val != 0 and abs(eff - dt_val) <= 0.05:
                if eff < 0:
                    acts["TDS to be booked in vendor"] = eff
                else:
                    acts["TDS to be booked in anika"] = eff
            elif eff < 0:
                acts["Payment to be recorded in Vendor"] = eff
            else:
                acts["Payment to be recoreded in anika"] = eff

        elif vt == "TDS":
            if eff < 0:
                acts["TDS to be booked in vendor"] = eff
            else:
                acts["TDS to be booked in anika"] = eff

        else:  # Credit Note / Opening / Other
            if r["ven_cn"] == 0 and r["our_cn"] != 0:
                acts["Credit note to be recoreded in vendor"] = eff
            elif r["our_cn"] == 0 and r["ven_cn"] != 0:
                acts["Credit note to be recoreded in Anika"] = eff
            elif eff > 0:
                acts["Aditional entry in anika"] = eff
            else:
                acts["Aditional entry in vendor"] = eff

    totals = {
        "our_inv": round(sum(r["our_inv"] for r in rows), 2),
        "our_pay": round(sum(r["our_pay"] for r in rows), 2),
        "our_cn": round(sum(r["our_cn"] for r in rows), 2),
        "our_tds": round(sum(r["our_tds"] for r in rows), 2),
        "our_net": round(sum(r["our_net"] for r in rows), 2),
        "ven_inv": round(sum(r["ven_inv"] for r in rows), 2),
        "ven_pay": round(sum(r["ven_pay"] for r in rows), 2),
        "ven_cn": round(sum(r["ven_cn"] for r in rows), 2),
        "ven_tds": round(sum(r["ven_tds"] for r in rows), 2),
        "ven_net": round(sum(r["ven_net"] for r in rows), 2),
        "diff_inv": round(sum(r["diff_inv"] for r in rows), 2),
        "diff_pay": round(sum(r["diff_pay"] for r in rows), 2),
        "diff_cn": round(sum(r["diff_cn"] for r in rows), 2),
        "diff_tds": round(sum(r["diff_tds"] for r in rows), 2),
        "diff_net": round(sum(r["diff_net"] for r in rows), 2),
        "offset": round(sum(r["offset"] for r in rows), 2),
        "actions": {col: round(sum(r["actions"][col] for r in rows), 2) for col in ACTION_COLUMNS},
    }
    action_grand_total = round(sum(totals["actions"].values()), 2)
    return totals, action_grand_total


def apply_manual_cn_adjustments(
    reco_sheet: dict[str, Any],
    adjustments: list[dict[str, Any]],
    roundoff_tolerance: float = 5.0,
) -> dict[str, Any]:
    """Apply interactive zero-sum Credit Note -> Target Invoice offsets and recompute action buckets."""
    rows = [dict(r, actions=dict(r.get("actions") or {})) for r in reco_sheet.get("rows", [])]
    n = len(rows)
    for adj in adjustments:
        cn_idx = int(adj["cn_row_idx"])
        tgt_idx = int(adj["target_row_idx"])
        if not (0 <= cn_idx < n and 0 <= tgt_idx < n) or cn_idx == tgt_idx:
            raise ValueError("Invalid row selection for Credit Note adjustment.")
        cn_row = rows[cn_idx]
        tgt_row = rows[tgt_idx]
        cn_eff = round(cn_row["diff_net"] + cn_row["offset"], 2)
        tgt_eff = round(tgt_row["diff_net"] + tgt_row["offset"], 2)
        if abs(cn_eff) <= 0.005 or abs(tgt_eff) <= 0.005:
            raise ValueError("Selected row already has 0.00 remaining difference.")
        if cn_eff * tgt_eff > 0:
            raise ValueError("Credit Note and Target Invoice must have opposite-sign remaining differences to offset.")
        req_amt = adj.get("amount")
        max_mag = min(abs(cn_eff), abs(tgt_eff))
        mag = round(min(abs(float(req_amt)), max_mag), 2) if req_amt is not None else round(max_mag, 2)
        if mag <= 0.005:
            continue
        delta_cn = -mag if cn_eff > 0 else mag
        cn_row["offset"] = round(cn_row["offset"] + delta_cn, 2)
        tgt_row["offset"] = round(tgt_row["offset"] - delta_cn, 2)

    totals, action_grand_total = _recompute_actions_and_totals(rows, roundoff_tolerance)
    return {
        **reco_sheet,
        "rows": rows,
        "totals": totals,
        "action_grand_total": action_grand_total,
        "variance_check": round(totals["diff_net"] - action_grand_total, 2),
    }


def export_reco_statement_csv(reco_sheet: dict[str, Any]) -> bytes:
    """Export the 31-column Reco matrix as CSV matching the reference Reco.csv layout."""
    buf = io.StringIO()
    w = csv.writer(buf)

    our_lbl = reco_sheet["our_label"]
    ven_lbl = reco_sheet["vendor_label"]
    act_cols = reco_sheet["action_columns"]

    # Row 1: Top super-header
    w.writerow([""] * 21 + ["Reco"] + [""] * (len(act_cols) - 1))
    # Row 2: Section header aligned cleanly over exact column groups
    w.writerow(
        [
            "Particulars",
            "",
            "",
            f"As Per {our_lbl}",
            "",
            "",
            "",
            "",
            "",
            f"As per {ven_lbl}",
            "",
            "",
            "",
            "",
            "",
            "Difference",
            "",
            "",
            "",
            "",
            "Offset",
        ]
        + [""] * len(act_cols)
    )
    # Row 3: Column names
    w.writerow(
        [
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
        ]
        + act_cols
    )

    def _fmt(v: float, blank_zero: bool = True) -> str:
        clean = 0.0 if abs(v) < 0.005 else round(v, 2)
        if blank_zero and clean == 0.0:
            return ""
        return f"{clean:,.2f}"

    for r in reco_sheet["rows"]:
        w.writerow(
            [
                "Dynamic" if r["type"] == "Dynamics" else r["type"],
                r["voucher_type"],
                r["invoice_no"],
                "" if r.get("our_id") is None else r["our_id"],
                _fmt(r["our_inv"]),
                _fmt(r["our_pay"]),
                _fmt(r["our_cn"]),
                _fmt(r["our_tds"]),
                _fmt(r["our_net"], blank_zero=False),
                "" if r.get("ven_id") is None else r["ven_id"],
                _fmt(r["ven_inv"]),
                _fmt(r["ven_pay"]),
                _fmt(r["ven_cn"]),
                _fmt(r["ven_tds"]),
                _fmt(r["ven_net"], blank_zero=False),
                _fmt(r["diff_inv"], blank_zero=False),
                _fmt(r["diff_pay"], blank_zero=False),
                _fmt(r["diff_cn"], blank_zero=False),
                _fmt(r["diff_tds"], blank_zero=False),
                _fmt(r["diff_net"], blank_zero=False),
                _fmt(r["offset"], blank_zero=False),
            ]
            + [_fmt(r["actions"][c]) for c in act_cols]
        )

    t = reco_sheet["totals"]
    w.writerow(
        [
            "Total",
            "",
            "",
            "",
            _fmt(t["our_inv"], blank_zero=False),
            _fmt(t["our_pay"], blank_zero=False),
            _fmt(t["our_cn"], blank_zero=False),
            _fmt(t["our_tds"], blank_zero=False),
            _fmt(t["our_net"], blank_zero=False),
            "",
            _fmt(t["ven_inv"], blank_zero=False),
            _fmt(t["ven_pay"], blank_zero=False),
            _fmt(t["ven_cn"], blank_zero=False),
            _fmt(t["ven_tds"], blank_zero=False),
            _fmt(t["ven_net"], blank_zero=False),
            _fmt(t["diff_inv"], blank_zero=False),
            _fmt(t["diff_pay"], blank_zero=False),
            _fmt(t["diff_cn"], blank_zero=False),
            _fmt(t["diff_tds"], blank_zero=False),
            _fmt(t["diff_net"], blank_zero=False),
            _fmt(t["offset"], blank_zero=False),
        ]
        + [_fmt(t["actions"][c], blank_zero=False) for c in act_cols]
    )

    return buf.getvalue().encode("utf-8-sig")
