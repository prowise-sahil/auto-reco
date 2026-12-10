"""Multi-pass Vendor Reconciliation Engine with automated TDS, batch, cutoff, and contra resolution."""

from __future__ import annotations

import datetime as dt
from functools import lru_cache
import itertools
import re
from typing import Any

from rapidfuzz import fuzz

from .utils import normalize_ref_key, parse_single_date


@lru_cache(maxsize=16384)
def _date_ordinal(d: str) -> int | None:
    if not d:
        return None
    dt_obj = parse_single_date(d)
    return dt_obj.toordinal() if dt_obj else None


def _days_between(d1: str, d2: str) -> int | None:
    o1 = _date_ordinal(d1)
    o2 = _date_ordinal(d2)
    if o1 is None or o2 is None:
        return None
    return abs(o1 - o2)


def _format_doc_list(items: list[dict[str, Any]], is_our: bool) -> str:
    parts = []
    for it in items:
        if is_our:
            ref = it.get("ext_ref") or it.get("doc_no") or ""
            src = it.get("source", "")
            doc = it.get("doc_no", "")
            parts.append(f"{src}:{doc}" + (f" ({ref})" if ref and ref != doc else ""))
        else:
            vtype = it.get("vch_type", "")
            vno = it.get("vch_no") or it.get("ref") or ""
            parts.append(f"{vtype}:{vno}".strip(":"))
    return " | ".join(parts)


def _make_group(
    group_id: str,
    status: str,
    match_rule: str,
    our_items: list[dict[str, Any]],
    ven_items: list[dict[str, Any]],
    remark: str = "",
) -> dict[str, Any]:
    our_net = round(sum(x["net_amount"] for x in our_items), 2)
    ven_net = round(sum(x["net_amount"] for x in ven_items), 2)
    diff = round(our_net - ven_net, 2)

    our_tds_raw = sum(x.get("tds_amount", 0.0) for x in our_items)
    tds_rect_adj = sum(
        x["net_amount"]
        for x in our_items
        if x.get("category") == "Credit/TDS Note"
        and "tds" in f"{x.get('text', '')} {x.get('for_it', '')} {x.get('ext_ref', '')}".lower()
    )
    our_tds = round(our_tds_raw + tds_rect_adj, 2)
    ven_tds = round(
        sum(
            x.get("inline_tds", 0.0)
            + (x["net_amount"] if x.get("category") == "TDS Journal" else 0.0)
            for x in ven_items
        ),
        2,
    )

    our_dates = [x.get("doc_date") or x.get("posting_date") or "" for x in our_items if x.get("doc_date") or x.get("posting_date")]
    ven_dates = [x.get("date") or "" for x in ven_items if x.get("date")]

    refs = []
    for x in our_items:
        if x.get("ext_ref"):
            refs.append(x["ext_ref"])
    for x in ven_items:
        if x.get("vch_no"):
            refs.append(x["vch_no"])
        elif x.get("ref"):
            refs.append(x["ref"])
    refs = list(dict.fromkeys(refs))

    return {
        "group_id": group_id,
        "status": status,
        "match_rule": match_rule,
        "reference": ", ".join(refs[:3]) + ("..." if len(refs) > 3 else ""),
        "our_date": min(our_dates) if our_dates else "",
        "ven_date": min(ven_dates) if ven_dates else "",
        "our_sources": ", ".join(dict.fromkeys(x["source"] for x in our_items)),
        "our_docs": _format_doc_list(our_items, is_our=True),
        "ven_docs": _format_doc_list(ven_items, is_our=False),
        "our_net": our_net,
        "ven_net": ven_net,
        "diff": diff,
        "our_tds": our_tds,
        "ven_tds": ven_tds,
        "tds_diff": round(our_tds - ven_tds, 2),
        "remark": remark,
        "our_items": our_items,
        "ven_items": ven_items,
    }


def _find_subset_match(
    target: float,
    candidates: list[dict[str, Any]],
    max_size: int = 4,
    tolerance: float = 0.05,
) -> list[dict[str, Any]] | None:
    """Find a small subset of candidates (size 2..max_size) summing to target."""
    pool = candidates[:20]  # cap search space for speed
    n = len(pool)
    if n < 2:
        return None

    amts = [c["net_amount"] for c in pool]
    pos_sum = sum(a for a in amts if a > 0)
    neg_sum = sum(a for a in amts if a < 0)
    if target > pos_sum + tolerance or target < neg_sum - tolerance:
        return None

    tol_p = int(round(tolerance * 100)) + 1
    by_paise: dict[int, list[int]] = {}
    for idx, a in enumerate(amts):
        by_paise.setdefault(int(round(a * 100)), []).append(idx)

    # k = 2
    for i in range(n - 1):
        rem = target - amts[i]
        tgt_p = int(round(rem * 100))
        best_j = n
        for b in range(tgt_p - tol_p, tgt_p + tol_p + 1):
            for j in by_paise.get(b, ()):
                if j > i and j < best_j and abs(amts[i] + amts[j] - target) <= tolerance:
                    best_j = j
                    break
        if best_j < n:
            return [pool[i], pool[best_j]]

    # k = 3
    if max_size >= 3 and n >= 3:
        for i in range(n - 2):
            ai = amts[i]
            for j in range(i + 1, n - 1):
                s2 = ai + amts[j]
                tgt_p = int(round((target - s2) * 100))
                best_m = n
                for b in range(tgt_p - tol_p, tgt_p + tol_p + 1):
                    for m in by_paise.get(b, ()):
                        if m > j and m < best_m and abs(s2 + amts[m] - target) <= tolerance:
                            best_m = m
                            break
                if best_m < n:
                    return [pool[i], pool[j], pool[best_m]]

    # k = 4 (meet-in-the-middle preserving exact lexicographical combination order)
    if max_size >= 4 and n >= 4:
        pair_by_paise: dict[int, list[tuple[int, int]]] = {}
        for c in range(2, n - 1):
            ac = amts[c]
            for d in range(c + 1, n):
                pair_by_paise.setdefault(int(round((ac + amts[d]) * 100)), []).append((c, d))
        for a in range(n - 3):
            aa = amts[a]
            for b in range(a + 1, n - 2):
                s2 = aa + amts[b]
                tgt_p = int(round((target - s2) * 100))
                best_cd: tuple[int, int] | None = None
                for bucket in range(tgt_p - tol_p, tgt_p + tol_p + 1):
                    for c, d in pair_by_paise.get(bucket, ()):
                        if c > b and (best_cd is None or (c, d) < best_cd):
                            if abs(s2 + amts[c] + amts[d] - target) <= tolerance:
                                best_cd = (c, d)
                if best_cd is not None:
                    return [pool[a], pool[b], pool[best_cd[0]], pool[best_cd[1]]]

    for k in range(5, min(max_size, n) + 1):
        for combo in itertools.combinations(pool, k):
            s = sum(c["net_amount"] for c in combo)
            if abs(s - target) <= tolerance:
                return list(combo)
    return None


def reconcile_ledgers(
    combined_books: dict[str, Any],
    vendor_parsed: dict[str, Any],
    cutoff_date: str | None = None,
    payment_date_tolerance_days: int = 15,
    roundoff_tolerance: float = 5.0,
    enable_fuzzy_ref: bool = True,
    enable_contra_detection: bool = True,
) -> dict[str, Any]:
    """Run multi-pass vendor reconciliation between Combined Books and Vendor Ledger."""
    our_all = [dict(x) for x in combined_books["entries"]]
    ven_all = [dict(x) for x in vendor_parsed["entries"]]

    eff_cutoff = cutoff_date
    if eff_cutoff is None:
        eff_cutoff = vendor_parsed["metadata"].get("effective_period_end") or ""

    # ------------------------------------------------------------------
    # PASS 0: Period Cutoff Classification
    # ------------------------------------------------------------------
    our_in_period: list[dict[str, Any]] = []
    our_post_period: list[dict[str, Any]] = []
    for item in our_all:
        p_dt = item.get("posting_date") or item.get("doc_date") or ""
        if eff_cutoff and p_dt and p_dt > eff_cutoff:
            our_post_period.append(item)
        else:
            our_in_period.append(item)

    ven_in_period: list[dict[str, Any]] = []
    ven_post_period: list[dict[str, Any]] = []
    for item in ven_all:
        v_dt = item.get("date") or ""
        if eff_cutoff and v_dt and v_dt > eff_cutoff:
            ven_post_period.append(item)
        else:
            ven_in_period.append(item)

    used_our: set[str] = set()
    used_ven: set[str] = set()
    groups: list[dict[str, Any]] = []
    seq = 1

    def next_id() -> str:
        nonlocal seq
        gid = f"REC-{seq:03d}"
        seq += 1
        return gid

    # ------------------------------------------------------------------
    # PASS 1A: Pre-index Vendor TDS Journals & Credit Notes referencing an Invoice
    # ------------------------------------------------------------------
    ven_invoices = [v for v in ven_in_period if v["category"] == "Invoice"]
    ven_tds_journals = [v for v in ven_in_period if v["category"] == "TDS Journal"]
    ven_credit_notes = [v for v in ven_in_period if v["category"] == "Credit/TDS Note"]

    ven_inv_by_ref: dict[str, list[dict[str, Any]]] = {}
    for v in ven_invoices:
        rk = v.get("primary_ref_key") or v.get("vch_no_key") or ""
        if rk:
            ven_inv_by_ref.setdefault(rk, []).append(v)

    def _find_ven_invoice(item: dict[str, Any]) -> dict[str, Any] | None:
        for kf in ("ref_key", "alt_ref_key", "vch_no_key"):
            k = item.get(kf) or ""
            if k and k in ven_inv_by_ref:
                return ven_inv_by_ref[k][0]
        for tok in item.get("tokens", []):
            tk = normalize_ref_key(tok)
            if tk in ven_inv_by_ref:
                return ven_inv_by_ref[tk][0]
        return None

    linked_tds_by_inv_id: dict[str, list[dict[str, Any]]] = {}
    for tj in ven_tds_journals:
        matched_inv = _find_ven_invoice(tj)
        if matched_inv:
            linked_tds_by_inv_id.setdefault(matched_inv["id"], []).append(tj)

    linked_cn_by_inv_id: dict[str, list[dict[str, Any]]] = {}
    for cn in ven_credit_notes:
        matched_inv = _find_ven_invoice(cn)
        if matched_inv:
            linked_cn_by_inv_id.setdefault(matched_inv["id"], []).append(cn)

    # ------------------------------------------------------------------
    # PASS 1B: Match Our Invoices to Vendor Invoices by Reference
    # ------------------------------------------------------------------
    our_invoices = [
        o for o in our_in_period if o["category"] in {"Invoice"} and o["id"] not in used_our
    ]
    invoice_groups: list[dict[str, Any]] = []

    def _consume_invoice_match(
        o_list: list[dict[str, Any]],
        v_list: list[dict[str, Any]],
        rule: str,
    ) -> None:
        nonlocal invoice_groups
        all_v = list(v_list)
        for v in v_list:
            for extra in linked_tds_by_inv_id.get(v["id"], []) + linked_cn_by_inv_id.get(v["id"], []):
                if extra not in all_v:
                    all_v.append(extra)
        for o in o_list:
            used_our.add(o["id"])
        for v in all_v:
            used_ven.add(v["id"])

        our_net = round(sum(x["net_amount"] for x in o_list), 2)
        ven_net = round(sum(x["net_amount"] for x in all_v), 2)
        diff = round(our_net - ven_net, 2)

        if abs(diff) <= 0.01:
            status = "Matched"
            remark = "Exact invoice match"
        elif abs(diff) <= roundoff_tolerance:
            status = "Matched (Round-Off)"
            remark = f"Minor round-off difference of {diff:+.2f}"
        else:
            status = "Amount / TDS Mismatch"
            remark = f"Difference of {diff:+.2f} pending TDS/rectification check"

        invoice_groups.append(_make_group(next_id(), status, rule, o_list, all_v, remark))

    # Exact normalized reference key match (handles 1-to-1 or many-to-many with same ref)
    our_inv_by_ref: dict[str, list[dict[str, Any]]] = {}
    for o in our_invoices:
        rk = o.get("ext_ref_key") or ""
        if rk:
            our_inv_by_ref.setdefault(rk, []).append(o)

    for rk, o_list in our_inv_by_ref.items():
        if rk in ven_inv_by_ref:
            v_list = [v for v in ven_inv_by_ref[rk] if v["id"] not in used_ven]
            if v_list:
                _consume_invoice_match(o_list, v_list, "Invoice Reference (Exact)")

    # Fuzzy reference match for remaining invoices (if enabled)
    if enable_fuzzy_ref:
        def _trailing_digits(s: str) -> str:
            digits = "".join(ch for ch in s if ch.isdigit())
            return digits[-4:] if len(digits) >= 3 else digits

        rem_our_inv = [o for o in our_invoices if o["id"] not in used_our and o.get("ext_ref_key")]
        rem_ven_inv = [v for v in ven_invoices if v["id"] not in used_ven and v.get("primary_ref_key")]
        ven_by_tail: dict[str, list[tuple[int, dict[str, Any]]]] = {}
        ven_no_tail: list[tuple[int, dict[str, Any]]] = []
        for idx, v in enumerate(rem_ven_inv):
            v_tail = _trailing_digits(v.get("primary_ref", "") or v["primary_ref_key"])
            if v_tail:
                ven_by_tail.setdefault(v_tail, []).append((idx, v))
            else:
                ven_no_tail.append((idx, v))

        for o in rem_our_inv:
            if o["id"] in used_our:
                continue
            our_tail = _trailing_digits(o.get("ext_ref", "") or o["ext_ref_key"])
            cands = (
                ven_by_tail.get(our_tail, []) + ven_no_tail
                if our_tail
                else list(enumerate(rem_ven_inv))
            )
            if our_tail and len(cands) > 1:
                cands = sorted(cands, key=lambda x: x[0])
            best_v = None
            best_score = 0.0
            for _, v in cands:
                if v["id"] in used_ven:
                    continue
                score = fuzz.ratio(o["ext_ref_key"], v["primary_ref_key"])
                if score >= 88:
                    if score > best_score:
                        best_score = score
                        best_v = v
            if best_v is not None:
                _consume_invoice_match([o], [best_v], f"Invoice Reference (Fuzzy {best_score:.0f}%)")

    # ------------------------------------------------------------------
    # PASS 1C: Attach remaining unlinked Vendor TDS Journals by exact TDS diff!
    # ------------------------------------------------------------------
    rem_tds_journals = [tj for tj in ven_tds_journals if tj["id"] not in used_ven]
    tds_by_int: dict[int, list[tuple[int, dict[str, Any]]]] = {}
    for idx, tj in enumerate(rem_tds_journals):
        tds_by_int.setdefault(int(round(tj["net_amount"])), []).append((idx, tj))

    for grp in invoice_groups:
        if grp["diff"] > 0.01 and rem_tds_journals:
            # Our net is less negative than Vendor net because Vendor hasn't subtracted TDS
            needed_tds = round(grp["diff"], 2)
            cand_idx = None
            best_days = 9999
            lo_b = int(round(needed_tds - roundoff_tolerance)) - 1
            hi_b = int(round(needed_tds + roundoff_tolerance)) + 1
            for b in range(lo_b, hi_b + 1):
                for idx, tj in tds_by_int.get(b, ()):
                    if tj["id"] in used_ven:
                        continue
                    if abs(tj["net_amount"] - needed_tds) <= roundoff_tolerance:
                        d_gap = _days_between(grp["ven_date"], tj["date"])
                        gap = d_gap if d_gap is not None else 999
                        if gap <= 60 and (gap < best_days or (gap == best_days and (cand_idx is None or idx < cand_idx))):
                            best_days = gap
                            cand_idx = idx
            if cand_idx is not None:
                tj = rem_tds_journals[cand_idx]
                used_ven.add(tj["id"])
                grp["ven_items"].append(tj)
                grp["ven_docs"] = _format_doc_list(grp["ven_items"], is_our=False)
                grp["ven_net"] = round(sum(x["net_amount"] for x in grp["ven_items"]), 2)
                grp["diff"] = round(grp["our_net"] - grp["ven_net"], 2)
                grp["ven_tds"] = round(
                    sum(
                        x.get("inline_tds", 0.0)
                        + (x["net_amount"] if x.get("category") == "TDS Journal" else 0.0)
                        for x in grp["ven_items"]
                    ),
                    2,
                )
                grp["tds_diff"] = round(grp["our_tds"] - grp["ven_tds"], 2)
                if abs(grp["diff"]) <= 0.01:
                    grp["status"] = "Matched"
                    grp["match_rule"] += " + Unlinked TDS Journal"
                    grp["remark"] = f"Matched after linking unreferenced TDS journal ({tj['vch_no']})"
                elif abs(grp["diff"]) <= roundoff_tolerance:
                    grp["status"] = "Matched (Round-Off)"
                    grp["remark"] = f"Matched with round-off {grp['diff']:+.2f} after linking TDS journal"

    # ------------------------------------------------------------------
    # PASS 1D: Link Our Credit / TDS Rectification Notes (e.g. SAP KG) to Invoice Groups
    # ------------------------------------------------------------------
    our_notes = [
        o
        for o in our_in_period
        if o["id"] not in used_our and o["category"] in {"Credit/TDS Note"}
    ]
    for note in our_notes:
        # Find invoice groups referenced by SAP doc_no, ext_ref, or tokens in text
        note_keys = set()
        if note.get("ext_ref_key"):
            note_keys.add(note["ext_ref_key"])
        for tok in note.get("tokens", []):
            note_keys.add(normalize_ref_key(tok))

        # Check text for short invoice suffixes like "& 092" when full prefix STBS/2025-26/093 is present
        text_upper = (note.get("text") or "").upper()
        matched_grp_indices: list[int] = []
        for idx, grp in enumerate(invoice_groups):
            grp_keys = set()
            grp_refs = []
            for oi in grp["our_items"]:
                if oi.get("doc_no"):
                    grp_keys.add(normalize_ref_key(oi["doc_no"]))
                if oi.get("ext_ref_key"):
                    grp_keys.add(oi["ext_ref_key"])
                    grp_refs.append(oi["ext_ref"].upper())
            if grp_keys & note_keys:
                matched_grp_indices.append(idx)
                continue
            # Check if text contains trailing invoice segment (e.g. "/093 & 092" -> "092")
            for ref in grp_refs:
                tail = ref.split("/")[-1] if "/" in ref else ""
                prefix = ref.split("/")[0] if "/" in ref else ""
                if (
                    tail
                    and len(tail) >= 3
                    and len(prefix) >= 3
                    and prefix[:4] in text_upper
                    and re.search(rf"\b{re.escape(tail)}\b", text_upper)
                ):
                    matched_grp_indices.append(idx)
                    break

        if matched_grp_indices:
            # Merge all referenced invoice groups + this rectification note!
            matched_grp_indices = sorted(set(matched_grp_indices))
            first_idx = matched_grp_indices[0]
            merged_our = []
            merged_ven = []
            for idx in matched_grp_indices:
                merged_our.extend(invoice_groups[idx]["our_items"])
                merged_ven.extend(invoice_groups[idx]["ven_items"])
            merged_our.append(note)
            used_our.add(note["id"])

            new_grp = _make_group(
                invoice_groups[first_idx]["group_id"],
                "Matched (TDS Rectified)"
                if abs(sum(x["net_amount"] for x in merged_our) - sum(x["net_amount"] for x in merged_ven)) <= 0.01
                else "Amount / TDS Mismatch",
                "Invoice + TDS/Credit Note Rectification",
                merged_our,
                merged_ven,
                f"Rectified via {note['doc_no']} ({note.get('text') or note['ext_ref']})",
            )
            invoice_groups[first_idx] = new_grp
            for idx in reversed(matched_grp_indices[1:]):
                invoice_groups.pop(idx)

    # ------------------------------------------------------------------
    # PASS 1E: Fallback Invoice Match by Exact Net/Gross Amount + Date Window
    # ------------------------------------------------------------------
    rem_our_inv2 = [o for o in our_invoices if o["id"] not in used_our]
    rem_ven_inv2 = [v for v in ven_invoices if v["id"] not in used_ven]
    ven_inv2_by_paise: dict[int, list[tuple[int, dict[str, Any]]]] = {}
    for idx, v in enumerate(rem_ven_inv2):
        v_tds_sum = sum(x["net_amount"] for x in linked_tds_by_inv_id.get(v["id"], []))
        v_eff_net = round(v["net_amount"] + v_tds_sum, 2)
        ven_inv2_by_paise.setdefault(int(round(v_eff_net * 100)), []).append((idx, v))

    for o in rem_our_inv2:
        if o["id"] in used_our:
            continue
        best_v = None
        best_idx = 10**9
        best_gap = 9999
        tgt = int(round(o["net_amount"] * 100))
        for b in (tgt - 1, tgt, tgt + 1):
            for idx, v in ven_inv2_by_paise.get(b, ()):
                if v["id"] in used_ven:
                    continue
                gap = _days_between(o["doc_date"], v["date"])
                if gap is not None and gap <= 10 and (gap < best_gap or (gap == best_gap and idx < best_idx)):
                    best_gap = gap
                    best_idx = idx
                    best_v = v
        if best_v is not None:
            _consume_invoice_match([o], [best_v], "Invoice Amount & Date Match")

    groups.extend(invoice_groups)

    # ------------------------------------------------------------------
    # PASS 2: Payment Matching
    # ------------------------------------------------------------------
    our_pays = [
        o for o in our_in_period if o["id"] not in used_our and o["category"] == "Payment"
    ]
    ven_pays = [
        v
        for v in ven_in_period
        if v["id"] not in used_ven and v["category"] in {"Payment", "Credit/TDS Note"}
    ]

    # Pass 2A: 1-to-1 Exact Amount within date tolerance (closest date first)
    ven_pays_by_paise: dict[int, list[dict[str, Any]]] = {}
    for v in ven_pays:
        ven_pays_by_paise.setdefault(int(round(v["net_amount"] * 100)), []).append(v)

    exact_pairs: list[tuple[int, float, dict[str, Any], dict[str, Any]]] = []
    for o in our_pays:
        tgt = int(round(o["net_amount"] * 100))
        o_dt = o["doc_date"] or o["posting_date"]
        for b in (tgt - 1, tgt, tgt + 1):
            for v in ven_pays_by_paise.get(b, ()):
                if abs(o["net_amount"] - v["net_amount"]) <= 0.01:
                    d_gap = _days_between(o_dt, v["date"])
                    if d_gap is None or d_gap <= payment_date_tolerance_days:
                        exact_pairs.append((d_gap if d_gap is not None else 999, abs(o["net_amount"]), o, v))
    exact_pairs.sort(key=lambda t: (t[0], t[2]["doc_date"], t[3]["date"]))

    for d_gap, _, o, v in exact_pairs:
        if o["id"] in used_our or v["id"] in used_ven:
            continue
        used_our.add(o["id"])
        used_ven.add(v["id"])
        groups.append(
            _make_group(
                next_id(),
                "Matched",
                "Payment 1-to-1 (Exact Amount & Date)",
                [o],
                [v],
                f"Matched ({d_gap}d date gap)" if d_gap else "Matched exact date & amount",
            )
        )

    # Pass 2B: Grouped Reference / Clearing Batch (Many-to-1)
    rem_our_pays = [o for o in our_pays if o["id"] not in used_our]
    rem_ven_pays = [v for v in ven_pays if v["id"] not in used_ven]

    # Group Our payments by non-empty ext_ref (like UTR FCM-250911IL2YES) or clearing_doc
    batch_buckets: dict[str, list[dict[str, Any]]] = {}
    for o in rem_our_pays:
        if o.get("ext_ref_key"):
            batch_buckets.setdefault(f"REF:{o['ext_ref_key']}", []).append(o)
        if o.get("clearing_doc"):
            batch_buckets.setdefault(f"CLR:{o['clearing_doc']}", []).append(o)

    rem_ven_pays_by_paise: dict[int, list[tuple[int, dict[str, Any]]]] = {}
    for idx, v in enumerate(rem_ven_pays):
        rem_ven_pays_by_paise.setdefault(int(round(v["net_amount"] * 100)), []).append((idx, v))

    for b_key, b_items in batch_buckets.items():
        if len(b_items) < 2 or any(x["id"] in used_our for x in b_items):
            continue
        b_sum = round(sum(x["net_amount"] for x in b_items), 2)
        tgt = int(round(b_sum * 100))
        cands_2b: list[tuple[int, dict[str, Any]]] = []
        for b in (tgt - 1, tgt, tgt + 1):
            cands_2b.extend(rem_ven_pays_by_paise.get(b, ()))
        if len(cands_2b) > 1:
            cands_2b.sort(key=lambda x: x[0])
        for _, v in cands_2b:
            if v["id"] in used_ven:
                continue
            if abs(b_sum - v["net_amount"]) <= 0.01:
                # Check at least one payment in batch is within tolerance of vendor date
                gaps = [_days_between(x["doc_date"] or x["posting_date"], v["date"]) for x in b_items]
                valid_gaps = [g for g in gaps if g is not None]
                if not valid_gaps or min(valid_gaps) <= payment_date_tolerance_days:
                    for x in b_items:
                        used_our.add(x["id"])
                    used_ven.add(v["id"])
                    groups.append(
                        _make_group(
                            next_id(),
                            "Matched (Grouped Batch)",
                            f"Grouped Payments ({b_key})",
                            b_items,
                            [v],
                            f"{len(b_items)} entries combined to match vendor receipt",
                        )
                    )
                    break

    # Pass 2C: Payment Net-of-TDS / WHT Match (e.g. 305,030 - 30,503 WHT = 274,527)
    rem_our_pays = [o for o in our_pays if o["id"] not in used_our and o.get("tds_amount", 0.0) > 0]
    rem_ven_pays = [v for v in ven_pays if v["id"] not in used_ven]
    ven_pays_by_int: dict[int, list[tuple[int, dict[str, Any]]]] = {}
    for idx, v in enumerate(rem_ven_pays):
        ven_pays_by_int.setdefault(int(round(v["net_amount"])), []).append((idx, v))

    for o in rem_our_pays:
        if o["id"] in used_our:
            continue
        net_after_wht = round(o["net_amount"] - o["tds_amount"], 2)
        lo_b = int(round(net_after_wht - roundoff_tolerance)) - 1
        hi_b = int(round(net_after_wht + roundoff_tolerance)) + 1
        cands_2c: list[tuple[int, dict[str, Any]]] = []
        for b in range(lo_b, hi_b + 1):
            cands_2c.extend(ven_pays_by_int.get(b, ()))
        if len(cands_2c) > 1:
            cands_2c.sort(key=lambda x: x[0])
        for _, v in cands_2c:
            if v["id"] in used_ven:
                continue
            if abs(net_after_wht - v["net_amount"]) <= roundoff_tolerance:
                d_gap = _days_between(o["doc_date"] or o["posting_date"], v["date"])
                if d_gap is None or d_gap <= payment_date_tolerance_days:
                    used_our.add(o["id"])
                    used_ven.add(v["id"])
                    diff_val = round(o["net_amount"] - v["net_amount"], 2)
                    groups.append(
                        _make_group(
                            next_id(),
                            "Matched (Payment TDS Diff)",
                            "Payment Gross vs Net-of-WHT",
                            [o],
                            [v],
                            f"Our payment includes TDS {o['tds_amount']:,.2f}; vendor recorded net receipt {v['net_amount']:,.2f} (Diff {diff_val:+,.2f})",
                        )
                    )
                    break

    # Pass 2D: Bank Round-Off / Minor Tolerance Payment Match (e.g. 37.00 vs 36.64 + 0.36 Round Off)
    rem_our_pays = [o for o in our_pays if o["id"] not in used_our]
    rem_ven_pays = [v for v in ven_pays if v["id"] not in used_ven]
    ven_2d_by_int: dict[int, list[tuple[int, dict[str, Any]]]] = {}
    ven_2d_by_bank: dict[int, list[tuple[int, dict[str, Any]]]] = {}
    for idx, v in enumerate(rem_ven_pays):
        ven_2d_by_int.setdefault(int(round(v["net_amount"])), []).append((idx, v))
        ven_2d_by_bank.setdefault(int(round(v.get("bank_amount", v["net_amount"]))), []).append((idx, v))

    for o in rem_our_pays:
        if o["id"] in used_our:
            continue
        amt = o["net_amount"]
        lo_b = int(round(amt - roundoff_tolerance)) - 1
        hi_b = int(round(amt + roundoff_tolerance)) + 1
        seen_idx: set[int] = set()
        cands_2d: list[tuple[int, dict[str, Any]]] = []
        for b in range(lo_b, hi_b + 1):
            for idx, v in ven_2d_by_int.get(b, ()):
                if idx not in seen_idx:
                    seen_idx.add(idx)
                    cands_2d.append((idx, v))
        b_amt = int(round(amt))
        for b in (b_amt - 1, b_amt, b_amt + 1):
            for idx, v in ven_2d_by_bank.get(b, ()):
                if idx not in seen_idx:
                    seen_idx.add(idx)
                    cands_2d.append((idx, v))
        if len(cands_2d) > 1:
            cands_2d.sort(key=lambda x: x[0])

        o_dt = o["doc_date"] or o["posting_date"]
        for _, v in cands_2d:
            if v["id"] in used_ven:
                continue
            d_gap = _days_between(o_dt, v["date"])
            if d_gap is not None and d_gap > payment_date_tolerance_days:
                continue
            bank_match = abs(amt - v.get("bank_amount", amt)) <= 0.05
            tol_match = abs(amt - v["net_amount"]) <= roundoff_tolerance
            if bank_match or tol_match:
                used_our.add(o["id"])
                used_ven.add(v["id"])
                diff_val = round(amt - v["net_amount"], 2)
                groups.append(
                    _make_group(
                        next_id(),
                        "Matched (Round-Off)",
                        "Payment Bank/Round-Off Match",
                        [o],
                        [v],
                        f"Matched with round-off {diff_val:+.2f}"
                        + (f" (Vendor bank line {v['bank_amount']:,.2f})" if bank_match and v.get("sub_roundoff") else ""),
                    )
                )
                break

    # Pass 2E: Date-window subset-sum match (multiple split payments = 1 payment)
    rem_our_pays = [o for o in our_pays if o["id"] not in used_our]
    rem_ven_pays = [v for v in ven_pays if v["id"] not in used_ven]
    our_pay_ords = [_date_ordinal(o["doc_date"] or o["posting_date"]) for o in rem_our_pays]
    for v in rem_ven_pays:
        if v["id"] in used_ven:
            continue
        v_ord = _date_ordinal(v["date"])
        near_our = [
            o
            for o, o_ord in zip(rem_our_pays, our_pay_ords)
            if o["id"] not in used_our
            and (0 if (o_ord is None or v_ord is None) else abs(o_ord - v_ord)) <= payment_date_tolerance_days
        ]
        if len(near_our) < 2:
            continue
        subset = _find_subset_match(v["net_amount"], near_our, max_size=4, tolerance=0.05)
        if subset:
            for x in subset:
                used_our.add(x["id"])
            used_ven.add(v["id"])
            groups.append(
                _make_group(
                    next_id(),
                    "Matched (Grouped Batch)",
                    "Multi-Payment Subset Match",
                    subset,
                    [v],
                    f"{len(subset)} payments within {payment_date_tolerance_days}d sum to vendor receipt",
                )
            )

    # ------------------------------------------------------------------
    # PASS 3: Internal Contra / Self-Cancelling Detection on Remaining Unmatched
    # ------------------------------------------------------------------
    rem_our_all = [o for o in our_in_period if o["id"] not in used_our]
    rem_ven_all = [v for v in ven_in_period if v["id"] not in used_ven]

    if enable_contra_detection:
        # 3A: Same doc_no opposite sign reversals in Our Books
        by_doc: dict[str, list[dict[str, Any]]] = {}
        for o in rem_our_all:
            if o.get("doc_no"):
                by_doc.setdefault(f"{o['source']}:{o['doc_no']}", []).append(o)
        for key, items in by_doc.items():
            if len(items) >= 2 and abs(sum(x["net_amount"] for x in items)) <= 0.01:
                for x in items:
                    used_our.add(x["id"])
                groups.append(
                    _make_group(
                        next_id(),
                        "Internal Contra (Net ₹0)",
                        "Self-Cancelling Document Reversal",
                        items,
                        [],
                        f"Reversed / cancelled within {items[0]['source']} (Net 0.00)",
                    )
                )

        # 3B: Same-source subset netting to 0 (e.g. Dynamics pre-period invoice + payments)
        for src_name in ("Dynamics", "SAP"):
            pool = [o for o in our_in_period if o["id"] not in used_our and o["source"] == src_name]
            if 2 <= len(pool) <= 12 and abs(sum(x["net_amount"] for x in pool)) <= 0.01:
                for x in pool:
                    used_our.add(x["id"])
                groups.append(
                    _make_group(
                        next_id(),
                        "Internal Contra (Net ₹0)",
                        f"Settled {src_name} Group (Net ₹0)",
                        pool,
                        [],
                        f"Unmatched {src_name} entries internally net to 0.00",
                    )
                )
            elif len(pool) > 2:
                # Check smaller subsets of size 2..4 inside same source
                pos_pool = [x for x in pool if x["net_amount"] > 0]
                pos_by_paise: dict[int, list[dict[str, Any]]] = {}
                for p in pos_pool:
                    pos_by_paise.setdefault(int(round(p["net_amount"] * 100)), []).append(p)

                for neg in [x for x in pool if x["net_amount"] < 0]:
                    if neg["id"] in used_our:
                        continue
                    # 1-to-1 exact opposite
                    tgt_p = int(round(-neg["net_amount"] * 100))
                    hit_pos = None
                    for b in (tgt_p - 1, tgt_p, tgt_p + 1):
                        hit_pos = next(
                            (p for p in pos_by_paise.get(b, ()) if p["id"] not in used_our and abs(p["net_amount"] + neg["net_amount"]) <= 0.01),
                            None,
                        )
                        if hit_pos:
                            break
                    if hit_pos:
                        used_our.add(neg["id"])
                        used_our.add(hit_pos["id"])
                        groups.append(
                            _make_group(
                                next_id(),
                                "Internal Contra (Net ₹0)",
                                f"Settled {src_name} Pair (Net ₹0)",
                                [neg, hit_pos],
                                [],
                                f"Self-settled inside {src_name} (Net 0.00)",
                            )
                        )
                        continue
                    pos_cands = [x for x in pos_pool if x["id"] not in used_our]
                    sub = _find_subset_match(-neg["net_amount"], pos_cands, max_size=4, tolerance=0.05)
                    if sub:
                        used_our.add(neg["id"])
                        for x in sub:
                            used_our.add(x["id"])
                        groups.append(
                            _make_group(
                                next_id(),
                                "Internal Contra (Net ₹0)",
                                f"Settled {src_name} Batch (Net ₹0)",
                                [neg] + sub,
                                [],
                                f"Invoice & payments settled internally inside {src_name} (Net 0.00)",
                            )
                        )

        # 3C: Vendor internal reversals netting to 0
        rem_ven_all = [v for v in ven_in_period if v["id"] not in used_ven]
        ven_pos_by_ref: dict[str, list[dict[str, Any]]] = {}
        for p in rem_ven_all:
            if p["net_amount"] > 0 and p.get("primary_ref_key"):
                ven_pos_by_ref.setdefault(p["primary_ref_key"], []).append(p)
        for neg in [x for x in rem_ven_all if x["net_amount"] < 0]:
            if neg["id"] in used_ven or not neg.get("primary_ref_key"):
                continue
            hit_pos = next(
                (
                    p
                    for p in ven_pos_by_ref.get(neg["primary_ref_key"], ())
                    if p["id"] not in used_ven
                    and abs(p["net_amount"] + neg["net_amount"]) <= 0.01
                ),
                None,
            )
            if hit_pos:
                used_ven.add(neg["id"])
                used_ven.add(hit_pos["id"])
                groups.append(
                    _make_group(
                        next_id(),
                        "Internal Contra (Net ₹0)",
                        "Vendor Self-Cancelling Pair",
                        [],
                        [neg, hit_pos],
                        "Reversed within Vendor statement (Net 0.00)",
                    )
                )

    # ------------------------------------------------------------------
    # PASS 4: Remaining Unmatched + Post-Period Entries
    # ------------------------------------------------------------------
    for o in our_in_period:
        if o["id"] not in used_our:
            groups.append(
                _make_group(
                    next_id(),
                    "Only in Our Books",
                    "Unmatched",
                    [o],
                    [],
                    "Present in Our Books (within period), not found in Vendor Ledger",
                )
            )

    # First emit unmatched Vendor Invoices bundled with their unused linked TDS / Credit Note rows
    for v in ven_in_period:
        if v["id"] in used_ven or v.get("category") != "Invoice":
            continue
        bundle = [v]
        used_ven.add(v["id"])
        for extra in linked_tds_by_inv_id.get(v["id"], []) + linked_cn_by_inv_id.get(v["id"], []):
            if extra["id"] not in used_ven:
                bundle.append(extra)
                used_ven.add(extra["id"])
        b_net = round(sum(x["net_amount"] for x in bundle), 2)
        is_contra = len(bundle) > 1 and abs(b_net) <= 0.01
        groups.append(
            _make_group(
                next_id(),
                "Internal Contra (Net ₹0)" if is_contra else "Only in Vendor Books",
                "Vendor Invoice + Linked CN/TDS (Net ₹0)" if is_contra else "Unmatched",
                [],
                bundle,
                "Cancelled / settled within Vendor statement (Net 0.00)"
                if is_contra
                else "Present in Vendor Ledger, not found in Our Books",
            )
        )

    for v in ven_in_period:
        if v["id"] not in used_ven:
            used_ven.add(v["id"])
            groups.append(
                _make_group(
                    next_id(),
                    "Only in Vendor Books",
                    "Unmatched",
                    [],
                    [v],
                    "Present in Vendor Ledger, not found in Our Books",
                )
            )

    for o in our_post_period:
        groups.append(
            _make_group(
                next_id(),
                "Post-Period (After Cutoff)",
                f"Date > {eff_cutoff}",
                [o],
                [],
                f"Entry posted after vendor cutoff date ({eff_cutoff})",
            )
        )

    for v in ven_post_period:
        groups.append(
            _make_group(
                next_id(),
                "Post-Period (After Cutoff)",
                f"Vendor Date > {eff_cutoff}",
                [],
                [v],
                f"Vendor entry dated after cutoff ({eff_cutoff})",
            )
        )

    # Sort groups cleanly: discrepancies & non-zero diffs first or chronological?
    # Let's keep chronological by earliest date across our_date / ven_date
    groups.sort(key=lambda g: (g["our_date"] or g["ven_date"] or "9999-99-99", g["group_id"]))

    # ------------------------------------------------------------------
    # BRIDGE & SUMMARY CALCULATIONS
    # ------------------------------------------------------------------
    our_combined_total = round(sum(x["net_amount"] for x in our_all), 2)
    our_post_total = round(sum(x["net_amount"] for x in our_post_period), 2)
    our_asof_total = round(our_combined_total - our_post_total, 2)

    ven_in_period_total = round(sum(x["net_amount"] for x in ven_in_period), 2)
    ven_opening = vendor_parsed["summary"].get("opening_balance", 0.0)
    ven_asof_total = round(ven_in_period_total + ven_opening, 2)
    ven_reported_closing = vendor_parsed["summary"].get("closing_balance_our_sign")
    ven_full_computed = vendor_parsed["summary"].get("computed_net_our_sign", ven_asof_total)

    # Categorized variance totals (diff = our_net - ven_net for in-period groups)
    pay_tds_diff = round(sum(g["diff"] for g in groups if g["status"] == "Matched (Payment TDS Diff)"), 2)
    inv_mismatch_diff = round(sum(g["diff"] for g in groups if g["status"] == "Amount / TDS Mismatch"), 2)
    roundoff_diff = round(sum(g["diff"] for g in groups if g["status"] == "Matched (Round-Off)"), 2)
    only_our_diff = round(sum(g["diff"] for g in groups if g["status"] == "Only in Our Books"), 2)
    only_ven_diff = round(sum(g["diff"] for g in groups if g["status"] == "Only in Vendor Books"), 2)
    contra_diff = round(sum(g["diff"] for g in groups if g["status"] == "Internal Contra (Net ₹0)"), 2)

    explained_in_period_diff = round(
        pay_tds_diff + inv_mismatch_diff + roundoff_diff + only_our_diff + only_ven_diff + contra_diff,
        2,
    )
    raw_gap_combined = round(our_combined_total - ven_full_computed, 2)
    raw_gap_asof = round(our_asof_total - ven_asof_total, 2)
    # Check exact bridge identity:
    # (our_asof_total - explained_in_period_diff) == ven_in_period_total,
    # and ven_in_period_total + ven_opening == ven_asof_total.
    unexplained_variance = round((our_asof_total - explained_in_period_diff + ven_opening) - ven_asof_total, 2)

    status_counts: dict[str, int] = {}
    for g in groups:
        status_counts[g["status"]] = status_counts.get(g["status"], 0) + 1

    matched_statuses = {
        "Matched",
        "Matched (TDS Rectified)",
        "Matched (Grouped Batch)",
        "Matched (Round-Off)",
        "Internal Contra (Net ₹0)",
    }
    in_period_groups = [g for g in groups if g["status"] != "Post-Period (After Cutoff)"]
    matched_count = sum(1 for g in in_period_groups if g["status"] in matched_statuses)
    match_rate = round((matched_count / len(in_period_groups) * 100.0), 1) if in_period_groups else 100.0

    bridge = [
        {
            "step": "Our Combined Books Balance (Dynamic + Filtered SAP)",
            "amount": our_combined_total,
            "note": f"{combined_books['summary']['combined_count']} entries ({combined_books['summary']['dynamic_count']} Dynamic + {combined_books['summary']['sap_kept_count']} SAP)",
        },
        {
            "step": f"Less: Post-Period Entries (After {eff_cutoff})" if eff_cutoff else "Less: Post-Period Entries",
            "amount": round(-our_post_total, 2),
            "note": f"{len(our_post_period)} entry(ies) dated after vendor statement cutoff",
        },
        {
            "step": f"Our Books Balance As-Of Cutoff ({eff_cutoff or 'Period End'})",
            "amount": our_asof_total,
            "note": "In-period net balance (Negative = Payable, Positive = Advance)",
            "is_subtotal": True,
        },
        {
            "step": "Less: Payment WHT / Advance TDS Unbooked by Vendor",
            "amount": round(-pay_tds_diff, 2),
            "note": "TDS deducted on payments not yet credited by vendor",
        },
        {
            "step": "Less/Add: Invoice Amount / TDS Mismatches",
            "amount": round(-inv_mismatch_diff, 2),
            "note": "Matched-reference invoices with net/TDS variance",
        },
        {
            "step": "Less/Add: Net Round-Off Differences",
            "amount": round(-roundoff_diff, 2),
            "note": "Paisa / minor round-off variances",
        },
        {
            "step": "Less: Entries Only in Our Books (Missing in Vendor)",
            "amount": round(-only_our_diff, 2),
            "note": f"{status_counts.get('Only in Our Books', 0)} entry(ies)",
        },
        {
            "step": "Add: Entries Only in Vendor Books (Missing in Our Books)",
            "amount": round(-only_ven_diff, 2),
            "note": f"{status_counts.get('Only in Vendor Books', 0)} entry(ies)",
        },
    ]
    if abs(ven_opening) > 0.01:
        bridge.append(
            {
                "step": "Add: Vendor Opening Balance (Pre-Period)",
                "amount": round(ven_opening, 2),
                "note": "Opening balance present on vendor ledger",
            }
        )
    bridge.append(
        {
            "step": "Reconciled Vendor Balance (Our Perspective)",
            "amount": ven_asof_total,
            "note": (
                f"Vendor Closing: {abs(ven_asof_total):,.2f} "
                + ("Payable (Vendor Dr)" if ven_asof_total < 0 else "Advance (Vendor Cr)")
            ),
            "is_subtotal": True,
        }
    )
    bridge.append(
        {
            "step": "Unexplained Variance",
            "amount": unexplained_variance,
            "note": "Must be 0.00 when all period differences are accounted for",
            "is_final": True,
        }
    )

    discrepancies = [
        g
        for g in groups
        if g["status"]
        not in {
            "Matched",
            "Matched (TDS Rectified)",
            "Matched (Grouped Batch)",
            "Internal Contra (Net ₹0)",
        }
    ]

    return {
        "cutoff_date": eff_cutoff,
        "summary": {
            "our_combined_total": our_combined_total,
            "our_post_period_total": our_post_total,
            "our_asof_total": our_asof_total,
            "vendor_closing_our_sign": ven_asof_total,
            "vendor_reported_closing": ven_reported_closing,
            "vendor_closing_tag": vendor_parsed["summary"].get("closing_balance_tag", ""),
            "raw_gap_combined": raw_gap_combined,
            "raw_gap_asof": raw_gap_asof,
            "unexplained_variance": unexplained_variance,
            "match_rate_pct": match_rate,
            "total_groups": len(groups),
            "discrepancy_count": len(discrepancies),
            "status_counts": status_counts,
            "our_total_tds": round(
                sum(
                    g["our_tds"]
                    for g in in_period_groups
                    if g["status"] != "Internal Contra (Net ₹0)"
                ),
                2,
            ),
            "vendor_total_tds": round(
                sum(
                    g["ven_tds"]
                    for g in in_period_groups
                    if g["status"] != "Internal Contra (Net ₹0)"
                ),
                2,
            ),
        },
        "bridge": bridge,
        "groups": groups,
        "discrepancies": discrepancies,
    }
