"""Local JSON storage for Vendor Format Profiles and Semantic Preflight Verification."""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import os
import re
from pathlib import Path
from typing import Any

DEFAULT_PROFILES_PATH = Path(__file__).resolve().parent.parent / "data" / "vendor_profiles.json"


def _norm_h(h: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", (h or "").lower()).strip()


def compute_header_fingerprint(headers: list[str]) -> str:
    tokens = [_norm_h(h) for h in headers if (h or "").strip()]
    sig = "|".join(tokens)
    return hashlib.sha256(sig.encode("utf-8")).hexdigest()[:16]


def load_profiles(profiles_path: Path = DEFAULT_PROFILES_PATH) -> list[dict[str, Any]]:
    if not profiles_path.exists():
        return []
    try:
        data = json.loads(profiles_path.read_text(encoding="utf-8"))
        return data if isinstance(data, list) else []
    except Exception:
        return []


def _write_profiles(profiles: list[dict[str, Any]], profiles_path: Path = DEFAULT_PROFILES_PATH) -> None:
    profiles_path.parent.mkdir(parents=True, exist_ok=True)
    tmp = profiles_path.with_suffix(".tmp")
    tmp.write_text(json.dumps(profiles, indent=2, ensure_ascii=False), encoding="utf-8")
    os.replace(tmp, profiles_path)


def save_profile(profile: dict[str, Any], profiles_path: Path = DEFAULT_PROFILES_PATH) -> dict[str, Any]:
    profiles = load_profiles(profiles_path)
    fp = (profile.get("header_fingerprint") or "").strip()
    pid = (profile.get("id") or "").strip() or (fp or hashlib.sha256((profile.get("label") or "profile").encode("utf-8")).hexdigest()[:12])
    now_iso = dt.datetime.now(dt.timezone.utc).isoformat()

    record = {
        "id": pid,
        "label": (profile.get("label") or "Saved Format Profile").strip(),
        "header_fingerprint": fp,
        "vendor_name": (profile.get("vendor_name") or "").strip(),
        "sheet_name": profile.get("sheet_name") or None,
        "header_row": profile.get("header_row") or None,
        "column_map": profile.get("column_map") or {},
        "sign_mode": profile.get("sign_mode") or "auto",
        "doc_type_overrides": profile.get("doc_type_overrides") or {},
        "updated_at": now_iso,
    }

    idx = next((i for i, p in enumerate(profiles) if p.get("id") == pid or (fp and p.get("header_fingerprint") == fp)), None)
    if idx is not None:
        profiles[idx] = record
    else:
        profiles.insert(0, record)

    _write_profiles(profiles, profiles_path)
    return record


def delete_profile(profile_id: str, profiles_path: Path = DEFAULT_PROFILES_PATH) -> bool:
    profiles = load_profiles(profiles_path)
    new_list = [p for p in profiles if p.get("id") != profile_id]
    if len(new_list) == len(profiles):
        return False
    _write_profiles(new_list, profiles_path)
    return True


def find_matching_profile(
    headers: list[str],
    profiles_path: Path = DEFAULT_PROFILES_PATH,
) -> dict[str, Any] | None:
    fp = compute_header_fingerprint(headers)
    if not fp:
        return None
    for p in load_profiles(profiles_path):
        if p.get("header_fingerprint") == fp:
            return p
    return None


def build_preflight_report(
    sap_parsed: dict[str, Any] | None,
    dyn_parsed: dict[str, Any] | None,
    combined: dict[str, Any],
    vendor_parsed: dict[str, Any],
    zoho_parsed: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Build Stage-1 semantic verification report checked before running reconciliation."""
    blocking_issues: list[str] = list(vendor_parsed.get("validation_errors", []))
    review_items: list[str] = []

    comb_sum = combined["summary"]
    ven_sum = vendor_parsed["summary"]
    ven_meta = vendor_parsed["metadata"]

    if comb_sum.get("combined_count", 0) == 0:
        blocking_issues.append("Combined Our Books has 0 active rows (check SAP/Dynamic/Tally uploads and filters).")

    if ven_sum.get("sign_polarity_ok") is False:
        blocking_issues.append(
            "Vendor Invoice and Payment signs appear inverted relative to selected Sign Orientation. "
            "Open 'Inspect / Map' and switch Sign Orientation."
        )

    if sap_parsed:
        for w in sap_parsed.get("warnings", []):
            review_items.append(f"SAP: {w}")
    if dyn_parsed:
        src_lbl = dyn_parsed.get("source_type", "Dynamic")
        for w in dyn_parsed.get("warnings", []):
            review_items.append(f"{src_lbl}: {w}")
    if zoho_parsed:
        for w in zoho_parsed.get("warnings", []):
            review_items.append(f"Zoho: {w}")
    for w in vendor_parsed.get("warnings", []):
        review_items.append(f"Vendor: {w}")

    cov = ven_sum.get("invoice_ref_coverage_pct", 100.0)
    if cov < 60.0 and any(e["category"] == "Invoice" for e in vendor_parsed["entries"]):
        review_items.append(
            f"Vendor: only {cov}% of Vendor Invoices have an extracted Invoice Ref key — check 'Voucher / Invoice No.' & 'Reference' mapping in Inspector."
        )

    our_inv_keys = {
        e["ext_ref_key"]
        for e in combined["entries"]
        if e["category"] == "Invoice" and e.get("ext_ref_key")
    }
    ven_inv_keys = {
        e["primary_ref_key"]
        for e in vendor_parsed["entries"]
        if e["category"] == "Invoice" and e.get("primary_ref_key")
    }
    direct_key_overlap = len(our_inv_keys & ven_inv_keys)

    return {
        "ready_to_reconcile": len(blocking_issues) == 0,
        "blocking_issues": blocking_issues,
        "review_items": list(dict.fromkeys(review_items)),
        "sap_check": {
            "present": bool(sap_parsed),
            "files": sap_parsed.get("filenames", [sap_parsed["filename"]]) if sap_parsed else [],
            "raw_count": comb_sum["sap_raw_count"],
            "kept_count": comb_sum["sap_kept_count"],
            "excluded_count": comb_sum["sap_excluded_count"],
            "uk_count": comb_sum["uk_count"],
            "ab_count": comb_sum.get("ab_count", 0),
            "not_consider_count": comb_sum["not_consider_count"],
            "cross_sap_dupe_count": comb_sum.get("cross_sap_dupe_count", 0),
            "cross_file_dupe_count": comb_sum.get("cross_file_dupe_count", 0),
            "kept_total": comb_sum["sap_kept_total"],
        },
        "dynamic_check": {
            "present": bool(dyn_parsed),
            "source_type": dyn_parsed.get("source_type", "Dynamic") if dyn_parsed else None,
            "filename": dyn_parsed["filename"] if dyn_parsed else None,
            "count": comb_sum["dynamic_count"],
            "total": comb_sum["dynamic_total"],
            "tds_column": dyn_parsed.get("tds_column") if dyn_parsed else None,
            "tds_total": dyn_parsed.get("tds_total", 0.0) if dyn_parsed else 0.0,
            "blank_jv_count": dyn_parsed.get("blank_jv_count", 0) if dyn_parsed else 0,
        },
        "zoho_check": {
            "present": bool(zoho_parsed),
            "source_type": "Zoho" if zoho_parsed else None,
            "filename": zoho_parsed["filename"] if zoho_parsed else None,
            "count": comb_sum.get("zoho_count", 0),
            "total": comb_sum.get("zoho_total", 0.0),
            "tds_total": zoho_parsed.get("tds_total", 0.0) if zoho_parsed else 0.0,
        },
        "vendor_check": {
            "filename": vendor_parsed["filename"],
            "header_row": vendor_parsed["header_row"],
            "header_fingerprint": compute_header_fingerprint(vendor_parsed["headers"]),
            "vendor_name": ven_meta.get("vendor_name") or "",
            "party_name": ven_meta.get("party_name") or "",
            "period_text": ven_meta.get("period_text") or f"{ven_meta.get('effective_period_start')} to {ven_meta.get('effective_period_end')}",
            "sign_mode": vendor_parsed["sign_mode"],
            "column_map": vendor_parsed["column_map"],
            "count": ven_sum["count"],
            "total_debit": ven_sum["total_debit"],
            "total_credit": ven_sum["total_credit"],
            "opening_balance": ven_sum["opening_balance"],
            "closing_balance_reported": ven_sum["closing_balance_reported"],
            "closing_balance_our_sign": ven_sum["closing_balance_our_sign"],
            "computed_net_our_sign": ven_sum["computed_net_our_sign"],
            "balance_check_ok": ven_sum["balance_check_ok"],
            "balance_check_diff": ven_sum["balance_check_diff"],
            "sign_polarity_ok": ven_sum["sign_polarity_ok"],
            "invoice_ref_coverage_pct": cov,
            "direct_invoice_key_overlap": direct_key_overlap,
            "our_unique_invoice_keys": len(our_inv_keys),
            "vendor_unique_invoice_keys": len(ven_inv_keys),
        },
        "doc_type_breakdown": vendor_parsed.get("doc_type_breakdown", []),
        "vendor_sample_rows": [
            {
                "row_number": e["row_number"],
                "date": e["date"],
                "vch_type": e["vch_type"],
                "vch_no": e["vch_no"],
                "ref": e["ref"],
                "primary_ref": e["primary_ref"],
                "category": e["category"],
                "debit": e["debit"],
                "credit": e["credit"],
                "tds_col": e["tds_col"],
            }
            for e in vendor_parsed["entries"][:8]
        ],
    }
