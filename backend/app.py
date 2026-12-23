"""FastAPI backend for the Automated Vendor Reconciliation Studio."""

from __future__ import annotations

import hashlib
import json
import re
import uuid
from collections import OrderedDict
from pathlib import Path
from typing import Any

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles

from .exporter import export_reconciliation_excel
from .parsers import (
    combine_our_books,
    parse_dynamic_or_tally_file,
    parse_sap_file,
    parse_sap_files,
    parse_vendor_file,
    parse_zoho_as_our_books,
)
from .profiles import (
    build_preflight_report,
    compute_header_fingerprint,
    delete_profile,
    find_matching_profile,
    load_profiles,
    save_profile,
)
from .reco_sheet import (
    apply_manual_cn_adjustments,
    build_reco_statement,
    export_reco_statement_csv,
)
from .reconciler import reconcile_ledgers

BASE_DIR = Path(__file__).resolve().parent.parent
STATIC_DIR = BASE_DIR / "static"

app = FastAPI(title="Vendor Reconciliation Automation", version="1.1.0")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

# In-memory bounded cache of generated Excel & Reco CSV exports (max 25 reports)
_REPORT_CACHE: OrderedDict[str, list[Any]] = OrderedDict()
_REPORT_CONTEXT: OrderedDict[str, dict[str, Any]] = OrderedDict()
# Bounded cache of recently parsed input bundles (max 6) so /api/reconcile reuses /api/preflight work
_PARSED_BUNDLE_CACHE: OrderedDict[str, tuple[dict[str, Any] | None, dict[str, Any] | None, dict[str, Any], dict[str, Any]]] = OrderedDict()


def _store_report(
    filename_base: str,
    xlsx_bytes: bytes | None,
    csv_bytes: bytes | None,
    context: dict[str, Any] | None = None,
) -> str:
    report_id = uuid.uuid4().hex[:12]
    safe_name = re.sub(r"[^A-Za-z0-9._-]+", "_", filename_base).strip("_") or "vendor"
    _REPORT_CACHE[report_id] = [
        f"Vendor_Reco_{safe_name}.xlsx",
        xlsx_bytes,
        f"Vendor_Reco_{safe_name}.csv",
        csv_bytes,
    ]
    if context is not None:
        _REPORT_CONTEXT[report_id] = {**context, "filename_base": safe_name}
    while len(_REPORT_CACHE) > 25:
        evicted_id, _ = _REPORT_CACHE.popitem(last=False)
        _REPORT_CONTEXT.pop(evicted_id, None)
    return report_id


def _parse_cfg(config_json: str) -> dict[str, Any]:
    if not config_json:
        return {}
    try:
        parsed = json.loads(config_json)
        return parsed if isinstance(parsed, dict) else {}
    except json.JSONDecodeError as exc:
        raise ValueError(f"Invalid config JSON: {exc}") from exc


async def _read_upload_items(files: list[UploadFile], label: str) -> list[tuple[bytes, str]]:
    items: list[tuple[bytes, str]] = []
    for f in files:
        if not f or not f.filename:
            continue
        raw = await f.read()
        if not raw or not raw.strip():
            raise ValueError(f"Uploaded {label} file '{f.filename}' is empty (0 bytes).")
        items.append((raw, f.filename))
    return items


def _bundle_cache_key(
    sap_items: list[tuple[bytes, str]],
    dyn_bytes_name: tuple[bytes, str] | None,
    ven_bytes_name: tuple[bytes, str],
    cfg: dict[str, Any],
) -> str:
    h = hashlib.sha256()
    for b, name in sap_items:
        h.update(name.encode("utf-8", errors="ignore"))
        h.update(b)
    h.update(b"|DYN|")
    if dyn_bytes_name is not None:
        h.update(dyn_bytes_name[1].encode("utf-8", errors="ignore"))
        h.update(dyn_bytes_name[0])
    h.update(b"|VEN|")
    h.update(ven_bytes_name[1].encode("utf-8", errors="ignore"))
    h.update(ven_bytes_name[0])
    h.update(b"|CFG|")
    parse_cfg = {
        k: cfg.get(k)
        for k in (
            "sap_sheet_name",
            "exclude_doc_types",
            "exclude_filter_col",
            "exclude_filter_values",
            "exclude_clearing_ab",
            "dedupe_sap_duplicates",
            "sap_header_row",
            "sap_column_map",
            "sap_doc_type_overrides",
            "sap_sign_mode",
            "sap_cn_keywords",
            "dynamic_sheet_name",
            "dynamic_tds_col",
            "dynamic_header_row",
            "dynamic_column_map",
            "dynamic_doc_type_overrides",
            "dynamic_sign_mode",
            "dynamic_cn_keywords",
            "dedupe_cross_file_exact",
            "vendor_sheet_name",
            "vendor_header_row",
            "vendor_column_map",
            "vendor_sign_mode",
            "vendor_doc_type_overrides",
            "vendor_cn_keywords",
        )
    }
    h.update(json.dumps(parse_cfg, sort_keys=True, default=str).encode("utf-8"))
    return h.hexdigest()


async def _parse_inputs_bundle(
    sap_items: list[tuple[bytes, str]],
    dyn_bytes_name: tuple[bytes, str] | None,
    ven_bytes_name: tuple[bytes, str],
    cfg: dict[str, Any],
    strict_vendor: bool = True,
    zoho_bytes_name: tuple[bytes, str] | None = None,
) -> tuple[dict[str, Any] | None, dict[str, Any] | None, dict[str, Any] | None, dict[str, Any], dict[str, Any]]:
    """Shared parser orchestration for both /api/preflight and /api/reconcile."""
    ckey = _bundle_cache_key(sap_items, dyn_bytes_name, ven_bytes_name, cfg)
    if zoho_bytes_name is not None:
        zh = hashlib.sha256(ckey.encode("utf-8"))
        zh.update(b"|ZOHO|")
        zh.update(zoho_bytes_name[1].encode("utf-8", errors="ignore"))
        zh.update(zoho_bytes_name[0])
        zh.update(json.dumps({k: cfg.get(k) for k in ("zoho_sheet_name", "zoho_header_row", "zoho_column_map", "zoho_doc_type_overrides", "zoho_sign_mode", "zoho_cn_keywords")}, sort_keys=True, default=str).encode("utf-8"))
        ckey = zh.hexdigest()
    cached = _PARSED_BUNDLE_CACHE.get(ckey)
    if cached is not None:
        _PARSED_BUNDLE_CACHE.move_to_end(ckey)
        return cached

    sap_parsed = (
        parse_sap_files(
            sap_items,
            sheet_name=cfg.get("sap_sheet_name"),
            exclude_doc_types=cfg.get("exclude_doc_types", ["UK"]),
            exclude_filter_col=cfg.get("exclude_filter_col"),
            exclude_filter_values=cfg.get("exclude_filter_values", ["not consider", "not-consider"]),
            exclude_clearing_ab=bool(cfg.get("exclude_clearing_ab", True)),
            dedupe_across_sap=bool(cfg.get("dedupe_sap_duplicates", True)),
            header_row_override=cfg.get("sap_header_row"),
            column_map_override=cfg.get("sap_column_map"),
            doc_type_overrides=cfg.get("sap_doc_type_overrides"),
            sign_mode=cfg.get("sap_sign_mode", "our_ap"),
            cn_keywords=cfg.get("sap_cn_keywords"),
        )
        if sap_items
        else None
    )

    dyn_parsed = None
    if dyn_bytes_name is not None:
        dyn_parsed = parse_dynamic_or_tally_file(
            dyn_bytes_name[0],
            dyn_bytes_name[1],
            sheet_name=cfg.get("dynamic_sheet_name"),
            dynamic_tds_col=cfg.get("dynamic_tds_col"),
            header_row_override=cfg.get("dynamic_header_row"),
            column_map_override=cfg.get("dynamic_column_map"),
            doc_type_overrides=cfg.get("dynamic_doc_type_overrides"),
            sign_mode=cfg.get("dynamic_sign_mode", "our_ap"),
            cn_keywords=cfg.get("dynamic_cn_keywords"),
        )

    zoho_parsed = None
    if zoho_bytes_name is not None:
        zoho_parsed = parse_zoho_as_our_books(
            zoho_bytes_name[0],
            zoho_bytes_name[1],
            sheet_name=cfg.get("zoho_sheet_name"),
            header_row_override=cfg.get("zoho_header_row"),
            column_map_override=cfg.get("zoho_column_map"),
            doc_type_overrides=cfg.get("zoho_doc_type_overrides"),
            sign_mode=cfg.get("zoho_sign_mode", "auto"),
            cn_keywords=cfg.get("zoho_cn_keywords"),
        )

    combined = combine_our_books(
        sap_parsed,
        dyn_parsed,
        dedupe_cross_file_exact=bool(cfg.get("dedupe_cross_file_exact", True)),
        zoho_parsed=zoho_parsed,
    )

    our_inv_refs = {
        e["ext_ref_key"]
        for e in combined["entries"]
        if e["category"] == "Invoice" and e.get("ext_ref_key")
    }

    vendor_parsed = parse_vendor_file(
        ven_bytes_name[0],
        ven_bytes_name[1],
        sheet_name=cfg.get("vendor_sheet_name") or None,
        header_row_override=cfg.get("vendor_header_row"),
        column_map_override=cfg.get("vendor_column_map"),
        sign_mode=cfg.get("vendor_sign_mode", "auto"),
        our_invoice_ref_keys=our_inv_refs,
        strict=strict_vendor,
        doc_type_overrides=cfg.get("vendor_doc_type_overrides"),
        cn_keywords=cfg.get("vendor_cn_keywords"),
    )
    bundle = (sap_parsed, dyn_parsed, zoho_parsed, combined, vendor_parsed)
    if not vendor_parsed.get("validation_errors"):
        _PARSED_BUNDLE_CACHE[ckey] = bundle
        while len(_PARSED_BUNDLE_CACHE) > 6:
            _PARSED_BUNDLE_CACHE.popitem(last=False)
    return bundle


@app.api_route("/api/health", methods=["GET", "HEAD"])
def health() -> dict[str, str]:
    return {"status": "ok"}


@app.get("/api/profiles")
def list_vendor_profiles() -> dict[str, Any]:
    return {"profiles": load_profiles()}


@app.post("/api/profiles")
def upsert_vendor_profile(payload: dict[str, Any]) -> dict[str, Any]:
    saved = save_profile(payload)
    return {"status": "saved", "profile": saved}


@app.delete("/api/profiles/{profile_id}")
def remove_vendor_profile(profile_id: str) -> dict[str, Any]:
    if not delete_profile(profile_id):
        raise HTTPException(status_code=404, detail="Profile not found.")
    return {"status": "deleted", "id": profile_id}


@app.post("/api/validate-file")
async def validate_uploaded_file(
    role: str = Form(...),
    file: list[UploadFile] = File(...),
    config_json: str = Form("{}"),
) -> Response:
    """Validate uploaded SAP (1 or more), Dynamic, or Vendor file(s) immediately on upload."""
    try:
        cfg = _parse_cfg(config_json)
    except ValueError:
        cfg = {}

    role_norm = (role or "").strip().lower()
    fname = file[0].filename if file and file[0].filename else f"{role_norm}.csv"
    try:
        items = await _read_upload_items(file, role_norm.upper())
        if not items:
            raise ValueError(f"Uploaded {role_norm.upper()} file '{fname}' is empty (0 bytes).")

        if role_norm == "sap":
            parsed = parse_sap_files(
                items,
                sheet_name=cfg.get("sap_sheet_name"),
                exclude_doc_types=cfg.get("exclude_doc_types", ["UK"]),
                exclude_filter_col=cfg.get("exclude_filter_col"),
                exclude_filter_values=cfg.get("exclude_filter_values", ["not consider", "not-consider"]),
                exclude_clearing_ab=bool(cfg.get("exclude_clearing_ab", True)),
                dedupe_across_sap=bool(cfg.get("dedupe_sap_duplicates", True)),
                header_row_override=cfg.get("sap_header_row"),
                column_map_override=cfg.get("sap_column_map"),
                doc_type_overrides=cfg.get("sap_doc_type_overrides"),
                sign_mode=cfg.get("sap_sign_mode", "our_ap"),
                cn_keywords=cfg.get("sap_cn_keywords"),
            )
            file_note = f"{len(items)} files • " if len(items) > 1 else ""
            dupe_note = (
                f", {parsed['filter_breakdown'].get('cross_sap_dupe_count', 0)} cross-SAP dupes removed"
                if parsed["filter_breakdown"].get("cross_sap_dupe_count", 0)
                else ""
            )
            return JSONResponse(
                {
                    "valid": True,
                    "role": "sap",
                    "summary": (
                        f"{file_note}{parsed['raw_valid_count']} rows "
                        f"({parsed['excluded_count']} excluded{dupe_note}, {parsed['kept_count']} active) • "
                        f"Net {parsed['kept_total']:,.2f}"
                    ),
                    "warnings": parsed.get("warnings", []),
                    "details": {
                        "file_count": len(items),
                        "filenames": parsed.get("filenames", [fname]),
                        "filter_breakdown": parsed.get("filter_breakdown", {}),
                    },
                }
            )

        raw_bytes, fname = items[0]
        if role_norm in {"dyn", "dynamic", "tally"}:
            parsed = parse_dynamic_or_tally_file(
                raw_bytes,
                fname,
                sheet_name=cfg.get("dynamic_sheet_name"),
                dynamic_tds_col=cfg.get("dynamic_tds_col"),
                header_row_override=cfg.get("dynamic_header_row"),
                column_map_override=cfg.get("dynamic_column_map"),
                doc_type_overrides=cfg.get("dynamic_doc_type_overrides"),
                sign_mode=cfg.get("dynamic_sign_mode", "our_ap"),
                cn_keywords=cfg.get("dynamic_cn_keywords"),
            )
            src_type = parsed.get("source_type", "Dynamics")
            tds_note = (
                f" • TDS: {parsed['tds_column']} ({parsed['tds_total']:,.2f})"
                if parsed.get("tds_column")
                else ""
            )
            return JSONResponse(
                {
                    "valid": True,
                    "role": "dynamic",
                    "summary": f"[{src_type}] {parsed['count']} rows • Net {parsed['total']:,.2f}{tds_note}",
                    "warnings": parsed.get("warnings", []),
                    "details": {
                        "source_type": src_type,
                        "tds_column": parsed.get("tds_column"),
                        "tds_total": parsed.get("tds_total", 0.0),
                        "blank_jv_count": parsed.get("blank_jv_count", 0),
                    },
                }
            )

        if role_norm == "zoho":
            parsed = parse_zoho_as_our_books(
                raw_bytes,
                fname,
                sheet_name=cfg.get("zoho_sheet_name"),
                header_row_override=cfg.get("zoho_header_row"),
                column_map_override=cfg.get("zoho_column_map"),
                doc_type_overrides=cfg.get("zoho_doc_type_overrides"),
                sign_mode=cfg.get("zoho_sign_mode", "auto"),
                cn_keywords=cfg.get("zoho_cn_keywords"),
            )
            if parsed.get("validation_errors"):
                raise ValueError(" ; ".join(parsed["validation_errors"]))
            bal_note = (
                " • Balance Check PASS"
                if parsed.get("balance_check_ok") is True
                else (" • Check Closing Balance" if parsed.get("balance_check_ok") is False else "")
            )
            return JSONResponse(
                {
                    "valid": True,
                    "role": "zoho",
                    "summary": f"[Zoho] {parsed['count']} rows • Net {parsed['total']:,.2f}{bal_note}",
                    "warnings": parsed.get("warnings", []),
                    "details": {
                        "source_type": "Zoho",
                        "tds_total": parsed.get("tds_total", 0.0),
                        "balance_check_ok": parsed.get("balance_check_ok"),
                        "balance_check_diff": parsed.get("balance_check_diff"),
                        "doc_type_breakdown": parsed.get("doc_type_breakdown", []),
                    },
                }
            )

        if role_norm in {"ven", "vendor"}:
            parsed = parse_vendor_file(
                raw_bytes,
                fname,
                sheet_name=cfg.get("vendor_sheet_name") or None,
                header_row_override=cfg.get("vendor_header_row"),
                column_map_override=cfg.get("vendor_column_map"),
                sign_mode=cfg.get("vendor_sign_mode", "auto"),
                strict=True,
                doc_type_overrides=cfg.get("vendor_doc_type_overrides"),
                cn_keywords=cfg.get("vendor_cn_keywords"),
            )
            meta = parsed["metadata"]
            vsum = parsed["summary"]
            matched_profile = find_matching_profile(parsed["headers"])
            per = meta.get("period_text") or (
                f"{meta.get('effective_period_start')} to {meta.get('effective_period_end')}"
                if meta.get("effective_period_start")
                else "Period auto-detected"
            )
            bal_note = (
                " • Balance Check PASS"
                if vsum.get("balance_check_ok") is True
                else (" • Check Closing Balance" if vsum.get("balance_check_ok") is False else "")
            )
            return JSONResponse(
                {
                    "valid": True,
                    "role": "vendor",
                    "summary": f"{vsum['count']} entries • {per}{bal_note} • Sign: {parsed['sign_mode']}",
                    "warnings": parsed.get("warnings", []),
                    "details": {
                        "sign_mode": parsed["sign_mode"],
                        "sign_polarity_ok": vsum.get("sign_polarity_ok"),
                        "balance_check_ok": vsum.get("balance_check_ok"),
                        "balance_check_diff": vsum.get("balance_check_diff"),
                        "header_fingerprint": compute_header_fingerprint(parsed["headers"]),
                        "matched_profile": matched_profile,
                        "doc_type_breakdown": parsed.get("doc_type_breakdown", []),
                    },
                }
            )

        raise ValueError(f"Unknown upload role '{role}'.")

    except ValueError as exc:
        msg = str(exc)
        can_map = role_norm in {"ven", "vendor", "sap", "dyn", "dynamic", "tally", "zoho"} and "Wrong file uploaded" not in msg and "is empty" not in msg
        return JSONResponse(
            status_code=400,
            content={"valid": False, "role": role_norm, "detail": msg, "can_map": can_map},
        )
    except Exception as exc:
        return JSONResponse(
            status_code=400,
            content={"valid": False, "role": role_norm, "detail": f"Could not read '{fname}': {exc}", "can_map": False},
        )


@app.post("/api/inspect-vendor")
async def inspect_vendor(
    vendor_file: UploadFile = File(...),
    sheet_name: str | None = Form(None),
    header_row: int | None = Form(None),
    column_map_json: str | None = Form(None),
    sign_mode: str = Form("auto"),
    doc_type_overrides_json: str | None = Form(None),
    cn_keywords_json: str | None = Form(None),
) -> dict[str, Any]:
    """Inspect an arbitrary vendor file and return detected structure, doc types, preview, and parsed sample."""
    try:
        v_bytes = await vendor_file.read()
        col_map = json.loads(column_map_json) if column_map_json else None
        dt_overrides = json.loads(doc_type_overrides_json) if doc_type_overrides_json else None
        cn_kws = json.loads(cn_keywords_json) if cn_keywords_json else None
        parsed = parse_vendor_file(
            v_bytes,
            vendor_file.filename or "vendor.csv",
            sheet_name=sheet_name or None,
            header_row_override=header_row,
            column_map_override=col_map,
            sign_mode=sign_mode or "auto",
            strict=False,
            doc_type_overrides=dt_overrides,
            cn_keywords=cn_kws,
        )
        fp = compute_header_fingerprint(parsed["headers"])
        matched_profile = find_matching_profile(parsed["headers"])
        return {
            "filename": parsed["filename"],
            "format": parsed["format"],
            "sheets": parsed["sheets"],
            "selected_sheet": parsed["selected_sheet"],
            "header_row": parsed["header_row"],
            "headers": parsed["headers"],
            "header_fingerprint": fp,
            "matched_profile": matched_profile,
            "column_map": parsed["column_map"],
            "sign_mode": parsed["sign_mode"],
            "metadata": parsed["metadata"],
            "summary": parsed["summary"],
            "doc_type_breakdown": parsed.get("doc_type_breakdown", []),
            "raw_preview": parsed["raw_preview"],
            "parsed_preview": parsed["entries"][:40],
            "validation_errors": parsed.get("validation_errors", []),
            "warnings": parsed.get("warnings", []),
        }
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/api/inspect-file")
async def inspect_any_file(
    role: str = Form("vendor"),
    file: UploadFile = File(...),
    sheet_name: str | None = Form(None),
    header_row: int | None = Form(None),
    column_map_json: str | None = Form(None),
    sign_mode: str = Form("auto"),
    doc_type_overrides_json: str | None = Form(None),
    cn_keywords_json: str | None = Form(None),
    config_json: str = Form("{}"),
) -> dict[str, Any]:
    """Inspect SAP, Tally, Dynamics, or Vendor files and return structure, doc types, and column map."""
    try:
        raw_bytes = await file.read()
        fname = file.filename or f"{role}.csv"
        role_norm = (role or "vendor").strip().lower()
        col_map = json.loads(column_map_json) if column_map_json else None
        dt_overrides = json.loads(doc_type_overrides_json) if doc_type_overrides_json else None
        cn_kws = json.loads(cn_keywords_json) if cn_keywords_json else None
        cfg = _parse_cfg(config_json)

        if role_norm == "sap":
            parsed = parse_sap_file(
                raw_bytes,
                fname,
                sheet_name=sheet_name or None,
                exclude_doc_types=cfg.get("exclude_doc_types", ["UK"]),
                exclude_filter_col=cfg.get("exclude_filter_col"),
                exclude_filter_values=cfg.get("exclude_filter_values", ["not consider", "not-consider"]),
                exclude_clearing_ab=bool(cfg.get("exclude_clearing_ab", True)),
                header_row_override=header_row,
                column_map_override=col_map,
                doc_type_overrides=dt_overrides,
                sign_mode=sign_mode or "our_ap",
                cn_keywords=cn_kws,
            )
            return {
                "filename": parsed["filename"],
                "role": "sap",
                "source_type": parsed.get("source_type", "SAP"),
                "format": parsed["format"],
                "sheets": parsed["sheets"],
                "selected_sheet": parsed["selected_sheet"],
                "header_row": parsed["header_row"],
                "headers": parsed.get("headers", []),
                "header_fingerprint": compute_header_fingerprint(parsed.get("headers", [])),
                "matched_profile": None,
                "column_map": parsed.get("column_map", {}),
                "sign_mode": parsed.get("sign_mode", "our_ap"),
                "metadata": {},
                "summary": {
                    "count": parsed["kept_count"],
                    "excluded_count": parsed["excluded_count"],
                    "net_total": parsed["kept_total"],
                },
                "doc_type_breakdown": parsed.get("doc_type_breakdown", []),
                "raw_preview": parsed.get("raw_preview", []),
                "parsed_preview": parsed["kept"][:40],
                "validation_errors": [],
                "warnings": parsed.get("warnings", []),
            }

        if role_norm in {"dyn", "dynamic", "tally"}:
            parsed = parse_dynamic_or_tally_file(
                raw_bytes,
                fname,
                sheet_name=sheet_name or None,
                dynamic_tds_col=cfg.get("dynamic_tds_col"),
                header_row_override=header_row,
                column_map_override=col_map,
                doc_type_overrides=dt_overrides,
                sign_mode=sign_mode or "our_ap",
                cn_keywords=cn_kws,
            )
            return {
                "filename": parsed["filename"],
                "role": "dynamic",
                "source_type": parsed.get("source_type", "Dynamics"),
                "format": parsed["format"],
                "sheets": parsed["sheets"],
                "selected_sheet": parsed["selected_sheet"],
                "header_row": parsed["header_row"],
                "headers": parsed.get("headers", []),
                "header_fingerprint": compute_header_fingerprint(parsed.get("headers", [])),
                "matched_profile": None,
                "column_map": parsed.get("column_map", {}),
                "sign_mode": parsed.get("sign_mode", "our_ap"),
                "metadata": {},
                "summary": {
                    "count": parsed["count"],
                    "net_total": parsed["total"],
                    "tds_total": parsed.get("tds_total", 0.0),
                },
                "doc_type_breakdown": parsed.get("doc_type_breakdown", []),
                "raw_preview": parsed.get("raw_preview", []),
                "parsed_preview": parsed["entries"][:40],
                "validation_errors": parsed.get("validation_errors", []),
                "warnings": parsed.get("warnings", []),
            }

        if role_norm == "zoho":
            parsed = parse_zoho_as_our_books(
                raw_bytes,
                fname,
                sheet_name=sheet_name or None,
                header_row_override=header_row,
                column_map_override=col_map,
                doc_type_overrides=dt_overrides,
                sign_mode=sign_mode or "auto",
                cn_keywords=cn_kws,
            )
            return {
                "filename": parsed["filename"],
                "role": "zoho",
                "source_type": "Zoho",
                "format": parsed["format"],
                "sheets": parsed["sheets"],
                "selected_sheet": parsed["selected_sheet"],
                "header_row": parsed["header_row"],
                "headers": parsed.get("headers", []),
                "header_fingerprint": compute_header_fingerprint(parsed.get("headers", [])),
                "matched_profile": None,
                "column_map": parsed.get("column_map", {}),
                "sign_mode": parsed.get("sign_mode", "our_ap"),
                "metadata": parsed.get("metadata", {}),
                "summary": {
                    "count": parsed["count"],
                    "net_total": parsed["total"],
                    "tds_total": parsed.get("tds_total", 0.0),
                },
                "doc_type_breakdown": parsed.get("doc_type_breakdown", []),
                "raw_preview": parsed.get("raw_preview", []),
                "parsed_preview": parsed["entries"][:40],
                "validation_errors": parsed.get("validation_errors", []),
                "warnings": parsed.get("warnings", []),
            }

        parsed = parse_vendor_file(
            raw_bytes,
            fname,
            sheet_name=sheet_name or None,
            header_row_override=header_row,
            column_map_override=col_map,
            sign_mode=sign_mode or "auto",
            strict=False,
            doc_type_overrides=dt_overrides,
            cn_keywords=cn_kws,
        )
        return {
            "filename": parsed["filename"],
            "role": "vendor",
            "source_type": "Vendor",
            "format": parsed["format"],
            "sheets": parsed["sheets"],
            "selected_sheet": parsed["selected_sheet"],
            "header_row": parsed["header_row"],
            "headers": parsed["headers"],
            "header_fingerprint": compute_header_fingerprint(parsed["headers"]),
            "matched_profile": find_matching_profile(parsed["headers"]),
            "column_map": parsed["column_map"],
            "sign_mode": parsed["sign_mode"],
            "metadata": parsed["metadata"],
            "summary": parsed["summary"],
            "doc_type_breakdown": parsed.get("doc_type_breakdown", []),
            "raw_preview": parsed["raw_preview"],
            "parsed_preview": parsed["entries"][:40],
            "validation_errors": parsed.get("validation_errors", []),
            "warnings": parsed.get("warnings", []),
        }
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/api/preflight")
async def run_preflight_verification(
    vendor_file: UploadFile = File(...),
    sap_file: list[UploadFile] = File(default=[]),
    dynamic_file: UploadFile | None = File(None),
    zoho_file: UploadFile | None = File(None),
    config_json: str = Form("{}"),
) -> dict[str, Any]:
    """Stage-1 Semantic Preflight Verification across SAP(s)/Dynamic/Tally/Zoho and Vendor before Reconcile."""
    try:
        cfg = _parse_cfg(config_json)
        sap_items = await _read_upload_items(sap_file, "SAP")

        dyn_item = None
        if dynamic_file is not None and dynamic_file.filename:
            d_bytes = await dynamic_file.read()
            if not d_bytes or not d_bytes.strip():
                raise ValueError(f"Uploaded Dynamic/Tally file '{dynamic_file.filename}' is empty (0 bytes).")
            dyn_item = (d_bytes, dynamic_file.filename)

        zoho_item = None
        if zoho_file is not None and zoho_file.filename:
            z_bytes = await zoho_file.read()
            if not z_bytes or not z_bytes.strip():
                raise ValueError(f"Uploaded Zoho file '{zoho_file.filename}' is empty (0 bytes).")
            zoho_item = (z_bytes, zoho_file.filename)

        if not sap_items and dyn_item is None and zoho_item is None:
            raise ValueError("Please upload at least one 'Our Books' file (SAP, Dynamic / Tally, or Zoho) along with the Vendor Statement.")

        v_bytes = await vendor_file.read()
        if not v_bytes or not v_bytes.strip():
            raise ValueError(f"Uploaded Vendor file '{vendor_file.filename}' is empty (0 bytes).")
        ven_item = (v_bytes, vendor_file.filename or "vendor.csv")

        sap_parsed, dyn_parsed, zoho_parsed, combined, vendor_parsed = await _parse_inputs_bundle(
            sap_items, dyn_item, ven_item, cfg, strict_vendor=False, zoho_bytes_name=zoho_item
        )
        report = build_preflight_report(sap_parsed, dyn_parsed, combined, vendor_parsed, zoho_parsed=zoho_parsed)
        report["matched_profile"] = find_matching_profile(vendor_parsed["headers"])
        return report
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Preflight error: {exc}") from exc


@app.post("/api/reconcile")
async def run_reconciliation(
    vendor_file: UploadFile = File(...),
    sap_file: list[UploadFile] = File(default=[]),
    dynamic_file: UploadFile | None = File(None),
    zoho_file: UploadFile | None = File(None),
    config_json: str = Form("{}"),
) -> dict[str, Any]:
    """Combine SAP(s) / Dynamic / Tally / Zoho, remove duplicates, verify & parse Vendor, reconcile, and stage exports."""
    try:
        cfg = _parse_cfg(config_json)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc

    try:
        sap_items = await _read_upload_items(sap_file, "SAP")

        dyn_item = None
        if dynamic_file is not None and dynamic_file.filename:
            d_bytes = await dynamic_file.read()
            if not d_bytes or not d_bytes.strip():
                raise ValueError(f"Uploaded Dynamic/Tally file '{dynamic_file.filename}' is empty (0 bytes).")
            dyn_item = (d_bytes, dynamic_file.filename)

        zoho_item = None
        if zoho_file is not None and zoho_file.filename:
            z_bytes = await zoho_file.read()
            if not z_bytes or not z_bytes.strip():
                raise ValueError(f"Uploaded Zoho file '{zoho_file.filename}' is empty (0 bytes).")
            zoho_item = (z_bytes, zoho_file.filename)

        if not sap_items and dyn_item is None and zoho_item is None:
            raise ValueError("Please upload at least one 'Our Books' file (SAP, Dynamic / Tally, or Zoho) along with the Vendor Statement.")

        v_bytes = await vendor_file.read()
        if not v_bytes or not v_bytes.strip():
            raise ValueError(f"Uploaded Vendor file '{vendor_file.filename}' is empty (0 bytes).")
        ven_item = (v_bytes, vendor_file.filename or "vendor.csv")

        sap_parsed, dyn_parsed, zoho_parsed, combined, vendor_parsed = await _parse_inputs_bundle(
            sap_items, dyn_item, ven_item, cfg, strict_vendor=True, zoho_bytes_name=zoho_item
        )
        preflight = build_preflight_report(sap_parsed, dyn_parsed, combined, vendor_parsed, zoho_parsed=zoho_parsed)
        if not preflight["ready_to_reconcile"]:
            raise ValueError(" ; ".join(preflight["blocking_issues"]))

        cutoff_date = cfg.get("cutoff_date")
        # Distinguish None (auto-detect) from "" (disabled)
        if cutoff_date is None and cfg.get("use_cutoff", True) is False:
            cutoff_date = ""

        reco = reconcile_ledgers(
            combined,
            vendor_parsed,
            cutoff_date=cutoff_date,
            payment_date_tolerance_days=int(cfg.get("payment_date_tolerance_days", 15)),
            roundoff_tolerance=float(cfg.get("roundoff_tolerance", 5.0)),
            enable_fuzzy_ref=bool(cfg.get("enable_fuzzy_ref", True)),
            enable_contra_detection=bool(cfg.get("enable_contra_detection", True)),
        )

        reco_sheet = build_reco_statement(
            combined,
            vendor_parsed,
            roundoff_tolerance=float(cfg.get("roundoff_tolerance", 5.0)),
            enable_fuzzy_ref=bool(cfg.get("enable_fuzzy_ref", True)),
            our_label=cfg.get("our_label"),
            vendor_label=cfg.get("vendor_label"),
            payment_date_tolerance_days=int(cfg.get("payment_date_tolerance_days", 15)),
        )

        vendor_label = (
            vendor_parsed["metadata"].get("vendor_name")
            or (combined["summary"]["vendor_names"][0] if combined["summary"]["vendor_names"] else "")
            or Path(vendor_file.filename or "vendor").stem
        )
        report_id = _store_report(
            vendor_label,
            None,
            None,
            context={
                "combined": combined,
                "vendor_parsed": vendor_parsed,
                "reco": reco,
                "reco_sheet": reco_sheet,
                "roundoff_tolerance": float(cfg.get("roundoff_tolerance", 5.0)),
            },
        )

        return {
            "report_id": report_id,
            "preflight": preflight,
            "sap_info": {
                "filename": sap_parsed["filename"],
                "filenames": sap_parsed.get("filenames", [sap_parsed["filename"]]),
                "sheets": sap_parsed["sheets"],
                "selected_sheet": sap_parsed["selected_sheet"],
                "header_row": sap_parsed["header_row"],
                "footer_notes": sap_parsed["footer_notes"],
                "warnings": sap_parsed.get("warnings", []),
            }
            if sap_parsed
            else None,
            "dynamic_info": {
                "filename": dyn_parsed["filename"],
                "sheets": dyn_parsed["sheets"],
                "selected_sheet": dyn_parsed["selected_sheet"],
                "header_row": dyn_parsed["header_row"],
                "tds_column": dyn_parsed.get("tds_column"),
                "tds_total": dyn_parsed.get("tds_total", 0.0),
                "warnings": dyn_parsed.get("warnings", []),
            }
            if dyn_parsed
            else None,
            "zoho_info": {
                "filename": zoho_parsed["filename"],
                "sheets": zoho_parsed["sheets"],
                "selected_sheet": zoho_parsed["selected_sheet"],
                "header_row": zoho_parsed["header_row"],
                "tds_total": zoho_parsed.get("tds_total", 0.0),
                "warnings": zoho_parsed.get("warnings", []),
            }
            if zoho_parsed
            else None,
            "vendor_info": {
                "filename": vendor_parsed["filename"],
                "format": vendor_parsed["format"],
                "sheets": vendor_parsed["sheets"],
                "selected_sheet": vendor_parsed["selected_sheet"],
                "header_row": vendor_parsed["header_row"],
                "headers": vendor_parsed["headers"],
                "column_map": vendor_parsed["column_map"],
                "sign_mode": vendor_parsed["sign_mode"],
                "metadata": vendor_parsed["metadata"],
                "summary": vendor_parsed["summary"],
                "doc_type_breakdown": vendor_parsed.get("doc_type_breakdown", []),
                "raw_preview": vendor_parsed["raw_preview"],
                "skipped_footer_rows": vendor_parsed["skipped_footer_rows"],
                "warnings": vendor_parsed.get("warnings", []),
            },
            "combine_summary": combined["summary"],
            "combined_entries": combined["entries"],
            "excluded_duplicates": combined["excluded_duplicates"],
            "vendor_entries": vendor_parsed["entries"],
            "reco_sheet": reco_sheet,
            "reco_summary": reco["summary"],
            "cutoff_date": reco["cutoff_date"],
            "bridge": reco["bridge"],
            "groups": reco["groups"],
            "discrepancies": reco["discrepancies"],
        }
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Reconciliation error: {exc}") from exc


@app.post("/api/adjust-reco/{report_id}")
def adjust_reco_credit_notes(report_id: str, payload: dict[str, Any]) -> dict[str, Any]:
    """Apply interactive Credit Note -> Target Invoice offsets and regenerate Excel/CSV exports."""
    if report_id not in _REPORT_CONTEXT:
        raise HTTPException(status_code=404, detail="Report expired or not found. Please run reconciliation again.")
    ctx = _REPORT_CONTEXT[report_id]
    adjustments = payload.get("adjustments") or []
    if not adjustments:
        raise HTTPException(status_code=400, detail="No adjustments provided.")
    try:
        updated_sheet = apply_manual_cn_adjustments(
            ctx["reco_sheet"],
            adjustments,
            roundoff_tolerance=ctx.get("roundoff_tolerance", 5.0),
        )
        ctx["reco_sheet"] = updated_sheet
        safe_name = ctx.get("filename_base") or "vendor"
        _REPORT_CACHE[report_id] = [
            f"Vendor_Reco_{safe_name}.xlsx",
            None,
            f"Vendor_Reco_{safe_name}.csv",
            None,
        ]
        return {"report_id": report_id, "reco_sheet": updated_sheet}
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.get("/api/export/{report_id}")
def download_excel_report(report_id: str) -> Response:
    if report_id not in _REPORT_CACHE:
        raise HTTPException(status_code=404, detail="Report expired or not found. Please run reconciliation again.")
    entry = _REPORT_CACHE[report_id]
    filename, xlsx_data = entry[0], entry[1]
    if xlsx_data is None:
        ctx = _REPORT_CONTEXT.get(report_id)
        if not ctx:
            raise HTTPException(status_code=404, detail="Report context expired. Please run reconciliation again.")
        xlsx_data = export_reconciliation_excel(
            ctx["combined"],
            ctx["vendor_parsed"],
            ctx["reco"],
            reco_sheet=ctx["reco_sheet"],
        )
        entry[1] = xlsx_data
    return Response(
        content=xlsx_data,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.get("/api/export-reco-csv/{report_id}")
def download_reco_csv(report_id: str) -> Response:
    if report_id not in _REPORT_CACHE:
        raise HTTPException(status_code=404, detail="Report expired or not found. Please run reconciliation again.")
    entry = _REPORT_CACHE[report_id]
    csv_name, csv_data = entry[2], entry[3]
    if csv_data is None:
        ctx = _REPORT_CONTEXT.get(report_id)
        if not ctx:
            raise HTTPException(status_code=404, detail="Report context expired. Please run reconciliation again.")
        csv_data = export_reco_statement_csv(ctx["reco_sheet"])
        entry[3] = csv_data
    return Response(
        content=csv_data,
        media_type="text/csv; charset=utf-8",
        headers={"Content-Disposition": f'attachment; filename="{csv_name}"'},
    )


# ---------------------------------------------------------------------------
# File format templates — downloadable sample CSVs for each upload slot
# ---------------------------------------------------------------------------

_TEMPLATES: dict[str, tuple[str, str]] = {
    "sap": (
        "SAP_Vendor_LineItems_Template.csv",
        "\r\n".join([
            # Row 0: Company / export header (optional — parser auto-detects data rows)
            "Company Code,Vendor Reconciliation Export,,,,,,,,,,",
            # Row 1: blank spacer
            ",,,,,,,,,,,,",
            # Row 2: actual column headers (the parser detects this row automatically)
            (
                "Document Type,Document Number,Posting Date,Reference,"
                "Amount in Local Currency,Withholding Tax Amt,Clearing Document,"
                "Clearing Date,For IT,Assignment,Text,Business Place"
            ),
            # Sample data rows covering RE, KZ, KG (Credit Memo), KR-TDS, AB, UK
            "RE,1900001,01-Oct-25,INV/2025/001,-118000.00,-2000.00,,,,,Supplier Invoice Oct,MUM",
            "KZ,1500001,10-Oct-25,1900001,118000.00,0.00,1500001,10-Oct-25,,,Payment against INV/2025/001,MUM",
            "RE,1900002,05-Oct-25,INV/2025/002,-59000.00,-1000.00,,,,,Supplier Invoice Oct 2,MUM",
            "KZ,1500002,15-Oct-25,1900002,59000.00,0.00,1500002,15-Oct-25,,,Payment against INV/2025/002,MUM",
            "RE,1900003,12-Oct-25,INV/2025/003,-23600.00,-400.00,,,,,Supplier Invoice Oct 3,DEL",
            "KG,1600001,20-Oct-25,INV/2025/003,5000.00,0.00,,,,,Vendor Credit Memo against INV/2025/003,DEL",
            "KR,2900001,25-Oct-25,INV/2025/002-TDS,-140.00,0.00,,,,,TDS Payable 194C Adjustment,MUM",
            "AB,9900001,31-Oct-25,,0.00,0.00,9900001,31-Oct-25,,,Clearing rounding (auto-excluded),MUM",
            "UK,9800001,31-Oct-25,,5000.00,0.00,,,not consider,,Upload Vendor item (auto-excluded),MUM",
            # Guide rows (skipped cleanly by parser because Document Number is blank)
            "# --- SAP UPLOAD & COLUMN GUIDE ---,,,,,,,,,,,,",
            "# REQUIRED COLUMNS: Document Type | Document Number | Posting Date | Reference | Amount in Local Currency,,,,,,,,,,,,",
            "# OPTIONAL COLUMNS: Withholding Tax Amt | Clearing Document | Clearing Date | For IT | Text | Business Place,,,,,,,,,,,,",
            "# MULTI-FILE UPLOAD: Upload 1 or multiple SAP files (e.g. Goa + UP) together; duplicate rows are auto-deduped.,,,,,,,,,,,,",
            "# MASTER DOC TYPES: RE/RN/KR/DR=Invoice | KZ/DZ/ZR/BT=Payment | KG/DG/DS/RG/RA/RF/DN/TD=Credit or TDS Note,,,,,,,,,,,,",
            "# EXCLUSIONS: AB=Clearing(auto-excluded) | UK=Upload Vendor(auto-excluded) | For IT='not consider'(excluded),,,,,,,,,,,,",
            "# SIGN RULE: Negative = Payable (Invoice) | Positive = Payment / Credit Memo; WHT negative on Invoices,,,,,,,,,,,,",
        ]),
    ),
    "dynamic": (
        "Dynamic_NAV_BC_Template.csv",
        "\r\n".join([
            # Actual column headers
            (
                "Posting Date,Document Type,Document No.,External Document No.,"
                "Amount,Remaining Amount,Description,Open,TDS Section Code,TDS Amount"
            ),
            # Sample data rows
            "10/01/2025,Invoice,PPI-2025-001,INV/2025/001,-118000.00,-118000.00,Supplier Invoice Oct,Yes,194C,2000.00",
            "10/10/2025,Payment,BPP-2025-001,,118000.00,0.00,Payment INV/2025/001,No,,0.00",
            "10/05/2025,Invoice,PPI-2025-002,INV/2025/002,-59000.00,-59000.00,Supplier Invoice Oct 2,Yes,194C,1000.00",
            "10/15/2025,Payment,BPP-2025-002,,59000.00,0.00,Payment INV/2025/002,No,,0.00",
            "10/20/2025, ,AI-JV-TDS-001,,-2000.00,-2000.00,TDS Payable - Contractor 194C,Yes,,0.00",
            "10/20/2025,Credit Memo,CM-2025-001,INV/2025/003,5000.00,5000.00,Credit Note against Oct Invoice,Yes,,0.00",
            # Guide rows
            "# --- DYNAMIC / NAV UPLOAD & COLUMN GUIDE ---,,,,,,,,,",
            "# OPTIONAL SLOT: Upload only if you also have legacy Microsoft Dynamics / NAV entries alongside SAP.,,,,,,,,,",
            "# REQUIRED COLUMNS: Posting Date (or Document Date) | Document Type | Document No. | External Document No. | Amount,,,,,,,,,",
            "# TDS DETECTION: Uses 'TDS Amount' or auto-detects unnamed numeric TDS columns (like 'Column1'); ignores text 'TDS Section Code'.,,,,,,,,,",
            "# BLANK / JV ROWS: Blank Document Type or 'JV' rows are auto-classified (TDS if description has TDS; 0-sum JV pairs split).,,,,,,,,,",
            "# CROSS-FILE DEDUPE: Entries already present in SAP (same Reference & Amount) are automatically skipped.,,,,,,,,,",
        ]),
    ),
    "vendor": (
        "Vendor_Statement_Template.csv",
        "\r\n".join([
            # Optional metadata header rows (parsed automatically for date range, entity name)
            "Statement of Account,,,,,,,,,",
            "From Date 01-OCT-2025,,,,,,,,,",
            "To Date 31-OCT-2025,,,,,,,,,",
            "Vendor / Entity Name,Supplier Corp Ltd,,,,,,,,",
            ",,,,,,,,,",
            # Actual column headers (includes optional Credit Note Amt & Credit Note ID columns)
            "Vch Type,Date,Vch No.,Reference / Invoice No.,Debit,Credit,TDS,Credit Note Amt,Credit Note ID,Net / Balance",
            # Sample data rows
            "Invoice,01-Oct-25,INV/2025/001,INV/2025/001,118000.00,0.00,2000.00,0.00,,116000.00",
            "Receipt,10-Oct-25,REC-001,PMT/OCT/01,0.00,118000.00,0.00,0.00,,0.00",
            "Invoice,05-Oct-25,INV/2025/002,INV/2025/002,59000.00,0.00,1000.00,0.00,,58000.00",
            "Receipt,15-Oct-25,REC-002,PMT/OCT/02,0.00,59000.00,0.00,0.00,,0.00",
            "TDS Journal,20-Oct-25,TDS-JNL-01,INV/2025/001,0.00,2000.00,2000.00,0.00,,0.00",
            "Credit,22-Oct-25,CN-2025-001,INV/2025/003,0.00,5000.00,0.00,0.00,CN-2025-001,5000.00",
            "Invoice,25-Oct-25,INV/2025/004,INV/2025/004,23600.00,0.00,400.00,0.00,,23200.00",
            ",,,,Closing Balance,0.00,0.00,,,,",
            # Guide rows
            "# --- VENDOR STATEMENT UPLOAD & COLUMN GUIDE ---,,,,,,,,,",
            "# SUPPORTED FORMATS: .csv  .xlsx  .xlsm  .xls (incl. HTML-XLS)  .pdf (Tally / Oracle Debtor SOA / Custom Excel),,,,,,,,,",
            "# REQUIRED COLUMNS: Date | Debit & Credit (or single signed Amount) | Vch No. / Reference / Particulars,,,,,,,,,",
            "# DOC TYPES (FUZZY-MATCHED): Invoice | Receipt/Payment | Credit / Credit Note / Reversal | TDS Journal,,,,,,,,,",
            "# CREDIT NOTE FLEXIBILITY: Put CN in Credit column OR map 'Credit Note Amt' / 'Credit Note ID' / CN Keywords in Inspect & Map.,,,,,,,,,",
            "# INTERACTIVE TOOLS: Use 'Inspect / Map' to override Header Row/Columns/Doc Types & save Profiles; use 'Link CN' in Reco Sheet to offset unlinked CNs.,,,,,,,,,",
        ]),
    ),
}


@app.get("/api/download-template/{file_type}")
def download_format_template(file_type: str) -> Response:
    """Return a sample CSV template for the given upload slot (sap | dynamic | vendor)."""
    entry = _TEMPLATES.get(file_type.lower())
    if not entry:
        raise HTTPException(
            status_code=404,
            detail=f"Unknown template type '{file_type}'. Use: sap, dynamic, or vendor.",
        )
    filename, content = entry
    return Response(
        content=content.encode("utf-8-sig"),   # UTF-8 with BOM so Excel opens cleanly
        media_type="text/csv; charset=utf-8",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


if STATIC_DIR.exists():
    app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


@app.api_route("/", methods=["GET", "HEAD"])
def serve_index() -> FileResponse:
    index_path = STATIC_DIR / "index.html"
    if not index_path.exists():
        raise HTTPException(status_code=404, detail="Frontend index.html not found.")
    return FileResponse(str(index_path))
