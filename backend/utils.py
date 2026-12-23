"""Shared parsing, normalization, and multi-format file-loading utilities."""

from __future__ import annotations

import csv
import datetime as dt
from functools import lru_cache
import io
import re
import zipfile
from typing import Any

import openpyxl
from bs4 import BeautifulSoup


_CURRENCY_RE = re.compile(r"[₹$€£]|INR|RS\.?", re.IGNORECASE)
_NUM_SUFFIX_RE = re.compile(r"^([+-]?\d+(?:\.\d+)?)\s*(CR|DR)?$", re.IGNORECASE)


def parse_number_with_tag(val: Any) -> tuple[float, str]:
    """Parse an accounting number string into (float_value, 'Dr'|'Cr'|'')."""
    if val is None:
        return 0.0, ""
    if isinstance(val, (int, float)):
        if val != val:  # NaN
            return 0.0, ""
        return float(val), ""

    s = str(val).strip()
    if not s or s in {"-", "--", "—", "nil", "NIL", "nan", "NaN", "None"}:
        return 0.0, ""

    s = _CURRENCY_RE.sub("", s).strip()
    is_paren_neg = False
    if s.startswith("(") and s.endswith(")"):
        is_paren_neg = True
        s = s[1:-1].strip()

    s = s.replace(",", "").replace(" ", "")
    # Handle trailing minus like "38280.00-"
    if s.endswith("-"):
        s = "-" + s[:-1]

    m = _NUM_SUFFIX_RE.match(s)
    if m:
        num = float(m.group(1))
        tag = (m.group(2) or "").capitalize()
        if is_paren_neg:
            num = -abs(num)
        return round(num, 2), tag

    # Try stripping trailing non-numeric noise if purely numeric inside
    try:
        num = float(s)
        if is_paren_neg:
            num = -abs(num)
        return round(num, 2), ""
    except ValueError:
        return 0.0, ""


def parse_number(val: Any) -> float:
    """Parse a numeric string into a rounded float (2 decimal places)."""
    return parse_number_with_tag(val)[0]


def infer_mdy_preference(raw_values: list[Any]) -> bool:
    """Inspect a whole column of date values to decide whether slash dates are MM/DD/YYYY."""
    slash_first_gt12 = 0
    slash_second_gt12 = 0
    for val in raw_values:
        if val is None:
            continue
        s = str(val).strip()
        m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{2,4})$", s)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if a > 12:
                slash_first_gt12 += 1
            if b > 12:
                slash_second_gt12 += 1
    # If second number ever exceeds 12 (e.g. 8/31/2025) and first never does, it's MM/DD
    if slash_second_gt12 > 0 and slash_first_gt12 == 0:
        return True
    return False


_DATE_FORMATS_DMY = (
    "%Y-%m-%d",
    "%d-%b-%y",
    "%d-%b-%Y",
    "%d %b %y",
    "%d %b %Y",
    "%d-%B-%y",
    "%d-%B-%Y",
    "%d/%m/%Y",
    "%d/%m/%y",
    "%d-%m-%Y",
    "%d-%m-%y",
    "%d.%m.%Y",
    "%d.%m.%y",
    "%m/%d/%Y",
    "%m/%d/%y",
    "%Y/%m/%d",
)

_DATE_FORMATS_MDY = (
    "%Y-%m-%d",
    "%m/%d/%Y",
    "%m/%d/%y",
    "%d-%b-%y",
    "%d-%b-%Y",
    "%d %b %y",
    "%d %b %Y",
    "%m-%d-%Y",
    "%m-%d-%y",
    "%d/%m/%Y",
    "%d/%m/%y",
    "%d-%m-%Y",
    "%d-%m-%y",
    "%Y/%m/%d",
)


@lru_cache(maxsize=16384)
def _parse_date_str(s: str, prefer_mdy: bool) -> dt.date | None:
    if not s or s.lower() in {"nan", "nat", "none", "-"}:
        return None

    # Strip time component if present (e.g. "2025-08-31 00:00:00")
    if " " in s and re.match(r"^\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}", s):
        s = s.split(" ")[0]

    # Fast path for ISO YYYY-MM-DD
    if len(s) == 10 and s[4] == "-" and s[7] == "-":
        try:
            return dt.date.fromisoformat(s)
        except ValueError:
            pass

    # Excel numeric serial date fallback
    if re.match(r"^\d{5}(\.\d+)?$", s):
        serial = float(s)
        if 20000 <= serial <= 70000:
            return (dt.datetime(1899, 12, 30) + dt.timedelta(days=serial)).date()

    formats = _DATE_FORMATS_MDY if prefer_mdy else _DATE_FORMATS_DMY
    for fmt in formats:
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def parse_single_date(val: Any, prefer_mdy: bool = False) -> dt.date | None:
    """Parse a cell value into a datetime.date, or None if invalid/empty."""
    if val is None:
        return None
    if isinstance(val, dt.datetime):
        return val.date()
    if isinstance(val, dt.date):
        return val

    return _parse_date_str(str(val).strip(), prefer_mdy)


def parse_date_column(raw_values: list[Any]) -> list[dt.date | None]:
    """Parse an entire date column with column-level MDY vs DMY format inference."""
    prefer_mdy = infer_mdy_preference(raw_values)
    return [parse_single_date(v, prefer_mdy=prefer_mdy) for v in raw_values]


def format_date_iso(d: dt.date | None) -> str:
    """Return YYYY-MM-DD string or empty string."""
    return d.isoformat() if d else ""


def normalize_ref_strict(ref: Any) -> str:
    """Trimmed uppercase reference preserving separators."""
    if ref is None:
        return ""
    s = str(ref).strip()
    if s.lower() in {"nan", "none", ""}:
        return ""
    return re.sub(r"\s+", " ", s).upper()


def normalize_ref_key(ref: Any) -> str:
    """Alphanumeric-only uppercase key for resilient invoice reference matching."""
    strict = normalize_ref_strict(ref)
    if not strict:
        return ""
    return re.sub(r"[^A-Z0-9]", "", strict)


def extract_invoice_tokens(text: Any) -> list[str]:
    """Extract likely invoice/document reference tokens from narration/text fields."""
    if text is None:
        return []
    s = str(text).upper()
    if not s or s == "NAN":
        return []
    # Match patterns like STBS/2025-26/093 or AI-BP-08-2526-0389 or 35001012
    tokens = re.findall(r"[A-Z]{2,}[/\-][A-Z0-9/\-]{3,}", s)
    # Also capture standalone numbers >= 6 digits (SAP doc numbers)
    nums = re.findall(r"\b\d{6,12}\b", s)
    return list(dict.fromkeys(tokens + nums))


def _cell_to_str(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, dt.datetime):
        return val.date().isoformat()
    if isinstance(val, dt.date):
        return val.isoformat()
    if isinstance(val, float):
        if val != val:
            return ""
        if val.is_integer():
            return str(int(val))
        return f"{val:.2f}"
    return str(val).strip()


def _decode_text_bytes(file_bytes: bytes) -> str:
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin1"):
        try:
            return file_bytes.decode(enc)
        except UnicodeDecodeError:
            continue
    return file_bytes.decode("utf-8", errors="replace")


def _load_csv_grid(file_bytes: bytes, force_tsv: bool = False) -> list[list[str]]:
    text = _decode_text_bytes(file_bytes)
    lines = text.splitlines()
    sample = "\n".join(lines[:30])
    delimiter = "\t" if force_tsv else ","
    if not force_tsv:
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",\t;|")
            delimiter = dialect.delimiter
        except csv.Error:
            # Heuristic fallback
            counts = {d: sample.count(d) for d in (",", "\t", ";", "|")}
            delimiter = max(counts, key=counts.get)
            if counts[delimiter] == 0:
                delimiter = ","
    reader = csv.reader(io.StringIO(text), delimiter=delimiter)
    return [[cell.strip() for cell in row] for row in reader]


def _load_html_table_grid(file_bytes: bytes) -> list[list[str]]:
    text = _decode_text_bytes(file_bytes)
    soup = BeautifulSoup(text, "lxml")
    tables = soup.find_all("table")
    if not tables:
        return []
    # Pick the largest table by row count
    best_table = max(tables, key=lambda t: len(t.find_all("tr")))
    grid: list[list[str]] = []
    for tr in best_table.find_all("tr"):
        row = [cell.get_text(" ", strip=True) for cell in tr.find_all(["th", "td"])]
        if any(row):
            grid.append(row)
    return grid


def _col_letters_to_idx(ref: str) -> int:
    col = 0
    for ch in ref:
        if "A" <= ch <= "Z":
            col = col * 26 + (ord(ch) - 64)
        elif "a" <= ch <= "z":
            col = col * 26 + (ord(ch) - 96)
        else:
            break
    return col - 1


def _is_excel_date_fmt(fmt_code: str) -> bool:
    if not fmt_code:
        return False
    # Strip quoted strings, bracketed colors/locales, and escaped chars
    cleaned = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.', "", fmt_code).lower()
    return any(ch in cleaned for ch in ("y", "d")) and not any(ch in cleaned for ch in ("0", "#"))


def _load_xlsx_grid_fast(
    file_bytes: bytes, sheet_name: str | None = None
) -> tuple[list[list[str]], list[str], str]:
    from lxml import etree

    _STD_DATE_FMTS = {14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47}
    with zipfile.ZipFile(io.BytesIO(file_bytes)) as zf:
        names_set = set(zf.namelist())
        if "xl/workbook.xml" not in names_set:
            raise ValueError("Missing xl/workbook.xml")

        # 1. Resolve sheet names -> target paths
        wb_root = etree.fromstring(zf.read("xl/workbook.xml"))
        rels_map: dict[str, str] = {}
        if "xl/_rels/workbook.xml.rels" in names_set:
            rels_root = etree.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
            for rel in rels_root:
                rid = rel.attrib.get("Id", "")
                tgt = rel.attrib.get("Target", "")
                if rid and tgt:
                    tgt_clean = tgt.lstrip("/")
                    if not tgt_clean.startswith("xl/"):
                        tgt_clean = "xl/" + tgt_clean
                    rels_map[rid] = tgt_clean

        sheet_entries: list[tuple[str, str]] = []
        for s_el in wb_root.xpath(".//*[local-name()='sheet']"):
            sname = s_el.attrib.get("name", "")
            rid = ""
            for k, v in s_el.attrib.items():
                if k.endswith("}id") or k == "r:id":
                    rid = v
                    break
            target = rels_map.get(rid, "")
            if sname and target in names_set:
                sheet_entries.append((sname, target))

        sheet_names = [s for s, _ in sheet_entries]
        if not sheet_names:
            return [], [], ""

        # 2. Shared strings
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in names_set:
            with zf.open("xl/sharedStrings.xml") as f:
                for _, si in etree.iterparse(f, events=("end",), tag="{*}si"):
                    # Fast path: single <t> child
                    children = list(si)
                    if len(children) == 1 and children[0].tag.endswith("}t"):
                        shared_strings.append((children[0].text or "").strip())
                    else:
                        parts = [t.text for t in si.iter() if t.tag.endswith("}t") and t.text]
                        shared_strings.append("".join(parts).strip())
                    si.clear()

        # 3. Date style indices from xl/styles.xml
        date_xf_indices: set[int] = set()
        if "xl/styles.xml" in names_set:
            st_root = etree.fromstring(zf.read("xl/styles.xml"))
            custom_date_fmts: set[int] = set()
            for nf in st_root.xpath(".//*[local-name()='numFmts']/*[local-name()='numFmt']"):
                try:
                    nf_id = int(nf.attrib.get("numFmtId", "-1"))
                except ValueError:
                    continue
                if _is_excel_date_fmt(nf.attrib.get("formatCode", "")):
                    custom_date_fmts.add(nf_id)
            for idx, xf in enumerate(st_root.xpath(".//*[local-name()='cellXfs']/*[local-name()='xf']")):
                try:
                    nf_id = int(xf.attrib.get("numFmtId", "0"))
                except ValueError:
                    nf_id = 0
                if nf_id in _STD_DATE_FMTS or nf_id in custom_date_fmts:
                    date_xf_indices.add(idx)

        # 4. Choose sheet
        chosen = sheet_name if sheet_name in sheet_names else None
        if chosen is None:
            if len(sheet_entries) == 1:
                chosen = sheet_entries[0][0]
            else:
                best_score = -1
                for sname, spath in sheet_entries:
                    non_empty = 0
                    row_cnt = 0
                    with zf.open(spath) as f:
                        for _, row_el in etree.iterparse(f, events=("end",), tag="{*}row"):
                            row_cnt += 1
                            for c_el in row_el:
                                v_el = c_el.find("{*}v")
                                if v_el is not None and v_el.text and v_el.text.strip():
                                    non_empty += 1
                                else:
                                    is_el = c_el.find("{*}is")
                                    if is_el is not None and "".join(is_el.itertext()).strip():
                                        non_empty += 1
                            row_el.clear()
                            if row_cnt >= 100:
                                break
                    if non_empty > best_score:
                        best_score = non_empty
                        chosen = sname

        chosen = chosen or sheet_names[0]
        chosen_path = dict(sheet_entries)[chosen]

        # 5. Parse chosen sheet
        grid: list[list[str]] = []
        epoch = dt.datetime(1899, 12, 30)
        with zf.open(chosen_path) as f:
            for _, row_el in etree.iterparse(f, events=("end",), tag="{*}row"):
                r_idx_str = row_el.attrib.get("r")
                target_r = (int(r_idx_str) - 1) if (r_idx_str and r_idx_str.isdigit()) else len(grid)

                row_vals: list[str] = []
                next_col = 0
                for c_el in row_el:
                    ref = c_el.attrib.get("r", "")
                    col_idx = _col_letters_to_idx(ref) if ref else next_col
                    if col_idx < 0:
                        col_idx = next_col
                    while len(row_vals) <= col_idx:
                        row_vals.append("")
                    next_col = col_idx + 1

                    ctype = c_el.attrib.get("t", "")
                    val_str = ""
                    if ctype == "s":
                        v_el = c_el.find("{*}v")
                        if v_el is not None and v_el.text is not None:
                            try:
                                val_str = shared_strings[int(v_el.text)]
                            except (ValueError, IndexError):
                                val_str = ""
                    elif ctype == "inlineStr":
                        is_el = c_el.find("{*}is")
                        if is_el is not None:
                            val_str = "".join(t.text for t in is_el.iter() if t.tag.endswith("}t") and t.text).strip()
                    elif ctype in ("str", "b", "e"):
                        v_el = c_el.find("{*}v")
                        if v_el is not None and v_el.text is not None:
                            if ctype == "b":
                                val_str = "TRUE" if v_el.text == "1" else "FALSE"
                            else:
                                val_str = v_el.text.strip()
                    else:
                        v_el = c_el.find("{*}v")
                        if v_el is not None and v_el.text is not None:
                            raw_num = v_el.text.strip()
                            s_attr = c_el.attrib.get("s")
                            if s_attr and s_attr.isdigit() and int(s_attr) in date_xf_indices:
                                try:
                                    serial = float(raw_num)
                                    if 1 <= serial <= 2958465:
                                        val_str = (epoch + dt.timedelta(days=serial)).date().isoformat()
                                    else:
                                        val_str = raw_num
                                except ValueError:
                                    val_str = raw_num
                            else:
                                val_str = raw_num
                    row_vals[col_idx] = val_str
                if any(v.strip() for v in row_vals):
                    while len(grid) < target_r:
                        grid.append([])
                    grid.append(row_vals)
                row_el.clear()

    return grid, sheet_names, chosen


def _load_xlsx_grid(
    file_bytes: bytes, sheet_name: str | None = None
) -> tuple[list[list[str]], list[str], str]:
    try:
        return _load_xlsx_grid_fast(file_bytes, sheet_name=sheet_name)
    except Exception:
        pass

    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
    sheet_names = list(wb.sheetnames)
    if not sheet_names:
        wb.close()
        return [], [], ""

    chosen = sheet_name if sheet_name in sheet_names else None
    if chosen is None:
        # Score sheets by non-empty cell density in first 100 rows
        best_score = -1
        for sname in sheet_names:
            ws = wb[sname]
            non_empty = 0
            for idx, row in enumerate(ws.iter_rows(values_only=True)):
                if idx >= 100:
                    break
                non_empty += sum(1 for c in row if c is not None and str(c).strip() != "")
            if non_empty > best_score:
                best_score = non_empty
                chosen = sname
    chosen = chosen or sheet_names[0]
    ws = wb[chosen]
    grid = [[_cell_to_str(c) for c in row] for row in ws.iter_rows(values_only=True)]
    wb.close()
    return grid, sheet_names, chosen


def _load_pdf_grid(file_bytes: bytes) -> list[list[str]]:
    import fitz  # PyMuPDF

    doc = fitz.open(stream=file_bytes, filetype="pdf")
    grid: list[list[str]] = []
    for page in doc:
        try:
            tabs = page.find_tables()
            if tabs and tabs.tables:
                for tab in tabs.tables:
                    extracted = tab.extract()
                    for row in extracted:
                        cleaned = [(c or "").replace("\n", " ").strip() for c in row]
                        if any(cleaned):
                            grid.append(cleaned)
                continue
        except Exception:
            pass
        # Fallback: split text lines on 2+ spaces
        text = page.get_text("text")
        for line in text.splitlines():
            parts = [p.strip() for p in re.split(r"\s{2,}", line.strip()) if p.strip()]
            if parts:
                grid.append(parts)
    doc.close()
    return grid


def load_raw_grid(
    file_bytes: bytes, filename: str, sheet_name: str | None = None
) -> tuple[list[list[str]], list[str], str, str]:
    """
    Load an uploaded spreadsheet/ledger file into a normalized 2D list of strings.
    Returns (grid, sheet_names, selected_sheet, detected_format).
    """
    lower = filename.lower()
    if lower.endswith((".xlsx", ".xlsm")):
        grid, sheets, selected = _load_xlsx_grid(file_bytes, sheet_name=sheet_name)
        return grid, sheets, selected, "xlsx"

    if lower.endswith(".xls"):
        # Check if HTML/XML masquerading as .xls (common Tally/ERP export)
        head = file_bytes[:512].lstrip().lower()
        if b"<html" in head or b"<table" in head or b"<?xml" in head:
            grid = _load_html_table_grid(file_bytes)
            if grid:
                return grid, ["Sheet1"], "Sheet1", "html-xls"
        raise ValueError(
            "Binary .xls (Excel 97-2003) files should be saved as .xlsx or .csv before upload "
            "(HTML-formatted .xls exports are supported directly)."
        )

    if lower.endswith(".pdf"):
        grid = _load_pdf_grid(file_bytes)
        return grid, ["PDF"], "PDF", "pdf"

    if lower.endswith(".tsv"):
        grid = _load_csv_grid(file_bytes, force_tsv=True)
        return grid, ["CSV"], "CSV", "tsv"

    # Check if text file is actually HTML table
    head = file_bytes[:512].lstrip().lower()
    if b"<html" in head or b"<table" in head:
        grid = _load_html_table_grid(file_bytes)
        if grid:
            return grid, ["HTML"], "HTML", "html"

    grid = _load_csv_grid(file_bytes, force_tsv=False)
    return grid, ["CSV"], "CSV", "csv"


def pad_grid(grid: list[list[str]]) -> list[list[str]]:
    """Strip trailing completely empty rows and pad remaining rows to uniform width."""
    if not grid:
        return []
    end_idx = len(grid)
    while end_idx > 0 and not any(c.strip() for c in grid[end_idx - 1]):
        end_idx -= 1
    if end_idx == 0:
        return []
    trimmed = grid[:end_idx]
    max_cols = max((len(r) for r in trimmed), default=0)
    return [r + [""] * (max_cols - len(r)) for r in trimmed]
