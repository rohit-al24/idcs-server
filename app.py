from __future__ import annotations

import io
import re
from datetime import date, datetime, timedelta
from typing import Any, Dict, List, Optional, Tuple

from fastapi import FastAPI, File, HTTPException, Request, UploadFile
from dotenv import load_dotenv
from fastapi.middleware.cors import CORSMiddleware
from openpyxl import load_workbook
from openpyxl.cell.cell import Cell
import os
import requests
from pydantic import BaseModel
import traceback


class ImportEventsPayload(BaseModel):
    events: list

app = FastAPI(title="IDCS Academic Calendar Upload API", version="1.0")

# Dev-friendly CORS; lock down later if you want.
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=False,
    allow_methods=["*"] ,
    allow_headers=["*"],
)

# Load environment variables from a local .env for developer convenience (ignored in prod).
load_dotenv()


@app.on_event("startup")
def _startup_check_env() -> None:
    supabase_url = os.environ.get("VITE_SUPABASE_URL") or os.environ.get("SUPABASE_URL")
    service_key = os.environ.get("SUPABASE_SERVICE_ROLE_KEY") or os.environ.get("VITE_SUPABASE_SERVICE_ROLE_KEY")
    if not supabase_url or not service_key:
        print("[startup] WARNING: Supabase credentials not configured. Set SUPABASE_URL and SUPABASE_SERVICE_ROLE_KEY.")
    else:
        print("[startup] Supabase URL and service key present (service key hidden).")


def _to_text(v: Any) -> str:
    if v is None:
        return ""
    return str(v).strip()


_DATE_RE_ISO = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_DATE_RE_DMY = re.compile(r"^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$")
_NUMERIC_TITLE_RE = re.compile(r"^\s*\d+(?:\.0+)?\s*$")


def parse_calendar_date(value: Any) -> Optional[str]:
    """Best-effort parse to YYYY-MM-DD."""
    if value is None:
        return None

    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()

    # Some sheets yield numbers; openpyxl will often convert to datetime when cell.is_date,
    # but if not, we still try to interpret as excel serial (1900 system).
    if isinstance(value, (int, float)):
        # Excel 1900 system: day 1 == 1899-12-31 (with leap-year bug). Using 1899-12-30 is common.
        # This is close enough for academic calendars; if the sheet uses 1904 system this will be off.
        base = date(1899, 12, 30)
        try:
            d = base + timedelta(days=int(value))
            # sanity clamp
            if 1900 <= d.year <= 2100:
                return d.isoformat()
        except Exception:
            return None

    if isinstance(value, str):
        s = value.strip()
        if not s:
            return None
        if _DATE_RE_ISO.match(s):
            return s
        m = _DATE_RE_DMY.match(s)
        if m:
            dd = int(m.group(1))
            mm = int(m.group(2))
            yy = int(m.group(3))
            if yy < 100:
                yy += 2000
            try:
                return date(yy, mm, dd).isoformat()
            except Exception:
                return None

    return None


def cell_value(cell: Cell) -> Any:
    return cell.value


def is_date_like(value: Any) -> bool:
    if value is None:
        return False
    if isinstance(value, (date, datetime)):
        return True
    if isinstance(value, (int, float)):
        return True
    if isinstance(value, str):
        s = value.strip()
        if not s:
            return False
        if _DATE_RE_ISO.match(s) or _DATE_RE_DMY.match(s):
            return True
    return False


def extract_sheet_grid(wb) -> Tuple[List[List[Any]], List[List[Cell]]]:
    ws = wb.worksheets[0]
    max_row = ws.max_row or 0
    max_col = ws.max_column or 0

    values_grid: List[List[Any]] = []
    cells_grid: List[List[Cell]] = []

    for r in range(1, max_row + 1):
        row_values: List[Any] = []
        row_cells: List[Cell] = []
        for c in range(1, max_col + 1):
            cell = ws.cell(row=r, column=c)
            row_cells.append(cell)
            row_values.append(cell_value(cell))
        values_grid.append(row_values)
        cells_grid.append(row_cells)

    return values_grid, cells_grid


def detect_columns(values_grid: List[List[Any]]) -> Tuple[int, int, int, int]:
    """Returns (header_row_index, date_col, day_col, event_col). header_row_index may be -1."""
    scan_rows = min(10, len(values_grid))
    header_row_index = -1

    for r in range(scan_rows):
        row = values_grid[r]
        for v in row:
            if isinstance(v, str) and "date" in v.lower():
                header_row_index = r
                break
        if header_row_index != -1:
            break

    date_col = -1
    day_col = -1
    event_col = -1

    if header_row_index != -1:
        header = values_grid[header_row_index]
        for idx, h in enumerate(header):
            hs = _to_text(h).lower()
            if date_col == -1 and "date" in hs:
                date_col = idx
            if day_col == -1 and "day" in hs:
                day_col = idx
            if event_col == -1 and ("event" in hs or "placement" in hs or "training" in hs):
                event_col = idx

    if date_col == -1:
        # Scan columns by date-like density in the next ~40 rows
        max_cols = max((len(r) for r in values_grid), default=0)
        start = 0 if header_row_index == -1 else header_row_index + 1
        end = min(len(values_grid), start + 40)
        scores = [0] * max_cols
        for r in range(start, end):
            row = values_grid[r]
            for c in range(max_cols):
                v = row[c] if c < len(row) else None
                if is_date_like(v):
                    scores[c] += 1
        best_col = max(range(max_cols), key=lambda c: scores[c], default=-1)
        if best_col != -1 and scores[best_col] > 0:
            date_col = best_col

    return header_row_index, date_col, day_col, event_col


def detect_year_columns(values_grid: List[List[Any]], header_row_index: int) -> Dict[int, str]:
    if header_row_index == -1:
        return {}
    header = values_grid[header_row_index]
    year_columns: Dict[int, str] = {}
    for idx, cell in enumerate(header):
        label = _to_text(cell)
        if not label:
            continue
        normalized = label.lower()
        if 'year' in normalized:
            year_columns[idx] = label.strip()
        elif any(token in normalized for token in ['i year', 'ii year', 'iii year', 'iv year', '1st', '2nd', '3rd', '4th']):
            year_columns[idx] = label.strip()
    return year_columns


def year_label_to_int(label: Optional[str]) -> Optional[int]:
    if not label:
        return None
    s = label.strip().lower()
    # direct digit
    m = re.search(r"([1-4])", s)
    if m:
        try:
            return int(m.group(1))
        except Exception:
            pass
    # roman numerals
    # check longer tokens first and use word boundaries to avoid 'i' matching 'ii'
    if re.search(r"\biv\b", s):
        return 4
    if re.search(r"\biii\b", s):
        return 3
    if re.search(r"\bii\b", s):
        return 2
    if re.search(r"\bi\b", s):
        return 1
    if re.search(r"\b1st\b", s):
        return 1
    if re.search(r"\b2nd\b", s):
        return 2
    if re.search(r"\b3rd\b", s):
        return 3
    if re.search(r"\b4th\b", s):
        return 4
    return None


def parse_events_from_excel(file_bytes: bytes) -> Dict[str, Any]:
    wb = load_workbook(io.BytesIO(file_bytes), data_only=True)
    values_grid, _cells_grid = extract_sheet_grid(wb)

    if len(values_grid) < 1:
        raise HTTPException(status_code=400, detail="Excel file is empty")

    header_row_index, date_col, day_col, event_col = detect_columns(values_grid)
    year_columns = detect_year_columns(values_grid, header_row_index)
    if date_col == -1:
        raise HTTPException(status_code=400, detail="Cannot find Date column")

    data_start = 0 if header_row_index == -1 else header_row_index + 1

    events: List[Dict[str, Any]] = []
    errors: List[Dict[str, Any]] = []

    for r in range(data_start, len(values_grid)):
        row = values_grid[r]
        date_val = row[date_col] if date_col < len(row) else None
        if date_val in (None, ""):
            continue

        try:
            date_iso = parse_calendar_date(date_val)
            if not date_iso:
                errors.append({"row": r + 1, "reason": f"Could not parse date: {date_val}"})
                continue

            title = ""
            if event_col != -1 and event_col < len(row):
                title = _to_text(row[event_col])

            if not title:
                # fallback: first non-empty cell that isn't date/day
                for c, v in enumerate(row):
                    if c == date_col or c == day_col:
                        continue
                    if v not in (None, ""):
                        title = _to_text(v)
                        if title:
                            break

            added_any = False
            # Skip titles that are purely numeric (e.g. '1', '4.0')
            if title and not _NUMERIC_TITLE_RE.match(title):
                events.append(
                    {
                        "title": title,
                        "description": "",
                        "start_date": date_iso,
                        "end_date": date_iso,
                        "all_day": True,
                        "audience_department": None,
                        "source": "iqac",
                        "created_by": None,
                        "image_url": None,
                        "year_label": "All",
                        "year": None,
                    }
                )
                added_any = True

            for idx, year_label in year_columns.items():
                if idx >= len(row):
                    continue
                year_value = row[idx]
                if year_value in (None, ""):
                    continue
                title_for_year = _to_text(year_value)
                if not title_for_year:
                    continue
                # Skip year-specific entries that are purely numeric
                if _NUMERIC_TITLE_RE.match(title_for_year):
                    continue
                events.append(
                    {
                        "title": title_for_year,
                        "description": "",
                        "start_date": date_iso,
                        "end_date": date_iso,
                        "all_day": True,
                        "audience_department": year_label,
                        "source": "iqac",
                        "created_by": None,
                        "image_url": None,
                        "year_label": year_label,
                        "year": year_label_to_int(year_label),
                    }
                )
                added_any = True

            if not added_any:
                continue
        except Exception as e:
            errors.append({"row": r + 1, "reason": str(e)})

    return {
        "success": True,
        "events": events,
        "errors": errors,
        "message": f"Parsed {len(events)} events from Excel",
    }


def _as_bool(v: Any) -> bool:
    if isinstance(v, bool):
        return v
    if v is None:
        return False
    if isinstance(v, (int, float)):
        return v != 0
    if isinstance(v, str):
        s = v.strip().lower()
        if s in ("true", "t", "yes", "y", "1"):
            return True
        if s in ("false", "f", "no", "n", "0", ""):
            return False
    return bool(v)


def _col_letter_to_index(col: str) -> int:
    """A -> 1, Z -> 26, AA -> 27, ..."""
    col = col.strip().upper()
    n = 0
    for ch in col:
        if not ("A" <= ch <= "Z"):
            continue
        n = n * 26 + (ord(ch) - ord("A") + 1)
    return n


def parse_cdap_from_excel(file_bytes: bytes) -> Dict[str, Any]:
    wb = load_workbook(io.BytesIO(file_bytes), data_only=True)

    if not wb.worksheets:
        raise HTTPException(status_code=400, detail="Excel file has no worksheets")

    # Revised CDP must be read from the 7th sheet (1-indexed).
    # Fallback to a sheet named 'Revised CDP', then to the first sheet.
    ws_cdap = None
    if len(wb.worksheets) >= 7:
        ws_cdap = wb.worksheets[6]
    else:
        sheet_name = None
        for name in wb.sheetnames:
            if name.strip().lower() == "revised cdp":
                sheet_name = name
                break
        ws_cdap = wb[sheet_name] if sheet_name else wb.worksheets[0]

    # IQAC DATA must be read from the 1st sheet (A..T, starting from row 4)
    ws_iqac = wb.worksheets[0]

    # Fixed constraints from IQAC:
    # - headers in rows 11 and 12
    # - data to parse only in rows 13..61
    # - columns A..AG
    header_row_1 = 11
    header_row_2 = 12
    data_start = 13
    data_end = 61
    col_start = _col_letter_to_index("A")
    col_end = _col_letter_to_index("AG")

    # Unit blocks: 5 units; unit title lives in column B at fixed rows.
    unit_start_rows = [13, 23, 33, 43, 53]
    rows_per_unit = 9

    # Canonical keys aligned with the frontend CDAPEditor schema.
    # This is positional mapping: A..AG == 33 columns == 33 schema fields.
    keys: List[str] = [
        # core (A..I)
        "unit",
        "unit_name",
        "co",
        "content_type",
        "part_no",
        "topics",
        "sub_topics",
        "bt_level",
        "total_hours_required",
        # PO1..PO11 (J..T)
        *[f"po{i}" for i in range(1, 12)],
        # PSO1..PSO3 (U..W)
        *[f"pso{i}" for i in range(1, 4)],
        # Key Deliverables (X..AA)
        "kd_hours",
        "kd_reference",
        "kd_support",
        "kd_activity",
        # Assessments (AB..AG)
        "assess_ssa1",
        "assess_fa1",
        "assess_cia_qb",
        "assess_ssa2",
        "assess_fa2",
        "assess_activity",
    ]
    if len(keys) != (col_end - col_start + 1):
        raise HTTPException(status_code=500, detail="CDAP parser misconfigured: schema/column count mismatch")

    header_11: List[Any] = []
    header_12: List[Any] = []
    for c in range(col_start, col_end + 1):
        header_11.append(ws_cdap.cell(row=header_row_1, column=c).value)
        header_12.append(ws_cdap.cell(row=header_row_2, column=c).value)

    parsed_rows: List[Dict[str, Any]] = []
    units: List[Dict[str, Any]] = []
    warnings: List[Dict[str, Any]] = []

    # Helper to read a row (A..AG) into a dict using the canonical key order.
    checkbox_keys = {f"po{i}" for i in range(1, 12)} | {f"pso{i}" for i in range(1, 4)}

    def read_row(r: int, unit_index: int, unit_title: str) -> Dict[str, Any]:
        values: List[Any] = []
        for c in range(col_start, col_end + 1):
            values.append(ws_cdap.cell(row=r, column=c).value)

        record: Dict[str, Any] = {
            "excel_row": r,
            "unit_index": unit_index,
            "unit_title": unit_title,
        }
        for idx, k in enumerate(keys):
            v = values[idx] if idx < len(values) else None
            if k in checkbox_keys:
                record[k] = _as_bool(v)
            else:
                record[k] = "" if v is None else v

        # Common in Excel templates: merged cells only store the value in the first row.
        # Propagate unit number/title within the unit block for easier UI rendering.
        if record.get("unit") in (None, ""):
            record["unit"] = unit_index
        if record.get("unit_name") in (None, ""):
            record["unit_name"] = unit_title
        return record

    # Parse each unit block, only within 13..61.
    for unit_idx, start_row in enumerate(unit_start_rows, start=1):
        if start_row < data_start or start_row > data_end:
            continue
        unit_title = _to_text(ws_cdap.cell(row=start_row, column=_col_letter_to_index("B")).value)
        if not unit_title:
            warnings.append({"unit": unit_idx, "row": start_row, "warning": "Missing unit title in column B"})

        unit_rows: List[Dict[str, Any]] = []
        for offset in range(rows_per_unit):
            r = start_row + offset
            if r < data_start or r > data_end:
                continue
            rec = read_row(r, unit_idx, unit_title)
            unit_rows.append(rec)
            parsed_rows.append(rec)

        units.append({
            "unit_index": unit_idx,
            "unit_title": unit_title,
            "start_row": start_row,
            "rows": unit_rows,
        })
    # Extract textbook/reference values from fixed rows.
    # In the template, column B often contains a serial number (1,2,3) and the
    # actual book text is usually in column C/D (sometimes merged). So we scan
    # multiple columns and take the best (longest) non-numeric text.
    def best_text_in_row(r: int, col_a: str = "A", col_b: str = "E") -> str:
        start = _col_letter_to_index(col_a)
        end = _col_letter_to_index(col_b)
        candidates: List[str] = []
        for c in range(start, end + 1):
            v = _to_text(ws.cell(row=r, column=c).value)
            if not v:
                continue
            # Skip pure numbers like 1 / 2 / 3
            if _NUMERIC_TITLE_RE.match(v):
                continue
            low = v.strip().lower()
            if low in {"textbook", "text book", "reference", "reference book", "reference books"}:
                continue
            candidates.append(v)
        if not candidates:
            return ""
        return max(candidates, key=len)

    def best_text_near_row(target_row: int) -> str:
        # Try exact row first, then scan a small window.
        v = best_text_in_row(target_row)
        if v:
            return v
        for d in range(1, 6):
            down = best_text_in_row(target_row + d)
            if down:
                return down
            up = best_text_in_row(target_row - d)
            if up:
                return up
        return ""

    textbook_text = best_text_near_row(64)
    reference_text = best_text_near_row(68)

    # Active Learning dropdown options live in column G, rows 64..70
    # (one cell per row label in the frontend's Active Learning mapping table).
    def split_dropdown_options(text: str) -> List[str]:
        s = _to_text(text)
        if not s:
            return []
        # Normalize separators: Excel often uses newlines inside a cell.
        s = s.replace("\r\n", "\n").replace("\r", "\n")
        parts = [p.strip() for p in re.split(r"[\n,;]+", s) if p and p.strip()]
        # De-dupe while preserving order
        out: List[str] = []
        seen = set()
        for p in parts:
            if p not in seen:
                out.append(p)
                seen.add(p)
        return out

    g_col = _col_letter_to_index("G")
    active_learning_dropdown_rows = list(range(64, 71))
    active_learning_dropdown_options: List[List[str]] = []
    for r in active_learning_dropdown_rows:
        cell_text = ws_cdap.cell(row=r, column=g_col).value
        active_learning_dropdown_options.append(split_dropdown_options(_to_text(cell_text)))

    # IQAC DATA parser: Sheet 1, columns A..T (20 columns), data starts from row 4.
    iqac_row_start = 4
    iqac_col_start = _col_letter_to_index("A")
    iqac_col_end = _col_letter_to_index("T")
    iqac_keys: List[str] = [
        "year",
        "dept",
        "semester",
        "section",
        "rollNum",
        "name",
        "courseCategory",
        "courseType",
        "coursecode",
        "courseName",
        "internal",
        "beforeCQI",
        "ssa1",
        "ssa2",
        "cia1",
        "cia2",
        "form1",
        "form2",
        "model",
        "eseMarks",
    ]
    if len(iqac_keys) != (iqac_col_end - iqac_col_start + 1):
        raise HTTPException(status_code=500, detail="IQAC parser misconfigured: schema/column count mismatch")

    iqac_rows: List[Dict[str, Any]] = []
    max_row = ws_iqac.max_row or iqac_row_start
    for r in range(iqac_row_start, max_row + 1):
        vals: List[Any] = []
        for c in range(iqac_col_start, iqac_col_end + 1):
            vals.append(ws_iqac.cell(row=r, column=c).value)

        # Skip fully empty rows
        if all(v is None or (isinstance(v, str) and v.strip() == "") for v in vals):
            continue

        rec: Dict[str, Any] = {"excel_row": r}
        for idx, k in enumerate(iqac_keys):
            v = vals[idx] if idx < len(vals) else None
            rec[k] = "" if v is None else _to_text(v)
        iqac_rows.append(rec)

    return {
        "success": True,
        "meta": {
            "sheet_used": ws_cdap.title,
            "headers": {"row11": header_row_1, "row12": header_row_2, "col_start": "A", "col_end": "AG"},
            "data": {"row_start": data_start, "row_end": data_end},
            "unit_start_rows": unit_start_rows,
            "rows_per_unit": rows_per_unit,
        },
        "headers": {"row11": header_11, "row12": header_12},
        "rows": parsed_rows,
        "units": units,
        "textbook": textbook_text,
        "reference": reference_text,
        "activeLearningOptions": active_learning_dropdown_options,
        "iqac": {
            "sheet_used": ws_iqac.title,
            "row_start": iqac_row_start,
            "col_start": "A",
            "col_end": "T",
        },
        "iqacRows": iqac_rows,
        "warnings": warnings,
        "message": f"Parsed {len(parsed_rows)} rows across {len(units)} units",
    }


@app.get("/health")
def health() -> Dict[str, str]:
    return {"ok": "true"}


@app.post("/upload-academic-calendar")
async def upload_academic_calendar(request: Request, file: UploadFile | None = File(default=None)) -> Dict[str, Any]:
    # Support both:
    # 1) raw binary body (your frontend currently sends ArrayBuffer)
    # 2) multipart/form-data with a 'file' field

    if file is not None:
        file_bytes = await file.read()
    else:
        file_bytes = await request.body()

    if not file_bytes:
        raise HTTPException(status_code=400, detail="No file uploaded")

    try:
        return parse_events_from_excel(file_bytes)
    except HTTPException as e:
        # Convert FastAPI's 'detail' field to your frontend's expected {error: ...}
        raise HTTPException(status_code=e.status_code, detail=e.detail)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to parse Excel file: {e}")


@app.post("/upload-cdap")
async def upload_cdap(request: Request, file: UploadFile | None = File(default=None)) -> Dict[str, Any]:
    # Support both raw binary body and multipart/form-data with a 'file' field.
    if file is not None:
        file_bytes = await file.read()
    else:
        file_bytes = await request.body()

    if not file_bytes:
        raise HTTPException(status_code=400, detail="No file uploaded")

    try:
        print(f"upload_cdap: received {len(file_bytes) if file_bytes else 0} bytes")
        return parse_cdap_from_excel(file_bytes)
    except HTTPException as e:
        print("upload_cdap: HTTPException ->", e.detail)
        traceback.print_exc()
        raise HTTPException(status_code=e.status_code, detail=e.detail)
    except Exception as e:
        print("upload_cdap: Exception ->", str(e))
        traceback.print_exc()
        raise HTTPException(status_code=500, detail=f"Failed to parse CDAP Excel file: {e}")


@app.post("/upload-academic-calendar/import")
async def import_academic_calendar(payload: ImportEventsPayload) -> Dict[str, Any]:
    """Insert parsed events server-side using the Supabase service role key to avoid CORS and RLS issues."""
    supabase_url = os.environ.get("VITE_SUPABASE_URL") or os.environ.get("SUPABASE_URL")
    service_key = os.environ.get("SUPABASE_SERVICE_ROLE_KEY") or os.environ.get("VITE_SUPABASE_SERVICE_ROLE_KEY")
    if not supabase_url or not service_key:
        raise HTTPException(status_code=500, detail="Server not configured with Supabase credentials")

    url = supabase_url.rstrip("/") + "/rest/v1/academic_calendar_events"
    headers = {
        "apikey": service_key,
        "Authorization": f"Bearer {service_key}",
        "Content-Type": "application/json",
        "Prefer": "return=representation",
    }

    inserted = 0
    errors: list = []
    chunk_size = 100
    for i in range(0, len(payload.events), chunk_size):
        chunk = payload.events[i : i + chunk_size]
        try:
            resp = requests.post(url, headers=headers, json=chunk, timeout=60)
        except requests.RequestException as re:
            errors.append({"chunk_index": i // chunk_size, "error": str(re)})
            continue

        if resp.status_code not in (200, 201):
            errors.append({"chunk_index": i // chunk_size, "status": resp.status_code, "body": resp.text})
            continue

        try:
            data = resp.json()
            inserted += len(data) if isinstance(data, list) else 0
        except Exception:
            # If Supabase returned a success code but no JSON, just count the chunk as inserted
            inserted += len(chunk)

    if errors:
        raise HTTPException(status_code=400, detail={"inserted": inserted, "errors": errors})

    return {"inserted": inserted}


@app.exception_handler(HTTPException)
async def http_exc_handler(_req: Request, exc: HTTPException):
    return fastapi_json_error(exc.status_code, str(exc.detail))


def fastapi_json_error(status_code: int, message: str):
    # Local import to avoid circular import in typecheckers
    from fastapi.responses import JSONResponse

    return JSONResponse(status_code=status_code, content={"error": message})
