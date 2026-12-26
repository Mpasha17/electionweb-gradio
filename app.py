"""Electionweb voter search and phone-number entry app (Gradio + Google Sheets).

Data source priority:
  1. Google Sheets, when GOOGLE_SHEET_ID and a service-account key are available
     (GOOGLE_SERVICE_ACCOUNT_JSON env var holding the JSON, or a service_account.json file).
  2. A local .xlsx file (voters.xlsx / data.xlsx / any .xlsx in this folder) for local testing.
  3. Nothing: the app still starts and shows a setup banner.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import threading
from pathlib import Path

import gradio as gr
import pandas as pd

APP_DIR = Path(__file__).resolve().parent
MAIN_SHEET = "All Voters"
MAX_ROWS = 100  # rows shown in the results table (keeps phones fast)

CANONICAL = [
    "Part No",
    "Section / Village",
    "Serial No",
    "EPIC No",
    "Name",
    "Relation Type",
    "Relation Name",
    "House Number",
    "Age",
    "Gender",
    "JJM NO",
    "Phone Number",
]
SEARCH_FIELDS = [
    "Name",
    "Relation Name",
    "EPIC No",
    "House Number",
    "Section / Village",
    "Part No",
    "Serial No",
    "Phone Number",
    "JJM NO",
]
DISPLAY_FIELDS = [
    "Part No",
    "Serial No",
    "Name",
    "Relation Type",
    "Relation Name",
    "House Number",
    "Section / Village",
    "EPIC No",
    "Age",
    "Gender",
    "Phone Number",
    "JJM NO",
]
ALIASES = {
    "part no": "Part No",
    "part": "Part No",
    "part number": "Part No",
    "section / village": "Section / Village",
    "section/village": "Section / Village",
    "village": "Section / Village",
    "section": "Section / Village",
    "serial no": "Serial No",
    "serial": "Serial No",
    "serial number": "Serial No",
    "epic no": "EPIC No",
    "epic": "EPIC No",
    "epic number": "EPIC No",
    "name": "Name",
    "voter name": "Name",
    "relation type": "Relation Type",
    "relation name": "Relation Name",
    "relative name": "Relation Name",
    "relative's name": "Relation Name",
    "house number": "House Number",
    "house no": "House Number",
    "age": "Age",
    "gender": "Gender",
    "jjm no": "JJM NO",
    "jjm": "JJM NO",
    "jjm number": "JJM NO",
    "phone number": "Phone Number",
    "phone": "Phone Number",
    "mobile": "Phone Number",
    "mobile number": "Phone Number",
}
SETUP_MSG = "Setup needed: add GOOGLE_SHEET_ID and GOOGLE_SERVICE_ACCOUNT_JSON"


# --------------------------------------------------------------------------- #
# Helpers
# --------------------------------------------------------------------------- #
def cell_str(value) -> str:
    """Normalise any cell value to a clean string (119 -> '119', 119.0 -> '119')."""
    if value is None:
        return ""
    if isinstance(value, float):
        if value != value:  # NaN
            return ""
        if value.is_integer():
            return str(int(value))
        return str(value)
    if isinstance(value, int):
        return str(value)
    text = str(value).strip()
    if text.lower() in ("nan", "none"):
        return ""
    if re.fullmatch(r"-?\d+\.0", text):
        text = text[:-2]
    return text


def norm_header(value) -> str:
    raw = re.sub(r"\s+", " ", str(value if value is not None else "").strip())
    return ALIASES.get(raw.lower(), raw)


def extract_sheet_id(value: str) -> str:
    """Accept a bare Sheet ID or any Google Sheets URL and return the ID."""
    value = (value or "").strip()
    m = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", value)
    if m:
        return m.group(1)
    m = re.search(r"[?&]id=([a-zA-Z0-9-_]+)", value)
    if m:
        return m.group(1)
    return value


def clean_phone(value) -> str:
    text = cell_str(value)
    if not text:
        return ""
    if not re.fullmatch(r"[0-9+\-() /.]+", text):
        raise ValueError("Phone Number may only contain digits, spaces, +, -, ( and ).")
    if len(re.sub(r"\D", "", text)) < 5:
        raise ValueError("Phone Number looks too short.")
    return text


def find_header_row(values: list[list]) -> int:
    """Index (0-based) of the header row: the first row holding 'Name' plus an ID column."""
    for i, row in enumerate(values[:15]):
        names = {norm_header(c) for c in row}
        if "Name" in names and ({"EPIC No", "Serial No", "Part No"} & names):
            return i
    return 0


def parse_table(values: list[list]) -> tuple[list[str], list[dict], int]:
    """Turn raw sheet values into (headers, records, header_row_index).

    Each record keeps '_row' = 1-based row number in the sheet, used for writes.
    """
    if not values:
        return list(CANONICAL), [], 0
    h = find_header_row(values)
    headers = [norm_header(c) for c in values[h]]
    while headers and not headers[-1]:
        headers.pop()
    records = []
    for offset, row in enumerate(values[h + 1 :], start=h + 2):
        cells = [cell_str(c) for c in row]
        if not any(cells):
            continue
        rec = {"_row": offset}
        for j, name in enumerate(headers):
            if not name:
                continue
            rec[name] = cells[j] if j < len(cells) else ""
        for name in CANONICAL:
            rec.setdefault(name, "")
        records.append(rec)
    return headers, records, h


def col_letter(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def same_voter(a: dict, b: dict) -> bool:
    """Identity check before writing: EPIC if both have one, otherwise Part + Serial + Name."""
    ea, eb = cell_str(a.get("EPIC No")).upper(), cell_str(b.get("EPIC No")).upper()
    if ea and eb:
        return ea == eb
    return (
        cell_str(a.get("Part No")) == cell_str(b.get("Part No"))
        and cell_str(a.get("Serial No")) == cell_str(b.get("Serial No"))
        and cell_str(a.get("Name")).lower() == cell_str(b.get("Name")).lower()
    )


def _num_or_text(name: str, v):
    if name in ("Part No", "Serial No", "Age") and re.fullmatch(r"\d+", str(v)):
        return int(v)
    return v


# --------------------------------------------------------------------------- #
# Backends
# --------------------------------------------------------------------------- #
class LocalBackend:
    kind = "local"

    def __init__(self, path: Path):
        self.path = Path(path)
        self.label = f"Local file: {self.path.name}"

    def _load(self):
        import openpyxl

        return openpyxl.load_workbook(self.path)

    def _save(self, wb):
        tmp = self.path.with_suffix(".tmp.xlsx")
        wb.save(tmp)
        shutil.move(tmp, self.path)

    @staticmethod
    def _values(ws) -> list[list]:
        return [list(r) for r in ws.iter_rows(values_only=True)]

    def _main_ws(self, wb):
        if MAIN_SHEET in wb.sheetnames:
            return wb[MAIN_SHEET]
        return wb.worksheets[0]

    def read_main(self):
        wb = self._load()
        ws = self._main_ws(wb)
        return ws.title, self._values(ws)

    def _locate(self, ws, expected: dict) -> tuple[int, list[str], int]:
        values = self._values(ws)
        headers, records, h = parse_table(values)
        by_row = {r["_row"]: r for r in records}
        row = expected.get("_row")
        if row in by_row and same_voter(by_row[row], expected):
            return row, headers, h
        matches = [r for r in records if same_voter(r, expected)]
        if len(matches) == 1:
            return matches[0]["_row"], headers, h
        if not matches:
            raise LookupError(f"Could not find this voter in '{ws.title}'. Press Refresh and try again.")
        raise LookupError(f"More than one matching voter in '{ws.title}'; not saving to avoid overwriting the wrong row.")

    @staticmethod
    def _ensure_columns(ws, headers: list[str], h: int, names) -> list[str]:
        headers = list(headers)
        for name in names:
            if name not in headers:
                headers.append(name)
                ws.cell(row=h + 1, column=len(headers), value=name)
        return headers

    @staticmethod
    def _write_cells(ws, row: int, headers: list[str], updates: dict):
        for name, value in updates.items():
            c = ws.cell(row=row, column=headers.index(name) + 1, value=value if value != "" else None)
            c.number_format = "@"

    def update_voter(self, expected: dict, updates: dict) -> list[str]:
        wb = self._load()
        notes = []
        ws = self._main_ws(wb)
        row, headers, h = self._locate(ws, expected)
        headers = self._ensure_columns(ws, headers, h, list(updates))
        self._write_cells(ws, row, headers, updates)
        notes.append(f"{ws.title} row {row}")

        part_name = f"Part {cell_str(expected.get('Part No'))}"
        if part_name in wb.sheetnames and wb[part_name] is not ws:
            pws = wb[part_name]
            try:
                prow, pheaders, ph = self._locate(pws, {**expected, "_row": None})
                pheaders = self._ensure_columns(pws, pheaders, ph, list(updates))
                self._write_cells(pws, prow, pheaders, updates)
                notes.append(f"{part_name} row {prow}")
            except LookupError as e:
                notes.append(f"{part_name} not updated ({e})")
        self._save(wb)
        return notes

    def append_voter(self, record: dict) -> list[str]:
        wb = self._load()
        notes = []
        main = self._main_ws(wb)
        targets = [main]
        part_name = f"Part {cell_str(record.get('Part No'))}"
        if part_name in wb.sheetnames and wb[part_name] is not main:
            targets.append(wb[part_name])
        for ws in targets:
            values = self._values(ws)
            headers, records, h = parse_table(values)
            headers = self._ensure_columns(ws, headers, h, CANONICAL)
            last = max([r["_row"] for r in records], default=h + 1)
            new_row = last + 1
            for j, name in enumerate(headers):
                if not name:
                    continue
                v = _num_or_text(name, record.get(name, ""))
                c = ws.cell(row=new_row, column=j + 1, value=v if v != "" else None)
                if name in ("EPIC No", "House Number", "JJM NO", "Phone Number"):
                    c.number_format = "@"
            notes.append(f"{ws.title} row {new_row}")
        self._save(wb)
        return notes


class SheetsBackend:
    kind = "sheets"

    def __init__(self, sheet_id: str, creds_info: dict):
        import gspread
        from google.oauth2.service_account import Credentials

        scopes = ["https://www.googleapis.com/auth/spreadsheets"]
        creds = Credentials.from_service_account_info(creds_info, scopes=scopes)
        self.sheet_id = sheet_id
        self.book = gspread.authorize(creds).open_by_key(sheet_id)
        self.label = f"Google Sheet: {self.book.title}"

    def _worksheets(self):
        return {ws.title: ws for ws in self.book.worksheets()}

    @staticmethod
    def _main_ws(sheets):
        if MAIN_SHEET in sheets:
            return sheets[MAIN_SHEET]
        return next(iter(sheets.values()))

    def read_main(self):
        ws = self._main_ws(self._worksheets())
        return ws.title, ws.get_all_values()

    @staticmethod
    def _locate(ws, expected: dict):
        values = ws.get_all_values()
        headers, records, h = parse_table(values)
        by_row = {r["_row"]: r for r in records}
        row = expected.get("_row")
        if row in by_row and same_voter(by_row[row], expected):
            return row, headers, h
        matches = [r for r in records if same_voter(r, expected)]
        if len(matches) == 1:
            return matches[0]["_row"], headers, h
        if not matches:
            raise LookupError(f"Could not find this voter in '{ws.title}'. Press Refresh and try again.")
        raise LookupError(f"More than one matching voter in '{ws.title}'; not saving to avoid overwriting the wrong row.")

    @staticmethod
    def _ensure_columns(ws, headers, h, names):
        headers = list(headers)
        missing = [n for n in names if n not in headers]
        if missing:
            start = len(headers) + 1
            headers.extend(missing)
            if ws.col_count < len(headers):
                ws.add_cols(len(headers) - ws.col_count)
            ws.update(
                values=[missing],
                range_name=f"{col_letter(start)}{h + 1}:{col_letter(len(headers))}{h + 1}",
                value_input_option="RAW",
            )
        return headers

    @staticmethod
    def _write_cells(ws, row, headers, updates):
        data = [
            {"range": f"{col_letter(headers.index(name) + 1)}{row}", "values": [[value]]}
            for name, value in updates.items()
        ]
        ws.batch_update(data, value_input_option="RAW")

    def update_voter(self, expected: dict, updates: dict) -> list[str]:
        sheets = self._worksheets()
        notes = []
        ws = self._main_ws(sheets)
        row, headers, h = self._locate(ws, expected)
        headers = self._ensure_columns(ws, headers, h, list(updates))
        self._write_cells(ws, row, headers, updates)
        notes.append(f"{ws.title} row {row}")

        part_name = f"Part {cell_str(expected.get('Part No'))}"
        if part_name in sheets and sheets[part_name].id != ws.id:
            pws = sheets[part_name]
            try:
                prow, pheaders, ph = self._locate(pws, {**expected, "_row": None})
                pheaders = self._ensure_columns(pws, pheaders, ph, list(updates))
                self._write_cells(pws, prow, pheaders, updates)
                notes.append(f"{part_name} row {prow}")
            except LookupError as e:
                notes.append(f"{part_name} not updated ({e})")
        return notes

    def append_voter(self, record: dict) -> list[str]:
        sheets = self._worksheets()
        notes = []
        main = self._main_ws(sheets)
        targets = [main]
        part_name = f"Part {cell_str(record.get('Part No'))}"
        if part_name in sheets and sheets[part_name].id != main.id:
            targets.append(sheets[part_name])
        for ws in targets:
            values = ws.get_all_values()
            headers, records, h = parse_table(values)
            headers = self._ensure_columns(ws, headers, h, CANONICAL)
            row_values = [_num_or_text(name, record.get(name, "")) if name else "" for name in headers]
            last = max([r["_row"] for r in records], default=h + 1)
            new_row = last + 1
            if ws.row_count < new_row:
                ws.add_rows(new_row - ws.row_count)
            ws.update(
                values=[row_values],
                range_name=f"A{new_row}:{col_letter(len(row_values))}{new_row}",
                value_input_option="RAW",
            )
            notes.append(f"{ws.title} row {new_row}")
        return notes


# --------------------------------------------------------------------------- #
# Store (in-memory cache)
# --------------------------------------------------------------------------- #
class Store:
    def __init__(self):
        self.lock = threading.RLock()
        self.backend = None
        self.records: list[dict] = []
        self.headers: list[str] = list(CANONICAL)
        self.sheet_title = ""
        self.banner = ""
        self.error = ""

    @staticmethod
    def _service_account_info():
        raw = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
        if raw:
            if raw.startswith("{"):
                return json.loads(raw)
            p = Path(raw)
            if p.exists():
                return json.loads(p.read_text())
            raise ValueError("GOOGLE_SERVICE_ACCOUNT_JSON is set but is neither JSON nor a path to a JSON file.")
        p = APP_DIR / "service_account.json"
        if p.exists():
            return json.loads(p.read_text())
        return None

    @staticmethod
    def _local_file() -> Path | None:
        env = os.environ.get("LOCAL_XLSX", "").strip()
        if env and Path(env).exists():
            return Path(env)
        for name in ("voters.xlsx", "data.xlsx"):
            if (APP_DIR / name).exists():
                return APP_DIR / name
        candidates = sorted(
            p for p in APP_DIR.glob("*.xlsx") if not p.name.startswith(("~$", ".")) and ".tmp." not in p.name
        )
        return candidates[0] if candidates else None

    def connect(self):
        with self.lock:
            sheet_id = extract_sheet_id(os.environ.get("GOOGLE_SHEET_ID", ""))
            info = None
            problem = ""
            try:
                info = self._service_account_info()
            except Exception as e:  # bad JSON
                problem = f"Service account key could not be read: {e}"
            if sheet_id and info:
                try:
                    self.backend = SheetsBackend(sheet_id, info)
                    self.banner = ""
                    return
                except Exception as e:
                    problem = (
                        f"Could not open the Google Sheet ({type(e).__name__}: {e}). "
                        "Check GOOGLE_SHEET_ID and make sure the Sheet is shared with the service account email as Editor."
                    )
            elif not problem:
                missing = []
                if not sheet_id:
                    missing.append("GOOGLE_SHEET_ID")
                if not info:
                    missing.append("GOOGLE_SERVICE_ACCOUNT_JSON")
                problem = f"{SETUP_MSG} (missing: {', '.join(missing)})."

            local = self._local_file()
            if local:
                self.backend = LocalBackend(local)
                self.banner = (
                    f"⚠️ **{problem}**  \n"
                    f"Running in **local test mode** using the file **{local.name}**. "
                    "Changes are saved to that file on the server, not to Google Sheets."
                )
            else:
                self.backend = None
                self.banner = f"⚠️ **{problem}**  \nNo local .xlsx file was found either, so there is no data to show yet."

    def refresh(self):
        with self.lock:
            if self.backend is None:
                self.connect()
            if self.backend is None:
                self.records = []
                return
            try:
                self.sheet_title, values = self.backend.read_main()
                self.headers, self.records, _ = parse_table(values)
                self.error = ""
            except Exception as e:
                self.error = f"Could not read data: {type(e).__name__}: {e}"

    def parts(self) -> list[str]:
        vals = {cell_str(r.get("Part No")) for r in self.records if cell_str(r.get("Part No"))}
        return sorted(vals, key=lambda v: (0, int(v)) if v.isdigit() else (1, v))

    def stats_html(self) -> str:
        total = len(self.records)
        filled = sum(1 for r in self.records if cell_str(r.get("Phone Number")))
        jjm = sum(1 for r in self.records if cell_str(r.get("JJM NO")))
        src = self.backend.label if self.backend else "No data source"
        if self.sheet_title:
            src += f" · {self.sheet_title}"
        return (
            '<div class="stats">'
            f'<div class="stat"><div class="n">{total:,}</div><div class="l">Total records</div></div>'
            f'<div class="stat ok"><div class="n">{filled:,}</div><div class="l">Phone filled</div></div>'
            f'<div class="stat warn"><div class="n">{total - filled:,}</div><div class="l">Phone remaining</div></div>'
            f'<div class="stat"><div class="n">{jjm:,}</div><div class="l">JJM NO filled</div></div>'
            f'</div><div class="src">{src}</div>'
        )

    def search(self, query: str, part: str, missing_only: bool) -> list[int]:
        tokens = [t for t in re.split(r"\s+", (query or "").strip().lower()) if t]
        out = []
        for i, r in enumerate(self.records):
            if part and part != "All Parts" and cell_str(r.get("Part No")) != cell_str(part):
                continue
            if missing_only and cell_str(r.get("Phone Number")):
                continue
            if tokens:
                hay = " ".join(cell_str(r.get(f)) for f in SEARCH_FIELDS).lower()
                if not all(t in hay for t in tokens):
                    continue
            out.append(i)
        return out

    def table(self, indices: list[int]) -> pd.DataFrame:
        rows = [[cell_str(self.records[i].get(f)) for f in DISPLAY_FIELDS] for i in indices[:MAX_ROWS]]
        return pd.DataFrame(rows, columns=DISPLAY_FIELDS)

    def update(self, idx, phone, jjm) -> str:
        with self.lock:
            if self.backend is None:
                raise RuntimeError(SETUP_MSG)
            if idx is None or idx < 0 or idx >= len(self.records):
                raise ValueError("Select a voter from the results first.")
            phone = clean_phone(phone)
            jjm = cell_str(jjm)
            rec = self.records[idx]
            notes = self.backend.update_voter(dict(rec), {"Phone Number": phone, "JJM NO": jjm})
            rec["Phone Number"] = phone
            rec["JJM NO"] = jjm
            return "; ".join(notes)

    def add(self, record: dict) -> str:
        with self.lock:
            if self.backend is None:
                raise RuntimeError(SETUP_MSG)
            record = {k: cell_str(v) for k, v in record.items()}
            if not record.get("Name"):
                raise ValueError("Name is required.")
            if not record.get("Part No"):
                raise ValueError("Part No is required.")
            record["Phone Number"] = clean_phone(record.get("Phone Number", ""))
            epic = record.get("EPIC No", "").upper()
            if epic and any(cell_str(r.get("EPIC No")).upper() == epic for r in self.records):
                raise ValueError(f"EPIC No {epic} already exists. Search for it instead.")
            if record.get("Serial No") and any(
                cell_str(r.get("Part No")) == record["Part No"] and cell_str(r.get("Serial No")) == record["Serial No"]
                for r in self.records
            ):
                raise ValueError(
                    f"Part {record['Part No']}, Serial {record['Serial No']} already exists. Search for it instead."
                )
            notes = self.backend.append_voter(record)
            self.refresh()
            return "; ".join(notes)


STORE = Store()
STORE.refresh()


# --------------------------------------------------------------------------- #
# UI callbacks
# --------------------------------------------------------------------------- #
def banner_md() -> str:
    parts = []
    if STORE.banner:
        parts.append(STORE.banner)
    if STORE.error:
        parts.append(f"❌ **{STORE.error}**")
    return "\n\n".join(parts)


def part_choices():
    return ["All Parts"] + STORE.parts()


def results_label(indices: list[int]) -> str:
    n = len(indices)
    if n == 0:
        return "No matching voters."
    if n > MAX_ROWS:
        return f"**{n:,} matches.** Showing the first {MAX_ROWS}. Type more to narrow the search. Tap a row to edit it."
    return f"**{n:,} match{'es' if n != 1 else ''}.** Tap a row to edit it."


def do_search(query, part, missing_only):
    with STORE.lock:
        idx = STORE.search(query, part, missing_only)
        return STORE.table(idx), results_label(idx), idx[:MAX_ROWS]


def on_refresh(query, part, missing_only):
    STORE.refresh()
    table, label, visible = do_search(query, part, missing_only)
    choices = part_choices()
    value = part if part in choices else "All Parts"
    return banner_md(), STORE.stats_html(), gr.update(choices=choices, value=value), table, label, visible


def detail_md(idx) -> str:
    if idx is None or idx < 0 or idx >= len(STORE.records):
        return "Tap a row in the results above to select a voter."
    r = STORE.records[idx]
    lines = [f"### {cell_str(r.get('Name')) or '(no name)'}", "| Field | Value |", "|---|---|"]
    for key in ["Part No", "Serial No", "EPIC No", "Relation Type", "Relation Name", "House Number",
                "Section / Village", "Age", "Gender", "Phone Number", "JJM NO"]:
        lines.append(f"| {key} | {cell_str(r.get(key)).replace('|', '/')} |")
    return "\n".join(lines)


def on_select(visible, evt: gr.SelectData):
    try:
        row = evt.index[0] if isinstance(evt.index, (list, tuple)) else int(evt.index)
    except Exception:
        row = None
    if row is None or not visible or row < 0 or row >= len(visible):
        return None, detail_md(None), "", "", ""
    idx = visible[row]
    r = STORE.records[idx]
    return idx, detail_md(idx), cell_str(r.get("Phone Number")), cell_str(r.get("JJM NO")), ""


def on_save(idx, phone, jjm, query, part, missing_only):
    try:
        notes = STORE.update(idx, phone, jjm)
        r = STORE.records[idx]
        msg = (
            f"✅ Saved **{cell_str(r.get('Name'))}** (Part {cell_str(r.get('Part No'))}, "
            f"Serial {cell_str(r.get('Serial No'))}). "
            f"Phone: {cell_str(r.get('Phone Number')) or '—'} · JJM NO: {cell_str(r.get('JJM NO')) or '—'}  \n"
            f"Updated: {notes}"
        )
    except Exception as e:
        msg = f"❌ Not saved: {e}"
    table, label, visible = do_search(query, part, missing_only)
    return msg, STORE.stats_html(), table, label, visible, detail_md(idx)


def on_add(name, rel_name, rel_type, house, age, gender, part, serial, village, epic, jjm, phone):
    rec = {
        "Part No": part,
        "Section / Village": village,
        "Serial No": serial,
        "EPIC No": epic,
        "Name": name,
        "Relation Type": rel_type,
        "Relation Name": rel_name,
        "House Number": house,
        "Age": age,
        "Gender": gender,
        "JJM NO": jjm,
        "Phone Number": phone,
    }
    try:
        notes = STORE.add(rec)
        msg = f"✅ Added **{cell_str(name)}**. Written to: {notes}"
        clear = True
    except Exception as e:
        msg = f"❌ Not added: {e}"
        clear = False
    parts = gr.update(choices=part_choices())
    fields = [""] * 12 if clear else [gr.update()] * 12
    return (msg, STORE.stats_html(), parts, *fields)


# --------------------------------------------------------------------------- #
# UI
# --------------------------------------------------------------------------- #
CSS = """
.gradio-container {max-width: 1100px !important; margin: auto;}
.stats {display: flex; gap: 8px; flex-wrap: wrap; margin: 4px 0;}
.stat {flex: 1 1 120px; border: 1px solid #e2e8f0; border-radius: 12px; padding: 10px 12px; background: #f8fafc; text-align: center;}
.stat .n {font-size: 1.5rem; font-weight: 700; color: #0f172a;}
.stat .l {font-size: 0.8rem; color: #475569;}
.stat.ok .n {color: #15803d;}
.stat.warn .n {color: #b45309;}
.src {font-size: 0.78rem; color: #64748b; margin-bottom: 4px;}
@media (max-width: 640px) {
  .gradio-container {padding: 6px !important;}
  .stat .n {font-size: 1.25rem;}
  button {min-height: 44px;}
}
"""

try:
    _MAJOR = int(gr.__version__.split(".")[0])
except Exception:
    _MAJOR = 5

_blocks_kwargs = {"title": "Electionweb Voter Search"}
if _MAJOR < 6:
    _blocks_kwargs.update(css=CSS, theme=gr.themes.Soft())

with gr.Blocks(**_blocks_kwargs) as demo:
    gr.Markdown(
        "# 🗳️ Electionweb Voter Search\n"
        "Search a voter by name, EPIC, house number or village, then add their phone number."
    )
    banner = gr.Markdown(banner_md())
    stats = gr.HTML(STORE.stats_html())

    with gr.Tabs():
        with gr.Tab("Search & Update"):
            with gr.Row():
                search_box = gr.Textbox(
                    label="Search",
                    placeholder="Name, relative's name, EPIC, house no, village, phone…",
                    scale=4,
                )
                refresh_btn = gr.Button("🔄 Refresh from Sheet", scale=1)
            with gr.Row():
                part_dd = gr.Dropdown(choices=part_choices(), value="All Parts", label="Part", scale=2)
                missing_cb = gr.Checkbox(label="Missing phone only", value=False, scale=1)
            results_info = gr.Markdown(results_label(list(range(len(STORE.records)))))
            results = gr.Dataframe(
                value=STORE.table(list(range(len(STORE.records)))),
                headers=DISPLAY_FIELDS,
                interactive=False,
                wrap=True,
                max_height=420,
                label="Results",
            )
            visible_state = gr.State(list(range(min(MAX_ROWS, len(STORE.records)))))
            selected_state = gr.State(None)

            gr.Markdown("## Edit selected voter")
            detail = gr.Markdown(detail_md(None))
            with gr.Row():
                phone_in = gr.Textbox(label="Phone Number", placeholder="e.g. 9876543210")
                jjm_in = gr.Textbox(label="JJM NO", placeholder="JJM number")
            save_btn = gr.Button("💾 Save Phone / JJM to Sheet", variant="primary")
            save_msg = gr.Markdown("")

        with gr.Tab("Add Voter"):
            gr.Markdown("Add a new voter. It is appended to **All Voters** and to the matching **Part** sheet.")
            with gr.Row():
                a_name = gr.Textbox(label="Name *")
                a_rel_name = gr.Textbox(label="Relation Name")
            with gr.Row():
                a_rel_type = gr.Dropdown(
                    choices=["Fathers", "Husbands", "Mothers", "Others"], value=None,
                    label="Relation Type", allow_custom_value=True,
                )
                a_house = gr.Textbox(label="House Number")
            with gr.Row():
                a_age = gr.Textbox(label="Age")
                a_gender = gr.Dropdown(
                    choices=["Male", "Female", "Third Gender"], value=None, label="Gender", allow_custom_value=True
                )
            with gr.Row():
                a_part = gr.Textbox(label="Part No *", placeholder="e.g. 119")
                a_serial = gr.Textbox(label="Serial No")
            with gr.Row():
                a_village = gr.Textbox(label="Section / Village")
                a_epic = gr.Textbox(label="EPIC No")
            with gr.Row():
                a_jjm = gr.Textbox(label="JJM NO")
                a_phone = gr.Textbox(label="Phone Number")
            add_btn = gr.Button("➕ Add Voter", variant="primary")
            add_msg = gr.Markdown("")

    search_inputs = [search_box, part_dd, missing_cb]
    search_outputs = [results, results_info, visible_state]

    for comp_event in (search_box.change, search_box.submit, part_dd.change, missing_cb.change):
        comp_event(do_search, search_inputs, search_outputs, show_progress="hidden")

    refresh_outputs = [banner, stats, part_dd, results, results_info, visible_state]
    refresh_btn.click(on_refresh, search_inputs, refresh_outputs)
    demo.load(on_refresh, search_inputs, refresh_outputs)

    results.select(
        on_select,
        [visible_state],
        [selected_state, detail, phone_in, jjm_in, save_msg],
        show_progress="hidden",
    )
    save_btn.click(
        on_save,
        [selected_state, phone_in, jjm_in, *search_inputs],
        [save_msg, stats, results, results_info, visible_state, detail],
    )
    add_fields = [a_name, a_rel_name, a_rel_type, a_house, a_age, a_gender, a_part, a_serial,
                  a_village, a_epic, a_jjm, a_phone]
    add_btn.click(on_add, add_fields, [add_msg, stats, part_dd, *add_fields])


def launch_kwargs() -> dict:
    kwargs = {"server_name": "0.0.0.0", "server_port": int(os.environ.get("PORT", 7860))}
    if _MAJOR >= 6:  # Gradio 6 moved theme/css from Blocks() to launch()
        kwargs["css"] = CSS
        kwargs["theme"] = gr.themes.Soft()
    return kwargs


if __name__ == "__main__":
    demo.launch(**launch_kwargs())
