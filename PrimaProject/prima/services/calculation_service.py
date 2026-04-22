import csv
import os
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from typing import Any, Dict, Iterable, List, Optional, Tuple


_NS = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "rel": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


def _norm_header(val: Any) -> str:
    return str(val or "").strip().lower().replace(" ", "_")


def _excel_serial_to_date(val: Any) -> Optional[date]:
    """
    Excel stores dates as a serial number (days since 1899-12-30 for modern Excel).
    Returns a date, or None if val can't be parsed.
    """
    if val is None:
        return None
    if isinstance(val, date) and not isinstance(val, datetime):
        return val
    if isinstance(val, datetime):
        return val.date()
    try:
        f = float(val)
    except Exception:
        return None
    if f <= 0:
        return None
    base = date(1899, 12, 30)
    return base + timedelta(days=int(round(f)))


def _parse_date(val: Any) -> Optional[date]:
    """
    Accepts either Excel serial, or a string date like '31/12/2024' or '2024-12-31'.
    """
    d = _excel_serial_to_date(val)
    if d is not None:
        return d
    s = str(val or "").strip()
    if not s:
        return None
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except Exception:
            pass
    return None


def _parse_rate(val: Any) -> float:
    """
    Supports 0.0545, '0.0545', '5.45%', '5.45 %'
    """
    if val is None:
        raise ValueError("rate is empty")
    s = str(val).strip()
    if not s:
        raise ValueError("rate is empty")
    if "%" in s:
        return float(s.replace("%", "").strip()) / 100.0
    return float(s)


def _parse_int(val: Any) -> int:
    if val is None:
        raise ValueError("int is empty")
    s = str(val).strip()
    if not s:
        raise ValueError("int is empty")
    return int(float(s))


def _calculate_age(dob: date, valuation_date: date) -> int:
    years = valuation_date.year - dob.year
    if (valuation_date.month, valuation_date.day) < (dob.month, dob.day):
        years -= 1
    return years


def _col_letter_to_index(col: str) -> int:
    n = 0
    for ch in col:
        if "A" <= ch <= "Z":
            n = n * 26 + (ord(ch) - ord("A") + 1)
    return n


def _cell_ref_to_col(ref: str) -> int:
    letters = "".join([c for c in ref if c.isalpha()])
    return _col_letter_to_index(letters)


def _read_shared_strings(zf: zipfile.ZipFile) -> List[str]:
    try:
        data = zf.read("xl/sharedStrings.xml")
    except KeyError:
        return []
    root = ET.fromstring(data)
    strings: List[str] = []
    for si in root.findall("main:si", _NS):
        texts = [t.text or "" for t in si.findall(".//main:t", _NS)]
        strings.append("".join(texts))
    return strings


def _read_workbook_sheets(zf: zipfile.ZipFile) -> List[Tuple[str, str]]:
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    sheets: List[Tuple[str, str]] = []
    for sh in wb.findall("main:sheets/main:sheet", _NS):
        name = sh.attrib.get("name") or ""
        rid = sh.attrib.get("{%s}id" % _NS["rel"]) or ""
        sheets.append((name, rid))

    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rid_to_target: Dict[str, str] = {}
    for rel in rels.findall(
        "rel:Relationship",
        {"rel": "http://schemas.openxmlformats.org/package/2006/relationships"},
    ):
        rid_to_target[rel.attrib.get("Id", "")] = rel.attrib.get("Target", "")

    resolved: List[Tuple[str, str]] = []
    for name, rid in sheets:
        target = rid_to_target.get(rid)
        if not target:
            continue
        if not target.startswith("xl/"):
            target = "xl/" + target
        resolved.append((name, target))
    return resolved


def _iter_sheet_rows(
    zf: zipfile.ZipFile,
    sheet_path: str,
    shared_strings: List[str],
    *,
    max_cols: int = 50,
) -> Iterable[Tuple[int, List[str]]]:
    root = ET.fromstring(zf.read(sheet_path))
    for row in root.findall(".//main:sheetData/main:row", _NS):
        r_idx = int(row.attrib.get("r", "0") or 0)
        if r_idx <= 0:
            continue
        cells: Dict[int, str] = {}
        for c in row.findall("main:c", _NS):
            ref = c.attrib.get("r")
            if not ref:
                continue
            col = _cell_ref_to_col(ref)
            if col > max_cols:
                continue
            ctype = c.attrib.get("t")
            v = c.find("main:v", _NS)
            if v is None or v.text is None:
                val = ""
            else:
                if ctype == "s":
                    try:
                        val = shared_strings[int(v.text)]
                    except Exception:
                        val = v.text
                else:
                    val = v.text
            cells[col] = val
        if not cells:
            continue
        dense = [cells.get(i, "") for i in range(1, max_cols + 1)]
        while dense and dense[-1] == "":
            dense.pop()
        yield r_idx, dense


@dataclass(frozen=True)
class ParsedInputs:
    valuation_date: date
    salary_increase_rate: float
    retirement_age: int
    prob_by_age: Dict[int, float]
    employees: List[Dict[str, Any]]


def _parse_xlsx_inputs(input_file_path: str) -> ParsedInputs:
    with zipfile.ZipFile(input_file_path, "r") as zf:
        shared = _read_shared_strings(zf)
        sheets_list = _read_workbook_sheets(zf)
        sheets = {name: path for name, path in sheets_list}
        sheets_norm = {_norm_header(name): path for name, path in sheets_list}

        def sheet_path(name: str) -> str:
            if name in sheets:
                return sheets[name]
            n = _norm_header(name)
            if n in sheets_norm:
                return sheets_norm[n]
            raise ValueError(f"Missing sheet '{name}' in template.")

        # Assumptions
        assumptions: Dict[str, str] = {}
        for _, row in _iter_sheet_rows(zf, sheet_path("input_assumptions"), shared):
            if len(row) >= 2:
                key = _norm_header(row[0])
                if not key or key == "input_assumptions":
                    continue
                assumptions[key] = row[1]

        valuation_dt = _parse_date(assumptions.get("valuation_date"))
        if valuation_dt is None:
            raise ValueError("Invalid 'valuation_date' in input_assumptions.")

        try:
            salary_increase_rate = _parse_rate(assumptions.get("salary_increase_rate", "0.05"))
        except Exception as e:
            raise ValueError("Invalid 'salary_increase_rate' in input_assumptions.") from e

        try:
            retirement_age = _parse_int(assumptions.get("retirement_age", "60"))
        except Exception as e:
            raise ValueError("Invalid 'retirement_age' in input_assumptions.") from e

        # Probabilities
        prob_by_age: Dict[int, float] = {}
        prob_rows = list(_iter_sheet_rows(zf, sheet_path("lookup_probability"), shared))
        if not prob_rows:
            raise ValueError("Empty 'lookup_probability' sheet.")
        header = [_norm_header(h) for h in prob_rows[0][1]]
        try:
            age_i = header.index("age")
            qx_i = header.index("qx")
        except ValueError as e:
            raise ValueError("lookup_probability must have headers: age, qx (and optional px).") from e

        for _, row in prob_rows[1:]:
            if len(row) <= max(age_i, qx_i):
                continue
            try:
                age = int(float(row[age_i]))
                qx = _parse_rate(row[qx_i]) if "%" in str(row[qx_i]) else float(row[qx_i])
            except Exception:
                continue
            prob_by_age[age] = qx

        # Employees
        data_rows = list(_iter_sheet_rows(zf, sheet_path("input_data"), shared))
        if len(data_rows) < 2:
            raise ValueError("input_data sheet is empty.")

        # Find header row containing emp_id, date_birth, salary
        header_row_idx = None
        header_cells: List[str] = []
        for r_idx, row in data_rows[:25]:
            lowered = [_norm_header(c) for c in row]
            if "emp_id" in lowered and "date_birth" in lowered and "salary" in lowered:
                header_row_idx = r_idx
                header_cells = lowered
                break
        if header_row_idx is None:
            # fallback: use the first non-title row
            header_row_idx, header_cells = data_rows[1][0], [_norm_header(c) for c in data_rows[1][1]]

        def idx(name: str) -> int:
            if name not in header_cells:
                raise ValueError(f"input_data missing required column '{name}'.")
            return header_cells.index(name)

        emp_id_i = idx("emp_id")
        dob_i = idx("date_birth")
        sal_i = idx("salary")

        employees: List[Dict[str, Any]] = []
        started = False
        for _, row in data_rows:
            if not started:
                if _ == header_row_idx:
                    started = True
                continue
            if len(row) <= max(emp_id_i, dob_i, sal_i):
                continue
            if all((cell or "").strip() == "" for cell in row):
                continue
            emp_id = row[emp_id_i]
            dob = _parse_date(row[dob_i])
            if dob is None:
                continue
            try:
                salary = float(row[sal_i])
            except Exception:
                continue
            employees.append({"emp_id": emp_id, "date_birth": dob, "salary": salary})

        if not employees:
            raise ValueError("No valid employees found in input_data.")

        return ParsedInputs(
            valuation_date=valuation_dt,
            salary_increase_rate=salary_increase_rate,
            retirement_age=retirement_age,
            prob_by_age=prob_by_age,
            employees=employees,
        )


def _default_probability_path() -> str:
    # Stored persistently in the repo, not user uploads.
    return os.path.join(os.path.dirname(__file__), "data", "probability.csv")


def _load_probabilities_from_csv(path: str) -> Dict[int, float]:
    prob_by_age: Dict[int, float] = {}
    with open(path, newline="") as f:
        reader = csv.DictReader(f)
        if reader.fieldnames is None:
            raise ValueError("probability.csv is missing headers.")
        headers = [_norm_header(h) for h in reader.fieldnames]
        if "age" not in headers or "qx" not in headers:
            raise ValueError("probability.csv must have headers: age,qx")
        # Map actual keys (preserve original casing)
        age_key = reader.fieldnames[headers.index("age")]
        qx_key = reader.fieldnames[headers.index("qx")]
        for row in reader:
            try:
                age = int(float(row.get(age_key) or ""))
                qx_raw = row.get(qx_key)
                qx = _parse_rate(qx_raw) if "%" in str(qx_raw) else float(str(qx_raw).strip())
            except Exception:
                continue
            prob_by_age[age] = qx
    if not prob_by_age:
        raise ValueError("probability.csv contains no valid rows.")
    return prob_by_age


def _parse_csv_inputs(input_file_path: str) -> ParsedInputs:
    """
    CSV input must match the Excel input_data sheet format:
      emp_id, emp_name, date_birth, date_joining, salary
    Only emp_id, date_birth, salary are required for calculations.
    """
    # Defaults (mirror the Excel template assumptions)
    valuation_dt = _parse_date("31/12/2024")
    if valuation_dt is None:
        raise ValueError("Internal error: default valuation date invalid.")
    salary_increase_rate = 0.05
    retirement_age = 60

    prob_by_age = _load_probabilities_from_csv(_default_probability_path())

    employees: List[Dict[str, Any]] = []
    with open(input_file_path, newline="") as f:
        reader = csv.DictReader(f)
        if reader.fieldnames is None:
            raise ValueError("CSV file is missing headers.")
        norm = [_norm_header(h) for h in reader.fieldnames]

        def key(name: str) -> str:
            if name not in norm:
                raise ValueError(f"CSV missing required column '{name}'.")
            return reader.fieldnames[norm.index(name)]

        emp_id_key = key("emp_id")
        dob_key = key("date_birth")
        sal_key = key("salary")

        for row in reader:
            emp_id = (row.get(emp_id_key) or "").strip()
            if not emp_id:
                continue
            dob = _parse_date(row.get(dob_key))
            if dob is None:
                continue
            try:
                salary = float(str(row.get(sal_key) or "").strip())
            except Exception:
                continue
            employees.append({"emp_id": emp_id, "date_birth": dob, "salary": salary})

    if not employees:
        raise ValueError("No valid employees found in CSV.")

    return ParsedInputs(
        valuation_date=valuation_dt,
        salary_increase_rate=salary_increase_rate,
        retirement_age=retirement_age,
        prob_by_age=prob_by_age,
        employees=employees,
    )


def process_file(input_file_path: str) -> Tuple[List[Dict[str, Any]], int]:
    """
    Reads the provided Excel template (.xlsx) and returns:
    - rows: list of dicts to write to CSV
    - input_employee_count: number of employees processed
    """
    lower = input_file_path.lower()
    if lower.endswith(".xlsx"):
        inputs = _parse_xlsx_inputs(input_file_path)
    elif lower.endswith(".csv"):
        inputs = _parse_csv_inputs(input_file_path)
    else:
        raise ValueError("Unsupported input file type. Please upload a .csv or .xlsx file.")

    results: List[Dict[str, Any]] = []
    for emp in inputs.employees:
        current_age = _calculate_age(emp["date_birth"], inputs.valuation_date)
        salary = float(emp["salary"])

        for age in range(current_age, inputs.retirement_age):
            years = age - current_age
            future_salary = salary * ((1 + inputs.salary_increase_rate) ** years)

            death_prob = inputs.prob_by_age.get(age)
            if death_prob is None:
                continue

            expected_outflow = future_salary * death_prob
            results.append(
                {
                    "emp_id": emp["emp_id"],
                    "age": age,
                    "future_salary": round(future_salary, 2),
                    "death_prob": death_prob,
                    "expected_outflow": round(expected_outflow, 2),
                }
            )

    return results, len(inputs.employees)