import pandas as pd
from pathlib import Path
from fastmcp import FastMCP
from openpyxl import load_workbook

EXCEL_PATH = Path(__file__).parent / "VWO_TestCases_2000.xlsx"
MAX_RESULTS = 200

mcp = FastMCP("VWO Test Case Manager")

# ── data loader ───────────────────────────────────────────────────────────────

def _normalize_col(col: str) -> str:
    return col.strip().lower().replace(" ", "_").replace("-", "_")


def _safe_int(val):
    try:
        return int(val)
    except (ValueError, TypeError):
        return val


def load_data():
    xl = pd.ExcelFile(EXCEL_PATH, engine="openpyxl")
    summary_df = None
    frames = []
    sheet_info = {}

    for sheet in xl.sheet_names:
        df = pd.read_excel(xl, sheet_name=sheet)
        df.columns = [_normalize_col(c) for c in df.columns]

        if sheet == "Summary":
            summary_df = df
            sheet_info[sheet] = {"type": "summary", "rows": len(df), "columns": list(df.columns)}
        else:
            df["_sheet"] = sheet
            frames.append(df)
            sheet_info[sheet] = {"type": "data", "rows": len(df), "columns": list(df.columns)}

    unified = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
    return unified, summary_df, sheet_info


_data, _summary, _sheets = load_data()


# Pre-compute available values for enums
def _build_available_values():
    avail = {}
    for col in ["priority", "status", "test_type"]:
        if col in _data.columns:
            avail[col] = sorted(_data[col].dropna().unique().tolist())
    return avail


_available_values = _build_available_values()
_available_sheet_names = [s for s in _sheets if _sheets[s]["type"] == "data"]


def _format(df: pd.DataFrame):
    total = len(df)
    truncated = False
    if total > MAX_RESULTS:
        df = df.head(MAX_RESULTS)
        truncated = True
    records = df.fillna("").to_dict(orient="records")
    for r in records:
        for k, v in r.items():
            r[k] = _safe_int(v) if isinstance(v, (int, float)) else str(v) if v is not None else ""
    result = {"count": total, "results": records}
    if truncated:
        result["note"] = f"Showing first {MAX_RESULTS} of {total} results. Narrow your search for the rest."
    return result


def _coerce_str(val):
    return str(val).strip().lower()


# ── tools ─────────────────────────────────────────────────────────────────────

@mcp.tool()
def list_sheets() -> dict:
    """List all sheets in the workbook with their row counts, types, and columns."""
    return {
        "total_sheets": len(_sheets),
        "sheets": {
            name: {"type": info["type"], "rows": info["rows"], "columns": info["columns"]}
            for name, info in _sheets.items()
        }
    }


@mcp.tool()
def get_available_values() -> dict:
    """Get all available values for priority, status, and test_type columns.
    Use this before searching to see what values exist.
    """
    return {
        "priority": _available_values.get("priority", []),
        "status": _available_values.get("status", []),
        "test_type": _available_values.get("test_type", []),
        "sheets": _available_sheet_names,
        "total_test_cases": len(_data),
        "searchable_metadata_columns": [
            "tc_id", "module", "sub_module", "test_case_title",
            "pre_conditions", "test_steps", "expected_result",
            "priority", "test_type", "status", "_sheet"
        ]
    }


@mcp.tool()
def list_all_test_cases(sheet: str = "") -> dict:
    """List all test cases. Optionally filter by sheet name (e.g., 'AB Testing')."""
    df = _data.copy()
    if sheet:
        df = df[df["_sheet"].str.lower() == sheet.lower()]
        if df.empty:
            return {
                "count": 0, "results": [],
                "available_sheets": _available_sheet_names,
                "note": f"No sheet named '{sheet}'. Available data sheets: {_available_sheet_names}"
            }
    return _format(df)


@mcp.tool()
def search_by_priority(priority: str) -> dict:
    """Find test cases by priority. Use get_available_values to see valid options."""
    df = _data.copy()
    target = _coerce_str(priority)
    mask = df["priority"].apply(lambda x: target in _coerce_str(x))
    result = _format(df[mask])
    if result["count"] == 0:
        result["available_priorities"] = _available_values.get("priority", [])
        result["note"] = (
            f"No test cases found with priority matching '{priority}'. "
            f"Available priorities: {_available_values.get('priority', [])}"
        )
    return result


@mcp.tool()
def search_by_status(status: str) -> dict:
    """Find test cases by status. Use get_available_values to see valid options."""
    df = _data.copy()
    target = _coerce_str(status)
    mask = df["status"].apply(lambda x: target in _coerce_str(x))
    result = _format(df[mask])
    if result["count"] == 0:
        result["available_statuses"] = _available_values.get("status", [])
        result["note"] = (
            f"No test cases found with status matching '{status}'. "
            f"Available statuses: {_available_values.get('status', [])}"
        )
    return result


@mcp.tool()
def search_by_category(category: str) -> dict:
    """Find test cases by category — searches both Module and Sub-Module columns."""
    df = _data.copy()
    target = _coerce_str(category)
    mask = (
        df["module"].apply(lambda x: target in _coerce_str(x)) |
        df["sub_module"].apply(lambda x: target in _coerce_str(x))
    )
    result = _format(df[mask])
    if result["count"] == 0:
        all_modules = sorted(df["module"].dropna().unique().tolist())
        all_sub = sorted(df["sub_module"].dropna().unique().tolist())
        result["sample_modules"] = all_modules[:20]
        result["sample_sub_modules"] = all_sub[:20]
        result["note"] = (
            f"No test cases found matching '{category}' in Module or Sub-Module. "
            f"Sample modules (first 20): {all_modules[:20]}. "
            f"Sample sub-modules (first 20): {all_sub[:20]}"
        )
    return result


@mcp.tool()
def search_by_test_type(test_type: str) -> dict:
    """Find test cases by test type (e.g., Smoke, Regression, Functional)."""
    df = _data.copy()
    target = _coerce_str(test_type)
    mask = df["test_type"].apply(lambda x: target in _coerce_str(x))
    result = _format(df[mask])
    if result["count"] == 0:
        result["available_test_types"] = _available_values.get("test_type", [])
        result["note"] = (
            f"No test cases found with test type matching '{test_type}'. "
            f"Available test types: {_available_values.get('test_type', [])}"
        )
    return result


@mcp.tool()
def search_by_name_or_id(query: str) -> dict:
    """Search test cases by TC ID or title. Case-insensitive substring match."""
    df = _data.copy()
    target = _coerce_str(query)
    mask = (
        df["tc_id"].apply(lambda x: target in _coerce_str(x)) |
        df["test_case_title"].apply(lambda x: target in _coerce_str(x))
    )
    result = _format(df[mask])
    if result["count"] == 0:
        result["note"] = (
            f"No test cases found matching '{query}' in TC ID or title. "
            f"Total available: {len(_data)} test cases across {len(_available_sheet_names)} sheets."
        )
    return result


@mcp.tool()
def search_by_metadata(field: str, value: str) -> dict:
    """Search by any column. Provide the field name and value.
    Available fields: tc_id, module, sub_module, test_case_title, pre_conditions,
    test_steps, expected_result, priority, test_type, status, _sheet.
    """
    df = _data.copy()
    field_norm = _normalize_col(field)
    if field_norm not in df.columns:
        return {
            "count": 0, "results": [],
            "available_fields": list(df.columns),
            "note": f"Field '{field}' not found. Available columns: {list(df.columns)}"
        }
    target = _coerce_str(value)
    mask = df[field_norm].apply(lambda x: target in _coerce_str(x))
    result = _format(df[mask])
    if result["count"] == 0:
        if field_norm in _available_values:
            result["available_values"] = _available_values[field_norm]
            result["note"] = (
                f"No test cases found where {field_norm} matches '{value}'. "
                f"Available values for {field_norm}: {_available_values[field_norm]}"
            )
        else:
            result["note"] = f"No test cases found where {field_norm} matches '{value}'."
    return result


@mcp.tool()
def add_test_case(
    tc_id: str,
    module: str = "",
    sub_module: str = "",
    test_case_title: str = "",
    pre_conditions: str = "",
    test_steps: str = "",
    expected_result: str = "",
    priority: str = "Medium",
    test_type: str = "Functional",
    status: str = "Not Executed",
    sheet: str = "",
) -> dict:
    """Add a new test case to the in-memory data and persist it to the Excel file.

    Required: tc_id — must be unique across all sheets.

    Optional fields default to empty strings, priority defaults to Medium,
    test_type to Functional, status to Not Executed.

    If sheet is omitted, the case is appended to the first data sheet.
    If the given sheet doesn't exist, an error is returned with available sheets.
    """
    global _data, _available_values

    # validate uniqueness
    mask = _data["tc_id"].apply(lambda x: _coerce_str(x) == _coerce_str(tc_id))
    if mask.any():
        existing_sheet = _data[mask].iloc[0]["_sheet"]
        return {
            "success": False,
            "note": (
                f"TC ID '{tc_id}' already exists in sheet '{existing_sheet}'. "
                "Use a unique TC ID."
            )
        }

    # determine target sheet
    if not sheet:
        sheet = _available_sheet_names[0]
    elif sheet not in _available_sheet_names and sheet != _available_sheet_names[0]:
        return {
            "success": False,
            "available_sheets": _available_sheet_names,
            "note": f"Sheet '{sheet}' not found. Available data sheets: {_available_sheet_names}"
        }

    # build new row
    new_row = pd.DataFrame([{
        "tc_id": tc_id,
        "module": module,
        "sub_module": sub_module,
        "test_case_title": test_case_title,
        "pre_conditions": pre_conditions,
        "test_steps": test_steps,
        "expected_result": expected_result,
        "priority": priority,
        "test_type": test_type,
        "status": status,
        "_sheet": sheet,
    }])

    # add to in-memory DataFrame
    _data = pd.concat([_data, new_row], ignore_index=True)

    # persist to Excel — append to the target sheet
    try:
        _append_to_excel_sheet(tc_id, module, sub_module, test_case_title,
                               pre_conditions, test_steps, expected_result,
                               priority, test_type, status, sheet)
    except Exception as e:
        return {
            "success": True,
            "tc_id": tc_id,
            "sheet": sheet,
            "note": f"Test case added to memory but Excel write failed: {e}"
        }

    # update sheet row count and available values
    _sheets[sheet]["rows"] += 1
    _available_values = _build_available_values()

    return {
        "success": True,
        "tc_id": tc_id,
        "sheet": sheet,
        "total_test_cases": len(_data),
        "note": f"Test case '{tc_id}' added to sheet '{sheet}'. Total: {len(_data)} test cases."
    }


def _append_to_excel_sheet(tc_id, module, sub_module, test_case_title,
                           pre_conditions, test_steps, expected_result,
                           priority, test_type, status, sheet_name):
    """Append a single row to the named sheet in the Excel workbook using openpyxl."""
    wb = load_workbook(EXCEL_PATH)
    ws = wb[sheet_name]
    next_row = ws.max_row + 1
    values = [tc_id, module, sub_module, test_case_title,
              pre_conditions, test_steps, expected_result,
              priority, test_type, status]
    for col_idx, val in enumerate(values, start=1):
        ws.cell(row=next_row, column=col_idx, value=val)
    wb.save(EXCEL_PATH)
    wb.close()


@mcp.tool()
def get_test_case_detail(test_case_id: str) -> dict:
    """Get complete details for a single test case by its exact TC ID."""
    df = _data.copy()
    mask = df["tc_id"].apply(lambda x: _coerce_str(x) == _coerce_str(test_case_id))
    if mask.sum() == 0:
        sample_ids = df["tc_id"].head(5).tolist()
        return {
            "count": 0, "results": [],
            "note": (
                f"No test case found with TC ID '{test_case_id}'. "
                f"Sample IDs: {sample_ids}. Total cases: {len(_data)}"
            )
        }
    record = df[mask].iloc[0].fillna("").to_dict()
    for k, v in record.items():
        record[k] = _safe_int(v) if isinstance(v, (int, float)) else str(v)
    return {"count": 1, "results": [record]}


@mcp.tool()
def get_summary() -> dict:
    """Get summary sheet — test case counts by module split by priority."""
    if _summary is None:
        return {"note": "Summary sheet not found."}
    records = _summary.fillna("").to_dict(orient="records")
    for r in records:
        for k, v in r.items():
            r[k] = _safe_int(v) if isinstance(v, (int, float)) else str(v)
    return {"count": len(records), "results": records}


def main():
    mcp.run()


if __name__ == "__main__":
    main()
