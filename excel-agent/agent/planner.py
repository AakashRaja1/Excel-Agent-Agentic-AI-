from __future__ import annotations

import calendar
import hashlib
import re
from datetime import datetime, timedelta
from typing import Any, Dict, List, Optional, Tuple

from .llm_client import call_groq_plan


ACTION_WHITELIST = {
    "create_file",
    "build_sales_analysis_workbook",
    "create_workbook_with_sheets",
    "populate_synthetic_sales_data",
    "clean_validate_sales_data",
    "analyze_sales_data",
    "build_summary_dashboard",
    "set_sheet_tab_color",
    "add_sheet",
    "delete_sheet",
    "rename_sheet",
    "set_active_sheet",
    "write_cells",
    "apply_formula",
    "format_cells",
    "merge_cells",
    "unmerge_cells",
    "set_column_widths",
    "set_row_heights",
    "freeze_panes",
    "apply_filter",
    "add_table",
    "add_chart",
    "add_conditional_formatting",
    "add_data_validation",
    "insert_image",
    "sort_range",
    "protect_sheet",
    "unprotect_sheet",
    "save_file",
    "append_values",
    "append_rows",
}


def _extract_sheet_name(prompt: str) -> Optional[str]:
    """Extract a sheet/worksheet/tab name from a natural prompt.

    Handles common phrasings:
    - sheet: Name / sheet = Name
    - sheet named/called "Name" or 'Name' (space before quote optional)
    - create/add/make/insert sheet named/called "Name"/'Name'
    - on/in/to the sheet "Name"/'Name' or unquoted word(s)
    - direct reference: sheet "Name" or 'Name'
    - synonyms: worksheet, tab

    Returns the first plausible match; None if not found.
    """
    text = prompt.strip()

    # 1) Quoted name after sheet/worksheet/tab with optional named/called
    quoted_patterns = [
        r"(?:sheet|worksheet|tab)\s+(?:named|called)?\s*\"([^\"]+)\"",
        r"(?:sheet|worksheet|tab)\s+(?:named|called)?\s*'([^']+)'",
        r"(?:on|in|to)\s+(?:the\s+)?(?:sheet|worksheet|tab)\s*\"([^\"]+)\"",
        r"(?:on|in|to)\s+(?:the\s+)?(?:sheet|worksheet|tab)\s*'([^']+)'",
    ]
    for pat in quoted_patterns:
        m = re.search(pat, text, re.IGNORECASE)
        if m:
            name = m.group(1).strip()
            if name:
                return name

    # 2) Unquoted after explicit named/called
    unquoted_named_patterns = [
        r"(?:sheet|worksheet|tab)\s+(?:named|called)\s+([A-Za-z0-9 _\-]+?)(?=\s+(?:and|with|then)\b|[,.:;\n]|$)",
        r"(?:create|add|make|insert)\s+(?:a|the)?\s*(?:sheet|worksheet|tab)\s+(?:named|called)\s+([A-Za-z0-9 _\-]+?)(?=\s+(?:and|with|then)\b|[,.:;\n]|$)",
    ]
    for pat in unquoted_named_patterns:
        m = re.search(pat, text, re.IGNORECASE)
        if m:
            name = m.group(1).strip()
            if name:
                return name

    # 2b) Quoted sheet name after create/add sheet
    quoted_create_patterns = [
        r"(?:create|add|make|insert)\s+(?:a|the)?\s*(?:sheet|worksheet|tab)\s+(?:named|called)?\s*\"([^\"]+)\"",
        r"(?:create|add|make|insert)\s+(?:a|the)?\s*(?:sheet|worksheet|tab)\s+(?:named|called)?\s*'([^']+)'",
    ]
    for pat in quoted_create_patterns:
        m = re.search(pat, text, re.IGNORECASE)
        if m:
            name = m.group(1).strip()
            if name:
                return name

    # 3) Direct sheet reference without named/called (quoted or unquoted)
    direct_sheet_patterns = [
        r"(?:sheet|worksheet|tab)\s*[:=]\s*([A-Za-z0-9 _\-]+?)(?=\s+(?:and|with|then)\b|[,.:;\n]|$)",
        r"(?:sheet|worksheet|tab)\s+([A-Za-z0-9 _\-]+?)(?=\s+(?:and|with|then)\b|[,.:;\n]|$)",
        r"(?:on|in|to)\s+(?:the\s+)?(?:sheet|worksheet|tab)\s+([A-Za-z0-9 _\-]+?)(?=\s+(?:and|with|then)\b|[,.:;\n]|$)",
    ]
    for pat in direct_sheet_patterns:
        m = re.search(pat, text, re.IGNORECASE)
        if m:
            name = m.group(1).strip().strip('"').strip("'")
            # Avoid capturing generic words like 'the' or 'a'
            if name and name.lower() not in {"the", "a", "sheet", "worksheet", "tab"}:
                if name.lower() in {"named", "called"}:
                    continue
                if _looks_like_instruction(name) or _looks_like_file_phrase(name):
                    continue
                return name

    # 3b) Excel/workbook/file named <name> (fallback to sheet name if no explicit sheet provided)
    file_named_patterns = [
        r"(?:excel|workbook|file)\s+(?:named|called|name|with\s+name)\s+([A-Za-z0-9 _\-]+?)(?=\s+(?:and|with|then)\b|[,.:;\n]|$)",
    ]
    for pat in file_named_patterns:
        m = re.search(pat, text, re.IGNORECASE)
        if m:
            name = m.group(1).strip().strip('"').strip("'")
            if name and name.lower() not in {"the", "a", "sheet", "worksheet", "tab"}:
                return name

    # 4) Reversed phrasing like 'the "Summary" sheet' or '"Summary" sheet'
    reversed_patterns = [
        r"(?:the\s+)?\"([^\"]+)\"\s+(?:sheet|worksheet|tab)",
        r"(?:the\s+)?'([^']+)'\s+(?:sheet|worksheet|tab)",
        r"([A-Za-z0-9 _\-]+?)\s+(?:sheet|worksheet|tab)(?=\s+(?:and|with|then)\b|[,.:;\n]|$)",
    ]
    for pat in reversed_patterns:
        m = re.search(pat, text, re.IGNORECASE)
        if m:
            name = m.group(1).strip().strip('"').strip("'")
            if name and name.lower() not in {"the", "a", "sheet", "worksheet", "tab"}:
                if _looks_like_instruction(name) or _looks_like_file_phrase(name):
                    continue
                return name

    return None


def _extract_cell_assignments(prompt: str) -> Dict[str, Any]:
    cells: Dict[str, Any] = {}
    for match in re.finditer(r"\b([A-Z]{1,3}\d{1,7})\s*[:=]\s*([^;\n]+)", prompt):
        cell = match.group(1).upper()
        raw_value = match.group(2).strip()
        if raw_value.startswith("\"") and raw_value.endswith("\""):
            value: Any = raw_value.strip("\"")
        else:
            try:
                value = int(raw_value)
            except ValueError:
                try:
                    value = float(raw_value)
                except ValueError:
                    value = raw_value
        cells[cell] = value
    return cells


def _extract_formulas(prompt: str) -> Dict[str, str]:
    formulas: Dict[str, str] = {}
    for match in re.finditer(r"\b([A-Z]{1,3}\d{1,7})\s*[:=]\s*(=[^;\n]+)", prompt):
        formulas[match.group(1).upper()] = match.group(2).strip()
    return formulas


def _coerce_value(token: str) -> Any:
    t = token.strip()
    # try int
    try:
        return int(t)
    except ValueError:
        pass
    # try float
    try:
        return float(t)
    except ValueError:
        pass
    return t


def _normalize_color_word(color: str) -> Optional[str]:
    if not color:
        return None
    key = color.strip().lower()
    key = {
        "blu": "blue",
        "bule": "blue",
        "bleu": "blue",
        "blur": "blue",
        "grye": "grey",
        "gry": "grey",
        "gray": "grey",
        "xolot": "color",
    }.get(key, key)
    # Hex colors like #RRGGBB or RRGGBB
    hex_match = re.fullmatch(r"#?([0-9a-fA-F]{6})", key)
    if hex_match:
        return hex_match.group(1).upper()
    color_map = {
        "red": "FF0000",
        "blue": "0000FF",
        "green": "00B050",
        "yellow": "FFFF00",
        "orange": "FFA500",
        "purple": "800080",
        "black": "000000",
        "white": "FFFFFF",
        "grey": "808080",
        "gray": "808080",
    }
    if key in color_map:
        return color_map[key]
    # Fallback: deterministic color from arbitrary word
    digest = hashlib.md5(key.encode("utf-8")).hexdigest().upper()
    return digest[:6]


def _looks_like_instruction(text: str) -> bool:
    lowered = text.lower().strip()
    return any(
        phrase in lowered
        for phrase in (
            "and add",
            "and create",
            "and insert",
            "and create a sheet",
            "and add a sheet",
            "add all",
            "dates of",
            "months in",
            "create a excel file",
            "create an excel file",
            "excel file with name",
            "workbook with name",
        )
    )


def _looks_like_file_phrase(text: str) -> bool:
    lowered = text.lower().strip()
    return any(word in lowered for word in ("excel file", "workbook", "create a excel", "create an excel"))


def _extract_filename(prompt: str) -> Optional[str]:
    m = re.search(r"(?:excel|workbook|file)\s+(?:named|called|name|with\s+name)\s+([A-Za-z0-9 _\-]+?)(?=\s+(?:and|with|then)\b|[,.:;\n]|$)", prompt, re.IGNORECASE)
    if m:
        name = m.group(1).strip().strip('"').strip("'")
        if name and not _looks_like_instruction(name):
            return name
    return None


def _default_sheet_name(prompt: str) -> Optional[str]:
    return _extract_sheet_name(prompt) or _extract_filename(prompt)


def _extract_sheet_list(prompt: str) -> Optional[List[str]]:
    # Match patterns like "sheets named A, B, C, and D." or "sheets A, B, C"
    text = prompt.strip()
    m = re.search(r"sheets\s+(?:named|called)?\s+(.+?)(?:\.|$)", text, re.IGNORECASE)
    if not m:
        return None
    raw = m.group(1)
    # stop at common clause breakers
    raw = re.split(r"\b(do not|don't|must|should|with|in the|from this|and include)\b", raw, maxsplit=1, flags=re.IGNORECASE)[0]
    parts = re.split(r"\s*(?:,|;|\band\b)\s*", raw)
    cleaned = [p.strip().strip('"').strip("'") for p in parts if p.strip()]
    return cleaned or None


def _is_validation_prompt(prompt: str) -> bool:
    lowered = prompt.lower()
    return all(k in lowered for k in ("raw_data", "cleaned_data", "analysis", "summary", "validation_log"))


def _is_timesheet_prompt(prompt: str) -> bool:
    lowered = prompt.lower()
    return "time sheet" in lowered or "timesheet" in lowered


def _is_same_date_day_prompt(prompt: str) -> bool:
    text = prompt.lower()
    if "consecutive same dates" in text or "consecutive same date" in text:
        return True
    if "same dates" in text or "same date" in text:
        return True
    if "same day" in text and ("date" in text or "first column" in text):
        return True
    return False


def _is_full_month_prompt(prompt: str) -> bool:
    text = prompt.lower()
    return any(
        phrase in text
        for phrase in (
            "full month",
            "whole month",
            "entire month",
            "complete month",
            "full moth",
            "whole moth",
            "entire moth",
            "complete moth",
        )
    )


def _extract_start_date(prompt: str) -> Optional[datetime]:
    text = prompt.strip()
    # e.g., Feb 3, 2026 or February 3 2026
    m = re.search(r"\b([A-Za-z]+)\s+(\d{1,2})(?:,)?\s+(\d{4})\b", text)
    if m:
        month_name, day, year = m.group(1), m.group(2), m.group(3)
        for fmt in ("%b %d %Y", "%B %d %Y"):
            try:
                return datetime.strptime(f"{month_name} {day} {year}", fmt)
            except ValueError:
                continue
    # ISO date 2026-02-03
    m = re.search(r"\b(\d{4})-(\d{1,2})-(\d{1,2})\b", text)
    if m:
        try:
            return datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    # US date 02/03/2026
    m = re.search(r"\b(\d{1,2})/(\d{1,2})/(\d{4})\b", text)
    if m:
        try:
            return datetime(int(m.group(3)), int(m.group(1)), int(m.group(2)))
        except ValueError:
            return None
    return None


def _extract_even_month_color_request(prompt: str) -> Optional[str]:
    text = prompt.lower()
    if "even month" not in text and "even months" not in text:
        return None
    m = re.search(r"\b(red|blue|green|yellow|orange|purple|black|white|grey|gray)\b", text)
    if m:
        return _normalize_color_word(m.group(1))
    # fallback to a hex color if present
    m = re.search(r"#?[0-9a-fA-F]{6}", prompt)
    if m:
        return _normalize_color_word(m.group(0))
    return None


def _extract_all_months_color_request(prompt: str) -> Optional[str]:
    text = prompt.lower()
    if not re.search(r"odd\s*and\s*even\s*months|odd\s*even\s*months|odd/even\s*months", text):
        return None
    m = re.search(r"\b(red|blue|green|yellow|orange|purple|black|white|grey|gray)\b", text)
    if m:
        return _normalize_color_word(m.group(1))
    m = re.search(r"#?[0-9a-fA-F]{6}", prompt)
    if m:
        return _normalize_color_word(m.group(0))
    return None


def _month_cells() -> List[str]:
    return [f"A{row}" for row in range(1, 13)]


def _build_timesheet_actions(prompt: str, session_id: str) -> List[Dict[str, Any]]:
    sheet_name = _extract_explicit_sheet_name(prompt) or "Timesheet"
    headers = [
        "Date",
        "Day",
        "Start Time",
        "End Time",
        "Break (mins)",
        "Total Hours",
        "Project",
        "Task",
        "Notes",
    ]
    actions: List[Dict[str, Any]] = [
        {"action": "create_file", "payload": {"session_id": session_id}},
        {"action": "add_sheet", "payload": {"session_id": session_id, "sheet_name": sheet_name}},
        {
            "action": "append_rows",
            "payload": {
                "session_id": session_id,
                "rows": [headers],
                "include_header": True,
                "start_column": "A",
                "sheet_name": sheet_name,
            },
        },
    ]

    start_date = _extract_start_date(prompt) or datetime.today()
    rows: List[List[Any]] = []
    if _is_full_month_prompt(prompt):
        year = start_date.year
        month = start_date.month
        days_in_month = calendar.monthrange(year, month)[1]
        for day in range(1, days_in_month + 1):
            current = datetime(year, month, day)
            date_str = current.strftime("%Y-%m-%d")
            day_str = current.strftime("%A")
            if _is_same_date_day_prompt(prompt):
                for _ in range(5):
                    rows.append([date_str, day_str, "", "", "", "", "", "", ""])
            else:
                rows.append([date_str, day_str, "", "", "", "", "", "", ""])
    elif _is_same_date_day_prompt(prompt):
        same_date = start_date.strftime("%Y-%m-%d")
        same_day = start_date.strftime("%A")
        for _ in range(5):
            rows.append([same_date, same_day, "", "", "", "", "", "", ""])
    else:
        current = start_date
        while len(rows) < 5:
            if current.weekday() < 5:
                rows.append(
                    [
                        current.strftime("%Y-%m-%d"),
                        current.strftime("%A"),
                        "",
                        "",
                        "",
                        "",
                        "",
                        "",
                        "",
                    ]
                )
            current += timedelta(days=1)

    actions.append(
        {
            "action": "append_rows",
            "payload": {
                "session_id": session_id,
                "rows": rows,
                "include_header": False,
                "start_column": "A",
                "sheet_name": sheet_name,
            },
        }
    )

    formula_cells = {}
    for row in range(2, 7):
        formula_cells[f"F{row}"] = f"=IF(OR(C{row}=\"\",D{row}=\"\"),\"\",(D{row}-C{row})-(E{row}/1440))"

    actions.append(
        {
            "action": "apply_formula",
            "payload": {"session_id": session_id, "cells": formula_cells, "sheet_name": sheet_name},
        }
    )

    header_cells = [f"{_num_to_col(i + 1)}1" for i in range(len(headers))]
    actions.append(
        {
            "action": "format_cells",
            "payload": {
                "session_id": session_id,
                "cells": header_cells,
                "format": {"bold": True, "fill": {"type": "solid", "color": "D9D9D9"}},
                "sheet_name": sheet_name,
            },
        }
    )

    return actions


def _extract_explicit_sheet_name(prompt: str) -> Optional[str]:
    patterns = [
        r"(?:sheet|worksheet|tab)\s+(?:named|called)\s*\"([^\"]+)\"",
        r"(?:sheet|worksheet|tab)\s+(?:named|called)\s*'([^']+)'",
        r"(?:create|add|make|insert)\s+(?:a|the)?\s*(?:sheet|worksheet|tab)\s+(?:named|called)?\s*\"([^\"]+)\"",
        r"(?:create|add|make|insert)\s+(?:a|the)?\s*(?:sheet|worksheet|tab)\s+(?:named|called)?\s*'([^']+)'",
    ]
    for pat in patterns:
        m = re.search(pat, prompt, re.IGNORECASE)
        if m:
            name = m.group(1).strip()
            if name:
                return name
    return None


def _should_save_file(prompt: str) -> bool:
    text = prompt.lower()
    return any(kw in text for kw in ("download", "save", "export", "generate file", "get file"))


def _normalize_filename(name: str) -> str:
    safe = re.sub(r"[^A-Za-z0-9 _\-]", "", name).strip() or "generated"
    if not safe.lower().endswith(".xlsx"):
        safe = f"{safe}.xlsx"
    return safe


def _extract_row_color_requests(prompt: str) -> List[Tuple[int, str]]:
    """Extract row color changes like "row 3 to red" or "color of row 1 blue"."""
    results: List[Tuple[int, str]] = []
    text = prompt.lower()
    patterns = [
        r"(?:color|colour|xolot)\s+of\s+(?:row|rpw)\s*(\d+)\s*(?:to|as|is)?\s*([a-z]+)",
        r"(?:row|rpw)\s*(\d+)\s*(?:color|colour|xolot)?\s*(?:to|as|is)?\s*([a-z]+)",
    ]
    for pat in patterns:
        for m in re.finditer(pat, text, re.IGNORECASE):
            row = int(m.group(1))
            color_word = m.group(2)
            color_hex = _normalize_color_word(color_word)
            if color_hex:
                results.append((row, color_hex))
    return results


def _extract_sheet_color_request(prompt: str) -> Optional[str]:
    text = prompt.lower()
    if "sheet" not in text and "tab" not in text:
        return None
    if "color" in text or "colour" in text:
        m = re.search(r"(?:sheet|tab)\s*(?:color|colour)\s*(?:to|as|is)?\s*([a-z0-9#]+)", text, re.IGNORECASE)
        if m:
            return _normalize_color_word(m.group(1))
    m2 = re.search(r"change\s+it\s+color\s+to\s+([a-z0-9#]+)", text, re.IGNORECASE)
    if m2:
        return _normalize_color_word(m2.group(1))
    return None


def _extract_month_dates_request(prompt: str) -> Optional[Dict[str, Any]]:
    """Detect prompts asking for all dates of a month and return values + orientation."""
    text = prompt.lower()
    if "date" not in text or "month" not in text:
        return None
    # Determine orientation from wording
    orientation = "row" if re.search(r"\bcolumns?\b|\bin\s+columns?\b", text) else "column"
    # If explicitly in rows, flip
    if re.search(r"\brows?\b|\bin\s+rows?\b", text):
        orientation = "column"
    values = list(range(1, 32))
    return {"values": values, "orientation": orientation, "start_column": "A"}


def _extract_month_names_request(prompt: str) -> Optional[Dict[str, Any]]:
    text = prompt.lower()
    if "month" not in text:
        return None
    if "name" not in text and "months" not in text:
        return None
    orientation = "row" if "horizontal" in text or "horizontally" in text or "row" in text else "column"
    months = [
        "January",
        "February",
        "March",
        "April",
        "May",
        "June",
        "July",
        "August",
        "September",
        "October",
        "November",
        "December",
    ]
    return {"values": months, "orientation": orientation}


def _extract_odd_numbers_request(prompt: str) -> Optional[Dict[str, Any]]:
    text = prompt.lower()
    if "odd" not in text or "number" not in text:
        return None
    start = 1
    end = 500
    m = re.search(r"between\s+(\d+)\s+to\s+(\d+)", text)
    if m:
        start = int(m.group(1))
        end = int(m.group(2))
    if "row" in text or "rows" in text or "horizontal" in text or "horizontally" in text:
        orientation = "row"
    else:
        orientation = "column"
    values = [v for v in range(start, end + 1) if v % 2 == 1]
    return {"values": values, "orientation": orientation}


def _cells_from_start(values: List[Any], start_cell: Optional[str], orientation: str) -> Optional[Dict[str, Any]]:
    if not start_cell:
        return None
    m = re.match(r"([A-Za-z]{1,3})(\d{1,7})", start_cell.upper())
    if not m:
        return None
    col = m.group(1)
    row = int(m.group(2))
    if orientation == "row":
        start_idx = _col_to_num(col)
        return {f"{_num_to_col(start_idx + i)}{row}": v for i, v in enumerate(values)}
    return {f"{col}{row + i}": v for i, v in enumerate(values)}


def _extract_column_headers(prompt: str) -> List[str]:
    """Extract column header names from prompts like 'create 5 columns with name A,B,C'."""
    count_match = re.search(r"(\d+)\s*(?:columns?|colums|cols)", prompt, re.IGNORECASE)
    count = int(count_match.group(1)) if count_match else None
    m = re.search(r"(?:columns?|colums|cols|headers?)\s*(?:with\s*name|named|name)?\s*[:=]?\s*(.+)$", prompt, re.IGNORECASE)
    if not m:
        return []
    tail = m.group(1).strip()
    tail = re.split(r"[.;\n]", tail)[0]
    tail = re.sub(r"\s+and\s+", ",", tail, flags=re.IGNORECASE)
    parts = [p.strip().strip('"').strip("'") for p in tail.split(",")]
    headers = [p for p in parts if p]
    if count is not None and headers:
        headers = headers[:count]
    return headers


def _extract_values(prompt: str) -> Tuple[List[Any], Optional[int]]:
    """Extract a list of values from various phrasings.
    Supports:
      - add/make/create/insert/write/fill [N] cells <values>
      - values: <values>
      - data: <values>
    Values can be comma-separated or joined with 'and'.
    Returns (values, requested_count).
    """
    # Prefer explicit markers first
    m = re.search(r"(?:values|data)\s*[:=]\s*(.+)$", prompt, re.IGNORECASE)
    requested_count: Optional[int] = None
    tail = None
    if m:
        tail = m.group(1).strip()
    else:
        m2 = re.search(
            r"(?:add|make|create|insert|write|fill)\s+(?:([0-9]+)\s+)?(?:items|values|cells|entries)?\s+(.+)$",
            prompt,
            re.IGNORECASE,
        )
        if m2:
            requested_count = int(m2.group(1)) if m2.group(1) else None
            tail = m2.group(2).strip()
    if tail is None:
        return [], None
    tail = re.split(r"[.;\n]", tail)[0]
    tail = re.sub(r"\s+and\s+", ",", tail, flags=re.IGNORECASE)
    parts = [p.strip().strip('"').strip("'") for p in tail.split(",")]
    values = [_coerce_value(p) for p in parts if p]
    if requested_count and len(values) < requested_count:
        tokens = [w for w in re.findall(r"[A-Za-z0-9]+", tail) if w.lower() != "and"]
        if len(tokens) >= requested_count:
            values = [_coerce_value(x) for x in tokens[:requested_count]]
    return values, requested_count


def _extract_rows_from_prompt(prompt: str) -> Tuple[List[List[Any]], Optional[bool]]:
    """Extract tabular rows from common prompt patterns.

    Examples supported:
      - "append rows: Name, Age; Ali, 30; Sara, 28"
      - "rows=Name,Age | Ali,30 | Sara,28"
      - "table: Name, Age\nAli, 30\nSara, 28"
    Returns (rows, include_header?)
    """
    m = re.search(r"(?:append\s+rows|rows|table)\s*[:=]\s*(.+)$", prompt, re.IGNORECASE | re.DOTALL)
    if not m:
        return [], None
    tail = m.group(1).strip()
    # Split rows by semicolon, pipe, or newline
    row_chunks = re.split(r"\s*(?:;|\||\n)+\s*", tail)
    rows: List[List[Any]] = []
    for chunk in row_chunks:
        if not chunk:
            continue
        # If chunk contains " and " but no commas, treat "and" as separator
        if "," not in chunk and re.search(r"\s+and\s+", chunk, re.IGNORECASE):
            chunk = re.sub(r"\s+and\s+", ",", chunk, flags=re.IGNORECASE)
        parts = [p.strip().strip('"').strip("'") for p in chunk.split(",")]
        row = [_coerce_value(p) for p in parts if p]
        if row:
            rows.append(row)
    if not rows:
        return [], None

    include_header = None
    if len(rows) >= 2:
        first_row = rows[0]
        # Heuristic: header if all strings and at least one subsequent row has a non-string
        if all(isinstance(v, str) for v in first_row):
            include_header = any(not isinstance(v, str) for r in rows[1:] for v in r)
    return rows, include_header


# Utilities for ranges/coordinates
def _col_to_num(col: str) -> int:
    n = 0
    for ch in col.upper():
        if not ("A" <= ch <= "Z"):
            raise ValueError("Invalid column letter")
        n = n * 26 + (ord(ch) - ord("A") + 1)
    return n


def _num_to_col(n: int) -> str:
    res = ""
    while n > 0:
        n, r = divmod(n - 1, 26)
        res = chr(r + ord("A")) + res
    return res


def _expand_range(c1: str, c2: str) -> List[str]:
    m1 = re.match(r"([A-Z]{1,3})(\d{1,7})", c1.upper())
    m2 = re.match(r"([A-Z]{1,3})(\d{1,7})", c2.upper())
    if not m1 or not m2:
        return []
    col1, row1 = _col_to_num(m1.group(1)), int(m1.group(2))
    col2, row2 = _col_to_num(m2.group(1)), int(m2.group(2))
    if col1 > col2:
        col1, col2 = col2, col1
    if row1 > row2:
        row1, row2 = row2, row1
    cells: List[str] = []
    for r in range(row1, row2 + 1):
        for c in range(col1, col2 + 1):
            cells.append(f"{_num_to_col(c)}{r}")
    return cells


def _extract_start_cell(prompt: str) -> Optional[str]:
    m = re.search(r"(?:starting\s+at|from)\s+([A-Za-z]{1,3}\d{1,7})", prompt, re.IGNORECASE)
    return m.group(1).upper() if m else None


def _extract_range(prompt: str) -> Optional[Tuple[str, str]]:
    m = re.search(r"([A-Za-z]{1,3}\d{1,7})\s*[-:to]+\s*([A-Za-z]{1,3}\d{1,7})", prompt, re.IGNORECASE)
    if m:
        return m.group(1).upper(), m.group(2).upper()
    return None


def _extract_column_target(prompt: str) -> Optional[Tuple[str, int]]:
    # e.g., "column B starting at B2", "in column 3 from B5", "column C"
    m = re.search(r"(?:in\s+)?column\s+([A-Za-z]+|\d+)", prompt, re.IGNORECASE)
    if not m:
        return None
    col = m.group(1)
    col_letter = _num_to_col(int(col)) if col.isdigit() else col.upper()
    start_cell = _extract_start_cell(prompt)
    if start_cell:
        start_row = int(re.search(r"\d+", start_cell).group(0))  # type: ignore
    else:
        start_row = 1
    return col_letter, start_row


def _extract_row_target(prompt: str) -> Optional[Tuple[int, str]]:
    # e.g., "row 5 starting at B5", "in row 2 from C2", "row 3"
    m = re.search(r"(?:in\s+)?row\s+(\d+)", prompt, re.IGNORECASE)
    if not m:
        return None
    row = int(m.group(1))
    start_cell = _extract_start_cell(prompt)
    if start_cell:
        start_col = re.match(r"([A-Za-z]{1,3})", start_cell).group(1).upper()  # type: ignore
    else:
        start_col = "A"
    return row, start_col


def _compute_cells_from_prompt(prompt: str) -> Dict[str, Any]:
    # Highest precedence: explicit assignments
    cells = _extract_cell_assignments(prompt)
    if cells:
        return cells

    # Next: explicit range
    rng = _extract_range(prompt)
    values, _ = _extract_values(prompt)
    if rng and values:
        seq = _expand_range(rng[0], rng[1])
        out: Dict[str, Any] = {}
        for i, cell in enumerate(seq):
            if i >= len(values):
                break
            out[cell] = values[i]
        if out:
            return out

    # Column target
    col_target = _extract_column_target(prompt)
    if col_target:
        col, start_row = col_target
        vals, _ = _extract_values(prompt)
        out = {f"{col}{start_row + i}": v for i, v in enumerate(vals)} if vals else {}
        if out:
            return out

    # Row target
    row_target = _extract_row_target(prompt)
    if row_target:
        row, start_col = row_target
        vals, _ = _extract_values(prompt)
        if vals:
            start_idx = _col_to_num(start_col)
            out = {f"{_num_to_col(start_idx + i)}{row}": v for i, v in enumerate(vals)}
            return out

    # Start at specific cell, fill downward
    start = _extract_start_cell(prompt)
    if start:
        vals, _ = _extract_values(prompt)
        if vals:
            start_row = int(re.search(r"\d+", start).group(0))  # type: ignore
            col = re.match(r"([A-Za-z]{1,3})", start).group(1).upper()  # type: ignore
            return {f"{col}{start_row + i}": v for i, v in enumerate(vals)}

    # Fallback: simple values down from A1
    simple_vals, _ = _extract_values(prompt)
    if simple_vals:
        return {f"A{i+1}": v for i, v in enumerate(simple_vals)}
    return {}


def _expand_range_list(range_ref: str) -> List[str]:
    if ":" in range_ref or "-" in range_ref or re.search(r"[A-Za-z]+\d+", range_ref):
        # split if A1:B2 like
        m = re.match(r"^\s*([A-Za-z]{1,3}\d{1,7})\s*[:\-]\s*([A-Za-z]{1,3}\d{1,7})\s*$", range_ref)
        if m:
            return _expand_range(m.group(1).upper(), m.group(2).upper())
    # Single cell ref
    if re.match(r"^[A-Za-z]{1,3}\d{1,7}$", range_ref.strip()):
        return [range_ref.strip().upper()]
    return []


def _normalize_write_cells_payload(payload: Dict[str, Any], prompt: str) -> Dict[str, Any]:
    cells = payload.get("cells")
    if isinstance(cells, dict) and cells:
        return payload
    # Try payload-driven inference first
    values = payload.get("values") or payload.get("data") or payload.get("items")
    rng = payload.get("range")
    if isinstance(values, list) and isinstance(rng, str):
        seq = _expand_range_list(rng)
        if seq:
            mapped: Dict[str, Any] = {}
            for i, cell in enumerate(seq):
                if i >= len(values):
                    break
                mapped[cell] = values[i]
            if mapped:
                payload["cells"] = mapped
                return payload
    # Column/row/start driven inference in prompt
    inferred = _compute_cells_from_prompt(prompt)
    if inferred:
        payload["cells"] = inferred
    return payload


def _normalize_format_cells_payload(payload: Dict[str, Any]) -> Dict[str, Any]:
    cells = payload.get("cells")
    rng = payload.get("range")
    expanded: List[str] = []
    if isinstance(cells, str):
        expanded = _expand_range_list(cells)
    elif isinstance(cells, list) and cells:
        # ensure uppercase
        expanded = [str(c).upper() for c in cells]
    elif isinstance(rng, str):
        expanded = _expand_range_list(rng)
    if expanded:
        payload["cells"] = expanded
    return payload


SHEET_TARGET_ACTIONS = {
    "write_cells",
    "apply_formula",
    "format_cells",
    "merge_cells",
    "unmerge_cells",
    "set_column_widths",
    "set_row_heights",
    "freeze_panes",
    "apply_filter",
    "add_table",
    "add_chart",
    "add_conditional_formatting",
    "add_data_validation",
    "insert_image",
    "sort_range",
    "protect_sheet",
    "unprotect_sheet",
    "export_preview",
}


def _normalize_plan(actions: List[Dict[str, Any]], prompt: str, session_id: str) -> List[Dict[str, Any]]:
    sheet_from_prompt = _extract_sheet_name(prompt)
    normalized: List[Dict[str, Any]] = []
    for step in actions:
        if not isinstance(step, dict):
            continue
        action = step.get("action")
        payload = step.get("payload") or {}
        if action == "add_sheet":
            sheet_name = payload.get("sheet_name")
            if isinstance(sheet_name, str) and _looks_like_instruction(sheet_name):
                inferred = _extract_sheet_name(prompt)
                if inferred:
                    payload["sheet_name"] = inferred
                    step["payload"] = payload
        if not isinstance(payload, dict):
            payload = {}
        # Ensure session_id
        if payload.get("session_id") != session_id:
            payload["session_id"] = session_id

        if action == "write_cells":
            payload = _normalize_write_cells_payload(payload, prompt)
        elif action == "format_cells":
            payload = _normalize_format_cells_payload(payload)
        elif action == "apply_formula":
            if not isinstance(payload.get("cells"), dict):
                # single cell + formula fields support: {cell:"B5", formula:"=SUM(B2:B4)"}
                cell = payload.get("cell")
                formula = payload.get("formula")
                if isinstance(cell, str) and isinstance(formula, str):
                    payload["cells"] = {cell.upper(): formula}
        elif action in {"merge_cells", "unmerge_cells"}:
            ranges = payload.get("ranges")
            if not ranges:
                r = payload.get("range")
                if isinstance(r, str) and r.strip():
                    payload["ranges"] = [r.strip()]
        elif action == "add_chart":
            if "type" not in payload and "chart_type" in payload:
                payload["type"] = payload["chart_type"]
        elif action == "set_column_widths":
            cols = payload.get("columns")
            if isinstance(cols, dict):
                payload["columns"] = {str(k).upper(): float(v) for k, v in cols.items() if v is not None}
        elif action == "set_row_heights":
            rows = payload.get("rows")
            if isinstance(rows, dict):
                payload["rows"] = {str(k): float(v) for k, v in rows.items() if v is not None}

        # Inject sheet_name when inferred
        if action in SHEET_TARGET_ACTIONS and sheet_from_prompt and not payload.get("sheet_name"):
            payload["sheet_name"] = sheet_from_prompt

        normalized.append({"action": action, "payload": payload})
    return normalized


def plan_actions(prompt: str, session_id: str) -> List[Dict[str, Any]]:
    """
    Deterministically convert a prompt into a minimal action plan.
    This module does NOT perform any Excel logic or filesystem access.
    """
    actions: List[Dict[str, Any]] = []

    actions.append({"action": "create_file", "payload": {"session_id": session_id}})

    prompt_lower = prompt.lower()
    if _is_timesheet_prompt(prompt):
        return _build_timesheet_actions(prompt, session_id)

    if _is_validation_prompt(prompt):
        sheets = ["Raw_Data", "Cleaned_Data", "Analysis", "Summary", "Validation_Log"]
        actions = [
            {"action": "create_file", "payload": {"session_id": session_id}},
            {"action": "create_workbook_with_sheets", "payload": {"session_id": session_id, "sheets": sheets}},
            {"action": "populate_synthetic_sales_data", "payload": {"session_id": session_id, "sheet_name": "Raw_Data", "rows": 150}},
            {
                "action": "clean_validate_sales_data",
                "payload": {
                    "session_id": session_id,
                    "source_sheet": "Raw_Data",
                    "target_sheet": "Cleaned_Data",
                    "log_sheet": "Validation_Log",
                },
            },
            {"action": "analyze_sales_data", "payload": {"session_id": session_id, "source_sheet": "Cleaned_Data", "analysis_sheet": "Analysis"}},
            {
                "action": "build_summary_dashboard",
                "payload": {
                    "session_id": session_id,
                    "analysis_sheet": "Analysis",
                    "summary_sheet": "Summary",
                    "source_sheet": "Cleaned_Data",
                },
            },
        ]
        filename = _extract_filename(prompt) or "agent_validation.xlsx"
        actions.append({"action": "save_file", "payload": {"session_id": session_id, "filename": _normalize_filename(filename)}})
        return actions
    if _is_timesheet_prompt(prompt):
        return _build_timesheet_actions(prompt, session_id)
    if "sheets" in prompt_lower and (
        re.search(r"\b(create|make|build|new)\b", prompt_lower)
        or "workbook with" in prompt_lower
        or "workbook" in prompt_lower
        or "excel" in prompt_lower
        or "file" in prompt_lower
    ):
        sheets = _extract_sheet_list(prompt) or []
        actions.append({"action": "create_workbook_with_sheets", "payload": {"session_id": session_id, "sheets": sheets}})
        return actions

    if "populate" in prompt_lower and "raw_data" in prompt_lower:
        actions.append(
            {
                "action": "populate_synthetic_sales_data",
                "payload": {"session_id": session_id, "sheet_name": "Raw_Data", "rows": 100},
            }
        )
        return actions

    if "cleaned_data" in prompt_lower and "validation_log" in prompt_lower:
        actions.append(
            {
                "action": "clean_validate_sales_data",
                "payload": {
                    "session_id": session_id,
                    "source_sheet": "Raw_Data",
                    "target_sheet": "Cleaned_Data",
                    "log_sheet": "Validation_Log",
                },
            }
        )
        return actions

    if "analysis" in prompt_lower and "total revenue" in prompt_lower:
        actions.append(
            {
                "action": "analyze_sales_data",
                "payload": {"session_id": session_id, "source_sheet": "Cleaned_Data", "analysis_sheet": "Analysis"},
            }
        )
        return actions

    if "summary" in prompt_lower and "dashboard" in prompt_lower:
        actions.append(
            {
                "action": "build_summary_dashboard",
                "payload": {
                    "session_id": session_id,
                    "analysis_sheet": "Analysis",
                    "summary_sheet": "Summary",
                    "source_sheet": "Cleaned_Data",
                },
            }
        )
        return actions

    if "sales_analysis.xlsx" in prompt.lower() or "sales analysis" in prompt.lower():
        filename = _extract_filename(prompt) or "sales_analysis.xlsx"
        actions.append({"action": "build_sales_analysis_workbook", "payload": {"session_id": session_id, "filename": filename}})
        actions.append({"action": "save_file", "payload": {"session_id": session_id, "filename": _normalize_filename(filename)}})
        return actions

    sheet_name = _default_sheet_name(prompt)
    if sheet_name:
        actions.append({"action": "add_sheet", "payload": {"session_id": session_id, "sheet_name": sheet_name}})

    header_names = _extract_column_headers(prompt)
    date_request = _extract_month_dates_request(prompt)
    month_names_request = _extract_month_names_request(prompt)
    odd_numbers_request = _extract_odd_numbers_request(prompt)
    filename = _extract_filename(prompt)

    cell_values = _compute_cells_from_prompt(prompt)
    if cell_values:
        actions.append(
            {
                "action": "write_cells",
                "payload": {"session_id": session_id, "cells": cell_values, "sheet_name": sheet_name},
            }
        )
    else:
        start_cell = _extract_start_cell(prompt)
        if odd_numbers_request:
            values = odd_numbers_request["values"]
            orientation = odd_numbers_request["orientation"]
            mapped = _cells_from_start(values, start_cell, orientation)
            if mapped:
                actions.append(
                    {
                        "action": "write_cells",
                        "payload": {"session_id": session_id, "cells": mapped, "sheet_name": sheet_name},
                    }
                )
            else:
                actions.append(
                    {
                        "action": "append_values",
                        "payload": {
                            "session_id": session_id,
                            "values": values,
                            "orientation": orientation,
                            "start_column": "A",
                            "sheet_name": sheet_name,
                        },
                    }
                )
        elif month_names_request:
            values = month_names_request["values"]
            orientation = month_names_request["orientation"]
            mapped = _cells_from_start(values, start_cell or "A1", orientation)
            if mapped:
                actions.append(
                    {
                        "action": "write_cells",
                        "payload": {"session_id": session_id, "cells": mapped, "sheet_name": sheet_name},
                    }
                )
            else:
                actions.append(
                    {
                        "action": "append_values",
                        "payload": {
                            "session_id": session_id,
                            "values": values,
                            "orientation": orientation,
                            "start_column": "A",
                            "sheet_name": sheet_name,
                        },
                    }
                )
            all_color = _extract_all_months_color_request(prompt)
            even_color = _extract_even_month_color_request(prompt)
            if all_color and orientation == "column":
                actions.append(
                    {
                        "action": "format_cells",
                        "payload": {
                            "session_id": session_id,
                            "cells": _month_cells(),
                            "format": {"fill": {"type": "solid", "color": all_color}},
                            "sheet_name": sheet_name,
                        },
                    }
                )
            elif even_color and orientation == "column":
                even_cells = ["A2", "A4", "A6", "A8", "A10", "A12"]
                actions.append(
                    {
                        "action": "format_cells",
                        "payload": {
                            "session_id": session_id,
                            "cells": even_cells,
                            "format": {"fill": {"type": "solid", "color": even_color}},
                            "sheet_name": sheet_name,
                        },
                    }
                )
        elif date_request:
            actions.append(
                {
                    "action": "append_values",
                    "payload": {
                        "session_id": session_id,
                        "values": date_request["values"],
                        "orientation": date_request["orientation"],
                        "start_column": date_request["start_column"],
                        "sheet_name": sheet_name,
                    },
                }
            )
        elif header_names:
            header_cells = {f"{_num_to_col(i + 1)}1": name for i, name in enumerate(header_names)}
            actions.append(
                {
                    "action": "write_cells",
                    "payload": {"session_id": session_id, "cells": header_cells, "sheet_name": sheet_name},
                }
            )
        else:
            rows, include_header = _extract_rows_from_prompt(prompt)
            if rows:
                actions.append(
                    {
                        "action": "append_rows",
                        "payload": {
                            "session_id": session_id,
                            "rows": rows,
                            "include_header": bool(include_header) if include_header is not None else False,
                            "start_column": "A",
                            "sheet_name": sheet_name,
                        },
                    }
                )
            else:
                # If values exist but we couldn't compute absolute cells, append down starting at A / next empty
                values_list, _ = _extract_values(prompt)
                if values_list:
                    actions.append(
                        {
                            "action": "append_values",
                            "payload": {
                                "session_id": session_id,
                                "values": values_list,
                                "orientation": "column",
                                "start_column": "A",
                                "sheet_name": sheet_name,
                            },
                        }
                    )

    formulas = _extract_formulas(prompt)
    if formulas:
        actions.append(
            {
                "action": "apply_formula",
                "payload": {"session_id": session_id, "cells": formulas, "sheet_name": sheet_name},
            }
        )

    row_colors = _extract_row_color_requests(prompt)
    if row_colors:
        for row_idx, color_hex in row_colors:
            actions.append(
                {
                    "action": "format_cells",
                    "payload": {
                        "session_id": session_id,
                        "range": f"A{row_idx}:Z{row_idx}",
                        "format": {"fill": {"type": "solid", "color": color_hex}},
                        "sheet_name": sheet_name,
                    },
                }
            )

    sheet_color = _extract_sheet_color_request(prompt)
    if sheet_name and sheet_color:
        actions.append(
            {
                "action": "set_sheet_tab_color",
                "payload": {"session_id": session_id, "sheet_name": sheet_name, "color": sheet_color},
            }
        )

    final_filename = _normalize_filename(filename) if filename else "generated.xlsx"
    if _should_save_file(prompt):
        actions.append({"action": "save_file", "payload": {"session_id": session_id, "filename": final_filename}})

    for action in actions:
        if action["action"] not in ACTION_WHITELIST:
            raise ValueError(f"Unknown action planned: {action['action']}")

    return actions


def plan_actions_ai(prompt: str, session_id: str) -> List[Dict[str, Any]]:
    """Plan using the LLM, then validate against the whitelist.
    Falls back to heuristic planner on failure.
    """
    try:
        if _is_timesheet_prompt(prompt):
            return _build_timesheet_actions(prompt, session_id)
        actions = call_groq_plan(prompt, session_id)

        # First, normalize loose payloads and inject inferred details
        actions = _normalize_plan(actions, prompt, session_id)

        # Normalize common LLM variants before validation
        for step in actions:
            if not isinstance(step, dict):
                continue
            action = step.get("action")
            payload = step.get("payload") or {}
            if action == "create_workbook_with_sheets":
                sheets = payload.get("sheets")
                extracted = _extract_sheet_list(prompt)
                if extracted and (not isinstance(sheets, list) or any(len(str(s)) > 40 for s in sheets)):
                    payload["sheets"] = extracted
                    step["payload"] = payload
            if action == "write_cells":
                cells = payload.get("cells")
                # Some LLM outputs mistakenly use 'values' or 'data' instead of 'cells'
                if not isinstance(cells, dict) or not cells:
                    inferred = _compute_cells_from_prompt(prompt)
                    if inferred:
                        payload["cells"] = inferred
                        step["payload"] = payload
            if action == "append_rows":
                rows = payload.get("rows")
                if not isinstance(rows, list) or not rows:
                    inferred_rows, include_header = _extract_rows_from_prompt(prompt)
                    if inferred_rows:
                        payload["rows"] = inferred_rows
                        if include_header is not None and "include_header" not in payload:
                            payload["include_header"] = bool(include_header)
                        step["payload"] = payload
            if action == "append_values":
                values = payload.get("values")
                if not isinstance(values, list) or not values:
                    inferred_vals, _ = _extract_values(prompt)
                    if inferred_vals:
                        payload["values"] = inferred_vals
                        step["payload"] = payload
            if action == "add_sheet":
                sheet_name = payload.get("sheet_name")
                if isinstance(sheet_name, str) and (_looks_like_instruction(sheet_name) or _looks_like_file_phrase(sheet_name)):
                    inferred = _extract_explicit_sheet_name(prompt) or _default_sheet_name(prompt)
                    if inferred:
                        payload["sheet_name"] = inferred
                        step["payload"] = payload
                if isinstance(sheet_name, str) and sheet_name.lower() in {"named", "called"}:
                    inferred = _extract_explicit_sheet_name(prompt) or _default_sheet_name(prompt)
                    if inferred:
                        payload["sheet_name"] = inferred
                        step["payload"] = payload
            if action == "set_sheet_tab_color":
                if not payload.get("color"):
                    inferred_color = _extract_sheet_color_request(prompt)
                    if inferred_color:
                        payload["color"] = inferred_color
                        step["payload"] = payload

        # Basic validation and session id injection
        for step in actions:
            if step["action"] not in ACTION_WHITELIST:
                raise ValueError(f"Unknown action planned: {step['action']}")
            if not isinstance(step.get("payload"), dict):
                raise ValueError("Payload must be a dict")
            if step["payload"].get("session_id") != session_id:
                step["payload"]["session_id"] = session_id

        # Deterministic augmentation: if LLM missed obvious steps like write_cells/save_file/sheet
        sheet_from_prompt = _default_sheet_name(prompt)
        if "sales_analysis.xlsx" in prompt.lower() or "sales analysis" in prompt.lower():
            filename = _extract_filename(prompt) or "sales_analysis.xlsx"
            actions = [
                {"action": "create_file", "payload": {"session_id": session_id}},
                {"action": "build_sales_analysis_workbook", "payload": {"session_id": session_id, "filename": filename}},
                {"action": "save_file", "payload": {"session_id": session_id, "filename": _normalize_filename(filename)}},
            ]
            return actions
        has_add_sheet = any(s.get("action") == "add_sheet" for s in actions)
        has_write = any(s.get("action") == "write_cells" for s in actions)
        has_append_rows = any(s.get("action") == "append_rows" for s in actions)
        has_append_values = any(s.get("action") == "append_values" for s in actions)
        has_format = any(s.get("action") == "format_cells" for s in actions)
        has_save = any(s.get("action") == "save_file" for s in actions)
        month_names_request = _extract_month_names_request(prompt)
        even_color = _extract_even_month_color_request(prompt)
        all_color = _extract_all_months_color_request(prompt)

        # Ensure create_file is first
        if not any(s.get("action") == "create_file" for s in actions):
            actions.insert(0, {"action": "create_file", "payload": {"session_id": session_id}})

        # Insert add_sheet if prompt mentions a sheet name and step is missing
        if sheet_from_prompt and not has_add_sheet:
            actions.insert(1, {"action": "add_sheet", "payload": {"session_id": session_id, "sheet_name": sheet_from_prompt}})
            has_add_sheet = True

        # Insert write_cells if values/assignments are found but missing in plan
        if not has_write and not has_append_rows and not has_append_values:
            cells_payload = _compute_cells_from_prompt(prompt)
            if cells_payload:
                # Find insertion point before save_file if present
                insert_at = next((idx for idx, s in enumerate(actions) if s.get("action") == "save_file"), len(actions))
                actions.insert(
                    insert_at,
                    {
                        "action": "write_cells",
                        "payload": {"session_id": session_id, "cells": cells_payload, "sheet_name": sheet_from_prompt},
                    },
                )
                has_write = True
            else:
                # try append_rows first, else append_values
                rows, include_header = _extract_rows_from_prompt(prompt)
                if rows:
                    insert_at = next((idx for idx, s in enumerate(actions) if s.get("action") == "save_file"), len(actions))
                    actions.insert(
                        insert_at,
                        {
                            "action": "append_rows",
                            "payload": {
                                "session_id": session_id,
                                "rows": rows,
                                "include_header": bool(include_header) if include_header is not None else False,
                                "start_column": "A",
                                "sheet_name": sheet_from_prompt,
                            },
                        },
                    )
                    has_append_rows = True
                else:
                    odd_numbers_request = _extract_odd_numbers_request(prompt)
                    if odd_numbers_request:
                        insert_at = next((idx for idx, s in enumerate(actions) if s.get("action") == "save_file"), len(actions))
                        actions.insert(
                            insert_at,
                            {
                                "action": "append_values",
                                "payload": {
                                    "session_id": session_id,
                                    "values": odd_numbers_request["values"],
                                    "orientation": odd_numbers_request["orientation"],
                                    "start_column": "A",
                                    "sheet_name": sheet_from_prompt,
                                },
                            },
                        )
                        has_append_values = True
                    else:
                        month_names_request = _extract_month_names_request(prompt)
                        if month_names_request:
                            insert_at = next((idx for idx, s in enumerate(actions) if s.get("action") == "save_file"), len(actions))
                            actions.insert(
                                insert_at,
                                {
                                    "action": "append_values",
                                    "payload": {
                                        "session_id": session_id,
                                        "values": month_names_request["values"],
                                        "orientation": month_names_request["orientation"],
                                        "start_column": "A",
                                        "sheet_name": sheet_from_prompt,
                                    },
                                },
                            )
                            has_append_values = True
                            even_color = _extract_even_month_color_request(prompt)
                            if even_color and month_names_request["orientation"] == "column":
                                actions.insert(
                                    insert_at + 1,
                                    {
                                        "action": "format_cells",
                                        "payload": {
                                            "session_id": session_id,
                                            "cells": ["A2", "A4", "A6", "A8", "A10", "A12"],
                                            "format": {"fill": {"type": "solid", "color": even_color}},
                                            "sheet_name": sheet_from_prompt,
                                        },
                                    },
                                )
                        else:
                            date_request = _extract_month_dates_request(prompt)
                            if date_request:
                                insert_at = next((idx for idx, s in enumerate(actions) if s.get("action") == "save_file"), len(actions))
                                actions.insert(
                                    insert_at,
                                    {
                                        "action": "append_values",
                                        "payload": {
                                            "session_id": session_id,
                                            "values": date_request["values"],
                                            "orientation": date_request["orientation"],
                                            "start_column": date_request["start_column"],
                                            "sheet_name": sheet_from_prompt,
                                        },
                                    },
                                )
                                has_append_values = True
                            else:
                                # try append_values if we can extract values
                                vals, _ = _extract_values(prompt)
                                if vals:
                                    insert_at = next((idx for idx, s in enumerate(actions) if s.get("action") == "save_file"), len(actions))
                                    actions.insert(
                                        insert_at,
                                        {
                                            "action": "append_values",
                                            "payload": {
                                                "session_id": session_id,
                                                "values": vals,
                                                "orientation": "column",
                                                "start_column": "A",
                                                "sheet_name": sheet_from_prompt,
                                            },
                                        },
                                    )
                                    has_append_values = True

        # Insert headers if specified and no write/append actions
        header_names = _extract_column_headers(prompt)
        if header_names and not (has_write or has_append_rows or has_append_values):
            header_cells = {f"{_num_to_col(i + 1)}1": name for i, name in enumerate(header_names)}
            insert_at = next((idx for idx, s in enumerate(actions) if s.get("action") == "save_file"), len(actions))
            actions.insert(
                insert_at,
                {
                    "action": "write_cells",
                    "payload": {"session_id": session_id, "cells": header_cells, "sheet_name": sheet_from_prompt},
                },
            )
            has_write = True

        # If months were appended and even-month color requested, add formatting
        if month_names_request and (even_color or all_color) and not has_format:
            for idx, step in enumerate(actions):
                if step.get("action") == "append_values":
                    payload = step.get("payload", {})
                    if payload.get("orientation") == "column":
                        insert_at = idx + 1
                        actions.insert(
                            insert_at,
                            {
                                "action": "format_cells",
                                "payload": {
                                    "session_id": session_id,
                                    "cells": _month_cells() if all_color else ["A2", "A4", "A6", "A8", "A10", "A12"],
                                    "format": {"fill": {"type": "solid", "color": all_color or even_color}},
                                    "sheet_name": sheet_from_prompt,
                                },
                            },
                        )
                        has_format = True
                        break

        # Ensure row color formatting if requested
        if not has_format:
            row_colors = _extract_row_color_requests(prompt)
            if row_colors:
                insert_at = next((idx for idx, s in enumerate(actions) if s.get("action") == "save_file"), len(actions))
                for offset, (row_idx, color_hex) in enumerate(row_colors):
                    actions.insert(
                        insert_at + offset,
                        {
                            "action": "format_cells",
                            "payload": {
                                "session_id": session_id,
                                "range": f"A{row_idx}:Z{row_idx}",
                                "format": {"fill": {"type": "solid", "color": color_hex}},
                                "sheet_name": sheet_from_prompt,
                            },
                        },
                    )

        # Ensure payloads have sheet_name if we know it (write/formula)
        if sheet_from_prompt:
            for step in actions:
                if step.get("action") in {"write_cells", "apply_formula", "set_sheet_tab_color"}:
                    payload = step.get("payload", {})
                    if not payload.get("sheet_name"):
                        payload["sheet_name"] = sheet_from_prompt
                        step["payload"] = payload

        # Final guard: add even-month formatting if requested and missing
        if month_names_request and (even_color or all_color) and not any(s.get("action") == "format_cells" for s in actions):
            actions.append(
                {
                    "action": "format_cells",
                    "payload": {
                        "session_id": session_id,
                        "cells": _month_cells() if all_color else ["A2", "A4", "A6", "A8", "A10", "A12"],
                        "format": {"fill": {"type": "solid", "color": all_color or even_color}},
                        "sheet_name": sheet_from_prompt,
                    },
                }
            )

        # Ensure save_file exists and is last
        filename = _extract_filename(prompt)
        final_filename = _normalize_filename(filename) if filename else "generated.xlsx"
        if not has_save and _should_save_file(prompt):
            actions.append({"action": "save_file", "payload": {"session_id": session_id, "filename": final_filename}})
        else:
            for step in actions:
                if step.get("action") == "save_file":
                    payload = step.get("payload", {})
                    if payload.get("filename") == "generated.xlsx" and filename:
                        payload["filename"] = final_filename
                        step["payload"] = payload
                    break

        return actions
    except Exception:
        # fallback to deterministic heuristic
        return plan_actions(prompt, session_id)
