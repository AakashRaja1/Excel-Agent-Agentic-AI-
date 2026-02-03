from __future__ import annotations

import json
import re
from typing import Any, Dict, List, Optional

import httpx

from config.settings import settings


SYSTEM_PROMPT = (
    "You are an expert XLSX automation planning agent. Convert natural language into a deterministic JSON action plan for an Excel MCP server. "
    "Output REQUIREMENTS: Return STRICT JSON ONLY (no markdown, no code fences, no prose). "
    "Use only these actions: create_file, build_sales_analysis_workbook, create_workbook_with_sheets, populate_synthetic_sales_data, clean_validate_sales_data, analyze_sales_data, build_summary_dashboard, set_sheet_tab_color, add_sheet, delete_sheet, rename_sheet, set_active_sheet, write_cells, apply_formula, format_cells, "
    "merge_cells, unmerge_cells, set_column_widths, set_row_heights, freeze_panes, apply_filter, add_table, add_chart, add_conditional_formatting, "
    "add_data_validation, insert_image, sort_range, protect_sheet, unprotect_sheet, save_file, append_values, append_rows. "
    "Each plan step is an object with 'action' and 'payload'. payload MUST include the provided session_id. Do not include explanations. "
    "PLANNING GUIDELINES: Ensure a minimal viable sequence in correct order. Typically include create_file first and save_file last. "
    "If a target sheet is mentioned, include add_sheet (if new) or set_active_sheet and pass sheet_name in relevant steps. "
    "Prefer append_values/append_rows when the user does NOT specify exact locations. Use write_cells only when exact cells are known. "
    "For writing data, ALWAYS use write_cells with payload.cells as an object mapping cell references to values (e.g., {\"A1\": \"Hello\", \"A2\": 123}). "
    "For formulas, use apply_formula with payload.cells mapping cell reference to a string formula (starting with '='). "
    "Use format_cells for styling (bold headers, alignment, number formats) after writing data. "
    "If the user asks for tables, filters, or charts, ensure the data range exists before adding those objects. "
    "SCHEMA HINTS (required fields): "
    "- create_file: {session_id} | build_sales_analysis_workbook: {session_id, filename?} | create_workbook_with_sheets: {session_id, sheets} | populate_synthetic_sales_data: {session_id, sheet_name, rows?} | clean_validate_sales_data: {session_id, source_sheet, target_sheet, log_sheet} | analyze_sales_data: {session_id, source_sheet, analysis_sheet} | build_summary_dashboard: {session_id, analysis_sheet, summary_sheet, source_sheet} | set_sheet_tab_color: {session_id, sheet_name, color} | add_sheet: {session_id, sheet_name} | delete_sheet: {session_id, sheet_name} | rename_sheet: {session_id, sheet_name, new_name} | set_active_sheet: {session_id, sheet_name}. "
    "- write_cells: {session_id, cells, sheet_name?} (cells is an object: cell => value). "
    "- append_values: {session_id, values, orientation?, start_column?, sheet_name?} (auto-places values; orientation in [column|row], defaults column from A). "
    "- append_rows: {session_id, rows, include_header?, start_column?, sheet_name?} (auto-appends list-of-lists to next empty row). "
    "- apply_formula: {session_id, cells, sheet_name?} (cells is an object: cell => formula string). "
    "- format_cells: {session_id, cells, format, sheet_name?} (cells is array of cell refs; format is an object, e.g., {bold:true} or {alignment:{horizontal:\"center\"}}). "
    "- merge_cells/unmerge_cells: {session_id, ranges, sheet_name?} (ranges is an array of \"A1:B2\" strings). "
    "- set_column_widths: {session_id, columns, sheet_name?} (columns is object: \"A\": 20 or 1: 20). set_row_heights: {session_id, rows, sheet_name?} (rows is object: \"1\": 18). "
    "- freeze_panes: {session_id, cell, sheet_name?} | apply_filter: {session_id, range, sheet_name?}. "
    "- add_table: {session_id, range, table_name, style?, sheet_name?}. "
    "- add_chart: {session_id, type, data_range, categories_range?, position, title?, sheet_name?} (type in [bar,line,pie,area,scatter]). "
    "- add_conditional_formatting: {session_id, range, rule, sheet_name?} (rule: {type:\"color_scale\",...} or {type:\"cell_is\", operator:\"greaterThan\", formula:[\"10\"], fill:{color:\"C6EFCE\"}}). "
    "- add_data_validation: {session_id, range, validation, sheet_name?} (validation: {type:\"list\", formula1:\"A1:A5\"}). "
    "- insert_image: {session_id, image_base64, position, sheet_name?, width?, height?}. "
    "- sort_range: {session_id, range, sort_by, descending, sheet_name?}. "
    "- protect_sheet: {session_id, password?, options, sheet_name} | unprotect_sheet: {session_id, sheet_name}. "
    "- save_file: {session_id, filename}. "
    "Return a compact, correct plan strictly following this schema."
)


ALLOWED_ACTIONS = {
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


def _extract_json_array(text: str) -> Optional[str]:
    # Find the first top-level JSON array in the text
    start = text.find("[")
    end = text.rfind("]")
    if start == -1 or end == -1 or end <= start:
        return None
    candidate = text[start : end + 1]
    return candidate


def call_groq_plan(prompt: str, session_id: str) -> List[Dict[str, Any]]:
    if not settings.GROQ_API_KEY:
        raise RuntimeError("GROQ_API_KEY not configured")

    url = "https://api.groq.com/openai/v1/chat/completions"
    headers = {
        "Authorization": f"Bearer {settings.GROQ_API_KEY}",
        "Content-Type": "application/json",
    }
    body = {
        "model": settings.LLM_MODEL,
        "temperature": 0,
        "messages": [
            {"role": "system", "content": SYSTEM_PROMPT},
            {
                "role": "user",
                "content": (
                    "Return only the JSON array of plan steps (no prose, no code fences). If needed, infer minimal steps. "
                    "Adhere to the schema hints and include sheet_name where relevant.\n"
                    f"User prompt: {prompt}\n"
                    f"session_id: {session_id}"
                ),
            },
        ],
    }

    with httpx.Client(timeout=45.0) as client:
        resp = client.post(url, headers=headers, json=body)
        resp.raise_for_status()
        data = resp.json()
        content = data["choices"][0]["message"]["content"]
        json_str = _extract_json_array(content)
        if not json_str:
            raise ValueError("LLM did not return a JSON array")
        actions = json.loads(json_str)
        if not isinstance(actions, list):
            raise ValueError("LLM plan is not a list")
        # Validate basics
        for step in actions:
            if not isinstance(step, dict):
                raise ValueError("Each step must be an object")
            a = step.get("action")
            if a not in ALLOWED_ACTIONS:
                raise ValueError(f"Unknown action from LLM: {a}")
            payload = step.get("payload")
            if not isinstance(payload, dict):
                raise ValueError("payload must be an object")
            if payload.get("session_id") != session_id:
                payload["session_id"] = session_id
        return actions
