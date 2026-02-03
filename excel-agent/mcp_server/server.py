from __future__ import annotations

from typing import Any, Dict

from fastapi import FastAPI, HTTPException
from pydantic import BaseModel

from mcp_server.excel_tools import execute_action


class ActionRequest(BaseModel):
    action: str
    payload: Dict[str, Any]


class ActionResponse(BaseModel):
    status: str
    result: Dict[str, Any]


app = FastAPI(title="Excel MCP Server")


@app.get("/tools/list")
async def list_tools() -> Dict[str, Any]:
    return {
        "tools": [
            "create_file",
            "build_sales_analysis_workbook",
            "set_sheet_tab_color",
            "create_workbook_with_sheets",
            "populate_synthetic_sales_data",
            "clean_validate_sales_data",
            "analyze_sales_data",
            "build_summary_dashboard",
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
            "export_preview",
            "save_file",
            "append_values",
            "append_rows",
        ]
    }


@app.post("/execute", response_model=ActionResponse)
async def execute_tool(request: ActionRequest) -> ActionResponse:
    try:
        result = execute_action(request.action, request.payload)
        return ActionResponse(status="ok", result=result)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:  # pragma: no cover - defensive
        raise HTTPException(status_code=500, detail="Internal error") from exc
