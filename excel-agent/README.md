# AI Excel Automation (MCP)

## Architecture Overview
- **Agent (Planner)**: converts user prompt into a deterministic JSON action plan. No Excel or filesystem logic.
- **Agent (Executor)**: sends each action to the MCP server and handles responses. No business logic.
- **MCP Server**: validates and executes actions.
- **Excel Tools**: all Excel logic lives here using `openpyxl`.

## Flow Diagram (Text)
User Prompt → Planner (JSON Plan) → Executor → MCP Server → Excel Tools → output/generated.xlsx

## Example Prompts
- "Create a sheet: Payroll; A1=Name; B1=Salary; A2=Alex; B2=82000"
- "sheet: Summary; A1=Revenue; B1=Costs; C1=Profit; C2==B2-A2"

## Example Action Plan
```json
[
  {"action": "create_file", "payload": {"session_id": "demo"}},
  {"action": "add_sheet", "payload": {"session_id": "demo", "sheet_name": "Payroll"}},
  {"action": "write_cells", "payload": {"session_id": "demo", "sheet_name": "Payroll", "cells": {"A1": "Name", "B1": "Salary"}}},
  {"action": "save_file", "payload": {"session_id": "demo", "filename": "generated.xlsx"}}
]
```

## How to Run MCP Server
1. Create a virtual environment and install requirements:
   - `pip install -r requirements.txt`
2. Start MCP server:
   - `uvicorn mcp_server.server:app --host 0.0.0.0 --port 8001`

## How to Run Frontend + Backend (Streaming)
1. Start backend (serves frontend UI + agent endpoints + SSE streaming):
   - `uvicorn app:app --host 0.0.0.0 --port 8081`
2. Open http://localhost:8081
3. Enter your prompt, optional preview range/sheet, and click "Run Agent" to watch step-by-step execution and live previews.

## Raw Prompts via LLM Planner
- If `GROQ_API_KEY` is present in your `.env`, the backend defaults to the LLM planner. Raw prompts like:
   - `"Create a sheet named Sales; add columns Product, Units, Price; chart total revenue"`
   are converted to a strict JSON action plan and executed via MCP.
- You can toggle the "Use LLM planner" checkbox in the UI. If unchecked (or if no key is configured), the deterministic heuristic planner is used.

## How to Run Agent (Direct)
1. Generate a plan:
   - Use `plan_actions(prompt, session_id)` from `agent/planner.py`
2. Execute a plan:
   - Use `execute_plan(actions)` from `agent/executor.py`

## Notes
- The agent never touches Excel or the filesystem.
- Only the MCP server performs Excel operations.
- All actions are whitelisted and validated.
