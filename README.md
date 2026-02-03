Excel Agent (Agentic AI)
AI-assisted Excel automation using a planner–executor architecture and an MCP-backed Excel toolchain. Provide a natural-language request, get a deterministic action plan, and generate a real .xlsx file with traceable steps.

Highlights
Planner–Executor separation for clean reasoning vs. execution.
MCP server isolates Excel operations and validates actions.
Streaming execution with step-by-step updates via SSE.
LLM optional (Groq) with a deterministic fallback planner.
Pure Python + openpyxl for file generation (no Excel needed).
Architecture
Flow

User Prompt → Planner (JSON Plan) → Executor → MCP Server → Excel Tools → output/{session}/generated.xlsx

Roles

Planner: converts a prompt into a strict JSON plan.
Executor: posts each action to MCP and collects results.
MCP Server: validates allowed actions, executes them safely.
Excel Tools: openpyxl-based workbook engine.
Features
Create workbooks and worksheets
Write cells and apply formulas
Formatting, tables, charts, filters, and data validation
Append rows / values
Export previews for live UI updates
Built-in synthetic sales analysis workflow
Quickstart
1) Install dependencies
pip install -r requirements.txt
2) Start the MCP server
uvicorn mcp_server.server:app --host 0.0.0.0 --port 8001
3) Start the backend + UI
uvicorn app:app --host 0.0.0.0 --port 8081
4) Open the UI
Visit http://localhost:8081 and enter a prompt.

Configuration
Create a .env file at the workspace root (optional):
GROQ_API_KEY=your_key_here
MCP_BASE_URL=http://127.0.0.1:8001
Example Prompts
Create a sheet: Payroll; A1=Name; B1=Salary; A2=Alex; B2=82000
Sheet: Summary; A1=Revenue; B1=Costs; C1=Profit; C2==B2-A2
Build a sales analysis workbook with charts and a summary dashboard
[
  {"action": "create_file", "payload": {"session_id": "demo"}},
  {"action": "add_sheet", "payload": {"session_id": "demo", "sheet_name": "Payroll"}},
  {"action": "write_cells", "payload": {"session_id": "demo", "sheet_name": "Payroll", "cells": {"A1": "Name", "B1": "Salary"}}},
  {"action": "save_file", "payload": {"session_id": "demo", "filename": "generated.xlsx"}}
]
API Endpoints
Backend (app.py)

POST /agent/plan → returns a plan for a prompt
POST /agent/run → executes a plan and returns a download URL
GET /agent/stream → SSE stream of steps + previews
GET /chat/stream → chat-style SSE stream with session reuse
GET /files/{session_id}/{filename} → download generated file
MCP Server (mcp_server/server.py)

POST /execute → validate + execute a tool action
GET /tools/list → list allowed actions
Project Structure
excel-agent/
  app.py
  agent/
    planner.py
    executor.py
    llm_client.py
  mcp_server/
    server.py
    excel_tools.py
  config/
    settings.py
  web/
    index.html
  output/

  Tech Stack
Python, FastAPI, Uvicorn
openpyxl for Excel authoring
httpx + SSE for streaming execution
Groq (optional) for LLM planning
Safety & Validation
Actions are whitelisted and validated in the MCP layer.
File I/O only happens on the MCP server.
Planner never touches the filesystem.
Roadmap
Add richer UI previews
More chart presets and templates
Data import connectors
