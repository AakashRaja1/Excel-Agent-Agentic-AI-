from pathlib import Path
from agent.planner import plan_actions_ai
from mcp_server.excel_tools import execute_action
from config.settings import settings
import openpyxl

prompt = "Make a time sheet in which first column contain 5 consecutive same dates and in next column same day."
session_id = "rerun_timesheet_same_date"
plan = plan_actions_ai(prompt, session_id)
# execute locally (no MCP server needed)
results = []
for step in plan:
    results.append(execute_action(step["action"], step["payload"]))
# save
filename = "timesheet_same_date.xlsx"
results.append(execute_action("save_file", {"session_id": session_id, "filename": filename}))
print("RESULTS:", results)

# read back first 6 rows of A/B
file_path = Path(settings.OUTPUT_DIR) / session_id / filename
wb = openpyxl.load_workbook(file_path)
ws = wb.active
for row in range(1, 7):
    print(row, ws[f"A{row}"].value, ws[f"B{row}"].value)
