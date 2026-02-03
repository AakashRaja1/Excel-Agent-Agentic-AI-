from pathlib import Path
from agent.planner import plan_actions_ai
from mcp_server.excel_tools import execute_action

prompt = "Create a file named months, write the months names in columns, make the color of odd even months red, and download/save it as months.xlsx."
session_id = "test_months_download_local"
plan = plan_actions_ai(prompt, session_id)
if not any(step.get("action") == "save_file" for step in plan):
    plan.append({"action": "save_file", "payload": {"session_id": session_id, "filename": "months.xlsx"}})
for step in plan:
    execute_action(step["action"], step["payload"])
path = Path("output") / session_id / "months.xlsx"
print(path.resolve())
print(path.stat().st_size)
