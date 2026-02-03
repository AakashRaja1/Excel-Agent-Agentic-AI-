from agent.planner import plan_actions_ai
from agent.executor import execute_plan
from mcp_server.excel_tools import execute_action

prompt = "Make a time sheet in which first column contain 5 consecutive same dates and in next column same day."
session_id = "rerun_timesheet_same_date"
plan = plan_actions_ai(prompt, session_id)
print("PLAN:", plan)
results = execute_plan(plan)
print("RESULTS:", results)
# Save to inspect
save = execute_action("save_file", {"session_id": session_id, "filename": "timesheet_same_date.xlsx"})
print("SAVE:", save)
