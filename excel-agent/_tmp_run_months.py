from agent.planner import plan_actions_ai
from mcp_server.excel_tools import execute_action

prompt = "Write the names of the months in a column in a sheet named Months and make the color of even months red."
session_id = "test_months_even_red_v6"
plan = plan_actions_ai(prompt, session_id)
print("PLAN:", plan)
results = []
for step in plan:
    results.append(execute_action(step["action"], step["payload"]))
print("RESULTS:", results)
