from agent.planner import plan_actions, plan_actions_ai

prompt = "Write the names of the months in a column in a sheet named Months and make the color of even months red."
print("plan_actions:", plan_actions(prompt, "p1"))
print("plan_actions_ai:", plan_actions_ai(prompt, "p2"))
