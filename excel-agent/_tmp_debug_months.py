from agent.planner import plan_actions_ai, _extract_month_names_request, _extract_even_month_color_request

prompt = "Write the names of the months in a column in a sheet named Months and make the color of even months red."
print("month_names_request:", _extract_month_names_request(prompt))
print("even_color:", _extract_even_month_color_request(prompt))
print("plan:", plan_actions_ai(prompt, "debug_months"))
