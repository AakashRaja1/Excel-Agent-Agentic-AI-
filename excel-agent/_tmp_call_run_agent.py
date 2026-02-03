from app import run_agent, RunRequest
import asyncio

req = RunRequest(prompt="Create a file named months, write the months names in columns, make the color of odd even months red, and download/save it as months.xlsx.", use_ai=True)
resp = asyncio.run(run_agent(req))
print(resp)
