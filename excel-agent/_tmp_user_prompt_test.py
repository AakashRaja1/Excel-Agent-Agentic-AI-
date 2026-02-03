from app import run_agent, RunRequest
from config.settings import settings
from pathlib import Path
import asyncio

prompt = "create a file named months write the months names in columns and make the color of odd even months red and download/save it as months.xlsx"
req = RunRequest(prompt=prompt, use_ai=True)
resp = asyncio.run(run_agent(req))
print(resp.download_url)
filename = resp.download_url.split('/')[-1]
path = Path(settings.OUTPUT_DIR) / resp.session_id / filename
print(path.resolve())
print(path.stat().st_size)
