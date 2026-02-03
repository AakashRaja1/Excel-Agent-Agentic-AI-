from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any, AsyncGenerator, Dict, Generator, List, Optional
from uuid import uuid4

import anyio
import httpx
from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import FileResponse, HTMLResponse, StreamingResponse
from pydantic import BaseModel

from agent.executor import execute_plan, execute_plan_yield
from agent.planner import plan_actions, plan_actions_ai
from config.settings import settings


class PlanRequest(BaseModel):
    prompt: str
    session_id: str
    use_ai: Optional[bool] = None


class RunRequest(BaseModel):
    prompt: str
    session_id: Optional[str] = None
    use_ai: Optional[bool] = None


class RunResponse(BaseModel):
    session_id: str
    plan: List[Dict[str, Any]]
    results: List[Dict[str, Any]]
    download_url: str


app = FastAPI(title="Excel Agent Backend")

# Simple in-memory chat session store: chat_id -> session_id
CHAT_SESSIONS: Dict[str, str] = {}


@app.get("/")
async def index() -> HTMLResponse:
    html_path = Path(__file__).resolve().parent / "web" / "index.html"
    return HTMLResponse(content=html_path.read_text(encoding="utf-8"))


@app.get("/health")
async def health() -> Dict[str, str]:
    return {"status": "ok"}


def _should_use_ai(flag: Optional[bool]) -> bool:
    if flag is None:
        return bool(settings.GROQ_API_KEY)
    return bool(flag)


@app.post("/agent/plan")
async def create_plan(request: PlanRequest) -> Dict[str, Any]:
    use_ai = _should_use_ai(request.use_ai)
    plan = plan_actions_ai(request.prompt, request.session_id) if use_ai else plan_actions(request.prompt, request.session_id)
    return {"session_id": request.session_id, "plan": plan, "use_ai": use_ai}


@app.post("/agent/run", response_model=RunResponse)
async def run_agent(request: RunRequest) -> RunResponse:
    session_id = request.session_id or uuid4().hex
    use_ai = _should_use_ai(request.use_ai)
    plan = plan_actions_ai(request.prompt, session_id) if use_ai else plan_actions(request.prompt, session_id)
    results = execute_plan(plan)
    filename = _extract_save_filename(plan)
    download_url = f"/files/{session_id}/{filename}"
    return RunResponse(session_id=session_id, plan=plan, results=results, download_url=download_url)


def _sse(data: Dict[str, Any]) -> bytes:
    return f"data: {json.dumps(data)}\n\n".encode("utf-8")


def _extract_save_filename(plan: List[Dict[str, Any]]) -> str:
    for step in reversed(plan):
        if step.get("action") == "save_file":
            payload = step.get("payload") or {}
            name = payload.get("filename")
            if isinstance(name, str) and name.strip():
                return name.strip()
    return "generated.xlsx"


def _is_download_request(prompt: str) -> bool:
    lowered = prompt.lower().strip()
    return any(word in lowered for word in ("download", "save", "export"))


def _extract_filename_from_prompt(prompt: str) -> Optional[str]:
    m = re.search(r"(?:named|called|name)\s+([A-Za-z0-9 _\-]+)(?:\.xlsx)?", prompt, re.IGNORECASE)
    if not m:
        return None
    name = m.group(1).strip().strip('"').strip("'")
    if not name:
        return None
    if not name.lower().endswith(".xlsx"):
        name = f"{name}.xlsx"
    return name


async def _preview_with_fallback(session_id: str, preview_range: Optional[str], sheet_name: Optional[str]) -> Dict[str, Any]:
    payload = {
        "action": "export_preview",
        "payload": {"session_id": session_id, "range": preview_range or "A1:D25", "sheet_name": sheet_name},
    }
    last_error: Exception | None = None
    for base_url in settings.mcp_base_urls():
        try:
            async with httpx.AsyncClient(base_url=base_url, timeout=30.0) as aclient:
                resp = await aclient.post("/execute", json=payload)
            if resp.status_code != 200:
                return {"status": "error", "detail": resp.text}
            return resp.json()
        except (httpx.ConnectError, httpx.ConnectTimeout) as exc:
            last_error = exc
            continue
    return {"status": "error", "detail": f"MCP connection failed: {last_error}"}


@app.get("/agent/stream")
async def stream_agent(prompt: str, preview_range: Optional[str] = None, sheet_name: Optional[str] = None, use_ai: Optional[bool] = None):
    session_id = uuid4().hex
    use_ai_final = _should_use_ai(use_ai)
    plan = plan_actions_ai(prompt, session_id) if use_ai_final else plan_actions(prompt, session_id)
    filename = _extract_save_filename(plan)

    async def event_gen() -> AsyncGenerator[bytes, None]:
        yield _sse({"type": "session", "session_id": session_id})
        yield _sse({"type": "plan", "plan": plan, "use_ai": use_ai_final})

        # Execute step-by-step and stream results
        def runner():
            for item in execute_plan_yield(plan):
                yield item
        async with anyio.create_task_group() as tg:
            # Synchronous generator wrapped via a thread to avoid blocking
            send_channel, receive_channel = anyio.create_memory_object_stream(10)

            async def produce():
                try:
                    with anyio.move_on_after(None):
                        for item in runner():
                            await send_channel.send(item)
                finally:
                    await send_channel.aclose()

            async def consume():
                async with receive_channel:
                    async for item in receive_channel:
                        yield _sse({"type": "step", "data": item})
                        # after each step, request preview snapshot
                        snap = await _preview_with_fallback(session_id, preview_range, sheet_name)
                        yield _sse({"type": "preview", "data": snap})

            tg.start_soon(produce)
            async for chunk in consume():
                yield chunk

        # final download link
        yield _sse({"type": "done", "download_url": f"/files/{session_id}/{filename}"})

    return StreamingResponse(event_gen(), media_type="text/event-stream")


@app.get("/chat/stream")
async def chat_stream(
    prompt: str,
    chat_id: Optional[str] = None,
    preview_range: Optional[str] = None,
    sheet_name: Optional[str] = None,
    use_ai: Optional[bool] = None,
):
    # Reuse session across messages in a chat to keep the same workbook
    if chat_id and chat_id in CHAT_SESSIONS:
        session_id = CHAT_SESSIONS[chat_id]
        is_new_chat = False
    elif chat_id and chat_id not in CHAT_SESSIONS and _is_download_request(prompt):
        async def event_gen() -> AsyncGenerator[bytes, None]:
            yield _sse({"type": "chat", "chat_id": chat_id})
            yield _sse({"type": "done", "message": "No active session. Send a prompt first."})
        return StreamingResponse(event_gen(), media_type="text/event-stream")
    else:
        session_id = uuid4().hex
        chat_id = chat_id or uuid4().hex
        CHAT_SESSIONS[chat_id] = session_id
        is_new_chat = True

    use_ai_final = _should_use_ai(use_ai)
    planned_actions = plan_actions_ai(prompt, session_id) if use_ai_final else plan_actions(prompt, session_id)
    if not is_new_chat and _is_download_request(prompt):
        filename_hint = _extract_filename_from_prompt(prompt)
        planned_actions = [{"action": "save_file", "payload": {"session_id": session_id, "filename": filename_hint or "generated.xlsx"}}]
    filename = _extract_save_filename(planned_actions)

    # If the session already exists, avoid recreating the workbook
    if not is_new_chat:
        planned_actions = [step for step in planned_actions if step.get("action") != "create_file"]

    async def event_gen() -> AsyncGenerator[bytes, None]:
        yield _sse({"type": "chat", "chat_id": chat_id})
        yield _sse({"type": "session", "session_id": session_id})
        yield _sse({"type": "plan", "plan": planned_actions, "use_ai": use_ai_final})

        def runner():
            for item in execute_plan_yield(planned_actions):
                yield item
        async with anyio.create_task_group() as tg:
            send_channel, receive_channel = anyio.create_memory_object_stream(10)

            async def produce():
                try:
                    with anyio.move_on_after(None):
                        for item in runner():
                            await send_channel.send(item)
                finally:
                    await send_channel.aclose()

            async def consume():
                async with receive_channel:
                    async for item in receive_channel:
                        yield _sse({"type": "step", "data": item})
                        snap = await _preview_with_fallback(session_id, preview_range, sheet_name)
                        yield _sse({"type": "preview", "data": snap})

            tg.start_soon(produce)
            async for chunk in consume():
                yield chunk

        if any(step.get("action") == "save_file" for step in planned_actions):
            yield _sse({"type": "done", "download_url": f"/files/{session_id}/{filename}"})
        else:
            yield _sse({"type": "done", "message": "Saved state updated. Ask to download when ready."})

    return StreamingResponse(event_gen(), media_type="text/event-stream")


@app.get("/files/{session_id}/{filename}")
async def download_file(session_id: str, filename: str, http_request: Request) -> FileResponse:
    if Path(session_id).name != session_id:
        raise HTTPException(status_code=400, detail="Invalid session id")
    if Path(filename).name != filename:
        raise HTTPException(status_code=400, detail="Invalid filename")
    if not filename.lower().endswith(".xlsx"):
        raise HTTPException(status_code=400, detail="Invalid filename")
    file_path = Path(settings.OUTPUT_DIR) / session_id / filename
    if not file_path.exists():
        raise HTTPException(status_code=404, detail="File not found")
    return FileResponse(file_path, filename=filename, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
