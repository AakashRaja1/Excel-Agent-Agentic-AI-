from __future__ import annotations

from typing import Any, Dict, Generator, Iterable, List

import httpx

from config.settings import settings


class MCPExecutionError(RuntimeError):
    pass


def _post_with_fallback(step: Dict[str, Any]) -> Dict[str, Any]:
    last_error: Exception | None = None
    for base_url in settings.mcp_base_urls():
        try:
            with httpx.Client(base_url=base_url, timeout=30.0) as client:
                response = client.post("/execute", json=step)
            if response.status_code != 200:
                raise MCPExecutionError(f"MCP error {response.status_code}: {response.text}")
            return response.json()
        except (httpx.ConnectError, httpx.ConnectTimeout) as exc:
            last_error = exc
            continue
    raise MCPExecutionError(f"MCP connection failed: {last_error}")


def execute_plan(actions: Iterable[Dict[str, Any]]) -> List[Dict[str, Any]]:
    results: List[Dict[str, Any]] = []
    for step in actions:
        results.append(_post_with_fallback(step))
    return results


def execute_plan_yield(actions: Iterable[Dict[str, Any]]) -> Generator[Dict[str, Any], None, None]:
    for step in actions:
        yield {"action_input": step, "result": _post_with_fallback(step)}
