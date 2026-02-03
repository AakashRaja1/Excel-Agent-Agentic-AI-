from __future__ import annotations

from pathlib import Path
from typing import List, Optional

from pydantic_settings import BaseSettings

try:
    # Best-effort load of workspace-level .env (two levels up from config/)
    from dotenv import load_dotenv  # type: ignore

    load_dotenv(Path(__file__).resolve().parents[2] / ".env")
except Exception:
    # If python-dotenv is not installed, skip; env vars can still be provided by the shell
    pass


class Settings(BaseSettings):
    MCP_BASE_URL: str = "http://127.0.0.1:8001"
    OUTPUT_DIR: Path = Path(__file__).resolve().parents[1] / "output"

    # LLM settings (Groq)
    LLM_PROVIDER: str = "groq"
    GROQ_API_KEY: Optional[str] = None
    LLM_MODEL: str = "llama3-70b-8192"

    def mcp_base_urls(self) -> List[str]:
        urls = [self.MCP_BASE_URL]
        for candidate in ("http://127.0.0.1:8001", "http://localhost:8001"):
            if candidate not in urls:
                urls.append(candidate)
        return urls


settings = Settings()
