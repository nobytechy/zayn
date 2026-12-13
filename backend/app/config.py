"""Settings come from environment variables, never from code or the add-in.

GEMINI_API_KEY   your key (set once with:  setx GEMINI_API_KEY "...")
GEMINI_MODEL     optional, defaults below; any Gemini model your key can use
GEMINI_THINKING  optional thinking level: low (default), medium, high; minimal on Flash-Lite
ZAYN_FAKE_BRAIN  "1" to answer with a fake planner (no key needed, for testing)
"""
from __future__ import annotations

import os
from dataclasses import dataclass, field


@dataclass(frozen=True)
class Settings:
    gemini_api_key: str = field(default_factory=lambda: os.environ.get("GEMINI_API_KEY", ""))
    gemini_model: str = field(default_factory=lambda: os.environ.get("GEMINI_MODEL", "gemini-3.8-flash"))
    # How much the model "thinks" before answering. Our planning task is simple, so think little:
    # much faster. Gemini 3.8 Flash accepts low/medium/high (default medium; "minimal" is an error
    # on 3.8). Flash-Lite models accept "minimal". Empty = the model's own default.
    gemini_thinking: str = field(default_factory=lambda: os.environ.get("GEMINI_THINKING", "low"))
    fake_brain: bool = field(default_factory=lambda: os.environ.get("ZAYN_FAKE_BRAIN", "") == "1")
    timeout_s: float = 20.0          # per Gemini attempt; 2 attempts max. The add-in waits 60 s.
    max_request_bytes: int = 200_000
