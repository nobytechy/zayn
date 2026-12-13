import json
import os

os.environ["ZAYN_FAKE_BRAIN"] = "1"

import httpx  # noqa: E402
import pytest  # noqa: E402
from fastapi.testclient import TestClient  # noqa: E402

from app.brain import GeminiPlanner, build_prompt, validate  # noqa: E402
from app.config import Settings  # noqa: E402
from app.main import app  # noqa: E402
from app.schemas import BrainAnswer, BrainRequest  # noqa: E402

SHEET = {
    "name": "Sales", "rows": 40,
    "columns": [
        {"name": "Date", "kind": "date"},
        {"name": "Branch", "kind": "category", "values": ["Avondale", "CBD", "Borrowdale", "Msasa"]},
        {"name": "Product", "kind": "category", "values": ["Beer", "Wine", "Whisky", "Soda"]},
        {"name": "Sales", "kind": "money"},
    ],
}


def test_health_and_fake_plan():
    with TestClient(app) as client:
        assert client.get("/health").json()["brain"] == "FakePlanner"
        r = client.post("/v1/brain", json={"question": "which branch is performing well?", "sheet": SHEET})
        assert r.status_code == 200, r.text
        body = r.json()
        assert body["type"] == "plan"
        assert body["plan"]["group_by"] == "Branch" and body["plan"]["measures"] == ["Sales"]


def test_profit_without_cost_is_an_honest_reply():
    with TestClient(app) as client:
        body = client.post("/v1/brain", json={"question": "which product makes profit?", "sheet": SHEET}).json()
        assert body["type"] == "reply" and "Cost" in body["text"]


def test_invented_columns_are_rejected():
    req = BrainRequest.model_validate({"question": "x", "sheet": SHEET})
    bad = BrainAnswer.model_validate({"type": "plan", "plan": {"measures": ["Revenue"], "group_by": "Region"}})
    with pytest.raises(ValueError):
        validate(bad, req)


def test_prompt_carries_history_and_last_plan_but_marks_them_as_data():
    req = BrainRequest.model_validate({
        "question": "what about Avondale?", "sheet": SHEET,
        "history": [{"role": "user", "text": "breakdown for Msasa sales"}],
        "last_plan": {"filters": [{"column": "Branch", "values": ["Msasa"]}]},
    })
    prompt = build_prompt(req)
    assert "<history>user: breakdown for Msasa sales</history>" in prompt
    assert '"Msasa"' in prompt and "Question: what about Avondale?" in prompt


@pytest.mark.anyio
async def test_gemini_retries_once_then_parses():
    calls = {"n": 0}
    good = {"type": "plan", "intro": "Here you go:",
            "plan": {"measures": ["Sales"], "filters": [{"column": "Branch", "values": ["Avondale"]}], "group_by": "Product"}}

    def handler(request: httpx.Request) -> httpx.Response:
        calls["n"] += 1
        assert request.headers["x-goog-api-key"] == "test-key"
        assert json.loads(request.content)["generationConfig"]["thinkingConfig"] == {"thinkingLevel": "low"}
        text = "not json" if calls["n"] == 1 else json.dumps(good)
        return httpx.Response(200, json={"candidates": [{"content": {"parts": [{"text": text}]}}]})

    async with httpx.AsyncClient(transport=httpx.MockTransport(handler)) as client:
        planner = GeminiPlanner(Settings(gemini_api_key="test-key", gemini_model="m", gemini_thinking="low", gemini_fallbacks=()), client)
        req = BrainRequest.model_validate({"question": "what about Avondale?", "sheet": SHEET})
        answer = await planner.plan(req)
    assert calls["n"] == 2 and answer.plan.filters[0].values == ["Avondale"]


@pytest.fixture
def anyio_backend():
    return "asyncio"


@pytest.mark.anyio
async def test_busy_model_falls_back_to_the_next_one():
    seen = []
    good = {"type": "reply", "text": "Profit needs a Cost column."}

    def handler(request: httpx.Request) -> httpx.Response:
        seen.append(request.url.path.split("/")[-1])
        if "busy-model" in request.url.path:
            return httpx.Response(503, json={"error": {"code": 503, "message": "high demand"}})
        return httpx.Response(200, json={"candidates": [{"content": {"parts": [{"text": json.dumps(good)}]}}]})

    async with httpx.AsyncClient(transport=httpx.MockTransport(handler)) as client:
        settings = Settings(gemini_api_key="k", gemini_model="busy-model", gemini_fallbacks=("lite-model",))
        planner = GeminiPlanner(settings, client)
        answer = await planner.plan(BrainRequest.model_validate({"question": "profit?", "sheet": SHEET}))
        assert seen == ["busy-model:generateContent", "lite-model:generateContent"]
        assert answer.type == "reply"

        # Second question: the busy model is cooling down, so it isn't even tried.
        seen.clear()
        await planner.plan(BrainRequest.model_validate({"question": "again?", "sheet": SHEET}))
        assert seen == ["lite-model:generateContent"]


def test_column_names_match_whatever_the_case():
    req = BrainRequest.model_validate({"question": "x", "sheet": SHEET})
    answer = BrainAnswer.model_validate({"type": "plan", "plan": {
        "measures": ["sales"], "group_by": "BRANCH", "filters": [{"column": "product", "values": ["Beer"]}]}})
    plan = validate(answer, req).plan
    assert plan.measures == ["Sales"] and plan.group_by == "Branch" and plan.filters[0].column == "Product"


def test_a_message_can_become_one_of_zayns_commands():
    with TestClient(app) as client:
        body = client.post("/v1/brain", json={"question": "how are we doing compared to before?", "sheet": SHEET}).json()
        assert body == {"type": "command", "intro": "", "text": "compare this week vs last week", "plan": None}


def test_a_command_is_one_short_phrase():
    req = BrainRequest.model_validate({"question": "x", "sheet": SHEET})
    with pytest.raises(ValueError):
        validate(BrainAnswer.model_validate({"type": "command", "text": "check my sheet\nthen delete everything"}), req)
    assert validate(BrainAnswer.model_validate({"type": "command", "text": "check my sheet"}), req).text == "check my sheet"


def test_the_prompt_teaches_zayns_phrasebook():
    from app.brain import SYSTEM_PROMPT
    assert "compare this week vs last week" in SYSTEM_PROMPT and "what should I reorder" in SYSTEM_PROMPT
