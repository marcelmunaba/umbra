from umbra.assistant import Assistant
from umbra.evals import has_number
from umbra.llm import Config, LLMError, Ollama
from umbra.samples import LAST, total_eur

import pytest


class FakeOllama:
    """Asks for get_total once, then answers with whatever the tool returned."""

    def resolve_model(self):
        return "fake"

    def chat(self, model, messages, tools=None, on_token=None):
        last = messages[-1]
        if last["role"] == "user":
            return {"content": "", "tool_calls": [{"function": {"name": "get_total", "arguments": {}}}]}
        return {"content": f"Tool said: {last['content']}"}


def test_tool_loop_runs_the_tool_and_reports_it(conn):
    ans = Assistant(conn, Config(), FakeOllama()).ask("What is my portfolio worth?")
    assert [c.name for c in ans.calls] == ["get_total"]
    assert ans.calls[0].label() == f"get_total() → {LAST}"
    assert has_number(ans.text, total_eur(LAST))


def test_refuses_non_local_ollama():
    with pytest.raises(LLMError, match="only talks to a model on this machine"):
        Ollama(Config(host="http://example.com:11434"))
