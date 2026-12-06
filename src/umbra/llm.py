"""Minimal Ollama client over HTTP on localhost. No third-party dependency, no other hosts."""

from __future__ import annotations

import json
import os
import urllib.error
import urllib.request
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable
from urllib.parse import urlparse

import yaml

from .db import data_dir

LOCAL_HOSTS = {"localhost", "127.0.0.1", "::1"}


class LLMError(Exception):
    pass


@dataclass
class Config:
    model: str | None = None
    host: str = "http://localhost:11434"
    temperature: float = 0.2
    think: bool = False          # thinking is slow on small models and not needed here
    mode: str = "tools"          # "tools" or "stuffed" (prompt-stuffing for weak tool callers)
    max_tool_rounds: int = 6
    timeout: int = 300
    extra: dict = field(default_factory=dict)


def load_config(path: str | Path | None = None) -> Config:
    """~/.umbra/config.yaml (all keys optional), then UMBRA_MODEL / UMBRA_OLLAMA_HOST overrides."""
    p = Path(path) if path else data_dir() / "config.yaml"
    raw = {}
    if p.exists():
        raw = yaml.safe_load(p.read_text()) or {}
    known = {k: raw[k] for k in Config.__dataclass_fields__ if k in raw and k != "extra"}
    cfg = Config(**known, extra={k: v for k, v in raw.items() if k not in known})
    cfg.model = os.environ.get("UMBRA_MODEL", cfg.model)
    cfg.host = os.environ.get("UMBRA_OLLAMA_HOST", cfg.host).rstrip("/")
    if cfg.mode not in ("tools", "stuffed"):
        raise LLMError("config 'mode' must be 'tools' or 'stuffed'")
    return cfg


class Ollama:
    def __init__(self, cfg: Config):
        host = urlparse(cfg.host).hostname
        if host not in LOCAL_HOSTS:
            raise LLMError(f"Refusing to use Ollama at {cfg.host}: umbra only talks to a model on this "
                           "machine (localhost), so your data never leaves it.")
        self.cfg = cfg

    def _post(self, path: str, body: dict) -> dict:
        req = urllib.request.Request(self.cfg.host + path, data=json.dumps(body).encode(),
                                     headers={"Content-Type": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=self.cfg.timeout) as r:
                return json.loads(r.read())
        except urllib.error.HTTPError as e:
            raise LLMError(f"Ollama {path} failed: {e.code} {e.read().decode(errors='replace')[:300]}")
        except (urllib.error.URLError, ConnectionError, TimeoutError) as e:
            raise LLMError(f"Can't reach Ollama at {self.cfg.host} ({e}). Is it running? Try 'ollama serve'.")

    def _get(self, path: str) -> dict:
        try:
            with urllib.request.urlopen(self.cfg.host + path, timeout=10) as r:
                return json.loads(r.read())
        except (urllib.error.URLError, ConnectionError, TimeoutError) as e:
            raise LLMError(f"Can't reach Ollama at {self.cfg.host} ({e}). Is it running? Try 'ollama serve'.")

    def models(self) -> list[str]:
        return [m["name"] for m in self._get("/api/tags").get("models", [])]

    def capabilities(self, model: str) -> list[str]:
        return self._post("/api/show", {"model": model}).get("capabilities", [])

    def resolve_model(self) -> str:
        installed = self.models()
        if not installed:
            raise LLMError("No Ollama models installed. Install one, e.g. 'ollama pull gemma3:4b'.")
        if self.cfg.model:
            if self.cfg.model not in installed and f"{self.cfg.model}:latest" not in installed:
                raise LLMError(f"Model {self.cfg.model!r} is not installed. Installed: {', '.join(installed)}")
            return self.cfg.model
        return installed[0]

    def chat(self, model: str, messages: list[dict], tools: list[dict] | None = None,
             on_token: Callable[[str], None] | None = None, format: dict | None = None,
             options: dict | None = None) -> dict:
        """One assistant message. With on_token, the reply is streamed and each piece of
        text is passed to on_token as it arrives; tool calls are collected along the way.
        `format` is a JSON schema the reply must follow; `options` override model options."""
        body = {"model": model, "messages": messages, "stream": on_token is not None,
                "options": {"temperature": self.cfg.temperature, **(options or {})}, "think": self.cfg.think}
        if tools:
            body["tools"] = tools
        if format:
            body["format"] = format
        if on_token is None:
            res = self._post("/api/chat", body)
            msg = res.get("message", {})
            if "num_ctx" in (options or {}) and res.get("prompt_eval_count", 0) >= options["num_ctx"] - 16:
                raise LLMError(f"The prompt filled the model's whole context window ({options['num_ctx']} "
                               "tokens), so part of it was cut off.")
            return msg

        req = urllib.request.Request(self.cfg.host + "/api/chat", data=json.dumps(body).encode(),
                                     headers={"Content-Type": "application/json"})
        content, tool_calls = [], []
        try:
            with urllib.request.urlopen(req, timeout=self.cfg.timeout) as r:
                for line in r:  # newline-delimited JSON chunks
                    if not line.strip():
                        continue
                    chunk = json.loads(line)
                    if "error" in chunk:
                        raise LLMError(f"Ollama: {chunk['error']}")
                    msg = chunk.get("message", {})
                    if msg.get("content"):
                        content.append(msg["content"])
                        on_token(msg["content"])
                    tool_calls.extend(msg.get("tool_calls") or [])
                    if chunk.get("done"):
                        break
        except urllib.error.HTTPError as e:
            raise LLMError(f"Ollama /api/chat failed: {e.code} {e.read().decode(errors='replace')[:300]}")
        except (urllib.error.URLError, ConnectionError, TimeoutError) as e:
            raise LLMError(f"Can't reach Ollama at {self.cfg.host} ({e}). Is it running? Try 'ollama serve'.")
        out = {"role": "assistant", "content": "".join(content)}
        if tool_calls:
            out["tool_calls"] = tool_calls
        return out
