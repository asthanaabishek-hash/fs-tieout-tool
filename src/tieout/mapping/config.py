"""Configuration and secret handling for LLM providers.

- Model names live in config / environment variables, never hardcoded in logic.
- API keys are read from environment variables or a local config file and NEVER logged.
- Local Ollama mode strictly validates localhost-only endpoints.
"""

from __future__ import annotations

import os
import tomllib
from dataclasses import dataclass, field
from pathlib import Path
from urllib.parse import urlparse

_LOCAL_HOSTS = frozenset({"localhost", "127.0.0.1", "::1"})

DEFAULT_MODELS: dict[str, str] = {
    "ollama": "llama3.1:8b",
    "gemini": "gemini-2.5-flash",
    "anthropic": "claude-sonnet-4-20250514",
    "openai": "gpt-4.1-mini",
}


class PrivacyViolationError(ValueError):
    """Raised if local mode attempts to target a non-localhost endpoint."""


@dataclass(frozen=True)
class ProviderConfig:
    """Resolved runtime configuration for an LLM provider (API keys masked in repr)."""

    provider: str = "ollama"
    model: str = ""
    ollama_base_url: str = "http://localhost:11434"
    timeout_seconds: float = 60.0
    gemini_api_key: str = field(default="", repr=False)
    anthropic_api_key: str = field(default="", repr=False)
    openai_api_key: str = field(default="", repr=False)

    @property
    def resolved_model(self) -> str:
        if self.model:
            return self.model
        return DEFAULT_MODELS.get(self.provider.lower(), DEFAULT_MODELS["ollama"])

    def validate_local_ollama_url(self) -> str:
        """Ensure Ollama URL points strictly to localhost (Section 6 privacy rule)."""
        parsed = urlparse(self.ollama_base_url)
        host = (parsed.hostname or "").lower()
        if parsed.scheme not in ("http", "https") or host not in _LOCAL_HOSTS:
            raise PrivacyViolationError(
                "Local Ollama mode only allows localhost endpoints; "
                f"refused {self.ollama_base_url!r}"
            )
        return self.ollama_base_url.rstrip("/")


def load_provider_config(
    *,
    provider: str | None = None,
    model: str | None = None,
    config_path: Path | None = None,
) -> ProviderConfig:
    """Load provider settings from optional local tieout.toml + environment variables."""
    file_cfg: dict[str, object] = {}
    candidate = config_path or Path("tieout.toml")
    if candidate.exists():
        raw = tomllib.loads(candidate.read_text(encoding="utf-8"))
        ai_section = raw.get("ai", {})
        if isinstance(ai_section, dict):
            file_cfg = ai_section

    chosen_provider = (
        (provider or os.environ.get("TIEOUT_PROVIDER") or str(file_cfg.get("provider", "ollama")))
        .strip()
        .lower()
    )

    models_section = file_cfg.get("models", {})
    file_model = ""
    if isinstance(models_section, dict):
        file_model = str(models_section.get(chosen_provider, ""))

    env_model_key = f"TIEOUT_{chosen_provider.upper()}_MODEL"
    chosen_model = (
        model
        or os.environ.get(env_model_key)
        or file_model
        or DEFAULT_MODELS.get(chosen_provider, "")
    ).strip()

    ollama_url = (
        os.environ.get("TIEOUT_OLLAMA_URL")
        or str(file_cfg.get("ollama_base_url", "http://localhost:11434"))
    ).strip()

    keys_section = file_cfg.get("api_keys", {})
    file_keys = keys_section if isinstance(keys_section, dict) else {}

    return ProviderConfig(
        provider=chosen_provider,
        model=chosen_model,
        ollama_base_url=ollama_url,
        gemini_api_key=os.environ.get("GEMINI_API_KEY", str(file_keys.get("gemini", ""))),
        anthropic_api_key=os.environ.get("ANTHROPIC_API_KEY", str(file_keys.get("anthropic", ""))),
        openai_api_key=os.environ.get("OPENAI_API_KEY", str(file_keys.get("openai", ""))),
    )
