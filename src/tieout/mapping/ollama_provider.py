"""Local Ollama LLM provider (default runtime — localhost only, zero external network calls)."""

from __future__ import annotations

import httpx

from tieout.mapping.config import ProviderConfig
from tieout.mapping.prompts import SANITIZED_RETRY_GUIDANCE, SYSTEM_PROMPT, build_user_prompt
from tieout.mapping.validation import MappingValidationError, validate_mapping_response
from tieout.model import MappingContext, MappingResponse, MappingTaskType


class ProviderConnectionError(RuntimeError):
    """Raised when an LLM provider endpoint cannot be reached."""


class OllamaProvider:
    """LLMProvider communicating exclusively with a local Ollama server."""

    def __init__(
        self,
        config: ProviderConfig | None = None,
        *,
        client: httpx.Client | None = None,
    ) -> None:
        self._config = config or ProviderConfig(provider="ollama")
        self._base_url = self._config.validate_local_ollama_url()
        self._client = client

    @property
    def provider_name(self) -> str:
        return "ollama"

    @property
    def model_name(self) -> str:
        return self._config.resolved_model

    @property
    def is_local(self) -> bool:
        return True

    def map(self, task: MappingTaskType, context: MappingContext) -> MappingResponse:
        """Send number-free MappingContext to local Ollama, validating strictly with 1 retry."""
        user_prompt = build_user_prompt(context)
        last_error: Exception | None = None

        for attempt in range(2):
            prompt_text = (
                user_prompt if attempt == 0 else f"{user_prompt}\n\n{SANITIZED_RETRY_GUIDANCE}"
            )

            try:
                raw_content = self._chat(SYSTEM_PROMPT, prompt_text)
                return validate_mapping_response(raw_content, context)
            except MappingValidationError as exc:
                last_error = exc

        raise MappingValidationError(
            f"Ollama failed strict mapping validation after retry: {last_error}"
        )

    def _chat(self, system_prompt: str, user_prompt: str) -> str:
        # Re-verify localhost invariant before every single HTTP call
        base = self._config.validate_local_ollama_url()
        url = f"{base}/api/chat"
        body = {
            "model": self.model_name,
            "stream": False,
            "format": "json",
            "options": {"temperature": 0},
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_prompt},
            ],
        }
        try:
            if self._client is not None:
                resp = self._client.post(url, json=body, timeout=self._config.timeout_seconds)
            else:
                # trust_env=False guarantees HTTP_PROXY / HTTPS_PROXY env vars can NEVER
                # route localhost Ollama traffic off the machine (Section 6).
                with httpx.Client(
                    timeout=self._config.timeout_seconds,
                    trust_env=False,
                ) as client:
                    resp = client.post(url, json=body)
            resp.raise_for_status()
        except (httpx.ConnectError, httpx.TimeoutException) as exc:
            raise ProviderConnectionError(
                f"Could not connect to local Ollama at {base}. "
                "Ensure Ollama is running (`ollama serve`) or select another provider."
            ) from exc
        except httpx.HTTPStatusError as exc:
            raise ProviderConnectionError(
                f"Local Ollama returned HTTP {exc.response.status_code} for model "
                f"{self.model_name!r}. Confirm it is pulled (`ollama pull {self.model_name}`)."
            ) from exc
        except httpx.HTTPError as exc:
            raise ProviderConnectionError(
                f"Local Ollama request failed ({type(exc).__name__})."
            ) from exc

        try:
            data = resp.json()
        except ValueError as exc:
            raise MappingValidationError("Local Ollama returned non-JSON HTTP response.") from exc
        if not isinstance(data, dict):
            raise MappingValidationError("Local Ollama returned non-object JSON payload.")
        message = data.get("message", {})
        if isinstance(message, dict) and "content" in message:
            return str(message["content"])
        if "response" in data:
            return str(data["response"])
        raise MappingValidationError(f"Unexpected Ollama response payload keys: {list(data)}")
