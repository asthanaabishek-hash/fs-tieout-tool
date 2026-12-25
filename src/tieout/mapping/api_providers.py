"""Cloud API LLM providers (Gemini, Anthropic, OpenAI) with strict ID-only validation.

These providers send ONLY number-free MappingContext prompts (IDs/labels) to the
configured external API. API keys are never logged, never included in repr(), and
never embedded in URLs.
"""

from __future__ import annotations

from typing import Any
from urllib.parse import quote

import httpx

from tieout.mapping.config import ProviderConfig
from tieout.mapping.ollama_provider import ProviderConnectionError
from tieout.mapping.orchestrator import register_provider
from tieout.mapping.prompts import SANITIZED_RETRY_GUIDANCE, SYSTEM_PROMPT, build_user_prompt
from tieout.mapping.validation import MappingValidationError, validate_mapping_response
from tieout.model import MappingContext, MappingResponse, MappingTaskType

_GEMINI_ENDPOINT = "https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
_ANTHROPIC_ENDPOINT = "https://api.anthropic.com/v1/messages"
_OPENAI_ENDPOINT = "https://api.openai.com/v1/chat/completions"
_ANTHROPIC_VERSION = "2023-06-01"


class _BaseAPIProvider:
    """Shared base for external API providers with strict validation + one retry."""

    _provider: str
    _api_key_field: str

    def __init__(
        self,
        config: ProviderConfig,
        *,
        client: httpx.Client | None = None,
    ) -> None:
        self._config = config
        self._client = client
        api_key = self._read_api_key(config)
        if not api_key:
            raise ValueError(
                f"Missing API key for provider {self.provider_name!r}. "
                f"Set {self._api_key_env_name()} or configure tieout.toml [ai.api_keys]."
            )
        # Stored privately; never exposed via repr or error messages.
        self._api_key = api_key

    @property
    def provider_name(self) -> str:
        return self._provider

    @property
    def model_name(self) -> str:
        return self._config.resolved_model

    @property
    def is_local(self) -> bool:
        return False

    def __repr__(self) -> str:
        return (
            f"{self.__class__.__name__}(provider={self.provider_name!r}, "
            f"model={self.model_name!r}, is_local={self.is_local})"
        )

    def _read_api_key(self, config: ProviderConfig) -> str:
        return str(getattr(config, self._api_key_field, "") or "").strip()

    def _api_key_env_name(self) -> str:
        names = {
            "gemini": "GEMINI_API_KEY",
            "anthropic": "ANTHROPIC_API_KEY",
            "openai": "OPENAI_API_KEY",
        }
        return names.get(self.provider_name, f"{self.provider_name.upper()}_API_KEY")

    def map(self, task: MappingTaskType, context: MappingContext) -> MappingResponse:
        """Send number-free context to the provider, validate strictly, retry once on failure."""
        user_prompt = build_user_prompt(context)
        last_error: Exception | None = None

        for attempt in range(2):
            prompt_text = user_prompt
            if attempt == 1 and last_error is not None:
                prompt_text = f"{user_prompt}\n\n{SANITIZED_RETRY_GUIDANCE}"

            raw_content = self._complete(system_prompt=SYSTEM_PROMPT, user_prompt=prompt_text)
            try:
                return validate_mapping_response(raw_content, context)
            except MappingValidationError as exc:
                last_error = exc

        raise MappingValidationError(
            f"{self.provider_name} failed strict mapping validation after retry: {last_error}"
        )

    def _complete(self, *, system_prompt: str, user_prompt: str) -> str:
        raise NotImplementedError

    def _post_json(
        self,
        url: str,
        *,
        headers: dict[str, str],
        body: dict[str, Any],
    ) -> dict[str, Any]:
        try:
            if self._client is not None:
                response = self._client.post(
                    url,
                    headers=headers,
                    json=body,
                    timeout=self._config.timeout_seconds,
                )
            else:
                with httpx.Client(timeout=self._config.timeout_seconds) as client:
                    response = client.post(url, headers=headers, json=body)
            response.raise_for_status()
        except (httpx.ConnectError, httpx.TimeoutException) as exc:
            raise ProviderConnectionError(
                f"Could not reach {self.provider_name} API endpoint. "
                "Check network connectivity and API configuration."
            ) from exc
        except httpx.HTTPStatusError as exc:
            raise ProviderConnectionError(
                f"{self.provider_name} API returned HTTP {exc.response.status_code} "
                f"for model {self.model_name!r}."
            ) from exc
        except httpx.HTTPError as exc:
            raise ProviderConnectionError(
                f"{self.provider_name} API request failed ({type(exc).__name__})."
            ) from exc
        try:
            data = response.json()
        except ValueError as exc:
            raise ProviderConnectionError(
                f"{self.provider_name} API returned non-JSON HTTP response."
            ) from exc
        if not isinstance(data, dict):
            raise MappingValidationError(
                f"{self.provider_name} returned a non-object JSON payload."
            )
        return data


class GeminiProvider(_BaseAPIProvider):
    """Google Gemini provider (external API, ID-only mapping context)."""

    _provider = "gemini"
    _api_key_field = "gemini_api_key"

    def _complete(self, *, system_prompt: str, user_prompt: str) -> str:
        raw_model = self.model_name.strip()
        if raw_model.lower().startswith("models/"):
            raw_model = raw_model[7:]
        encoded_model = quote(raw_model, safe="")
        url = _GEMINI_ENDPOINT.format(model=encoded_model)
        headers = {
            "x-goog-api-key": self._api_key,
            "Content-Type": "application/json",
        }
        body: dict[str, Any] = {
            "system_instruction": {"parts": [{"text": system_prompt}]},
            "contents": [{"role": "user", "parts": [{"text": user_prompt}]}],
            "generationConfig": {"temperature": 0, "responseMimeType": "application/json"},
        }
        data = self._post_json(url, headers=headers, body=body)
        return _extract_gemini_text(data)


class AnthropicProvider(_BaseAPIProvider):
    """Anthropic Messages API provider (external API, ID-only mapping context)."""

    _provider = "anthropic"
    _api_key_field = "anthropic_api_key"

    def _complete(self, *, system_prompt: str, user_prompt: str) -> str:
        headers = {
            "x-api-key": self._api_key,
            "anthropic-version": _ANTHROPIC_VERSION,
            "content-type": "application/json",
        }
        body: dict[str, Any] = {
            "model": self.model_name,
            "max_tokens": 4096,
            "temperature": 0,
            "system": system_prompt,
            "messages": [{"role": "user", "content": user_prompt}],
        }
        data = self._post_json(_ANTHROPIC_ENDPOINT, headers=headers, body=body)
        return _extract_anthropic_text(data)


class OpenAIProvider(_BaseAPIProvider):
    """OpenAI Chat Completions provider (external API, ID-only mapping context)."""

    _provider = "openai"
    _api_key_field = "openai_api_key"

    def _complete(self, *, system_prompt: str, user_prompt: str) -> str:
        headers = {
            "Authorization": f"Bearer {self._api_key}",
            "Content-Type": "application/json",
        }
        body: dict[str, Any] = {
            "model": self.model_name,
            "temperature": 0,
            "response_format": {"type": "json_object"},
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_prompt},
            ],
        }
        data = self._post_json(_OPENAI_ENDPOINT, headers=headers, body=body)
        return _extract_openai_text(data)


def _extract_gemini_text(data: dict[str, Any]) -> str:
    candidates = data.get("candidates")
    if not isinstance(candidates, list) or not candidates:
        raise MappingValidationError("Gemini response missing candidates.")
    first = candidates[0]
    if not isinstance(first, dict):
        raise MappingValidationError("Gemini response candidate is malformed.")
    content = first.get("content")
    if not isinstance(content, dict):
        raise MappingValidationError("Gemini response missing content.")
    parts = content.get("parts")
    if not isinstance(parts, list) or not parts:
        raise MappingValidationError("Gemini response missing content parts.")
    texts: list[str] = []
    for part in parts:
        if isinstance(part, dict) and "text" in part:
            texts.append(str(part["text"]))
    if not texts:
        raise MappingValidationError("Gemini response contained no text parts.")
    return "\n".join(texts)


def _extract_anthropic_text(data: dict[str, Any]) -> str:
    content = data.get("content")
    if not isinstance(content, list) or not content:
        raise MappingValidationError("Anthropic response missing content.")
    texts: list[str] = []
    for block in content:
        if isinstance(block, dict) and block.get("type") == "text" and "text" in block:
            texts.append(str(block["text"]))
    if not texts:
        raise MappingValidationError("Anthropic response contained no text blocks.")
    return "\n".join(texts)


def _extract_openai_text(data: dict[str, Any]) -> str:
    choices = data.get("choices")
    if not isinstance(choices, list) or not choices:
        raise MappingValidationError("OpenAI response missing choices.")
    first = choices[0]
    if not isinstance(first, dict):
        raise MappingValidationError("OpenAI response choice is malformed.")
    message = first.get("message")
    if not isinstance(message, dict) or "content" not in message:
        raise MappingValidationError("OpenAI response missing message content.")
    content = message["content"]
    if content is None:
        raise MappingValidationError("OpenAI response content was null.")
    return str(content)


def register_api_providers() -> None:
    """Register Gemini/Anthropic/OpenAI providers in the orchestrator registry."""
    register_provider("gemini", lambda cfg: GeminiProvider(cfg))
    register_provider("anthropic", lambda cfg: AnthropicProvider(cfg))
    register_provider("openai", lambda cfg: OpenAIProvider(cfg))


__all__ = [
    "AnthropicProvider",
    "GeminiProvider",
    "OpenAIProvider",
    "register_api_providers",
]
