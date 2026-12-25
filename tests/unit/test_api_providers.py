"""Unit tests for Gemini/Anthropic/OpenAI mapping providers (mocked HTTP only)."""

from __future__ import annotations

import json

import httpx
import pytest

from tieout.mapping.api_providers import (
    AnthropicProvider,
    GeminiProvider,
    OpenAIProvider,
    register_api_providers,
)
from tieout.mapping.config import ProviderConfig
from tieout.mapping.ollama_provider import ProviderConnectionError
from tieout.mapping.orchestrator import create_provider
from tieout.mapping.validation import MappingValidationError
from tieout.model import (
    LLMProvider,
    MappingContext,
    MappingItemSummary,
    MappingResponse,
    MappingTaskType,
)


def _context() -> MappingContext:
    return MappingContext(
        task=MappingTaskType.NOTE_TO_FACE,
        source_items=[
            MappingItemSummary(id="fig_note_1", label="PP&E Note Total", context="Note 5"),
        ],
        target_items=[
            MappingItemSummary(
                id="fig_face_1",
                label="Property, Plant and Equipment",
                context="BS",
            ),
        ],
        allowed_ids=["fig_note_1", "fig_face_1"],
    )


def _valid_mapping_json() -> str:
    return json.dumps(
        {
            "mappings": [
                {
                    "from_ids": ["fig_note_1"],
                    "to_ids": ["fig_face_1"],
                    "relation": "note_to_face",
                    "confidence": 0.98,
                    "rationale": "Same line item label and context.",
                    "signs": {},
                }
            ]
        }
    )


def _bad_number_json() -> str:
    # Violates no-numbers rule (amount appears in rationale).
    return json.dumps(
        {
            "mappings": [
                {
                    "from_ids": ["fig_note_1"],
                    "to_ids": ["fig_face_1"],
                    "relation": "note_to_face",
                    "confidence": 0.98,
                    "rationale": "Matches 12345 amount.",
                    "signs": {},
                }
            ]
        }
    )


def _mock_client(handler):  # type: ignore[no-untyped-def]
    return httpx.Client(transport=httpx.MockTransport(handler))


def _gemini_response(text: str) -> dict[str, object]:
    return {"candidates": [{"content": {"parts": [{"text": text}]}}]}


def _anthropic_response(text: str) -> dict[str, object]:
    return {"content": [{"type": "text", "text": text}]}


def _openai_response(text: str) -> dict[str, object]:
    return {"choices": [{"message": {"role": "assistant", "content": text}}]}


def _response_for(provider_name: str, text: str) -> dict[str, object]:
    if provider_name == "gemini":
        return _gemini_response(text)
    if provider_name == "anthropic":
        return _anthropic_response(text)
    if provider_name == "openai":
        return _openai_response(text)
    raise AssertionError(provider_name)


@pytest.mark.parametrize(
    ("provider_name", "provider_cls", "config_kwargs"),
    [
        (
            "gemini",
            GeminiProvider,
            {"provider": "gemini", "model": "gemini-test", "gemini_api_key": "g-secret"},
        ),
        (
            "anthropic",
            AnthropicProvider,
            {
                "provider": "anthropic",
                "model": "claude-test",
                "anthropic_api_key": "a-secret",
            },
        ),
        (
            "openai",
            OpenAIProvider,
            {"provider": "openai", "model": "gpt-test", "openai_api_key": "o-secret"},
        ),
    ],
)
def test_provider_protocol_and_local_flag(
    provider_name: str,
    provider_cls: type[GeminiProvider | AnthropicProvider | OpenAIProvider],
    config_kwargs: dict[str, str],
) -> None:
    cfg = ProviderConfig(**config_kwargs)

    def handler(request: httpx.Request) -> httpx.Response:
        return httpx.Response(200, json=_response_for(provider_name, _valid_mapping_json()))

    provider = provider_cls(cfg, client=_mock_client(handler))
    assert isinstance(provider, LLMProvider)
    assert provider.provider_name == provider_name
    assert provider.is_local is False


@pytest.mark.parametrize(
    ("provider_cls", "config_kwargs"),
    [
        (GeminiProvider, {"provider": "gemini", "model": "gemini-test", "gemini_api_key": ""}),
        (
            AnthropicProvider,
            {"provider": "anthropic", "model": "claude-test", "anthropic_api_key": ""},
        ),
        (OpenAIProvider, {"provider": "openai", "model": "gpt-test", "openai_api_key": ""}),
    ],
)
def test_missing_api_key_raises_without_leaking_secret(
    provider_cls: type[GeminiProvider | AnthropicProvider | OpenAIProvider],
    config_kwargs: dict[str, str],
) -> None:
    cfg = ProviderConfig(**config_kwargs)
    with pytest.raises(ValueError) as exc:
        provider_cls(cfg, client=_mock_client(lambda _: httpx.Response(500)))
    msg = str(exc.value)
    assert "Missing API key" in msg
    # No actual secret value to leak in these cases, but ensure no "key=" style dump.
    assert "api_key=" not in msg.lower()


def test_api_key_not_in_repr_or_exception_messages() -> None:
    secret = "TOPSECRET-123"
    cfg = ProviderConfig(provider="openai", model="gpt-test", openai_api_key=secret)
    calls = {"n": 0}

    def handler(request: httpx.Request) -> httpx.Response:
        calls["n"] += 1
        return httpx.Response(500, json={"error": "boom"})

    provider = OpenAIProvider(cfg, client=_mock_client(handler))
    assert secret not in repr(provider)
    # Also ensure config repr hides secret (ProviderConfig uses repr=False)
    assert secret not in repr(cfg)

    with pytest.raises(ProviderConnectionError) as exc:
        provider.map(MappingTaskType.NOTE_TO_FACE, _context())
    assert secret not in str(exc.value)


def test_gemini_uses_header_not_query_string_and_parses_response() -> None:
    secret = "GEMINI-TOPSECRET"
    cfg = ProviderConfig(provider="gemini", model="gemini-test-model", gemini_api_key=secret)
    seen: dict[str, object] = {}

    def handler(request: httpx.Request) -> httpx.Response:
        seen["url"] = str(request.url)
        seen["headers"] = dict(request.headers)
        seen["json"] = json.loads(request.content.decode("utf-8"))
        return httpx.Response(200, json=_gemini_response(_valid_mapping_json()))

    provider = GeminiProvider(cfg, client=_mock_client(handler))
    response = provider.map(MappingTaskType.NOTE_TO_FACE, _context())

    assert isinstance(response, MappingResponse)
    assert len(response.mappings) == 1
    assert response.mappings[0].from_ids == ["fig_note_1"]
    assert response.mappings[0].to_ids == ["fig_face_1"]

    url = str(seen["url"])
    assert "key=" not in url.lower()
    assert secret not in url
    assert url.endswith("/v1beta/models/gemini-test-model:generateContent")

    headers = seen["headers"]
    assert isinstance(headers, dict)
    # httpx normalizes header names to lowercase
    assert headers.get("x-goog-api-key") == secret

    body = seen["json"]
    assert isinstance(body, dict)
    assert body["generationConfig"] == {"temperature": 0, "responseMimeType": "application/json"}
    # No API key in body either
    assert secret not in json.dumps(body)


@pytest.mark.parametrize(
    ("model", "expected_url"),
    [
        (
            "models/gemini-2.5-flash",
            "https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent",
        ),
        (
            "MODELS/gemini-2.5-pro",
            "https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-pro:generateContent",
        ),
    ],
)
def test_gemini_strips_models_prefix_from_model_name(model: str, expected_url: str) -> None:
    cfg = ProviderConfig(provider="gemini", model=model, gemini_api_key="g-secret")
    seen: dict[str, object] = {}

    def handler(request: httpx.Request) -> httpx.Response:
        seen["url"] = str(request.url)
        seen["headers"] = dict(request.headers)
        return httpx.Response(200, json=_gemini_response(_valid_mapping_json()))

    provider = GeminiProvider(cfg, client=_mock_client(handler))
    provider.map(MappingTaskType.NOTE_TO_FACE, _context())

    assert str(seen["url"]) == expected_url
    assert "/models/models/" not in str(seen["url"])
    headers = seen["headers"]
    assert isinstance(headers, dict)
    assert headers.get("x-goog-api-key") == "g-secret"


def test_gemini_url_encodes_special_characters_in_model_name() -> None:
    cfg = ProviderConfig(provider="gemini", model="../other?key=evil", gemini_api_key="g-secret")
    seen: dict[str, object] = {}

    def handler(request: httpx.Request) -> httpx.Response:
        seen["url"] = str(request.url)
        return httpx.Response(200, json=_gemini_response(_valid_mapping_json()))

    provider = GeminiProvider(cfg, client=_mock_client(handler))
    provider.map(MappingTaskType.NOTE_TO_FACE, _context())

    url = str(seen["url"])
    assert url == (
        "https://generativelanguage.googleapis.com/v1beta/models/"
        "..%2Fother%3Fkey%3Devil:generateContent"
    )
    assert "?" not in url
    assert "/../" not in url
    assert "/v1beta/models/" in url
    assert url.split("/v1beta/models/", 1)[1].endswith(":generateContent")


def test_gemini_url_encodes_spaces_in_model_name() -> None:
    cfg = ProviderConfig(provider="gemini", model="gemini test model", gemini_api_key="g-secret")
    seen: dict[str, object] = {}

    def handler(request: httpx.Request) -> httpx.Response:
        seen["url"] = str(request.url)
        return httpx.Response(200, json=_gemini_response(_valid_mapping_json()))

    provider = GeminiProvider(cfg, client=_mock_client(handler))
    provider.map(MappingTaskType.NOTE_TO_FACE, _context())

    url = str(seen["url"])
    assert url == (
        "https://generativelanguage.googleapis.com/v1beta/models/"
        "gemini%20test%20model:generateContent"
    )


def test_anthropic_request_shape_and_parse() -> None:
    secret = "ANTHROPIC-TOPSECRET"
    cfg = ProviderConfig(provider="anthropic", model="claude-test-model", anthropic_api_key=secret)
    seen: dict[str, object] = {}

    def handler(request: httpx.Request) -> httpx.Response:
        seen["url"] = str(request.url)
        seen["headers"] = dict(request.headers)
        seen["json"] = json.loads(request.content.decode("utf-8"))
        return httpx.Response(200, json=_anthropic_response(_valid_mapping_json()))

    provider = AnthropicProvider(cfg, client=_mock_client(handler))
    response = provider.map(MappingTaskType.NOTE_TO_FACE, _context())

    assert len(response.mappings) == 1
    assert str(seen["url"]) == "https://api.anthropic.com/v1/messages"
    headers = seen["headers"]
    assert isinstance(headers, dict)
    assert headers.get("x-api-key") == secret
    assert headers.get("anthropic-version") == "2023-06-01"
    body = seen["json"]
    assert isinstance(body, dict)
    assert body["model"] == "claude-test-model"
    assert body["temperature"] == 0
    assert body["max_tokens"] == 4096
    assert secret not in json.dumps(body)


def test_openai_request_shape_and_parse() -> None:
    secret = "OPENAI-TOPSECRET"
    cfg = ProviderConfig(provider="openai", model="gpt-test-model", openai_api_key=secret)
    seen: dict[str, object] = {}

    def handler(request: httpx.Request) -> httpx.Response:
        seen["url"] = str(request.url)
        seen["headers"] = dict(request.headers)
        seen["json"] = json.loads(request.content.decode("utf-8"))
        return httpx.Response(200, json=_openai_response(_valid_mapping_json()))

    provider = OpenAIProvider(cfg, client=_mock_client(handler))
    response = provider.map(MappingTaskType.NOTE_TO_FACE, _context())

    assert len(response.mappings) == 1
    assert str(seen["url"]) == "https://api.openai.com/v1/chat/completions"
    headers = seen["headers"]
    assert isinstance(headers, dict)
    assert headers.get("authorization") == f"Bearer {secret}"
    body = seen["json"]
    assert isinstance(body, dict)
    assert body["model"] == "gpt-test-model"
    assert body["temperature"] == 0
    assert body["response_format"] == {"type": "json_object"}
    assert secret not in json.dumps(body)


@pytest.mark.parametrize(
    ("provider_cls", "config_kwargs", "provider_name"),
    [
        (
            GeminiProvider,
            {"provider": "gemini", "model": "gemini-test", "gemini_api_key": "s"},
            "gemini",
        ),
        (
            AnthropicProvider,
            {"provider": "anthropic", "model": "claude-test", "anthropic_api_key": "s"},
            "anthropic",
        ),
        (
            OpenAIProvider,
            {"provider": "openai", "model": "gpt-test", "openai_api_key": "s"},
            "openai",
        ),
    ],
)
def test_no_numbers_violation_retries_once_then_succeeds(
    provider_cls: type[GeminiProvider | AnthropicProvider | OpenAIProvider],
    config_kwargs: dict[str, str],
    provider_name: str,
) -> None:
    cfg = ProviderConfig(**config_kwargs)
    calls = {"n": 0}

    def handler(request: httpx.Request) -> httpx.Response:
        calls["n"] += 1
        text = _bad_number_json() if calls["n"] == 1 else _valid_mapping_json()
        return httpx.Response(200, json=_response_for(provider_name, text))

    provider = provider_cls(cfg, client=_mock_client(handler))
    response = provider.map(MappingTaskType.NOTE_TO_FACE, _context())

    assert calls["n"] == 2
    assert len(response.mappings) == 1
    assert response.mappings[0].rationale == "Same line item label and context."


@pytest.mark.parametrize(
    ("provider_cls", "config_kwargs", "provider_name"),
    [
        (
            GeminiProvider,
            {"provider": "gemini", "model": "gemini-test", "gemini_api_key": "s"},
            "gemini",
        ),
        (
            AnthropicProvider,
            {"provider": "anthropic", "model": "claude-test", "anthropic_api_key": "s"},
            "anthropic",
        ),
        (
            OpenAIProvider,
            {"provider": "openai", "model": "gpt-test", "openai_api_key": "s"},
            "openai",
        ),
    ],
)
def test_double_validation_failure_raises(
    provider_cls: type[GeminiProvider | AnthropicProvider | OpenAIProvider],
    config_kwargs: dict[str, str],
    provider_name: str,
) -> None:
    cfg = ProviderConfig(**config_kwargs)
    calls = {"n": 0}

    def handler(request: httpx.Request) -> httpx.Response:
        calls["n"] += 1
        return httpx.Response(200, json=_response_for(provider_name, _bad_number_json()))

    provider = provider_cls(cfg, client=_mock_client(handler))
    with pytest.raises(MappingValidationError) as exc:
        provider.map(MappingTaskType.NOTE_TO_FACE, _context())

    assert calls["n"] == 2
    msg = str(exc.value)
    assert "after retry" in msg
    # ensure actual configured secret not present
    assert "TOPSECRET" not in msg


def test_register_api_providers_allows_create_provider_for_all_three() -> None:
    register_api_providers()

    gemini = create_provider(
        ProviderConfig(provider="gemini", model="gemini-test", gemini_api_key="g")
    )
    anthropic = create_provider(
        ProviderConfig(provider="anthropic", model="claude-test", anthropic_api_key="a")
    )
    openai = create_provider(
        ProviderConfig(provider="openai", model="gpt-test", openai_api_key="o")
    )

    assert isinstance(gemini, GeminiProvider)
    assert isinstance(anthropic, AnthropicProvider)
    assert isinstance(openai, OpenAIProvider)
    assert gemini.is_local is False
    assert anthropic.is_local is False
    assert openai.is_local is False
