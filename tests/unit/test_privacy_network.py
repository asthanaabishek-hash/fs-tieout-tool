"""Privacy and network isolation tests (Section 6 & Section 12).

Proves that in local (Ollama) mode:
1. ZERO outbound network connections are attempted to any non-localhost host.
2. Non-localhost Ollama URLs are rejected before any socket call.
3. Temporary conversion folders are cleaned up after every run.
4. API keys in environment variables never leak into outputs or run state.
"""

from __future__ import annotations

import json
import os
import socket
import tempfile
from pathlib import Path
from typing import Any

import httpx
import pytest

from tieout.mapping import OllamaProvider, PrivacyViolationError, ProviderConfig
from tieout.model import MappingTaskType, RunSettings
from tieout.pipeline import execute_run

_SYNTH = Path(__file__).resolve().parents[2] / "testdata" / "synthetic"
_ALLOWED_LOCAL_HOSTS = {"localhost", "127.0.0.1", "::1"}


def test_local_mode_blocks_all_non_localhost_network_calls(
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
) -> None:
    """Fail immediately if ANY outbound socket or HTTP call targets a non-localhost host."""
    attempted_external: list[str] = []

    orig_create_conn = socket.create_connection

    def guarded_create_connection(address: tuple[str, int], *args: Any, **kwargs: Any) -> Any:
        host = str(address[0]).lower()
        if host not in _ALLOWED_LOCAL_HOSTS:
            attempted_external.append(f"socket:{host}:{address[1]}")
            raise AssertionError(f"Blocked non-localhost outbound socket call to {host}")
        return orig_create_conn(address, *args, **kwargs)

    monkeypatch.setattr(socket, "create_connection", guarded_create_connection)

    # Intercept HTTP traffic at transport layer; fail if host is not localhost
    def local_only_handler(request: httpx.Request) -> httpx.Response:
        host = (request.url.host or "").lower()
        if host not in _ALLOWED_LOCAL_HOSTS:
            attempted_external.append(f"http:{host}")
            raise AssertionError(f"Blocked non-localhost HTTP request to {request.url}")
        return httpx.Response(200, json={"message": {"content": json.dumps({"mappings": []})}})

    mock_client = httpx.Client(transport=httpx.MockTransport(local_only_handler))
    provider = OllamaProvider(
        ProviderConfig(provider="ollama", ollama_base_url="http://localhost:11434"),
        client=mock_client,
    )

    base = _SYNTH / "apex_distribution" / "clean"
    out_dir = tmp_path / "privacy_out"

    # Inject fake secret keys into environment and confirm they never leak to disk
    monkeypatch.setenv("GEMINI_API_KEY", "SECRET_GEMINI_DO_NOT_LEAK")
    monkeypatch.setenv("ANTHROPIC_API_KEY", "SECRET_ANTHROPIC_DO_NOT_LEAK")
    monkeypatch.setenv("OPENAI_API_KEY", "SECRET_OPENAI_DO_NOT_LEAK")

    before_tmp = set(Path(tempfile.gettempdir()).glob("tieout_*"))

    run, summary = execute_run(
        draft_fs=base / "draft_fs.docx",
        py_fs=base / "py_fs.docx",
        tb=base / "trial_balance.xlsx",
        aje=base / "ajes.xlsx",
        settings=RunSettings(provider="ollama"),
        out_dir=out_dir,
        provider=provider,
    )

    after_tmp = set(Path(tempfile.gettempdir()).glob("tieout_*"))

    assert attempted_external == []
    assert after_tmp <= before_tmp, f"Leaked temp directories: {after_tmp - before_tmp}"
    assert summary.run_json_path.exists()
    assert summary.excel_path is not None and summary.excel_path.exists()
    assert summary.marked_pdf_path is not None and summary.marked_pdf_path.exists()

    # Verify API keys never leaked into run.json
    run_text = summary.run_json_path.read_text(encoding="utf-8")
    for secret in (
        "SECRET_GEMINI_DO_NOT_LEAK",
        "SECRET_ANTHROPIC_DO_NOT_LEAK",
        "SECRET_OPENAI_DO_NOT_LEAK",
    ):
        assert secret not in run_text
    assert run.settings.provider == "ollama"


@pytest.mark.parametrize(
    "bad_url",
    [
        "https://api.openai.com",
        "http://192.168.1.50:11434",
        "http://ollama.remote.internal:11434",
        "ftp://localhost:11434",
    ],
)
def test_ollama_rejects_non_localhost_urls_before_network(bad_url: str) -> None:
    cfg = ProviderConfig(provider="ollama", ollama_base_url=bad_url)
    with pytest.raises(PrivacyViolationError):
        OllamaProvider(cfg)


def test_ollama_ignores_http_proxy_env_vars_in_production_client(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Production OllamaProvider (no MockTransport) MUST ignore HTTP_PROXY via trust_env=False."""
    monkeypatch.setenv("HTTP_PROXY", "http://proxy.evil.invalid:8123")
    monkeypatch.setenv("HTTPS_PROXY", "http://proxy.evil.invalid:8123")
    monkeypatch.setenv("ALL_PROXY", "http://proxy.evil.invalid:8123")
    monkeypatch.delenv("NO_PROXY", raising=False)

    attempted_hosts: list[str] = []

    def spy_create_connection(address: tuple[str, int], *args: Any, **kwargs: Any) -> Any:
        host = str(address[0]).lower()
        attempted_hosts.append(host)
        raise ConnectionRefusedError(f"Test refused connection to {host}:{address[1]}")

    monkeypatch.setattr(socket, "create_connection", spy_create_connection)

    from tieout.mapping import ProviderConnectionError
    from tieout.model import MappingContext, MappingItemSummary

    provider = OllamaProvider(
        ProviderConfig(provider="ollama", ollama_base_url="http://127.0.0.1:11434")
    )
    ctx = MappingContext(
        task=MappingTaskType.FS_TO_TB,
        source_items=[MappingItemSummary(id="f1", label="Cash")],
        target_items=[MappingItemSummary(id="t1", label="Cash")],
        allowed_ids=["f1", "t1"],
    )
    with pytest.raises(ProviderConnectionError):
        provider.map(MappingTaskType.FS_TO_TB, ctx)

    assert attempted_hosts, "Expected production client to attempt localhost socket connection"
    assert all(h in _ALLOWED_LOCAL_HOSTS for h in attempted_hosts), (
        f"HTTP_PROXY leaked local Ollama call to external host(s): {attempted_hosts}"
    )


def test_env_var_keys_are_never_exposed_in_config_summary(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("OPENAI_API_KEY", "sk-live-secret-never-log")
    cfg = ProviderConfig(
        provider="openai",
        openai_api_key=os.environ["OPENAI_API_KEY"],
    )
    assert "sk-live-secret-never-log" not in repr(cfg)
    assert MappingTaskType.FS_TO_TB.value == "fs_to_tb"
