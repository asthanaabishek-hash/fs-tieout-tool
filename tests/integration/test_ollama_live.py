"""Live local Ollama integration test (skipped automatically when Ollama is not running)."""

from __future__ import annotations

import httpx
import pytest

from tieout.mapping import OllamaProvider, ProviderConfig
from tieout.model import MappingContext, MappingItemSummary, MappingTaskType


def _ollama_is_reachable() -> bool:
    try:
        resp = httpx.get("http://localhost:11434/api/tags", timeout=1.5)
        return resp.status_code == 200
    except Exception:
        return False


@pytest.mark.integration
@pytest.mark.skipif(not _ollama_is_reachable(), reason="Local Ollama server not running on 11434")
def test_live_ollama_id_only_mapping() -> None:
    provider = OllamaProvider(ProviderConfig(provider="ollama"))
    ctx = MappingContext(
        task=MappingTaskType.FS_TO_TB,
        source_items=[MappingItemSummary(id="fig_cash", label="Cash", context="Balance Sheet")],
        target_items=[
            MappingItemSummary(id="tb_1010", label="1010 Cash - Operating", group_ref="LS-A")
        ],
        allowed_ids=["fig_cash", "tb_1010"],
    )
    resp = provider.map(MappingTaskType.FS_TO_TB, ctx)
    assert resp.mappings
    assert resp.mappings[0].from_ids == ["fig_cash"]
    assert resp.mappings[0].to_ids == ["tb_1010"]
