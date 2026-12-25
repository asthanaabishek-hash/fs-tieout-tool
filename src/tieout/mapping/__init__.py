"""Public exports for AI structural mapping, providers, validation, and review queue."""

from tieout.mapping.api_providers import (
    AnthropicProvider,
    GeminiProvider,
    OpenAIProvider,
    register_api_providers,
)
from tieout.mapping.config import (
    DEFAULT_MODELS,
    PrivacyViolationError,
    ProviderConfig,
    load_provider_config,
)
from tieout.mapping.ollama_provider import OllamaProvider, ProviderConnectionError
from tieout.mapping.orchestrator import (
    build_mapping_contexts,
    create_provider,
    register_provider,
    run_ai_mapping,
    sanitize_label_for_llm,
)
from tieout.mapping.review import (
    apply_review_decision,
    describe_item_id,
    export_review_queue,
    get_pending_mappings,
    import_review_decisions,
)
from tieout.mapping.validation import (
    MappingValidationError,
    NumberInLLMOutputError,
    validate_mapping_response,
)

register_api_providers()

__all__ = [
    "DEFAULT_MODELS",
    "AnthropicProvider",
    "GeminiProvider",
    "MappingValidationError",
    "NumberInLLMOutputError",
    "OllamaProvider",
    "OpenAIProvider",
    "PrivacyViolationError",
    "ProviderConfig",
    "ProviderConnectionError",
    "apply_review_decision",
    "build_mapping_contexts",
    "create_provider",
    "describe_item_id",
    "export_review_queue",
    "get_pending_mappings",
    "import_review_decisions",
    "load_provider_config",
    "register_api_providers",
    "register_provider",
    "run_ai_mapping",
    "sanitize_label_for_llm",
    "validate_mapping_response",
]
