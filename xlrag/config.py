"""App config. Two-choice settings are booleans named for what True means,
with False as the safe default."""

from typing import Literal

from pydantic import SecretStr
from pydantic_settings import BaseSettings, SettingsConfigDict


class Settings(BaseSettings):
    model_config = SettingsConfigDict(env_prefix="RAG_", env_file=".env", extra="ignore")

    embedder: Literal["hash", "voyage", "cohere"] = "hash"
    voyage_api_key: SecretStr | None = None
    cohere_api_key: SecretStr | None = None
    anthropic_api_key: SecretStr | None = None
    answer_model: str = "claude-sonnet-5-5"

    top_k: int = 5
    rrf_k: int = 60                         # reciprocal rank fusion constant
    sql_row_limit: int = 200
    sql_timeout_s: float = 5.0

    uses_reranker: bool = False             # RAG_USES_RERANKER: calls a paid rerank API
    includes_hidden_sheets: bool = False    # RAG_INCLUDES_HIDDEN_SHEETS
    allows_code_execution: bool = False     # RAG_ALLOWS_CODE_EXECUTION: text-to-pandas in a sandbox
