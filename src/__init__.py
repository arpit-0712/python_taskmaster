"""Sprint reporting application package.

Layered architecture (Controller / Model / Service / Repository):
    - models.py            -> domain & DTO models, validated configuration
    - logging_config.py    -> structured logging with run correlation
    - excel_repository.py  -> ingestion, validation, data-quality audit (Repository)
    - llm_service.py       -> provider-agnostic LLM client (Service)
    - ppt_service.py       -> template-driven deck assembly (Service)
    - cli.py               -> entry point and orchestration (Controller)
"""

__version__ = "1.1.0"
