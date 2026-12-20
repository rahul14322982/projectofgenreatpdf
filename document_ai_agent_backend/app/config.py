from __future__ import annotations

import os
from pathlib import Path
from dotenv import load_dotenv

PROJECT_ROOT: Path = Path(__file__).resolve().parent.parent
ENV_FILE: Path = PROJECT_ROOT / ".env"

load_dotenv(dotenv_path=ENV_FILE)

APP_NAME: str = "CraftAI"
APP_VERSION: str = "1.1.0"
APP_DESCRIPTION: str = (
    "AI-powered Document Creation and Template Editing Platform using LangChain, "
    "OpenRouter, DeepSeek Chat, and native Python document processors."
)

OPENROUTER_API_KEY: str = os.getenv("OPENROUTER_API_KEY", "").strip()
OPENROUTER_MODEL: str = (
    os.getenv("OPENROUTER_MODEL", "deepseek/deepseek-chat").strip()
    or "deepseek/deepseek-chat"
)

LLM_TIMEOUT_SECONDS: int = int(os.getenv("LLM_TIMEOUT_SECONDS", "120"))
LLM_TIMEOUT_MS: int = LLM_TIMEOUT_SECONDS * 1000
AGENT_MAX_ITERATIONS: int = int(os.getenv("AGENT_MAX_ITERATIONS", "4"))
AGENT_MAX_EXECUTION_TIME: int = int(os.getenv("AGENT_MAX_EXECUTION_TIME", "150"))

GENERATED_DIR: Path = Path(
    os.getenv("GENERATED_DIR", str(PROJECT_ROOT / "generated"))
).resolve()
GENERATED_DIR.mkdir(parents=True, exist_ok=True)

# Template upload constraints
MAX_TEMPLATE_SIZE_MB: int = int(os.getenv("MAX_TEMPLATE_SIZE_MB", "25"))
MAX_TEMPLATE_UPLOAD_BYTES: int = MAX_TEMPLATE_SIZE_MB * 1024 * 1024
ALLOWED_TEMPLATE_EXTENSIONS: tuple[str, ...] = ("pptx", "pdf", "docx", "xlsx")

BACKEND_BASE_URL: str = os.getenv("BACKEND_BASE_URL", "http://127.0.0.1:8000").rstrip("/")

_raw_cors = os.getenv("CORS_ORIGINS", "http://localhost:3000,http://127.0.0.1:5500")
CORS_ORIGINS: list[str] = [
    origin.strip().rstrip("/")
    for origin in _raw_cors.split(",")
    if origin.strip()
]

SUPPORTED_FORMATS: list[dict[str, str]] = [
    {
        "format": "PPTX",
        "name": "PowerPoint Presentation",
        "extension": ".pptx",
        "library": "python-pptx",
        "tool": "generate_pptx",
        "description": "Editable multi-slide presentations with dark navy & cyan theme or template editing.",
    },
    {
        "format": "PDF",
        "name": "Portable Document Format",
        "extension": ".pdf",
        "library": "reportlab / pymupdf",
        "tool": "generate_pdf",
        "description": "Formatted multi-page reports and targeted template text editing.",
    },
    {
        "format": "DOCX",
        "name": "Word Document",
        "extension": ".docx",
        "library": "python-docx",
        "tool": "generate_docx",
        "description": "Editable Word documents preserving headings, tables, headers, and footers.",
    },
    {
        "format": "XLSX",
        "name": "Excel Workbook",
        "extension": ".xlsx",
        "library": "openpyxl",
        "tool": "generate_excel",
        "description": "Multi-sheet spreadsheets preserving formulas, styles, merged cells, and charts.",
    },
]


def is_api_key_configured() -> bool:
    """Return True if a non-placeholder OpenRouter API key is configured."""
    return bool(
        OPENROUTER_API_KEY
        and OPENROUTER_API_KEY != "your_openrouter_api_key"
        and len(OPENROUTER_API_KEY) > 10
    )