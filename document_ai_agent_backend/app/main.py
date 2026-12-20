from __future__ import annotations

import logging
import re
import tempfile
from contextlib import asynccontextmanager
from pathlib import Path
from typing import Any

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile, status
from fastapi.concurrency import run_in_threadpool
from fastapi.exceptions import RequestValidationError
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse

from app import config
from app.agent import agent_service
from app.file_utils import find_file_by_id, get_media_type, is_valid_file_id
from app.schemas import (
    VALID_FORMATS,
    GenerateRequest,
    GenerateResponse,
    TemplateAnalyzeResponse,
    TemplateGenerateResponse,
)
from app.template_engine import (
    analyze_template_file,
    apply_template_modifications,
    detect_template_format,
)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
)
logger = logging.getLogger(__name__)

_SAFE_DOWNLOAD_NAME = re.compile(r"^[A-Za-z0-9._-]+$")


@asynccontextmanager
async def lifespan(_app: FastAPI):
    config.GENERATED_DIR.mkdir(parents=True, exist_ok=True)
    agent_service.initialize()
    yield


app = FastAPI(
    title=config.APP_NAME,
    version=config.APP_VERSION,
    description=config.APP_DESCRIPTION,
    lifespan=lifespan,
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=config.CORS_ORIGINS,
    allow_origin_regex=r"^https?://(localhost|127\.0\.0\.1)(:\d+)?$",
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.exception_handler(RequestValidationError)
async def validation_exception_handler(_request: Request, exc: RequestValidationError) -> JSONResponse:
    messages: list[str] = []
    for err in exc.errors():
        msg = str(err.get("msg") or "Invalid request parameter.")
        if msg.startswith("Value error, "):
            msg = msg[len("Value error, "):]
        loc = " -> ".join(str(part) for part in err.get("loc", []) if part != "body")
        messages.append(f"{loc}: {msg}" if loc else msg)

    detail_text = " ".join(messages) if messages else "Invalid request payload."
    return JSONResponse(
        status_code=status.HTTP_422_UNPROCESSABLE_ENTITY,
        content={"status": "error", "detail": detail_text, "message": detail_text},
    )


@app.exception_handler(Exception)
async def unhandled_exception_handler(_request: Request, exc: Exception) -> JSONResponse:
    logger.exception("Unhandled server error: %s", exc)
    return JSONResponse(
        status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
        content={
            "status": "error",
            "message": "An unexpected server error occurred while processing your request.",
        },
    )


async def _read_and_validate_upload(upload: UploadFile) -> tuple[str, str, bytes]:
    """Validate uploaded template filename, extension, non-emptiness, and max size."""
    original_filename = Path(upload.filename or "").name or "template"
    try:
        fmt = detect_template_format(original_filename)
    except ValueError as exc:
        raise HTTPException(status_code=status.HTTP_400_BAD_REQUEST, detail=str(exc)) from exc

    raw_bytes = await upload.read()
    if not raw_bytes:
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail="Uploaded template file is empty.",
        )

    if len(raw_bytes) > config.MAX_TEMPLATE_UPLOAD_BYTES:
        raise HTTPException(
            status_code=status.HTTP_413_REQUEST_ENTITY_TOO_LARGE,
            detail=f"Template exceeds maximum allowed size of {config.MAX_TEMPLATE_SIZE_MB} MB.",
        )

    return original_filename, fmt, raw_bytes


@app.get("/")
def root() -> dict[str, Any]:
    return {
        "application": config.APP_NAME,
        "version": config.APP_VERSION,
        "description": config.APP_DESCRIPTION,
        "supported_formats": [fmt["format"] for fmt in config.SUPPORTED_FORMATS],
        "endpoints": {
            "health": "/health",
            "info": "/api/info",
            "generate": "/generate",
            "download": "/download/{file_id}",
            "template_analyze": "/api/template/analyze",
            "template_generate": "/api/template/generate",
            "template_download": "/api/template/download/{filename}",
            "docs": "/docs",
            "redoc": "/redoc",
        },
    }


@app.get("/health")
def health_check() -> dict[str, Any]:
    generated_dir_exists = config.GENERATED_DIR.exists() and config.GENERATED_DIR.is_dir()
    agent_ready = agent_service.is_ready
    return {
        "status": "healthy" if (agent_ready and generated_dir_exists) else "degraded",
        "backend": "online",
        "agent_initialized": agent_ready,
        "agent_error": None if agent_ready else agent_service.init_error,
        "generated_dir_exists": generated_dir_exists,
        "model": config.OPENROUTER_MODEL,
    }


@app.get("/api/info")
def api_info() -> dict[str, Any]:
    return {
        "application": config.APP_NAME,
        "version": config.APP_VERSION,
        "provider": "OpenRouter",
        "model": config.OPENROUTER_MODEL,
        "agent_initialized": agent_service.is_ready,
        "supported_formats": config.SUPPORTED_FORMATS,
        "max_template_size_mb": config.MAX_TEMPLATE_SIZE_MB,
    }


@app.post("/generate", response_model=GenerateResponse)
async def generate_document(payload: GenerateRequest) -> GenerateResponse:
    selected_format = payload.format
    description = payload.prompt

    if selected_format not in VALID_FORMATS:
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail="Invalid document format selected. Choose one of: pptx, pdf, docx, xlsx.",
        )

    if not agent_service.is_ready:
        if not agent_service.initialize():
            raise HTTPException(
                status_code=status.HTTP_503_SERVICE_UNAVAILABLE,
                detail=agent_service.init_error or "AI agent is not initialized. Verify OPENROUTER_API_KEY.",
            )

    try:
        result = await run_in_threadpool(agent_service.generate, description, selected_format)
    except TimeoutError as exc:
        raise HTTPException(
            status_code=status.HTTP_504_GATEWAY_TIMEOUT,
            detail="The AI model timed out while generating your document. Please try again.",
        ) from exc
    except Exception as exc:
        logger.exception("Document generation failed for format=%s", selected_format)
        if "timeout" in str(exc).lower():
            raise HTTPException(status_code=status.HTTP_504_GATEWAY_TIMEOUT, detail="OpenRouter request timed out.") from exc
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to generate {selected_format.upper()} document due to an AI provider or tool error.",
        ) from exc

    if result["status"] != "success" or not result.get("file_id"):
        raise HTTPException(
            status_code=status.HTTP_422_UNPROCESSABLE_ENTITY,
            detail=result.get("message") or f"Could not generate the {selected_format.upper()} document.",
        )

    return GenerateResponse(**result)


@app.get("/download/{file_id}")
def download_document(file_id: str) -> FileResponse:
    if not is_valid_file_id(file_id):
        raise HTTPException(status_code=status.HTTP_400_BAD_REQUEST, detail="Invalid file ID format.")

    found = find_file_by_id(file_id)
    if found is None:
        raise HTTPException(status_code=status.HTTP_404_NOT_FOUND, detail="Requested document was not found.")

    file_path, display_filename = found
    return FileResponse(
        path=str(file_path),
        filename=display_filename,
        media_type=get_media_type(display_filename),
    )


# ---------------------------------------------------------------------------
# TEMPLATE UPLOAD, ANALYSIS, MODIFICATION & DOWNLOAD ENDPOINTS
# ---------------------------------------------------------------------------

@app.post("/api/template/analyze", response_model=TemplateAnalyzeResponse)
async def analyze_template(file: UploadFile = File(...)) -> TemplateAnalyzeResponse:
    """Inspect an uploaded PPTX, PDF, DOCX, or XLSX template and return structure/preview."""
    original_filename, fmt, raw_bytes = await _read_and_validate_upload(file)

    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_path = Path(tmp_dir) / f"upload.{fmt}"
        tmp_path.write_bytes(raw_bytes)
        try:
            analysis = await run_in_threadpool(analyze_template_file, tmp_path, original_filename)
        except Exception as exc:
            logger.exception("Template analysis failed for %s", original_filename)
            raise HTTPException(
                status_code=status.HTTP_422_UNPROCESSABLE_ENTITY,
                detail=f"Could not parse the uploaded {fmt.upper()} file: {exc}",
            ) from exc

    return TemplateAnalyzeResponse(**analysis)


@app.post("/api/template/generate", response_model=TemplateGenerateResponse)
async def generate_from_template(
    file: UploadFile = File(...),
    instructions: str = Form(...),
) -> TemplateGenerateResponse:
    """
    Accept an existing template file and user modification instructions, plan edits
    via OpenRouter LLM, modify a fresh copy deterministically, and return download info.
    """
    clean_instructions = (instructions or "").strip()
    if len(clean_instructions) < 3:
        raise HTTPException(
            status_code=status.HTTP_422_UNPROCESSABLE_ENTITY,
            detail="Please describe the changes you want to make to your template.",
        )

    if not agent_service.is_ready:
        if not agent_service.initialize():
            raise HTTPException(
                status_code=status.HTTP_503_SERVICE_UNAVAILABLE,
                detail=agent_service.init_error or "AI agent is not initialized. Verify OPENROUTER_API_KEY.",
            )

    original_filename, fmt, raw_bytes = await _read_and_validate_upload(file)

    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_path = Path(tmp_dir) / f"template_source.{fmt}"
        tmp_path.write_bytes(raw_bytes)

        try:
            analysis = await run_in_threadpool(analyze_template_file, tmp_path, original_filename)
        except Exception as exc:
            logger.exception("Failed to parse uploaded template %s", original_filename)
            raise HTTPException(
                status_code=status.HTTP_422_UNPROCESSABLE_ENTITY,
                detail=f"Failed to read the uploaded {fmt.upper()} template: {exc}",
            ) from exc

        try:
            plan = await run_in_threadpool(
                agent_service.plan_template_modifications,
                original_filename,
                fmt,
                analysis["extracted_content"],
                clean_instructions,
            )
        except Exception as exc:
            logger.exception("AI template planning failed for %s", original_filename)
            raise HTTPException(
                status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
                detail=f"AI could not interpret modification instructions: {exc}",
            ) from exc

        if plan.get("needs_clarification"):
            question = str(
                plan.get("clarification_question")
                or "Please clarify specifically which sections, slides, or cells you want updated."
            )
            return TemplateGenerateResponse(
                status="clarification_needed",
                message=question,
                original_filename=original_filename,
                format=fmt,
                clarification_question=question,
            )

        try:
            output_info = await run_in_threadpool(
                apply_template_modifications,
                tmp_path,
                original_filename,
                analysis["extracted_content"],
                plan,
            )
        except Exception as exc:
            logger.exception("Deterministic template modification failed for %s", original_filename)
            raise HTTPException(
                status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
                detail=f"Failed to apply changes to the {fmt.upper()} template: {exc}",
            ) from exc

    stored_filename = output_info["stored_filename"]
    return TemplateGenerateResponse(
        status="success",
        message=str(plan.get("summary") or f"Successfully created updated {fmt.upper()} document."),
        original_filename=original_filename,
        updated_filename=output_info["updated_filename"],
        format=fmt,
        file_id=output_info["file_id"],
        download_url=f"{config.BACKEND_BASE_URL}/api/template/download/{stored_filename}",
        changes_applied=output_info["changes_applied"],
        limitation_note=output_info.get("limitation_note"),
    )


@app.get("/api/template/download/{filename}")
def download_template_output(filename: str) -> FileResponse:
    """Safely locate and download an updated template document."""
    clean_name = Path(filename).name
    if not clean_name or clean_name != filename or not _SAFE_DOWNLOAD_NAME.fullmatch(clean_name):
        raise HTTPException(status_code=status.HTTP_400_BAD_REQUEST, detail="Invalid filename.")

    direct_path = (config.GENERATED_DIR / clean_name).resolve()
    target_path: Path | None = None
    display_filename = clean_name

    if config.GENERATED_DIR in direct_path.parents and direct_path.is_file():
        target_path = direct_path
        if "__" in clean_name:
            display_filename = clean_name.split("__", 1)[1]
    else:
        # Also allow downloading by clean display filename (returns newest matching file)
        matches = sorted(
            config.GENERATED_DIR.glob(f"*__{clean_name}"),
            key=lambda p: p.stat().st_mtime,
            reverse=True,
        )
        for cand in matches:
            resolved = cand.resolve()
            if config.GENERATED_DIR in resolved.parents and resolved.is_file():
                target_path = resolved
                display_filename = clean_name
                break

    if target_path is None:
        raise HTTPException(
            status_code=status.HTTP_404_NOT_FOUND,
            detail="Updated template document was not found.",
        )

    return FileResponse(
        path=str(target_path),
        filename=display_filename,
        media_type=get_media_type(display_filename),
    )