from __future__ import annotations

from typing import Any, Optional
from pydantic import BaseModel, Field, field_validator

VALID_FORMATS: tuple[str, ...] = ("pptx", "pdf", "docx", "xlsx")


class GenerateRequest(BaseModel):
    """Structured document generation request with explicit format and prompt."""

    format: str = Field(
        ...,
        description="Selected output format: pptx, pdf, docx, or xlsx.",
        examples=["pdf"],
    )
    prompt: str = Field(
        ...,
        min_length=3,
        max_length=8000,
        description="User's document description without needing to mention file format.",
        examples=["Create a detailed report about Artificial Intelligence."],
    )

    @field_validator("format")
    @classmethod
    def validate_format(cls, value: str) -> str:
        cleaned = (value or "").strip().lower().lstrip(".")
        if cleaned not in VALID_FORMATS:
            raise ValueError(
                "Invalid or missing document format. Please select one of: pptx, pdf, docx, xlsx."
            )
        return cleaned

    @field_validator("prompt")
    @classmethod
    def validate_prompt(cls, value: str) -> str:
        cleaned = (value or "").strip()
        if len(cleaned) < 3:
            raise ValueError("Please enter a document description (at least 3 characters).")
        return cleaned


class GenerateResponse(BaseModel):
    """Response payload returned after document generation."""

    status: str = Field(..., description="Generation outcome: 'success' or 'error'.")
    message: str = Field(..., description="Human-readable status message.")
    format: Optional[str] = Field(default=None, description="Generated document format (pptx, pdf, docx, xlsx).")
    file_id: Optional[str] = Field(default=None, description="Unique identifier of the generated file.")
    filename: Optional[str] = Field(default=None, description="Safe downloadable filename.")
    download_url: Optional[str] = Field(default=None, description="URL to download the generated file.")
    agent_output: Optional[str] = Field(default=None, description="Summary returned by the AI agent.")


class TemplateAnalyzeResponse(BaseModel):
    """Response returned after analyzing an uploaded template file."""

    status: str
    filename: str
    format: str
    size_bytes: int
    preview: dict[str, Any]
    extracted_content: dict[str, Any]


class TemplateGenerateResponse(BaseModel):
    """Response returned after modifying a template file."""

    status: str
    message: str
    original_filename: str
    updated_filename: Optional[str] = None
    format: str
    file_id: Optional[str] = None
    download_url: Optional[str] = None
    changes_applied: list[str] = Field(default_factory=list)
    limitation_note: Optional[str] = None
    clarification_question: Optional[str] = None