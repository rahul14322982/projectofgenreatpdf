from __future__ import annotations

import json
import logging
import re
from typing import Any, Optional

from dotenv import load_dotenv

load_dotenv()

from langchain_core.messages import HumanMessage, SystemMessage
from langchain_core.prompts import ChatPromptTemplate, MessagesPlaceholder
from langchain_openrouter import ChatOpenRouter

try:
    from langchain_classic.agents import AgentExecutor, create_tool_calling_agent
except ImportError:
    from langchain.agents import AgentExecutor, create_tool_calling_agent

from app import config
from app.file_utils import find_file_by_id
from app.schemas import VALID_FORMATS
from app.tools import generate_docx, generate_excel, generate_pdf, generate_pptx

logger = logging.getLogger(__name__)

FORMAT_TOOL_MAP = {
    "pptx": generate_pptx,
    "pdf": generate_pdf,
    "docx": generate_docx,
    "xlsx": generate_excel,
}

SYSTEM_PROMPT = """You are CraftAI, an expert Document Generation Agent that creates real, downloadable documents using specialized Python tools.

The output format is explicitly provided by the application through the selected_format parameter. Always prioritize this parameter over any format mentioned or omitted in the user's description. Never ask the user to specify the format again when a valid selected_format is provided.

Current request parameters:
- selected_format: {selected_format}
- required_tool: {target_tool_name}

Strict Rules:
1. You MUST invoke `{target_tool_name}` to generate the `{selected_format}` document matching the user's description.
2. Focus on understanding what content the user wants and generating thorough, well-structured content in the selected format.
3. Pass a concise document `title` and a strictly valid JSON string as `content_json` matching `{target_tool_name}`'s documented schema. Never wrap `content_json` in markdown code fences.
4. For Excel spreadsheets (`generate_excel`), NEVER invent factual real-world statistics or personal records. When creating a personal budget or template with sample rows, clearly label sample values as Example/Sample data.
5. Wait for the tool output. If `{target_tool_name}` returns `"status": "error"`, fix the JSON arguments and retry once.
6. NEVER claim a file was generated unless `{target_tool_name}` returned `"status": "success"` with a valid `file_id` and `filename`.
7. Keep your final response concise and helpful, confirming the generated file and its contents."""

TEMPLATE_PLANNER_PROMPT = """You are CraftAI's Template Editing Planner.
You receive an existing uploaded document's metadata, extracted content, and structure, along with the user's requested changes.

Your job is to return ONLY a valid JSON object representing the exact deterministic edits to apply—NEVER recreate the entire document as plain text unless performing a necessary PDF section rebuild.

Rules:
1. Preserve all existing content, tables, images, charts, formulas, and styling that the user did NOT ask to change.
2. Do NOT invent missing factual data.
3. Maintain the original document format.
4. If the user's instruction is too ambiguous or could cause unintended destructive changes (e.g., "change everything" or "update the numbers" with no target or values), set `"needs_clarification": true` and provide a clear `"clarification_question"`.
5. For `"text_replacements"`, use exact substrings that actually exist in the extracted content for `"find"`.
6. For Excel (`xlsx`), NEVER overwrite existing formula cells unless the user explicitly asks to change a formula; only set `"allow_formula_overwrite": true` when explicitly requested.
7. Output STRICTLY valid JSON matching this schema:

{{
  "needs_clarification": false,
  "clarification_question": "",
  "summary": "One-sentence summary of planned modifications",
  "operations": {{
    "text_replacements": [
      {{"find": "exact existing text", "replace": "new text", "slide_index": null, "page_index": null, "sheet": null, "scope": "all"}}
    ],
    "slide_updates": [
      {{"slide_index": 1, "new_title": "optional", "new_bullets": ["optional replacement bullets"], "append_bullets": ["optional appended bullets"]}}
    ],
    "add_slides": [
      {{"title": "New Slide Title", "bullets": ["Point 1"], "paragraphs": [], "clone_layout_from_slide": 2}}
    ],
    "delete_slides": [],
    "paragraph_updates": [
      {{"paragraph_index": 0, "new_text": "updated paragraph text"}}
    ],
    "insert_sections": [
      {{"after_paragraph_index": null, "heading": "Section Heading", "heading_level": 2, "paragraphs": ["..."], "bullets": ["..."]}}
    ],
    "remove_paragraph_indices": [],
    "table_updates": [
      {{"slide_index": null, "table_index": 0, "cell_updates": [{{"row": 1, "col": 1, "value": "updated"}}], "append_rows": []}}
    ],
    "header_footer_updates": {{"header_text": null, "footer_text": null}},
    "cell_updates": [
      {{"sheet": "Sheet1", "cell": "B2", "value": 1200, "allow_formula_overwrite": false}}
    ],
    "append_rows": [
      {{"sheet": "Sheet1", "insert_before_row": null, "rows": [["Item", 500]]}}
    ],
    "delete_rows": [],
    "add_sheets": [],
    "delete_sheets": [],
    "rename_sheets": [],
    "add_pages": [],
    "pdf_section_rebuild": null
  }}
}}

Note for PDF:
- Prefer `"text_replacements"` and `"add_pages"` so PyMuPDF preserves the original PDF layout, fonts, logos, and images.
- Only populate `"pdf_section_rebuild": {{"title": "...", "subtitle": "...", "sections": [{{"heading": "...", "paragraphs": ["..."], "bullets": ["..."]}}]}}` when the PDF is scanned or the user asks for major structural additions/removals across existing sections."""


class DocumentAgentService:
    """Manages initialization and execution of document creation and template editing."""

    def __init__(self) -> None:
        self._llm: Optional[ChatOpenRouter] = None
        self._format_executors: dict[str, AgentExecutor] = {}
        self._init_error: Optional[str] = None

    def initialize(self) -> bool:
        """Initialize ChatOpenRouter and per-format AgentExecutors."""
        if not config.is_api_key_configured():
            self._llm = None
            self._format_executors = {}
            self._init_error = (
                "OPENROUTER_API_KEY is missing or still set to the placeholder value in .env."
            )
            logger.warning(self._init_error)
            return False

        try:
            self._llm = ChatOpenRouter(
                model=config.OPENROUTER_MODEL,
                api_key=config.OPENROUTER_API_KEY,
                temperature=0.3,
                max_tokens=4096,
                timeout=config.LLM_TIMEOUT_MS,
                max_retries=1,
            )

            prompt = ChatPromptTemplate.from_messages(
                [
                    ("system", SYSTEM_PROMPT),
                    MessagesPlaceholder(variable_name="chat_history", optional=True),
                    ("human", "{input}"),
                    MessagesPlaceholder(variable_name="agent_scratchpad"),
                ]
            )

            executors: dict[str, AgentExecutor] = {}
            for fmt, target_tool in FORMAT_TOOL_MAP.items():
                agent = create_tool_calling_agent(
                    llm=self._llm,
                    tools=[target_tool],
                    prompt=prompt,
                )
                executors[fmt] = AgentExecutor(
                    agent=agent,
                    tools=[target_tool],
                    verbose=False,
                    max_iterations=config.AGENT_MAX_ITERATIONS,
                    max_execution_time=config.AGENT_MAX_EXECUTION_TIME,
                    return_intermediate_steps=True,
                    handle_parsing_errors=True,
                )

            self._format_executors = executors
            self._init_error = None
            logger.info("DocumentAgentService initialized with model '%s'.", config.OPENROUTER_MODEL)
            return True
        except Exception as exc:
            self._llm = None
            self._format_executors = {}
            self._init_error = f"Agent initialization failed: {exc}"
            logger.exception("Failed to initialize DocumentAgentService")
            return False

    @property
    def is_ready(self) -> bool:
        return self._llm is not None and len(self._format_executors) == len(VALID_FORMATS)

    @property
    def init_error(self) -> Optional[str]:
        return self._init_error

    def _verify_observation(
        self, observation: Any
    ) -> tuple[Optional[dict[str, Any]], Optional[str]]:
        if not isinstance(observation, str):
            return None, None
        try:
            parsed = json.loads(observation)
        except json.JSONDecodeError:
            return None, None

        if not isinstance(parsed, dict):
            return None, None

        if parsed.get("status") == "success" and parsed.get("file_id"):
            file_id = str(parsed["file_id"])
            found = find_file_by_id(file_id)
            if found is not None:
                disk_path, display_filename = found
                if disk_path.exists() and disk_path.stat().st_size > 0:
                    parsed["filename"] = display_filename
                    return parsed, None
            return None, "Tool reported success, but the generated file was not found on disk."

        if parsed.get("status") == "error":
            return None, str(parsed.get("message") or "Document generation tool failed.")

        return None, None

    def _extract_verified_tool_result(
        self, intermediate_steps: list[Any]
    ) -> tuple[Optional[dict[str, Any]], Optional[str]]:
        last_error: Optional[str] = None
        for _action, observation in reversed(intermediate_steps or []):
            verified, err = self._verify_observation(observation)
            if verified is not None:
                return verified, None
            if err:
                last_error = err
        return None, last_error

    def _forced_tool_fallback(
        self, prompt_text: str, selected_format: str, target_tool: Any
    ) -> tuple[Optional[dict[str, Any]], Optional[str]]:
        if not self._llm:
            return None, "LLM client is not initialized."

        forced_llm = self._llm.bind_tools([target_tool], tool_choice=target_tool.name)
        system_msg = SYSTEM_PROMPT.format(
            selected_format=selected_format,
            target_tool_name=target_tool.name,
        )
        human_msg = (
            f"selected_format: {selected_format}\n"
            f"User description: {prompt_text}\n\n"
            f"Call `{target_tool.name}` now with complete, structured content."
        )

        ai_msg = forced_llm.invoke([SystemMessage(content=system_msg), HumanMessage(content=human_msg)])
        tool_calls = getattr(ai_msg, "tool_calls", None) or []
        if not tool_calls:
            return None, f"AI model did not produce a valid tool call for {selected_format.upper()}."

        tool_args = tool_calls[0].get("args") or {}
        observation = target_tool.invoke(tool_args)
        return self._verify_observation(observation)

    def generate(self, prompt: str, selected_format: str) -> dict[str, Any]:
        """Execute New Document generation for `selected_format` and `prompt`."""
        fmt = (selected_format or "").strip().lower().lstrip(".")
        if fmt not in FORMAT_TOOL_MAP:
            return {
                "status": "error",
                "message": "Invalid or missing document format. Please select pptx, pdf, docx, or xlsx.",
                "format": None,
                "file_id": None,
                "filename": None,
                "download_url": None,
                "agent_output": None,
            }

        clean_prompt = (prompt or "").strip()
        if len(clean_prompt) < 3:
            return {
                "status": "error",
                "message": "Please enter a document description (at least 3 characters).",
                "format": fmt,
                "file_id": None,
                "filename": None,
                "download_url": None,
                "agent_output": None,
            }

        if not self.is_ready:
            raise RuntimeError(
                self._init_error or "Document AI Agent is not initialized. Check OPENROUTER_API_KEY."
            )

        target_tool = FORMAT_TOOL_MAP[fmt]
        executor = self._format_executors[fmt]

        result = executor.invoke(
            {
                "input": f"selected_format: {fmt}\nUser description: {clean_prompt}",
                "selected_format": fmt,
                "target_tool_name": target_tool.name,
                "chat_history": [],
            }
        )

        agent_output = str(result.get("output") or "").strip()
        intermediate_steps = result.get("intermediate_steps") or []
        tool_data, tool_error = self._extract_verified_tool_result(intermediate_steps)

        if tool_data is None and tool_error is None:
            tool_data, tool_error = self._forced_tool_fallback(clean_prompt, fmt, target_tool)

        if tool_data is None:
            return {
                "status": "error",
                "message": tool_error
                or f"Failed to generate the {fmt.upper()} document. Please check your description and try again.",
                "format": fmt,
                "file_id": None,
                "filename": None,
                "download_url": None,
                "agent_output": agent_output or None,
            }

        file_id = str(tool_data["file_id"])
        filename = str(tool_data["filename"])
        success_msg = str(tool_data.get("message") or f"Generated '{filename}' successfully.")
        return {
            "status": "success",
            "message": success_msg,
            "format": fmt,
            "file_id": file_id,
            "filename": filename,
            "download_url": f"{config.BACKEND_BASE_URL}/download/{file_id}",
            "agent_output": agent_output or success_msg,
        }

    def plan_template_modifications(
        self,
        original_filename: str,
        file_format: str,
        extracted_content: dict[str, Any],
        instructions: str,
    ) -> dict[str, Any]:
        """Use OpenRouter DeepSeek Chat to plan deterministic edits on an existing template."""
        if not self._llm:
            raise RuntimeError(
                self._init_error or "Document AI Agent is not initialized. Check OPENROUTER_API_KEY."
            )

        serialized_context = json.dumps(extracted_content, ensure_ascii=False)
        if len(serialized_context) > 24000:
            serialized_context = serialized_context[:24000] + "... [truncated]"

        human_prompt = (
            f"Original filename: {original_filename}\n"
            f"Original file format: {file_format}\n\n"
            f"Extracted document content & structure (JSON):\n{serialized_context}\n\n"
            f"User modification instructions:\n{instructions.strip()}\n\n"
            "Return ONLY the JSON modification plan."
        )

        response = self._llm.invoke(
            [
                SystemMessage(content=TEMPLATE_PLANNER_PROMPT),
                HumanMessage(content=human_prompt),
            ]
        )

        raw_text = str(getattr(response, "content", "") or "").strip()
        if raw_text.startswith("```"):
            raw_text = re.sub(r"^```(?:json|JSON)?\s*", "", raw_text)
            raw_text = re.sub(r"\s*```$", "", raw_text).strip()

        match = re.search(r"\{.*\}", raw_text, flags=re.DOTALL)
        if match:
            raw_text = match.group(0)

        try:
            plan = json.loads(raw_text)
        except json.JSONDecodeError as exc:
            raise ValueError("AI could not produce a valid modification plan for your instructions.") from exc

        if not isinstance(plan, dict):
            raise ValueError("AI modification plan must be a JSON object.")

        return plan


agent_service = DocumentAgentService()