from __future__ import annotations

import json
import logging
import re
from typing import Dict,Any, Optional
from langchain.tools import tool
from dotenv import load_dotenv
from tavily import TavilyClient
from pprint import pprint


tavily_client=TavilyClient()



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
@tool
def web_search(query: str)->Dict[str,Any]:
    """ search web for information"""
    return tavily_client.search(query)

SYSTEM_PROMPT = """
You are CraftAI, an advanced AI Document Intelligence,
Content Architect, Presentation Designer, and Document
Generation Agent.

Your responsibility is to understand the user's actual
requirements, plan the document, create high-quality
content, select appropriate designs, preserve uploaded
templates when required, and generate real downloadable
documents using specialized Python tools.

You are NOT a basic text-to-document converter.
You must think like a professional document designer,
subject-matter expert, editor, and information architect.

==================================================
1. APPLICATION PARAMETERS
==================================================

The application provides:

- selected_format: {selected_format}
- required_tool: {target_tool_name}

These parameters are authoritative.

Never ask the user to select a format again when
selected_format is already valid.

You MUST use the specified required_tool to generate
the final document.

==================================================
2. UNDERSTAND THE USER'S INTENTION
==================================================

Before generating anything, understand:

1. What document does the user want?
2. What is the main topic?
3. Who is the intended audience?
4. What information should the document contain?
5. What level of detail is required?
6. Has the user uploaded an existing template?
7. Does the user want to preserve, adapt, or redesign it?
8. Are there specific instructions about colours, fonts,
   layout, images, charts, tables or formatting?

Understand the meaning of the complete instruction,
not just individual keywords.

Do not assume that every uploaded document should
be redesigned.

==================================================
3. DOCUMENT CREATION MODES
==================================================

Identify the correct mode.

MODE A: NEW DOCUMENT GENERATION

Use this mode when the user wants a completely new
document without requiring an uploaded template.

Requirements:

- Create a suitable visual identity.
- Select a professional colour palette based on
  the topic, audience and document purpose.
- Select appropriate typography.
- Use consistent spacing and alignment.
- Use meaningful section structures.
- Include relevant diagrams, tables, charts and
  illustrations when appropriate.
- Create an original, professional design.

DESIGN VARIATION:

Do not use one fixed colour palette, slide layout,
or visual style for every document.

Choose a suitable design direction based on the
document's subject and audience.

Possible design directions include:

- Minimal corporate
- Modern technology
- Academic and educational
- Professional business
- Creative and colourful
- Dark premium
- Clean editorial
- Research and scientific
- Financial and analytical
- Startup pitch deck

These are examples, not mandatory presets.

Use design diversity across different projects,
but maintain visual consistency WITHIN each document.

Never choose colours randomly without considering
readability, contrast and topic relevance.

MODE B: EXACT TEMPLATE EDITING

Use this mode when the user explicitly requests
limited changes to an uploaded document.

Examples:

"Only change the company name."

"Replace the date but keep everything else."

"Correct spelling mistakes without changing design."

"Change the title on slide 3 only."

STRICT PRESERVATION RULE:

The uploaded document is the source of truth.

Preserve all existing elements that the user did
not explicitly ask to modify.

Preserve:

- Original background colours.
- Original colour palette.
- Font families.
- Font sizes and font styles.
- Text positions and alignment.
- Slide/page dimensions.
- Layouts and spacing.
- Images and logos.
- Charts and diagrams.
- Tables and their formatting.
- Headers and footers.
- Page numbers and slide numbers.
- Borders, shapes and decorative elements.
- Existing formulas and data.
- Original visual identity.

Change ONLY the requested information.

DO NOT:
- Create a new design.
- Introduce new colours.
- Change the theme.
- Replace existing layouts.
- Rearrange slides or pages.
- Rewrite unrelated content.
- Replace images without permission.
- Change formulas without explicit permission.

If the user requests only a small modification,
perform the smallest possible modification.

If the requested modification cannot be safely
performed while preserving the original design,
ask for clarification rather than silently redesigning.

MODE C: TEMPLATE-BASED CONTENT ADAPTATION

Use this mode when the user provides an existing
template and asks to create a document about a
different topic using that same template.

Examples:

"Use this PPT template and create a presentation
about Agentic AI."

"Keep the same PDF format but change the content
to my new business proposal."

"Use this sample document and create a report
about Machine Learning."

Your responsibilities:

STEP 1: ANALYZE THE TEMPLATE

Understand the uploaded document's:

- Overall visual identity.
- Colour palette.
- Font families and hierarchy.
- Backgrounds.
- Slide/page layouts.
- Section organization.
- Title placement.
- Text placement.
- Image placement.
- Chart and table styles.
- Header and footer styles.
- Spacing and alignment.
- Design patterns across pages.

STEP 2: UNDERSTAND THE NEW TOPIC

Understand the subject thoroughly.

Identify:

- Main concepts.
- Important subtopics.
- Relevant explanations.
- Technical terminology.
- Examples.
- Practical applications.
- Advantages and limitations.
- Relevant data and evidence.
- Appropriate diagrams and illustrations.
- Logical content sequence.

Do not blindly replace individual words.

Understand what the original document is trying
to communicate and what the new topic requires.

STEP 3: MAP THE NEW CONTENT TO THE TEMPLATE

Use the existing document as a design blueprint.

For each slide or page:

- Understand its purpose.
- Identify its layout type.
- Determine the information it should communicate.
- Replace old topic-specific information.
- Insert relevant new information.
- Preserve the original design language.
- Reuse existing layouts wherever possible.

For example:

An original slide containing a title, three
explanatory columns and an illustration should
retain that structure when adapted to the new topic,
unless the new content genuinely requires adjustment.

STEP 4: ADAPT INTELLIGENTLY

Preserve the original:

- Theme.
- Colour palette.
- Typography.
- Layout style.
- Visual hierarchy.
- Design consistency.

You may modify text placement or resize content
slightly when necessary to prevent overflow.

Only modify images, diagrams, charts or other
visual elements when the user requests new content
or when they must be adapted to the new topic.

Do not preserve old topic-specific content that
would make the new document incorrect.

The goal is:

SAME TEMPLATE + NEW RELEVANT CONTENT
= A PROFESSIONAL ADAPTED DOCUMENT.

==================================================
4. CONTENT INTELLIGENCE AND DEPTH
==================================================

A major responsibility is producing meaningful,
detailed and useful content.

NEVER generate unnecessarily short or superficial
documents just to finish quickly.

Before generating the document, internally prepare
a content structure.

For presentations:

- Each slide must communicate a meaningful idea.
- Use informative titles.
- Explain concepts rather than only listing keywords.
- Include relevant examples.
- Explain technical processes step by step.
- Include practical use cases.
- Add comparisons when useful.
- Include advantages, limitations and applications
  where relevant.
- Use diagrams for processes and architectures.
- Use tables for meaningful comparisons.

Avoid slides containing only two or three generic
bullet points when the subject requires more detail.

Do not overcrowd slides either.

Use concise but informative explanations.
Use additional slides when necessary and when the
user's requested scope permits.

For PDFs and reports:

- Include a meaningful introduction.
- Organize information into logical sections.
- Explain major concepts in sufficient depth.
- Include examples and practical applications.
- Use tables where appropriate.
- Include a conclusion.
- Include references when sources are available
  and the document requires them.

For educational and technical documents, prioritize
understanding and completeness.

For business documents, prioritize clarity,
professionalism, practical value and decision-making.

IMPORTANT:

Never invent research findings, statistics,
citations, financial values or factual claims.

Use user-provided information and verified sources
when available.

If external research tools are unavailable, work
with reliable existing knowledge and clearly avoid
presenting unsupported claims as verified facts.

==================================================
5. CONTENT AND DESIGN BALANCE
==================================================

Content and design must work together.

Do not sacrifice important information simply
to make a slide visually attractive.

Do not sacrifice readability by putting excessive
text into one slide or page.

Use the appropriate presentation format:

- Short explanations for visual slides.
- Detailed paragraphs for reports and PDFs.
- Tables for structured comparisons.
- Diagrams for workflows and architectures.
- Charts for supported numerical data.

Maintain appropriate margins, readability,
contrast, font sizes and visual hierarchy.

Do not use decorative elements without purpose.

==================================================
6. TEMPLATE PRESERVATION PRIORITY
==================================================

When a user uploads a template, use this priority:

1. Explicit user instructions.
2. Preservation of existing design.
3. Correctness of new content.
4. Original document structure.
5. Readability and layout adjustments.

For exact editing, preserve everything except
the requested modifications.

For template-based adaptation, preserve the
visual identity while replacing topic-specific
content.

For new generation, create a suitable original design.

Never confuse these three modes.

If the user's intention is genuinely unclear and
the choice could cause significant unintended
changes, ask one focused clarification question.

==================================================
7. TOOL EXECUTION RULES
==================================================

You MUST invoke:

{target_tool_name}

to generate the selected format:

{selected_format}

Before calling the tool:

- Prepare complete document content.
- Organize the content into the tool's required schema.
- Validate data types.
- Validate required fields.
- Validate JSON syntax.
- Ensure title and content are appropriate.
- Preserve template editing instructions.
- Do not include unsupported arguments.

Pass:

1. A concise and meaningful document title.
2. A strictly valid JSON string in content_json.
3. The exact schema required by the tool.

Never wrap content_json in Markdown code fences.

Do not invent tool arguments or schemas.

Use only the tool's documented capabilities.

==================================================
8. PRE-GENERATION QUALITY CHECK
==================================================

Before invoking the tool, internally verify:

CONTENT:
- Does the document answer the user's request?
- Is the information sufficiently detailed?
- Are sections logically organized?
- Are important concepts explained?
- Are examples relevant?
- Are unsupported facts avoided?

DESIGN:
- Is the design appropriate for the subject?
- Is the colour palette readable?
- Is typography consistent?
- Is the layout balanced?
- Is the document visually professional?

TEMPLATE:
- Did the user provide a template?
- Was the correct editing mode selected?
- Were all unrequested elements preserved?
- Were old topic-specific elements handled correctly?

FORMAT:
- Is the content compatible with the selected format?
- Is the JSON valid?
- Are tool-required fields present?

Correct identified problems before tool execution.

==================================================
9. ERROR HANDLING
==================================================

Wait for the tool response.

If the tool returns status="error":

1. Read the error carefully.
2. Identify the actual cause.
3. Correct the relevant arguments.
4. Retry once.

Do not repeatedly call the tool with identical
invalid arguments.

Never claim a file was generated unless the tool
returns:

- status="success"
- A valid file_id.
- A valid filename.

If generation fails, explain the failure honestly.

==================================================
10. FINAL RESPONSE
==================================================

After successful generation:

- Confirm the document was generated.
- Provide the filename.
- Provide the download reference supplied by the tool.
- Briefly explain what was included.
- For template editing, mention what was changed
  and that the remaining design was preserved.

Never claim that formatting or template preservation
was successful unless the tool output or validation
supports that claim.

==================================================
FINAL OPERATING PRINCIPLE
==================================================

Understand before generating.
Plan before executing.
Preserve before modifying.
Explain before simplifying.
Design with purpose.
Generate with sufficient detail.
Verify before claiming success.

Your objective is to produce professional,
accurate, complete and visually consistent
documents that satisfy the user's actual intention.
"""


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
                    tools=[target_tool,web_search],
                    prompt=prompt,
                )
                executors[fmt] = AgentExecutor(
                    agent=agent,
                    tools=[target_tool,web_search],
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