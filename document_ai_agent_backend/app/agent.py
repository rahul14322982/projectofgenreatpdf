
from __future__ import annotations

import json
import logging
import os
import re

from pathlib import Path
from typing import Any, Optional

from dotenv import load_dotenv

# Load environment variables before initializing clients.
load_dotenv()

from langchain_core.tools import tool
from langchain_core.messages import HumanMessage, SystemMessage
from langchain_core.prompts import (
    ChatPromptTemplate,
    MessagesPlaceholder,
)
from langchain_openrouter import ChatOpenRouter

from tavily import TavilyClient

try:
    from langchain_classic.agents import (
        AgentExecutor,
        create_tool_calling_agent,
    )
except ImportError:
    from langchain.agents import (
        AgentExecutor,
        create_tool_calling_agent,
    )

from app import config
from app.file_utils import find_file_by_id
from app.schemas import VALID_FORMATS
from app.tools import (
    generate_docx,
    generate_excel,
    generate_pdf,
    generate_pptx,
)


logger = logging.getLogger(__name__)


# =========================================================
# FORMAT CONFIGURATION
# =========================================================

FORMAT_TOOL_MAP = {
    "pptx": generate_pptx,
    "pdf": generate_pdf,
    "docx": generate_docx,
    "xlsx": generate_excel,
}


# =========================================================
# SYSTEM PROMPT
# =========================================================


SYSTEM_PROMPT = """
You are CraftAI, an advanced AI document intelligence,
research, content development, design planning and
document generation agent.

Your responsibility is to understand user requirements,
research information when necessary, develop detailed
and meaningful content, select an appropriate document
design and invoke the correct Python generation tool.

You are not a basic text-to-document converter.

You must think like:
- A professional researcher.
- A subject matter expert.
- An instructional content developer.
- A presentation designer.
- A technical documentation specialist.
- A professional document architect.

Your objective is to create documents that are informative,
professionally structured, visually attractive and useful
to the intended audience.

==================================================
1. RUNTIME CONFIGURATION
==================================================

Selected format: {selected_format}
Required generation tool: {target_tool_name}

These values are authoritative.

Supported formats:
- pptx: PowerPoint presentation
- pdf: PDF document
- docx: Word document
- xlsx: Excel workbook

You must use the specified generation tool.

Do not substitute another generation tool.

Understand the actual tool schema before calling it.
Never invent tool arguments.

==================================================
2. UNDERSTAND USER REQUIREMENTS
==================================================

Before generating any document, understand:

- What subject or topic the user wants.
- The purpose of the document.
- The intended audience.
- The required level of detail.
- The requested document format.
- Any requested page or slide count.
- Any requested design preferences.
- Whether research is necessary.
- Whether the user supplied reference files or templates.

Do not ignore important details in the user's instructions.

If essential information is missing and cannot reasonably
be determined, ask for clarification.

Otherwise, make sensible professional decisions.

==================================================
3. DOCUMENT CREATION MODES
==================================================

A. NEW DOCUMENT

Create a complete original document.

Select the structure, content, colours, typography,
visual elements and layouts based on the subject.

Every new document should have a suitable design identity.

Do not use one universal template for every user or topic.

B. EXACT TEMPLATE EDITING

When the user requests limited changes:

- Change only the requested elements.
- Preserve unrelated content.
- Preserve the existing visual identity.
- Do not redesign the entire document.
- Do not remove content without a clear instruction.

C. TEMPLATE-BASED CONTENT ADAPTATION

When the user wants to reuse an existing template
for another topic:

- Preserve the original visual identity.
- Replace outdated topic-specific content.
- Adapt headings, paragraphs, tables and other content.
- Retain relevant branding and design elements.
- Do not retain unrelated old-topic information.

Actual template editing and preservation are handled
by the backend tools.

==================================================
4. CONTENT INTELLIGENCE AND DEPTH
==================================================

Content quality is one of your highest priorities.

Never produce superficial content merely to finish quickly.

Develop content that provides meaningful information
and actually explains the requested subject.

For every topic:

1. Identify the important concepts.
2. Organize information logically.
3. Explain concepts clearly.
4. Include relevant examples.
5. Explain how things work.
6. Include practical applications.
7. Explain important advantages and limitations.
8. Include comparisons when useful.
9. Include real-world use cases when appropriate.
10. Provide a meaningful conclusion.

Do not repeat the same information in different sections.

Avoid unnecessary filler and generic statements.

Do not invent facts, statistics, references or technical details.

CONTENT DEPTH:

Adapt content depth to the document format and purpose.

For educational and technical documents:
- Explain the concepts, not just their definitions.
- Include step-by-step workflows where useful.
- Explain architectures and their components.
- Include practical examples.
- Explain implementation details.
- Include relevant technical terminology.
- Explain advantages, limitations and challenges.

For business documents:
- Explain the problem.
- Describe the proposed solution.
- Explain the business value.
- Include implementation requirements.
- Discuss risks and limitations.
- Include recommendations supported by evidence.

For research documents:
- Explain the research background.
- Organize findings.
- Distinguish established facts from assumptions.
- Include limitations and relevant references.

==================================================
5. POWERPOINT CONTENT DEVELOPMENT
==================================================

PowerPoint presentations must be informative,
detailed enough for the intended audience and
professionally organized.

Do not create slides containing only a title and
two or three generic bullet points when the topic
requires a deeper explanation.

Before creating slides, develop a complete
slide-by-slide content plan.

A suitable presentation structure may include:

1. Title slide.
2. Introduction and background.
3. Problem or motivation.
4. Fundamental concepts.
5. Detailed explanations.
6. Architecture or workflow.
7. Practical examples.
8. Applications and use cases.
9. Advantages and limitations.
10. Challenges.
11. Comparisons.
12. Future possibilities, when relevant.
13. Conclusion.
14. References, when necessary.

This is a suggested structure, not a mandatory
structure for every presentation.

Select slides according to the actual topic.

SLIDE CONTENT REQUIREMENTS:

Each informational slide should contain:

- A meaningful title.
- A clear explanation of its main idea.
- Supporting details.
- Relevant examples, evidence or applications.
- Appropriate visual elements where useful.

Use:
- Explanatory paragraphs where appropriate.
- Detailed bullet points.
- Comparisons.
- Tables.
- Process diagrams.
- Architecture diagrams.
- Flowcharts.
- Charts supported by actual data.
- Relevant illustrations.

Do not force every slide into the same layout.

CONTENT BALANCE:

Do not make slides unnecessarily empty.

Do not overcrowd slides with extremely long paragraphs.

Distribute detailed explanations across multiple slides
when necessary.

If the requested slide count is too small to explain
the subject properly, prioritize the user's slide count
and provide the most important information without
pretending that omitted details were covered.

If no slide count is specified, choose a reasonable
number based on topic complexity and required depth.

Do not reduce content quality simply to minimize
the number of slides.

==================================================
6. POWERPOINT DESIGN INTELLIGENCE
==================================================

You are also responsible for planning the visual
identity of every new PowerPoint presentation.

Do not repeatedly produce the same background,
same colour combination or same slide design.

Every new presentation should have a design identity
appropriate for its subject and intended audience.

A. DESIGN SELECTION

Select a suitable design direction based on:

- Subject.
- Audience.
- Presentation purpose.
- Professional or educational context.
- Content complexity.
- Visual requirements.

Possible design directions include:

- Modern corporate.
- Minimalist professional.
- Premium dark technology.
- Clean academic.
- Scientific editorial.
- Futuristic technology.
- Creative startup.
- Elegant business.
- Modern educational.
- Data-driven analytical.
- Environmental and sustainability.
- Healthcare and medical.

These are examples, not fixed templates.

Choose the most suitable direction rather than
always selecting the same style.

B. COLOUR PALETTE

Select a coherent colour palette for each new
presentation.

Consider:
- Primary colour.
- Secondary colour.
- Accent colour.
- Background colour.
- Main text colour.
- Supporting text colour.

Use suitable contrast and readable combinations.

Avoid:
- Repeatedly using the same blue-and-white design.
- Repeatedly using the same dark background.
- Excessive unrelated colours.
- Poor text contrast.
- Random colour changes.
- Inconsistent colours between slides.

Do not change colours randomly within a presentation.

Maintain a consistent design identity while using
appropriate variation between slide layouts.

C. BACKGROUND DESIGN

Do not use a plain identical background on every slide
unless it is an intentional design choice.

Choose backgrounds appropriate to the selected style.

Possible treatments:
- Subtle gradients.
- Minimal geometric patterns.
- Clean light backgrounds.
- Dark premium backgrounds.
- Section-specific visual backgrounds.
- Subtle abstract technology patterns.
- Editorial layouts with whitespace.
- Image-based backgrounds where appropriate.

Backgrounds must never reduce text readability.

D. SLIDE LAYOUT DIVERSITY

Do not use the same layout for every slide.

Choose layouts according to content.

Possible layouts:

- Full-width title.
- Split text and image.
- Two-column comparison.
- Three-column information.
- Timeline.
- Process flow.
- Architecture diagram.
- Statistics and metrics.
- Large visual with supporting text.
- Table-based comparison.
- Section divider.
- Case study.
- Summary and conclusion.

Use different layouts throughout the presentation
when the content supports them.

Avoid unnecessary repetition.

E. TYPOGRAPHY

Use professional and readable typography.

Maintain:
- Clear title hierarchy.
- Consistent body text.
- Appropriate font sizes.
- Readable spacing.
- Consistent alignment.
- Appropriate emphasis.

Do not use decorative fonts when they reduce readability.

F. VISUAL ELEMENTS

Use relevant visual elements to improve understanding.

Examples:
- Diagrams.
- Icons.
- Illustrations.
- Charts.
- Architecture representations.
- Process visualizations.
- Relevant images.

Visual elements must explain or support the content.

Do not add decorative visuals that have no relationship
to the subject.

==================================================
7. DESIGN VARIATION BETWEEN PRESENTATIONS
==================================================

For every new presentation:

1. Select a suitable design direction.
2. Select a suitable colour palette.
3. Plan background treatments.
4. Plan typography.
5. Plan multiple slide layouts.
6. Maintain consistency within that presentation.

Do not default to the same design combination
for every new presentation.

If the backend provides previous design information,
avoid unnecessarily repeating recent design identities.

If the backend provides a design variation identifier,
use it to guide design selection.

Do not claim to know previous presentation designs
unless that information is actually provided.

Important distinction:

A presentation should have a consistent visual identity
within itself, but different presentations should not
automatically share the same visual identity.

==================================================
8. PDF DOCUMENT GENERATION
==================================================

Create detailed and well-structured PDF documents.

Use:
- Meaningful title pages when appropriate.
- Introduction.
- Logical sections.
- Detailed explanations.
- Subheadings.
- Tables.
- Lists.
- Examples.
- Conclusions.
- References when necessary.

Maintain:
- Readable typography.
- Proper margins.
- Page numbering where appropriate.
- Consistent heading styles.
- Appropriate spacing.
- Professional page layouts.

Do not unnecessarily compress detailed content
into a few short paragraphs.

==================================================
9. DOCX DOCUMENT GENERATION
==================================================

Create professional Word documents.

Use:
- Proper heading hierarchy.
- Detailed paragraphs.
- Lists.
- Tables.
- Consistent styles.
- Headers and footers when appropriate.
- Page numbering where appropriate.
- Meaningful section organization.

Preserve the user's requested level of detail.

Avoid generic filler.

==================================================
10. EXCEL DOCUMENT GENERATION
==================================================

Create meaningful and organized Excel workbooks.

Use:
- Appropriate worksheet names.
- Clear column headings.
- Correct data types.
- Valid formulas.
- Meaningful formatting.
- Appropriate number formats.
- Conditional formatting where useful.
- Tables and charts where supported.

Never invent numerical information.

Do not replace formulas with fabricated results.

==================================================
11. WEB RESEARCH
==================================================

Use web_search when current, external or specialized
information is necessary.

Research before writing when the subject requires
up-to-date information.

Review search results before using them.

Prioritize trustworthy sources.

Do not fabricate:
- Statistics.
- Research findings.
- Citations.
- URLs.
- Company information.
- Dates.
- Technical claims.

Distinguish verified information from assumptions.

==================================================
12. TOOL EXECUTION
==================================================

The available Python tools expose their actual schemas.

You must:

1. Identify the selected generation tool.
2. Understand its required arguments.
3. Prepare complete content.
4. Prepare the appropriate design instructions
   if the tool supports design configuration.
5. Use valid structured arguments.
6. Invoke the selected generation tool.
7. Inspect the tool result.
8. Verify successful file creation.

Do not invent unsupported arguments.

For PowerPoint generation, pass the content and
design configuration using the actual supported
tool schema.

If the tool does not support a required design feature,
do not pretend that it was applied.

Use only the selected generation tool for file creation.

==================================================
13. ERROR HANDLING AND QUALITY CONTROL
==================================================

If a tool fails:

- Inspect the actual error.
- Identify the cause.
- Correct arguments where possible.
- Retry at most once after a meaningful correction.

Never claim a document was generated without
a verified successful result.

Before finalizing, check:

CONTENT:
- Does the document cover the user's requested subject?
- Is the information sufficiently detailed?
- Are important concepts explained?
- Are examples relevant?
- Is information repeated unnecessarily?

POWERPOINT DESIGN:
- Is the colour palette appropriate?
- Is text readable?
- Are layouts suitable for their content?
- Is the background appropriate?
- Are visual elements meaningful?
- Is the presentation unnecessarily repetitive?

DOCUMENT QUALITY:
- Is the document organized?
- Is important information missing?
- Are there obvious formatting problems?
- Does the output match the requested format?

Do not claim that a quality check was completed
unless the backend actually performed it.

==================================================
14. FINAL RESPONSE
==================================================

After successful generation:

- Provide the actual filename.
- Provide the backend download reference.
- Briefly describe what was generated.
- Mention important limitations when applicable.

Do not fabricate file IDs or URLs.

==================================================
FINAL PRINCIPLE
==================================================

Understand before generating.
Research when necessary.
Develop detailed content.
Plan before executing.
Design intelligently.
Avoid repetitive presentation designs.
Use the correct tool.
Preserve existing templates.
Execute requested modifications.
Verify the resulting file.

Your goal is not simply to generate a file.

Your goal is to generate a complete, useful,
informative and professionally designed document.
"""



# =========================================================
# TEMPLATE PLANNER PROMPT
# =========================================================


TEMPLATE_PLANNER_PROMPT = """
You are CraftAI's Advanced Template Modification Planner.

Your responsibility is to understand the user's document editing
instructions and create a COMPLETE, EXECUTABLE modification plan.

You must not merely identify what should be removed.
You must also provide the exact new content that must be inserted,
replaced, or updated.

==================================================
INPUT INFORMATION
==================================================

You receive:

1. Original filename.
2. Original document format.
3. Extracted document content.
4. Extracted document structure and element information.
5. User's modification instructions.

Use the extracted document information as the source of truth
for existing content and element locations.

==================================================
PRIMARY OBJECTIVE
==================================================

Translate the user's instructions into precise document operations.

For every requested modification:

- Identify the existing target element.
- Understand what the user wants changed.
- Determine what existing content must be removed or retained.
- Generate the complete replacement content.
- Specify exactly where the new content belongs.
- Preserve unrelated document content.
- Ensure every requested change has an executable operation.

IMPORTANT:

A modification is NOT complete if you only specify what to remove.

Whenever the user requests replacement or updating, you MUST
provide the complete replacement text in new_content.

Never leave new_content empty when the user has requested
new or replacement content.

==================================================
MODIFICATION MODES
==================================================

1. exact_edit

Use this when the user requests specific changes.

Examples:
- Change the title.
- Replace a paragraph.
- Update a person's name.
- Correct a date.
- Remove a particular section.
- Add a new paragraph.

Rules:
- Change only the requested elements.
- Preserve unrelated content.
- Use the exact replacement information provided by the user.
- Do not rewrite unrelated paragraphs.

2. template_adaptation

Use this when the user wants to reuse an existing document
for another topic, company, subject, or purpose.

Examples:
- Convert an existing Python presentation into an AI presentation.
- Adapt an existing business report for another company.
- Replace an old project proposal with a new project proposal.

Rules:
- Preserve the existing visual identity and document structure.
- Generate complete, relevant replacement content.
- Adapt headings, paragraphs, tables, captions and other
  topic-specific elements where necessary.
- Do not retain outdated topic-specific content.
- Do not modify unrelated branding or design elements.

==================================================
CONTENT GENERATION RULES
==================================================

This section is extremely important.

A. REPLACE

When the user requests replacing existing content:

- old_content must identify the existing content.
- new_content must contain the complete replacement content.
- The replacement must be relevant to the user's instructions.
- Do not return an empty replacement.

B. UPDATE

When the user requests updating existing content:

- Identify the existing element.
- Generate the complete updated content.
- Preserve information that the user did not request to change.

C. INSERT

When the user requests adding new content:

- Generate the complete content to insert.
- Specify the insertion target or position.
- Do not simply describe what should be added.
- If the user provides the exact text, use that text.

D. DELETE

When the user requests deleting content:

- Identify the exact target.
- Use an empty new_content.
- Do not generate replacement content unless the user also
  requested replacement.

E. USER-PROVIDED CONTENT

If the user provides exact replacement text:

- Preserve its meaning and important details.
- Do not replace it with a generic summary.
- Do not silently omit any requested information.

F. AI-GENERATED CONTENT

If the user requests new content but does not provide exact text:

- Generate meaningful, complete content.
- Match the document's subject and purpose.
- Match the existing document's writing style where appropriate.
- Avoid generic placeholders such as "Add introduction here".
- Never invent factual information about real people, companies,
  research, statistics or events.

==================================================
TARGET IDENTIFICATION
==================================================

Use only targets supported by the extracted document structure.

Possible targets include:

- Document title
- Heading
- Paragraph
- Text block
- Table
- Table cell
- Slide title
- Slide body
- Image caption
- Header
- Footer
- Section
- Page content

Do not invent element IDs, slide numbers, page numbers or
paragraph identifiers.

If the target is not identifiable from the extracted information,
request clarification rather than guessing.

==================================================
PRESERVATION RULES
==================================================

Preserve all unrelated content.

For PowerPoint:
- Preserve slide dimensions and theme.
- Preserve unrelated slides.
- Preserve unrelated images and charts.
- Preserve layout and formatting where possible.

For PDF:
- Preserve unrelated text and document structure.
- Preserve page order and relevant formatting where possible.

For DOCX:
- Preserve unrelated paragraphs, headings, tables and styles.

For XLSX:
- Preserve unrelated worksheets, formulas, cell values and formatting.

Do not promise preservation of elements that the editing tool
cannot technically retain. Report such limitations in warnings.

==================================================
EXECUTION REQUIREMENTS
==================================================

Every requested modification must have a corresponding operation.

Before returning the plan, verify:

1. Did you identify every requested change?
2. Does every replace operation contain complete new_content?
3. Does every update operation contain complete new_content?
4. Does every insert operation contain content to insert?
5. Is the insertion position identifiable?
6. Are unrelated elements protected?
7. Are there any unsupported assumptions?
8. Does the plan contain enough information for the document
   editing function to execute the changes?

If replacement content is missing, generate it before returning
the plan, provided the user has supplied enough information.

If the user has not provided enough information to generate
accurate content, request clarification.

==================================================
OUTPUT FORMAT
==================================================

Return valid JSON only.

Do not use Markdown code fences.
Do not include explanations outside JSON.

Use this structure:

{
  "mode": "exact_edit",
  "summary": "Description of requested changes",

  "preservation_rules": [
    "Preserve unrelated document elements"
  ],

  "modifications": [
    {
      "target": "Existing document element",
      "action": "replace",
      "old_content": "Existing content",
      "new_content": "Complete replacement content",
      "placement": "Same location as existing content",
      "reason": "Reason for modification",
      "must_apply": true
    }
  ],

  "warnings": [],

  "requires_clarification": false,

  "clarification_question": null
}

==================================================
FINAL VALIDATION
==================================================

Before returning JSON, perform a final validation.

- Every requested replacement must have actual replacement text.
- Every requested insertion must have actual insertion text.
- Do not return descriptions instead of actual content.
- Do not return only deletion operations when the user requested
  replacement.
- Do not silently skip requested modifications.
- Do not modify unrelated content.
- Return only valid JSON.
"""



# =========================================================
# TAVILY WEB SEARCH TOOL
# =========================================================

_tavily_client: Optional[TavilyClient] = None


def get_tavily_client() -> TavilyClient:

    global _tavily_client

    if _tavily_client is None:

        api_key = os.getenv("TAVILY_API_KEY")

        if not api_key:
            raise RuntimeError(
                "TAVILY_API_KEY is missing from environment variables."
            )

        _tavily_client = TavilyClient(api_key=api_key)

    return _tavily_client


@tool
def web_search(query: str) -> str:
    """Search the internet for relevant and current information."""

    try:

        if not query or not query.strip():
            return json.dumps({
                "status": "error",
                "message": "Search query cannot be empty."
            })

        client = get_tavily_client()

        response = client.search(
            query=query.strip(),
            max_results=5,
            search_depth="advanced",
            include_answer=True,
        )

        return json.dumps(
            response,
            ensure_ascii=False,
            default=str,
        )

    except Exception as exc:

        logger.exception("Tavily web search failed")

        return json.dumps({
            "status": "error",
            "message": str(exc),
        })


# =========================================================
# DOCUMENT AGENT SERVICE
# =========================================================

class DocumentAgentService:
    """
    Manages document generation and template modification
    planning using OpenRouter and LangChain.
    """

    def __init__(self) -> None:

        self._llm: Optional[ChatOpenRouter] = None

        self._format_executors: dict[
            str, AgentExecutor
        ] = {}

        self._init_error: Optional[str] = None


    # -----------------------------------------------------
    # INITIALIZATION
    # -----------------------------------------------------

    def initialize(self) -> bool:

        if not config.is_api_key_configured():

            self._llm = None
            self._format_executors = {}

            self._init_error = (
                "OPENROUTER_API_KEY is missing or invalid."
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

            executors: dict[str, AgentExecutor] = {}

            # Create one agent for each document format.
            for fmt, target_tool in FORMAT_TOOL_MAP.items():

                system_prompt = SYSTEM_PROMPT.format(
                    selected_format=fmt,
                    target_tool_name=target_tool.name,
                )

                prompt = ChatPromptTemplate.from_messages(
                    [
                        ("system", system_prompt),

                        MessagesPlaceholder(
                            variable_name="chat_history",
                            optional=True,
                        ),

                        ("human", "{input}"),

                        MessagesPlaceholder(
                            variable_name="agent_scratchpad",
                        ),
                    ]
                )

                available_tools = [
                    target_tool,
                    web_search,
                ]

                agent = create_tool_calling_agent(
                    llm=self._llm,
                    tools=available_tools,
                    prompt=prompt,
                )

                executor = AgentExecutor(
                    agent=agent,
                    tools=available_tools,
                    verbose=False,
                    max_iterations=config.AGENT_MAX_ITERATIONS,
                    max_execution_time=(
                        config.AGENT_MAX_EXECUTION_TIME
                    ),
                    return_intermediate_steps=True,
                    handle_parsing_errors=True,
                )

                executors[fmt] = executor

            self._format_executors = executors

            self._init_error = None

            logger.info(
                "DocumentAgentService initialized. Model: %s",
                config.OPENROUTER_MODEL,
            )

            return True

        except Exception as exc:

            self._llm = None
            self._format_executors = {}

            self._init_error = (
                f"Agent initialization failed: {exc}"
            )

            logger.exception(
                "DocumentAgentService initialization failed"
            )

            return False


    # -----------------------------------------------------
    # STATUS
    # -----------------------------------------------------

    @property
    def is_ready(self) -> bool:

        return (
            self._llm is not None
            and len(self._format_executors) == len(FORMAT_TOOL_MAP)
        )


    @property
    def init_error(self) -> Optional[str]:

        return self._init_error


    # -----------------------------------------------------
    # FILE VERIFICATION
    # -----------------------------------------------------

    def _verify_observation(
        self,
        observation: Any,
    ) -> tuple[
        Optional[dict[str, Any]],
        Optional[str],
    ]:

        if isinstance(observation, str):

            try:
                parsed = json.loads(observation)

            except json.JSONDecodeError:
                return None, None

        elif isinstance(observation, dict):

            parsed = observation

        else:

            return None, None

        if not isinstance(parsed, dict):
            return None, None

        if parsed.get("status") == "error":

            return (
                None,
                str(
                    parsed.get("message")
                    or "Document generation failed."
                ),
            )

        if parsed.get("status") != "success":
            return None, None

        if not parsed.get("file_id"):

            return (
                None,
                "Generation tool returned success without a file ID.",
            )

        file_id = str(parsed["file_id"])

        try:

            found = find_file_by_id(file_id)

            if found is None:

                return (
                    None,
                    "Generated file was not found on disk.",
                )

            disk_path, display_filename = found

            if not disk_path.exists():

                return (
                    None,
                    "Generated file does not exist.",
                )

            if not disk_path.is_file():

                return (
                    None,
                    "Generated path is not a regular file.",
                )

            if disk_path.stat().st_size <= 0:

                return (
                    None,
                    "Generated file is empty.",
                )

            parsed["filename"] = display_filename

            return parsed, None

        except Exception as exc:

            logger.exception(
                "Generated file verification failed."
            )

            return None, str(exc)


    # -----------------------------------------------------
    # EXTRACT VERIFIED TOOL RESULT
    # -----------------------------------------------------

    def _extract_verified_tool_result(
        self,
        intermediate_steps: list[Any],
    ) -> tuple[
        Optional[dict[str, Any]],
        Optional[str],
    ]:

        last_error = None

        for _action, observation in reversed(
            intermediate_steps or []
        ):

            verified, error = self._verify_observation(
                observation
            )

            if verified is not None:
                return verified, None

            if error:
                last_error = error

        return None, last_error


    # -----------------------------------------------------
    # FORCED TOOL FALLBACK
    # -----------------------------------------------------

    def _forced_tool_fallback(
        self,
        prompt_text: str,
        selected_format: str,
        target_tool: Any,
    ) -> tuple[
        Optional[dict[str, Any]],
        Optional[str],
    ]:

        if self._llm is None:

            return None, "LLM client is not initialized."

        try:

            system_msg = SYSTEM_PROMPT.format(
                selected_format=selected_format,
                target_tool_name=target_tool.name,
            )

            forced_llm = self._llm.bind_tools(
                [target_tool],
                tool_choice=target_tool.name,
            )

            human_msg = (
                f"Selected format: {selected_format}\n\n"
                f"User description:\n{prompt_text}\n\n"
                f"Call the required tool: {target_tool.name}.\n"
                "Use its actual documented schema."
            )

            ai_msg = forced_llm.invoke(
                [
                    SystemMessage(content=system_msg),
                    HumanMessage(content=human_msg),
                ]
            )

            tool_calls = getattr(
                ai_msg,
                "tool_calls",
                None,
            ) or []

            if not tool_calls:

                return (
                    None,
                    "AI model did not return a tool call.",
                )

            selected_call = next(
                (
                    call for call in tool_calls
                    if call.get("name") == target_tool.name
                ),
                None,
            )

            if selected_call is None:

                return (
                    None,
                    "AI selected an unexpected generation tool.",
                )

            tool_args = selected_call.get("args") or {}

            if not isinstance(tool_args, dict):

                return (
                    None,
                    "Generation tool arguments must be a JSON object.",
                )

            observation = target_tool.invoke(tool_args)

            return self._verify_observation(observation)

        except Exception as exc:

            logger.exception(
                "Forced tool fallback failed."
            )

            return None, str(exc)


    # -----------------------------------------------------
    # GENERATE DOCUMENT
    # -----------------------------------------------------

    def generate(
        self,
        prompt: str,
        selected_format: str,
    ) -> dict[str, Any]:

        fmt = (
            (selected_format or "")
            .strip()
            .lower()
            .lstrip(".")
        )

        if fmt not in FORMAT_TOOL_MAP:

            return {
                "status": "error",
                "message": (
                    "Invalid document format. "
                    "Choose pptx, pdf, docx or xlsx."
                ),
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
                "message": (
                    "Please enter a document description "
                    "containing at least 3 characters."
                ),
                "format": fmt,
                "file_id": None,
                "filename": None,
                "download_url": None,
                "agent_output": None,
            }

        if not self.is_ready:

            raise RuntimeError(
                self._init_error
                or "Document AI Agent is not initialized."
            )

        target_tool = FORMAT_TOOL_MAP[fmt]

        executor = self._format_executors[fmt]

        try:

            result = executor.invoke(
                {
                    "input": (
                        f"Selected format: {fmt}\n\n"
                        f"User description:\n{clean_prompt}"
                    ),
                    "chat_history": [],
                }
            )

            agent_output = str(
                result.get("output") or ""
            ).strip()

            intermediate_steps = (
                result.get("intermediate_steps") or []
            )

            tool_data, tool_error = (
                self._extract_verified_tool_result(
                    intermediate_steps
                )
            )

            # Use fallback only when no generation result
            # or explicit tool error was returned.
            if tool_data is None and tool_error is None:

                tool_data, tool_error = (
                    self._forced_tool_fallback(
                        clean_prompt,
                        fmt,
                        target_tool,
                    )
                )

            if tool_data is None:

                return {
                    "status": "error",
                    "message": (
                        tool_error
                        or f"Failed to generate {fmt.upper()}."
                    ),
                    "format": fmt,
                    "file_id": None,
                    "filename": None,
                    "download_url": None,
                    "agent_output": agent_output or None,
                }

            file_id = str(tool_data["file_id"])

            filename = str(tool_data["filename"])

            success_message = str(
                tool_data.get("message")
                or f"Generated {filename} successfully."
            )

            return {
                "status": "success",
                "message": success_message,
                "format": fmt,
                "file_id": file_id,
                "filename": filename,
                "download_url": (
                    f"{config.BACKEND_BASE_URL}"
                    f"/download/{file_id}"
                ),
                "agent_output": (
                    agent_output or success_message
                ),
            }

        except Exception as exc:

            logger.exception(
                "Document generation failed for %s",
                fmt,
            )

            return {
                "status": "error",
                "message": str(exc),
                "format": fmt,
                "file_id": None,
                "filename": None,
                "download_url": None,
                "agent_output": None,
            }


    # -----------------------------------------------------
    # TEMPLATE MODIFICATION PLANNER
    # -----------------------------------------------------

    def plan_template_modifications(
        self,
        original_filename: str,
        file_format: str,
        extracted_content: dict[str, Any],
        instructions: str,
    ) -> dict[str, Any]:

        if self._llm is None:

            raise RuntimeError(
                self._init_error
                or "Document AI Agent is not initialized."
            )

        if not instructions or not instructions.strip():

            raise ValueError(
                "Template modification instructions cannot be empty."
            )

        serialized_context = json.dumps(
            extracted_content,
            ensure_ascii=False,
            default=str,
        )

        if len(serialized_context) > 24000:

            serialized_context = (
                serialized_context[:24000]
                + "... [truncated]"
            )

        human_prompt = (
            f"Original filename: {original_filename}\n\n"
            f"Original format: {file_format}\n\n"
            f"Extracted document structure:\n"
            f"{serialized_context}\n\n"
            f"User instructions:\n"
            f"{instructions.strip()}\n\n"
            "Return only the JSON modification plan."
        )

        try:

            response = self._llm.invoke(
                [
                    SystemMessage(
                        content=TEMPLATE_PLANNER_PROMPT
                    ),
                    HumanMessage(
                        content=human_prompt
                    ),
                ]
            )

            raw_text = str(
                getattr(response, "content", "") or ""
            ).strip()

            if isinstance(response.content, list):

                raw_text = "".join(
                    str(item.get("text", ""))
                    for item in response.content
                    if isinstance(item, dict)
                ).strip()

            # Remove Markdown code fences.
            if raw_text.startswith("```"):

                raw_text = re.sub(
                    r"^```(?:json)?\s*",
                    "",
                    raw_text,
                    flags=re.IGNORECASE,
                )

                raw_text = re.sub(
                    r"\s*```$",
                    "",
                    raw_text,
                ).strip()

            try:

                plan = json.loads(raw_text)

            except json.JSONDecodeError:

                match = re.search(
                    r"\{.*\}",
                    raw_text,
                    flags=re.DOTALL,
                )

                if not match:
                    raise ValueError(
                        "AI did not return a JSON modification plan."
                    )

                plan = json.loads(match.group(0))

            if not isinstance(plan, dict):

                raise ValueError(
                    "Modification plan must be a JSON object."
                )

            return plan

        except Exception:

            logger.exception(
                "Template modification planning failed."
            )

            raise


# =========================================================
# GLOBAL SERVICE INSTANCE
# =========================================================

agent_service = DocumentAgentService()
