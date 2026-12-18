from asyncio import to_thread
from collections import Counter
from collections.abc import AsyncGenerator
from contextlib import asynccontextmanager
from functools import partial
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Annotated

from fastmcp.dependencies import CurrentAccessToken, TokenClaim
from fastmcp.exceptions import ToolError
from fastmcp.server.auth import AccessToken
from fastmcp.tools import ToolResult, tool
from fastmcp.utilities.logging import get_logger
from fastmcp.utilities.types import Image
from mcp.types import ToolAnnotations
from pydantic import Field, JsonValue

from config import settings
from schemas.office import (
    Commands,
    CommandsResult,
    ExportFile,
    Format,
    PptxInventory,
    StartResult,
    Template,
    TemplateList,
)
from services import pptx
from services.officecli import lookup_reference, run_batch
from services.owui import exchange_token, upload_file
from services.project import (
    add_asset,
    apply_batch,
    create_project,
    fetch_document,
    load_project,
    templates,
)
from tools._batch import build_batch

logger = get_logger(__name__)

_active: Counter[str] = Counter()


@asynccontextmanager
async def _admitted(
    user_id: str,
) -> AsyncGenerator[None]:

    if (
        _active.total() >= settings.max_concurrent_requests
        or _active[user_id] >= settings.max_concurrent_requests_per_user
    ):
        raise ToolError(
            "The server is busy; nothing was changed. Retry in a moment."
        )

    _active[user_id] += 1

    try:
        yield
    except ToolError as error:
        # Otherwise only the model would see it.
        logger.warning("user %s: %s", user_id, error)
        raise
    finally:

        _active[user_id] -= 1

        if not _active[user_id]:
            del _active[user_id]


@tool(
    name="list_templates",
    description=(
        "List the stored templates with their format and, for PPTX, their "
        "slide masters. Use it when the user attached no file, then pick a "
        "template of the wanted format and, for PPTX, the slide master the "
        "user named. If several fit and the user named none, ask in one "
        "question instead of guessing. With none stored, ask the user to "
        "attach a file whose design to use."
    ),
    annotations=ToolAnnotations(read_only_hint=True, open_world_hint=False),
)
async def list_templates() -> TemplateList:

    listed: list[Template] = []

    for name, stored in templates.items():

        inventory = stored.inventory
        listed.append(Template(
            name=name,
            format=stored.module.FORMAT,
            slide_masters=(
                {master.index: master.name for master in inventory.slide_masters}
                if isinstance(inventory, PptxInventory) else None
            ),
        ))

    return TemplateList(templates=listed)


@tool(
    name="start_project",
    description=(
        "Start a project from a stored template (`template_name`) or an "
        "attached file (`file_id`), exactly one. Of an attached file only the "
        "design is used unless `keep_content`; the attachment never changes."
    ),
    annotations=ToolAnnotations(destructive_hint=False, open_world_hint=True),
)
async def start_project(
    template_name: Annotated[str | None, Field(
        default=None,
        description="From `list_templates`.",
    )],
    file_id: Annotated[str | None, Field(
        default=None,
        pattern=r"^[A-Za-z0-9-]{1,64}$",
        description=(
            "OpenWebUI file ID of the attachment; never a template name, "
            "never invented."
        ),
    )],
    keep_content: Annotated[bool, Field(
        default=False,
        description=(
            "Edit the attached file as it is instead of using only its "
            "design; workbooks keep their content either way."
        ),
    )],
    slide_master: Annotated[int | None, Field(
        default=None,
        ge=1,
        description=(
            "PPTX: index of the slide master the project is bound to; "
            "required with several, the call lists them when missing."
        ),
    )],
    token: Annotated[AccessToken, CurrentAccessToken()],
    user_id: Annotated[str, TokenClaim("sub")],
) -> StartResult:

    async with _admitted(user_id):

        owui_token = await exchange_token(token.token)

        with TemporaryDirectory() as scratch:

            directory = Path(scratch)

            match template_name, file_id:

                case str(), None:
                    if (stored := templates.get(template_name)) is None:
                        raise ToolError(
                            f"Template '{template_name}' not found. Pick one "
                            "from `list_templates`."
                        )
                    if keep_content:
                        raise ToolError(
                            "`keep_content` applies to attached files only; "
                            "leave it out for templates."
                        )
                    module, inventory = stored.module, stored.inventory
                    document = directory / f"document.{module.FORMAT}"
                    await to_thread(document.write_bytes, stored.document)
                    origin = f"template '{template_name}'"

                case None, str():
                    module, document = await fetch_document(
                        directory, file_id, owui_token,
                    )
                    if not keep_content:
                        await module.prepare(document)
                    inventory = await module.inventory(document)
                    origin = (
                        f"attached file '{file_id}'" if keep_content
                        else f"the design of attached file '{file_id}'"
                    )

                case _:
                    raise ToolError("Pass either `template_name` or `file_id`.")

            if isinstance(inventory, PptxInventory):
                inventory = pptx.bind(inventory, slide_master)
                # Only kept slides can stray from the bound slide master.
                if keep_content:
                    (deck,) = await run_batch(document, [pptx.DECK])
                    pptx.check(deck, inventory)
            elif slide_master is not None:
                raise ToolError("`slide_master` applies to PPTX designs only.")

            project_id = await create_project(document, inventory, owui_token)

    return StartResult(
        hint=(
            f"Project started from {origin}. "
            + (
                'Read its content first, e.g. {"command": "view", "mode": '
                '"outline"}. ' if keep_content else ""
            )
            + module.START_HINT
        ),
        project_id=project_id,
        format=module.FORMAT,
        inventory=inventory,
    )


@tool(
    name="get_reference",
    description=(
        "Look up OfficeCLI's reference (`help`) of a format. An element "
        "lists its paths, props and aliases; a verb in front keeps only the "
        "props of that verb; a verb alone lists its elements."
    ),
    annotations=ToolAnnotations(read_only_hint=True, open_world_hint=False),
)
async def get_reference(
    format: Annotated[Format, Field(
        description="Document format.",
    )],
    topic: Annotated[str, Field(
        pattern=r"^[a-z][a-z0-9-]*( [a-z][a-z0-9-]*)?$",
        description="Element, verb or both, e.g. `chart` or `add chart`.",
    )],
    user_id: Annotated[str, TokenClaim("sub")],
) -> str:

    async with _admitted(user_id):
        return await lookup_reference(format, topic)


def _strip_src_keys(
    value: JsonValue,
) -> JsonValue:

    # `.src` keys say where an `effective.*` value comes from and double a read.
    if isinstance(value, dict):
        return {
            key: _strip_src_keys(item)
            for key, item in value.items() if not key.endswith(".src")
        }

    if isinstance(value, list):
        return [_strip_src_keys(item) for item in value]

    return value


@tool(
    name="run_commands",
    description=(
        "Apply one atomic batch of OfficeCLI commands, a whole step at once: "
        "if one fails, nothing is applied and its error names the command "
        "index. Reads (get, query, view, validate, raw) return their output "
        "in `results`."
    ),
    annotations=ToolAnnotations(destructive_hint=True, open_world_hint=True),
)
async def run_commands(
    project_id: Annotated[str, Field(
        pattern=r"^[A-Za-z0-9-]{1,64}$",
        description="From `start_project`.",
    )],
    commands: Annotated[Commands, Field(
        min_length=1,
        max_length=500,
        description=(
            'OfficeCLI commands, e.g. [{"command": "add", "parent": "/", '
            '"type": "slide", "props": {"layout": "3"}}].'
        ),
    )],
    token: Annotated[AccessToken, CurrentAccessToken()],
    user_id: Annotated[str, TokenClaim("sub")],
) -> ToolResult:

    async with (
        _admitted(user_id),
        load_project(project_id, await exchange_token(token.token)) as project,
    ):
        batch = await build_batch(
            commands,
            fetch=partial(add_asset, project),
        )
        # Queries answer in lines unless the model asks for the JSON tree.
        if project.module.COMPACT_QUERY:
            for command in batch:
                if command["command"] == "query":
                    command.setdefault("compact", True)
        results = await apply_batch(project, batch)

    output = CommandsResult(
        results=[_strip_src_keys(result.get("output")) for result in results],
        warnings=[
            f"Command {result['index']}: {warning['message']}"
            for result in results for warning in result.get("warnings", [])
        ],
    )

    # Text only, or the response limit counts the result twice.
    return ToolResult(content=output.model_dump_json())


@tool(
    name="preview_project",
    description=(
        "Render the project as an image to check it for overflowing or "
        "overlapping content, empty placeholders and broken layouts. Use it "
        "after building or larger edits, not after every change."
    ),
    annotations=ToolAnnotations(read_only_hint=True, open_world_hint=False),
)
async def preview_project(
    project_id: Annotated[str, Field(
        pattern=r"^[A-Za-z0-9-]{1,64}$",
        description="From `start_project`.",
    )],
    page: Annotated[int | None, Field(
        default=None,
        ge=1,
        description=(
            "Slide (PPTX) or page (DOCX) in full size; omit for thumbnails "
            "of all, and always for XLSX, which shows its first sheet."
        ),
    )],
    token: Annotated[AccessToken, CurrentAccessToken()],
    user_id: Annotated[str, TokenClaim("sub")],
) -> ToolResult:

    async with (
        _admitted(user_id),
        load_project(project_id, await exchange_token(token.token)) as project,
    ):
        image = await project.module.preview(project.document, page)

    if project.module.FORMAT == "xlsx":
        subject = "The first sheet"
    else:
        subject = f"Page {page}" if page else "The whole document"

    # OpenWebUI shows the image to the user and, with Vision on, the model.
    return ToolResult(content=[
        (
            f"{subject} is attached as an image and shown to the user. It "
            "approximates Office's rendering: judge layout, overflow and "
            "missing or unreadable content, not exact colors or pixel details. "
            "If you cannot see the image, check with `view issues` instead. "
            "Fix what is wrong with `run_commands`, then call `export_project`."
        ),
        Image(data=image),
    ])


@tool(
    name="export_project",
    description=(
        "Upload the document to OpenWebUI for the user once the request is "
        "fully applied, not after each change (`validate` first if in "
        "doubt). Then pass its `path` to `display_file` if available, "
        "otherwise give the Markdown link `[name](path)`. The project stays "
        "editable; export again after later edits."
    ),
    annotations=ToolAnnotations(destructive_hint=False, open_world_hint=True),
)
async def export_project(
    project_id: Annotated[str, Field(
        pattern=r"^[A-Za-z0-9-]{1,64}$",
        description="From `start_project`.",
    )],
    file_name: Annotated[str, Field(
        min_length=1,
        max_length=60,
        pattern=r'^[^/\\:*?"<>|]+$',
        description="Stem without extension.",
    )],
    token: Annotated[AccessToken, CurrentAccessToken()],
    user_id: Annotated[str, TokenClaim("sub")],
) -> ExportFile:

    async with (
        _admitted(user_id),
        load_project(project_id, await exchange_token(token.token)) as project,
    ):
        upload_name = f"{file_name}.{project.module.FORMAT}"
        file_id, path = await upload_file(
            file_name=upload_name,
            data=await to_thread(project.document.read_bytes),
            metadata={},
            owui_token=project.owui_token,
        )

    return ExportFile(
        id=file_id,
        name=upload_name,
        path=path,
    )
