from pathlib import Path
from xml.etree.ElementTree import fromstring

from fastmcp.exceptions import ToolError

from schemas.office import DocxInventory
from services.officecli import run_batch, screenshot

FORMAT = "docx"
INVENTORY = DocxInventory
COMPACT_QUERY = True

START_HINT = (
    "Use style IDs from `inventory`, the custom ones first, and check the "
    "result with `view text`. Each heading, paragraph and list item is its "
    "own block with a `style`. New blocks go into `/body` and are appended "
    "unless `index`, `after` or `before` say otherwise. Paths are 1-based, "
    "`index` in add/move is 0-based. Charts take `chartType` (`column` is "
    "vertical, `bar` horizontal), `categories` \"Q1,Q2\" and `data` "
    "\"Revenue:1,2;Costs:3,4\"; tables `data` \"H1,H2;r1c1,r1c2\", a cell with "
    "a comma in double quotes, e.g. `\"0,30 €\"`; images `src` "
    "\"file:<file_id>\" from attached files; comments are `add` type `comment` "
    "with the props `text` and `author` and the paragraph's path, e.g. "
    "`/body/p[1]`, as `parent`. Change colors and fonts only when the user "
    "asks or text would be unreadable, then with theme colors such as "
    "`accent1`. A `query` answers one line per match with shortened text; its "
    "`fields` add `get`'s format keys, e.g. \"style,effective.size\", and "
    "`\"compact\": false` gives the JSON tree. `get_reference` documents "
    "elements and props."
)

_DOCUMENT = "/document"


async def prepare(
    file: Path,
) -> None:

    (document,) = await run_batch(file, [
        {"command": "raw", "part": _DOCUMENT},
    ])

    body = fromstring(document["output"]).find("{*}body")

    if body is None:
        raise ToolError("The Word document has no body. Use another file.")

    sections = [
        block for block in body if block.find("{*}pPr/{*}sectPr") is not None
    ]
    commands: list[dict] = []

    if any(
        block not in sections and not block.tag.endswith("}sectPr")
        for block in body
    ):
        commands.append({
            "command": "raw-set", "part": _DOCUMENT, "action": "remove",
            "xpath": "//w:body/*[not(self::w:sectPr) and not(w:pPr/w:sectPr)]",
        })

    # Keep section properties, not text, fields or images in their paragraphs.
    if any(
        not child.tag.endswith("}pPr")
        for paragraph in sections for child in paragraph
    ):
        commands.append({
            "command": "raw-set", "part": _DOCUMENT, "action": "remove",
            "xpath": "//w:body/w:p[w:pPr/w:sectPr]/*[not(self::w:pPr)]",
        })

    if commands:
        await run_batch(file, commands)


async def inventory(
    file: Path,
) -> DocxInventory:

    (styles,) = await run_batch(file, [
        {"command": "query", "selector": "style"},
    ])

    groups = DocxInventory(
        custom_paragraph_styles=[],
        custom_table_styles=[],
        builtin_paragraph_styles=[],
        builtin_table_styles=[],
    )

    for style in styles["output"]["results"]:

        properties = style["format"]

        match properties.get("type"), bool(properties.get("customStyle")):
            case "paragraph", True:
                groups.custom_paragraph_styles.append(properties["id"])
            case "table", True:
                groups.custom_table_styles.append(properties["id"])
            case "paragraph", False:
                groups.builtin_paragraph_styles.append(properties["id"])
            case "table", False:
                groups.builtin_table_styles.append(properties["id"])

    return groups


async def preview(
    file: Path,
    page: int | None,
) -> bytes:

    if page:
        return await screenshot(file, "--page", str(page))

    return await screenshot(file, "--grid")
