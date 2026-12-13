from pathlib import Path

from schemas.office import Sheet, XlsxInventory
from services.officecli import run_batch, screenshot

FORMAT = "xlsx"
INVENTORY = XlsxInventory
# OfficeCLI has no compact xlsx query; `view text` is its compact form.
COMPACT_QUERY = False

START_HINT = (
    "Sheets, values and formulas of the design are kept; `inventory.sheets` "
    "counts their rows. Check the result with `view`. `import` with the "
    "sheet's path as `parent`, `text` (CSV, a command field) and the props "
    "`startCell` and `header` fills a block; `set` with the props `value` or "
    "`formula` one cell. Charts take `chartType` (`column` is vertical, `bar` "
    "horizontal), `dataRange` \"A1:B3\" and `anchor` \"D2:J18\"; images `src` "
    "\"file:<file_id>\" from attached files; comments are `add` type `comment` "
    "with the props `text` and `author` and the cell's path as `parent`, e.g. "
    "`/Sheet1/B2`. Change colors and fonts only when the user asks or text "
    "would be unreadable, then with theme colors such as `accent1`. "
    "`get_reference` documents elements and props."
)


async def prepare(
    file: Path,
) -> None:

    # Sheets, formulas and validation are workbook logic; nothing is removed.
    pass


async def inventory(
    file: Path,
) -> XlsxInventory:

    (sheets,) = await run_batch(file, [
        {"command": "query", "selector": "sheet"},
    ])

    return XlsxInventory(sheets=[
        Sheet(name=sheet["path"].removeprefix("/"), rows=sheet["childCount"])
        for sheet in sheets["output"]["results"]
    ])


async def preview(
    file: Path,
    page: int | None,
) -> bytes:

    if page:
        return await screenshot(file, "--page", str(page))

    # OfficeCLI refuses `--grid` for a workbook.
    return await screenshot(file)
