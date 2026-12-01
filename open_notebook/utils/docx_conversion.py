"""Fallback DOCX -> Markdown conversion with pandoc.

content-core's DOCX reader walks only top-level paragraphs, so a document whose
text sits inside a layout table (the bordered frames Word question sheets and
exam papers are built from) extracts as empty text. pandoc reads the table; the
filter below flattens it into plain paragraphs, so a question number stays a
paragraph instead of becoming a table cell. Images are dropped: their alt text
is empty and the source text cannot carry them anyway.

Only used when content-core returned no text, so documents it already reads keep
their current output. Needs pandoc installed; without it the caller falls
through to its usual "no text" error.
"""

import asyncio
import os
import shutil
import subprocess
import tempfile
from typing import Optional

from loguru import logger

CONVERT_TIMEOUT = 120

_LUA_FILTER = r"""local function flatten_table(tbl)
  local rows = pandoc.List()
  for _, r in ipairs(tbl.head.rows) do rows:insert(r) end
  for _, body in ipairs(tbl.bodies) do
    for _, r in ipairs(body.head) do rows:insert(r) end
    for _, r in ipairs(body.body) do rows:insert(r) end
  end
  for _, r in ipairs(tbl.foot.rows) do rows:insert(r) end
  local blocks = pandoc.List()
  for _, row in ipairs(rows) do
    for _, cell in ipairs(row.cells) do
      for _, b in ipairs(cell.contents) do blocks:insert(b) end
    end
  end
  return blocks
end

local function tidy_math(el)
  el.text = el.text:gsub([[\text{([^}]*)}]], function(s)
    return [[\text{]] .. s:gsub('~', ' ') .. '}'
  end)
  return el
end

return {
  { Table = flatten_table },
  { Math = tidy_math, Image = function() return {} end },
}
"""


def find_pandoc() -> Optional[str]:
    """Path to pandoc, from $PANDOC or PATH; None when it is not installed."""
    configured = os.environ.get("PANDOC")
    if configured:
        return configured
    return shutil.which("pandoc")


def _convert(pandoc: str, file_path: str) -> str:
    with tempfile.TemporaryDirectory(prefix="open-notebook-docx-") as tmp:
        filter_path = os.path.join(tmp, "flatten.lua")
        with open(filter_path, "w", encoding="utf-8") as handle:
            handle.write(_LUA_FILTER)
        result = subprocess.run(
            [
                pandoc,
                file_path,
                "-f",
                "docx",
                "-t",
                "markdown-raw_html",
                "--wrap=none",
                f"--lua-filter={filter_path}",
            ],
            capture_output=True,
            timeout=CONVERT_TIMEOUT,
            check=False,
        )
    if result.returncode != 0:
        detail = result.stderr.decode("utf-8", errors="replace").strip()
        raise RuntimeError(detail[:200] or f"pandoc exited {result.returncode}")
    return result.stdout.decode("utf-8", errors="replace")


async def docx_to_markdown(file_path: str) -> Optional[str]:
    """Markdown for a .docx, or None when pandoc is missing or cannot read it.

    Runs in a thread: subprocess support on the running event loop is not
    guaranteed (Windows workers), and content-core reads DOCX the same way.
    """
    if not file_path or not file_path.lower().endswith(".docx"):
        return None

    pandoc = find_pandoc()
    if not pandoc:
        logger.warning(
            "Cannot read this DOCX with pandoc: pandoc is not installed. "
            "Install it or set PANDOC to the binary's path."
        )
        return None

    try:
        text = await asyncio.get_running_loop().run_in_executor(
            None, _convert, pandoc, file_path
        )
    except Exception as e:
        logger.warning(f"pandoc could not convert {file_path}: {e}")
        return None
    return text if text.strip() else None
