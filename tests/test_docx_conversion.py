"""DOCX files whose text sits inside a layout table (#docx-tables).

content-core's DOCX reader walks top-level paragraphs only, so these documents
extract as empty text and the source failed with "Could not extract any text
content". content_process now falls back to pandoc for that case.
"""

from types import SimpleNamespace
from unittest.mock import AsyncMock, patch

import pytest
from content_core.common import ExtractionOutput

from open_notebook.graphs import source as source_graph
from open_notebook.utils import docx_conversion

# A one-cell table holding the text, as Word question sheets are laid out.
_DOCX_TABLE = "PK\x03\x04"  # not a real archive; the converter is stubbed in most tests


async def _run(state, extract, convert=None):
    settings = SimpleNamespace(
        youtube_preferred_languages=None,
        default_content_processing_engine_url=None,
        default_content_processing_engine_doc=None,
        docling_ocr=None,
        docling_formulas=None,
        docling_vision=None,
        docling_vision_url=None,
        docling_vision_model=None,
        docling_vision_prompt=None,
    )
    patches = [
        patch.object(
            source_graph.ContentSettings,
            "get_instance",
            new=AsyncMock(return_value=settings),
        ),
        patch.object(
            source_graph.ModelManager,
            "get_defaults",
            new=AsyncMock(
                return_value=SimpleNamespace(default_speech_to_text_model=None)
            ),
        ),
        patch.object(source_graph, "extract_content", new=extract),
        patch.object(
            source_graph,
            "docx_to_markdown",
            new=convert or AsyncMock(return_value=None),
        ),
    ]
    with patches[0], patches[1], patches[2], patches[3]:
        return await source_graph.content_process({"content_state": state})  # type: ignore[typeddict-item]


@pytest.fixture(autouse=True)
def _uploads_in_tmp(monkeypatch, tmp_path):
    monkeypatch.setattr(source_graph, "UPLOADS_FOLDER", str(tmp_path))


@pytest.mark.asyncio
async def test_empty_docx_extraction_falls_back_to_pandoc(tmp_path):
    docx = tmp_path / "worksheet.docx"
    docx.write_bytes(_DOCX_TABLE.encode())
    extract = AsyncMock(return_value=ExtractionOutput(title="worksheet.docx"))
    convert = AsyncMock(return_value="1. Find the scale factor.\n")

    state = await _run({"file_path": str(docx)}, extract, convert)

    convert.assert_awaited_once_with(str(docx))
    assert state["extraction"].content == "1. Find the scale factor.\n"
    assert state["extraction"].title == "worksheet.docx"


@pytest.mark.asyncio
async def test_empty_docx_without_pandoc_keeps_the_original_error(tmp_path):
    docx = tmp_path / "worksheet.docx"
    docx.write_bytes(_DOCX_TABLE.encode())
    extract = AsyncMock(return_value=ExtractionOutput(title="worksheet.docx"))

    with pytest.raises(ValueError, match="Could not extract any text content"):
        await _run({"file_path": str(docx)}, extract, AsyncMock(return_value=None))


@pytest.mark.asyncio
async def test_converter_ignores_non_docx_files(monkeypatch):
    """Only .docx goes to pandoc; PDFs and pasted text keep the old path."""
    monkeypatch.setattr(
        docx_conversion, "find_pandoc", lambda: pytest.fail("pandoc was called")
    )
    assert await docx_conversion.docx_to_markdown("/tmp/x.pdf") is None
    assert await docx_conversion.docx_to_markdown("") is None


def test_pandoc_conversion_flattens_a_table(monkeypatch, tmp_path):
    """Real pandoc run: the table is flattened, not emitted as a table."""
    pandoc = docx_conversion.find_pandoc()
    if not pandoc:
        pytest.skip("pandoc is not installed")

    from docx import Document

    path = tmp_path / "framed.docx"
    doc = Document()
    table = doc.add_table(rows=1, cols=2)
    table.cell(0, 0).text = "1."
    table.cell(0, 1).text = "Find the scale factor."
    doc.save(path)

    assert path.exists()
    # Sanity: the layout table is invisible to content-core's reader.
    assert not [p for p in Document(path).paragraphs if p.text.strip()]

    markdown = asyncio_run(docx_conversion.docx_to_markdown(str(path)))
    assert markdown is not None
    assert "Find the scale factor." in markdown
    assert "|" not in markdown


def asyncio_run(coro):
    import asyncio

    return asyncio.run(coro)
