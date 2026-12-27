"""Tests for the cross-platform (python-docx) tools.

These tests do not require Microsoft Word or any live application; they
exercise the file-based tools against temporary .docx files.
"""
import asyncio
import json

import pytest
from docx import Document

from word_document_server.tools.comment_tools import get_all_comments
from word_document_server.tools.comment_write_tools import add_comment
from word_document_server.tools.content_tools import (
    add_heading,
    add_paragraph,
    add_table,
    delete_paragraph,
    search_and_replace,
)
from word_document_server.tools.document_tools import (
    create_document,
    get_document_info,
    get_document_text,
)
from word_document_server.tools.format_tools import format_text


def run(coro):
    return asyncio.run(coro)


@pytest.fixture
def doc_path(tmp_path):
    return str(tmp_path / "sample.docx")


def test_create_document_with_metadata_and_read_back(doc_path):
    result = run(create_document(doc_path, title="My Title", author="Tester"))
    assert "created successfully" in result.lower()

    doc = Document(doc_path)
    assert doc.core_properties.title == "My Title"
    assert doc.core_properties.author == "Tester"

    info = json.loads(run(get_document_info(doc_path)))
    assert info["title"] == "My Title"
    assert info["author"] == "Tester"


def test_add_heading_and_paragraph(doc_path):
    run(create_document(doc_path))

    assert "added" in run(add_heading(doc_path, "Chapter 1", level=1)).lower()
    assert "added" in run(add_paragraph(doc_path, "Hello world")).lower()

    doc = Document(doc_path)
    assert [p.text for p in doc.paragraphs] == ["Chapter 1", "Hello world"]
    assert doc.paragraphs[0].style.name == "Heading 1"

    text = run(get_document_text(doc_path))
    assert text.splitlines() == ["Chapter 1", "Hello world"]


def test_add_paragraph_formatting(doc_path):
    run(create_document(doc_path))

    run(add_paragraph(
        doc_path,
        "Formatted",
        font_name="Arial",
        font_size=14,
        bold=True,
        italic=True,
        color="FF0000",
    ))

    run_ = Document(doc_path).paragraphs[0].runs[0]
    assert run_.text == "Formatted"
    assert run_.bold is True
    assert run_.italic is True
    assert run_.font.name == "Arial"
    assert run_.font.size.pt == 14
    assert str(run_.font.color.rgb) == "FF0000"


def test_add_table_with_data(doc_path):
    run(create_document(doc_path))

    result = run(add_table(doc_path, rows=2, cols=2, data=[["A", "B"], ["1", "2"]]))
    assert "added" in result.lower()

    doc = Document(doc_path)
    assert len(doc.tables) == 1
    table = doc.tables[0]
    assert len(table.rows) == 2
    assert len(table.columns) == 2
    assert table.cell(0, 0).text == "A"
    assert table.cell(0, 1).text == "B"
    assert table.cell(1, 0).text == "1"
    assert table.cell(1, 1).text == "2"


def test_search_and_replace_all_occurrences(doc_path):
    run(create_document(doc_path))
    run(add_paragraph(doc_path, "foo bar foo"))

    result = run(search_and_replace(doc_path, "foo", "baz"))
    assert "Replaced 2 occurrence(s)" in result
    assert Document(doc_path).paragraphs[0].text == "baz bar baz"

    no_match = run(search_and_replace(doc_path, "missing", "x"))
    assert "No occurrences" in no_match


def test_delete_paragraph(doc_path):
    run(create_document(doc_path))
    run(add_paragraph(doc_path, "First"))
    run(add_paragraph(doc_path, "Second"))

    result = run(delete_paragraph(doc_path, 0))
    assert "deleted successfully" in result.lower()
    assert [p.text for p in Document(doc_path).paragraphs] == ["Second"]

    invalid = run(delete_paragraph(doc_path, 5))
    assert "Invalid paragraph index" in invalid


def test_format_text_range(doc_path):
    run(create_document(doc_path))
    run(add_paragraph(doc_path, "Hello World"))

    result = run(format_text(doc_path, 0, 0, 5, bold=True, font_size=18, color="blue"))
    assert "formatted successfully" in result.lower()

    runs = [r for r in Document(doc_path).paragraphs[0].runs if r.text]
    assert [r.text for r in runs] == ["Hello", " World"]
    assert runs[0].bold is True
    assert runs[0].font.size.pt == 18
    assert str(runs[0].font.color.rgb) == "0000FF"
    assert runs[1].bold is not True


def test_add_and_list_comments(doc_path):
    run(create_document(doc_path))
    run(add_paragraph(doc_path, "Payment is due within 30 days."))

    add_result = json.loads(run(add_comment(
        doc_path,
        target_text="30 days",
        comment_text="Should we extend this to 45 days?",
        author="Jane Smith",
        initials="JS",
    )))
    assert add_result["success"] is True

    comments = json.loads(run(get_all_comments(doc_path)))
    assert comments["success"] is True
    assert comments["total_comments"] == 1
    assert comments["comments"][0]["text"] == "Should we extend this to 45 days?"
    assert comments["comments"][0]["author"] == "Jane Smith"
