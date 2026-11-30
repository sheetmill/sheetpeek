"""Notes and threaded comments in the read model (``Sheet.comments``, ARCHITECTURE.md §4.23)."""

import pytest

import sheetpeek

openpyxl = pytest.importorskip("openpyxl")

from capture.notes import Note, Run, Thread, add_notes  # noqa: E402

from tests.workbooks import rewrite, save  # noqa: E402


def _book(tmp_path, *notes, cells=("A1",)):
    wb = openpyxl.Workbook()
    for cell in cells:
        wb.active[cell] = 1
    path = save(wb, tmp_path / f"notes{len(list(tmp_path.iterdir()))}.xlsx")
    add_notes(path, list(notes))
    return path


def test_a_note_reads_with_its_runs_and_its_box(tmp_path):
    path = _book(tmp_path, Note("C3", (Run("Ann:", bold=True), Run("\ntext", font="Arial",
                                                                   size=12, color="C00000")),
                                visible=True, anchor=(3, 15, 1, 10, 5, 15, 5, 4)))  # fmt: skip
    [note] = sheetpeek.read(path).comments
    assert (note.ref, note.author, note.author_id, note.visible) == ("C3", "Ann", 0, True)
    assert note.anchor == (3, 15, 1, 10, 5, 15, 5, 4)
    assert [(s.text, s.font.name, s.font.size, s.font.bold) for s in note.text] == [
        ("Ann:", "Tahoma", 9.0, True), ("\ntext", "Arial", 12.0, False)]  # fmt: skip
    assert note.text[1].font.color == "C00000"
    assert note.attributes["fillcolor"] == "#ffffe1"
    assert note.shadow == {"on": "t", "color": "black", "obscured": "t"}
    assert note.stroke is None


def test_a_note_without_an_anchor_or_a_box(tmp_path):
    path = _book(tmp_path, Note("B2", (Run("x"),), shadow=False))
    [note] = sheetpeek.read(path).comments
    assert (note.anchor, note.visible, note.shadow) == (None, False, None)
    assert note.style.startswith("position:absolute;margin-left:59.25pt")
    # a note whose VML shape is missing reads with no box
    button = 'ObjectType="Button"'
    rewrite(path, "xl/drawings/vmlDrawing1.vml", lambda t: t.replace('ObjectType="Note"', button))
    [bare] = sheetpeek.read(path).comments
    assert (bare.anchor, bare.style, bare.attributes) == (None, None, {})


def test_a_run_without_properties_takes_the_normal_font(tmp_path):
    path = _book(tmp_path, Note("B2", (Run("plain"),)))
    rewrite(path, "xl/comments1.xml",
            lambda t: t.replace(t[t.index("<r>"):t.index("<t ")], "<r>"))  # fmt: skip
    sheet = sheetpeek.read(path)
    [span] = sheet.comments[0].text
    assert (span.text, span.font) == ("plain", sheet.normal_font)


def test_a_thread_reads_in_order_beside_its_placeholder_note(tmp_path):
    path = _book(tmp_path, Note("C3", thread=Thread((("Ann", "first"), ("Bob", "reply")),
                                                    done=True)))  # fmt: skip
    sheet = sheetpeek.read(path)
    [placeholder] = sheet.comments
    first, reply = sheet.threaded_comments
    assert placeholder.author == f"tc={first.id}" == f"tc={placeholder.uid}"
    assert (first.text, first.person.display_name, first.done, first.parent_id) == (
        "first", "Ann", True, None)  # fmt: skip
    assert (reply.text, reply.person.display_name, reply.parent_id) == ("reply", "Bob", first.id)


def test_a_sheet_without_notes_has_none(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    sheet = sheetpeek.read(save(wb, tmp_path / "plain.xlsx"))
    assert (sheet.comments, sheet.threaded_comments) == ((), ())


def test_a_note_on_a_reference_that_is_no_cell_reads_without_a_box(tmp_path):
    path = _book(tmp_path, Note("B2", (Run("x"),)))
    rewrite(path, "xl/comments1.xml", lambda t: t.replace('ref="B2"', 'ref="B2:C3"'))
    [note] = sheetpeek.read(path).comments
    assert (note.ref, note.anchor, note.attributes) == ("B2:C3", None, {})
