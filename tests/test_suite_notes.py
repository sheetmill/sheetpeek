"""The capture suites ``note_marks`` and ``note_boxes`` (ARCHITECTURE.md §4.23), without Excel:
the workbooks read back through xlio as built."""

import pytest

pytest.importorskip("openpyxl")

import xlio
from capture import note_boxes, note_marks


@pytest.fixture(scope="module", params=[note_marks, note_boxes], ids=lambda m: m.__name__)
def read(request, tmp_path_factory):
    suite = request.param
    path = tmp_path_factory.mktemp(suite.__name__.rsplit(".", 1)[1]) / "notes.xlsx"
    suite.build(path)
    with xlio.open(path) as book:
        sheet = book.sheets[0] if hasattr(book, "sheets") else book.sheet(book.sheet_names[0])
        yield suite, sheet.comments, sheet.threaded_comments, sheet.legacy_drawing


def test_every_note_and_thread_reads_back(read):
    suite, comments, threads, vml = read
    notes = [case.note for case in suite.CASES]
    assert [c.ref for c in comments] == [n.ref for n in notes]
    threaded = [n for n in notes if n.thread is not None]
    assert [t.ref for t in threads] == [n.ref for n in threaded for _ in n.thread.comments]
    # a thread's placeholder note is by tc={id}, its uid the thread's first comment's id
    by_ref = {c.ref: c for c in comments}
    for thread in (t for t in threads if t.parent_id is None):
        assert by_ref[thread.ref].author == f"tc={thread.id}"
        assert by_ref[thread.ref].uid == thread.id
    replies = [t for t in threads if t.parent_id is not None]
    assert all(t.person is not None for t in threads)
    assert len(replies) == sum(len(n.thread.comments) - 1 for n in threaded)
    assert len(vml.shapes) == len(notes)


def test_each_shown_note_is_visible_and_anchored_as_written(read):
    suite, _, _, vml = read
    for case, shape in zip(suite.CASES, vml.shapes, strict=True):
        assert shape.visible == case.note.visible, case.name
        anchor = case.note.anchor
        assert (tuple(shape.anchor) if shape.anchor else None) == anchor, case.name
