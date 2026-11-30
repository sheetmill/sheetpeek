"""Notes and threaded comments written into a saved workbook, as Excel writes them.

openpyxl writes a note with VML of its own (no ``x:Anchor``, no shadow) and no threaded comments;
the capture suites write the parts themselves. :func:`add_notes` adds to a sheet of a saved
workbook: the comments part (each note's runs, and for a thread its placeholder note, whose
author is ``tc={id}`` and whose ``xr:uid`` is the thread's id), the VML part (each note's box in
Excel's own look unless a case changes it), and for threads the threaded comments part and the
workbook's persons part, with their relationships and content types.

A note's ``anchor`` is ``x:Anchor``'s eight numbers as Excel writes them: left column, its offset
in pixels, top row, its offset, right column, offset, bottom row, offset, all 0-based.
"""

from __future__ import annotations

import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from xml.sax.saxutils import escape

from capture import xmlform

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
TC = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"
XR = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
REL_COMMENTS = f"{R}/comments"
REL_VML = f"{R}/vmlDrawing"
REL_THREADED = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment"
REL_PERSON = "http://schemas.microsoft.com/office/2017/10/relationships/person"
PLACEHOLDER = (
    "[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; "
    "however, any edits to it will get removed if the file is opened in a newer version of "
    "Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n\nComment:\n    "
)
"""The text Excel writes in a thread's placeholder note, before the first comment's text."""


@dataclass(frozen=True)
class Run:
    """A run of a note's text, in Excel's note font unless a case changes it."""

    text: str
    bold: bool = False
    font: str = "Tahoma"
    size: float = 9
    color: str | None = None
    """``RRGGBB``, or ``None`` for Excel's ``indexed="81"``."""


@dataclass(frozen=True)
class Thread:
    """A threaded comment and its replies: (person, text) in order."""

    comments: tuple[tuple[str, str], ...]
    done: bool = False


@dataclass(frozen=True)
class Note:
    """One note (or a thread's placeholder) on cell ``ref``."""

    ref: str
    runs: tuple[Run, ...] = ()
    author: str = "Ann"
    visible: bool = False
    anchor: tuple[int, int, int, int, int, int, int, int] | None = None
    """``x:Anchor``; ``None`` writes none (the box placed by ``style`` alone, as openpyxl's)."""
    style: str = "margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt"
    """The shape's place and size in its ``style``, which Excel writes beside the anchor."""
    fill: str = "#ffffe1"
    stroke: tuple[str, str] | None = None
    """``(color, weight)`` of a ``v:stroke``, or ``None`` for Excel's default line."""
    shadow: bool = True
    thread: Thread | None = None
    ids: tuple[str, ...] = field(default=())
    """The thread's comments' ids (``{GUID}``), set by :func:`add_notes`."""


def _guid(kind: int, k: int) -> str:
    return f"{{{kind:08X}-0000-4000-8000-{k:012X}}}"


def _color(run: Run) -> str:
    return f'<color rgb="FF{run.color}"/>' if run.color else '<color indexed="81"/>'


def _runs(runs: tuple[Run, ...]) -> str:
    out = []
    for run in runs:
        bold = "<b/>" if run.bold else ""
        props = f'<rPr>{bold}<sz val="{run.size:g}"/>{_color(run)}<rFont val="{run.font}"/>'
        props += '<family val="2"/></rPr>'
        out.append(f'<r>{props}<t xml:space="preserve">{escape(run.text)}</t></r>')
    return "".join(out)


def _comments(notes: list[Note]) -> str:
    authors = list(dict.fromkeys(n.author for n in notes))
    items = []
    for k, note in enumerate(notes):
        uid = note.ids[0] if note.ids else _guid(0xC0, k + 1)
        if note.thread is not None:
            first = note.thread.comments[0][1]
            text = f"<t>{escape(PLACEHOLDER + first)}</t>"
        else:
            text = _runs(note.runs)
        items.append(
            f'<comment ref="{note.ref}" authorId="{authors.index(note.author)}" shapeId="0" '
            f'xr:uid="{uid}"><text>{text}</text></comment>'
        )
    names = "".join(f"<author>{escape(a)}</author>" for a in authors)
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<comments xmlns="{MAIN}" xmlns:mc="{MC}" mc:Ignorable="xr" xmlns:xr="{XR}">'
        f"<authors>{names}</authors><commentList>{''.join(items)}</commentList></comments>"
    )


def _cell(ref: str) -> tuple[int, int]:
    """(row, column), 0-based."""
    letters = ref.rstrip("0123456789")
    column = 0
    for letter in letters:
        column = column * 26 + ord(letter) - 64
    return int(ref[len(letters) :]) - 1, column - 1


def _vml(notes: list[Note]) -> str:
    shapes = []
    for k, note in enumerate(notes):
        row, column = _cell(note.ref)
        visibility = "visible" if note.visible else "hidden"
        stroke = (
            f'<v:stroke color="{note.stroke[0]}" weight="{note.stroke[1]}"/>' if note.stroke else ""
        )
        shadow = '<v:shadow on="t" color="black" obscured="t"/>' if note.shadow else ""
        anchor = (
            f"<x:Anchor>{', '.join(str(n) for n in note.anchor)}</x:Anchor>"
            if note.anchor is not None
            else ""
        )
        shapes.append(
            f'<v:shape id="_x0000_s{1025 + k}" type="#_x0000_t202" '
            f"style='position:absolute;{note.style};z-index:{k + 1};visibility:{visibility}' "
            f'fillcolor="{note.fill}" o:insetmode="auto">'
            f'<v:fill color2="{note.fill}"/>{stroke}{shadow}<v:path o:connecttype="none"/>'
            "<v:textbox style='mso-direction-alt:auto'><div style='text-align:left'></div>"
            '</v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/>'
            f"{anchor}<x:AutoFill>False</x:AutoFill><x:Row>{row}</x:Row>"
            f"<x:Column>{column}</x:Column>{'<x:Visible/>' if note.visible else ''}"
            "</x:ClientData></v:shape>"
        )
    return (
        '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:'
        'office" xmlns:x="urn:schemas-microsoft-com:office:excel">'
        '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>'
        '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" '
        'path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/>'
        '<v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>'
        f"{''.join(shapes)}</xml>"
    )


def _threaded(notes: list[Note], persons: list[str]) -> str:
    items = []
    for note in notes:
        if note.thread is None:
            continue
        for k, ((person, text), cid) in enumerate(zip(note.thread.comments, note.ids, strict=True)):
            parent = f' parentId="{note.ids[0]}"' if k else ""
            done = ' done="1"' if note.thread.done and not k else ""
            items.append(
                f'<threadedComment ref="{note.ref}" dT="2026-11-11T10:0{k}:00.00" '
                f'personId="{_guid(0xBE, persons.index(person) + 1)}" id="{cid}"{parent}{done}>'
                f"<text>{escape(text)}</text></threadedComment>"
            )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<ThreadedComments xmlns="{TC}" xmlns:x="{MAIN}">{"".join(items)}</ThreadedComments>'
    )


def _persons(persons: list[str]) -> str:
    people = "".join(
        f'<person displayName="{escape(p)}" id="{_guid(0xBE, k + 1)}" userId="{escape(p)}" '
        'providerId="None"/>'
        for k, p in enumerate(persons)
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<personList xmlns="{TC}" xmlns:x="{MAIN}">{people}</personList>'
    )


def add_notes(path: Path, notes: list[Note] | tuple[Note, ...], sheet: int = 1) -> None:
    """Add ``notes`` (threads' placeholders among them) to sheet ``sheet`` of a saved workbook."""
    placed = []
    for k, note in enumerate(notes):
        if note.thread is not None:
            ids = tuple(_guid(0x7C + k, j + 1) for j in range(len(note.thread.comments)))
            placed.append(Note(**{**note.__dict__, "ids": ids, "author": f"tc={ids[0]}"}))
        else:
            placed.append(note)
    persons = list(
        dict.fromkeys(p for n in placed if n.thread is not None for p, _ in n.thread.comments)
    )
    with zipfile.ZipFile(path) as archive:
        items = [(info, archive.read(info.filename)) for info in archive.infolist()]
    names = {info.filename for info, _ in items}
    comments = f"xl/comments{sheet}.xml"
    vml = f"xl/drawings/vmlDrawing{sheet}.vml"
    threaded = f"xl/threadedComments/threadedComment{sheet}.xml"
    for part in (comments, vml, threaded):
        if part in names:
            raise ValueError(f"{part} exists already")
    sheet_part = f"xl/worksheets/sheet{sheet}.xml"
    sheet_rels = f"xl/worksheets/_rels/sheet{sheet}.xml.rels"
    rels = (
        f'<Relationship Id="rIdNotes1" Type="{REL_COMMENTS}" Target="../comments{sheet}.xml"/>'
        f'<Relationship Id="rIdVml1" Type="{REL_VML}" Target="../drawings/vmlDrawing{sheet}.vml"/>'
    )
    if persons:
        rels += (
            f'<Relationship Id="rIdThreads1" Type="{REL_THREADED}" '
            f'Target="../threadedComments/threadedComment{sheet}.xml"/>'
        )
    types = (
        f'<Override PartName="/{comments}" ContentType="application/vnd.openxmlformats-'
        'officedocument.spreadsheetml.comments+xml"/>'
    )
    if persons:
        types += (
            f'<Override PartName="/{threaded}" '
            'ContentType="application/vnd.ms-excel.threadedcomments+xml"/>'
            '<Override PartName="/xl/persons/person.xml" '
            'ContentType="application/vnd.ms-excel.person+xml"/>'
        )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for info, data in items:
            if info.filename == sheet_part:
                text = xmlform.standard_form(data.decode("utf-8"))
                if 'xmlns:r="' not in text.split(">", 2)[1] + text.split(">", 2)[0]:
                    text = text.replace("<worksheet ", f'<worksheet xmlns:r="{R}" ', 1)
                later = (
                    "legacyDrawingHF|drawingHF|picture|oleObjects|controls|webPublishItems|"
                    "tableParts|extLst"
                )
                found = re.search(rf"<({later})\b", text)
                at = found.start() if found else text.rindex("</worksheet>")
                data = (text[:at] + '<legacyDrawing r:id="rIdVml1"/>' + text[at:]).encode()
            elif info.filename == "[Content_Types].xml":
                text = data.decode("utf-8")
                if 'Extension="vml"' not in text:
                    types += (
                        '<Default Extension="vml" '
                        'ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>'
                    )
                data = text.replace("</Types>", types + "</Types>").encode()
            elif info.filename == sheet_rels:
                data = data.decode().replace("</Relationships>", rels + "</Relationships>").encode()
            elif info.filename == "xl/_rels/workbook.xml.rels" and persons:
                person = (
                    f'<Relationship Id="rIdPersons1" Type="{REL_PERSON}" '
                    'Target="persons/person.xml"/>'
                )
                data = (
                    data.decode().replace("</Relationships>", person + "</Relationships>").encode()
                )
            archive.writestr(info, data)
        if sheet_rels not in names:
            archive.writestr(
                sheet_rels,
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                f'<Relationships xmlns="{PKG}">{rels}</Relationships>',
            )
        archive.writestr(comments, _comments(placed))
        archive.writestr(vml, _vml(placed))
        if persons:
            archive.writestr(threaded, _threaded(placed, persons))
            archive.writestr("xl/persons/person.xml", _persons(persons))
