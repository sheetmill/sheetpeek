"""Notes and threaded comments: the read model's types (``Sheet.comments``, §4.23).

Their fields take xlio's names: a :class:`Comment` joins xlio's ``Comment`` and its box's
``VmlShape``, as :class:`~sheetpeek.Picture` joins xlio's drawing object and picture.
"""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass, field
from typing import TYPE_CHECKING

import xlio

if TYPE_CHECKING:
    from sheetpeek._runs_model import TextSpan


@dataclass(frozen=True, slots=True)
class Comment:
    """A note on a cell: what Excel calls a note (the comments part), with its box.

    A threaded comment's placeholder note (author ``tc={id}``, ``uid`` the thread's id) is one
    too, as the file holds it; Excel shows the thread instead (:class:`ThreadedComment`). The
    box's fields are its VML shape's (``xlio.VmlShape``), joined by the shape's row and column;
    a note without a shape has them empty.

    Attributes:
        ref: The cell, as ``C3``.
        author: The author's name, or ``None`` when ``author_id`` leads nowhere.
        author_id: The index into the part's authors, or ``None``.
        text: The text in runs, each in its resolved font.
        uid: ``xr:uid``, which a thread's placeholder note shares with the thread, or ``None``.
        anchor: ``x:Anchor``'s eight numbers (left column, its offset in pixels, top row, its
            offset, right column, offset, bottom row, offset, all 0-based), or ``None``.
        visible: ``x:Visible``: the box is shown, not only on hover.
        style: The shape's ``style`` as written (its place and size without an anchor), or
            ``None``.
        attributes: The shape's attributes as written (``fillcolor``, ``strokecolor``, ...).
        fill: ``v:fill``'s attributes, or ``None``.
        stroke: ``v:stroke``'s attributes, or ``None``.
        shadow: ``v:shadow``'s attributes, or ``None``.
    """

    ref: str
    author: str | None = None
    author_id: int | None = None
    text: tuple[TextSpan, ...] = ()
    uid: str | None = None
    anchor: tuple[int, ...] | None = None
    visible: bool = False
    style: str | None = None
    attributes: Mapping[str, str] = field(default_factory=dict)
    fill: Mapping[str, str] | None = None
    stroke: Mapping[str, str] | None = None
    shadow: Mapping[str, str] | None = None


@dataclass(frozen=True, slots=True)
class ThreadedComment:
    """One comment of a thread on a cell (the threaded comments part), in file order.

    Attributes:
        ref: The cell, as ``C3``.
        id: Its id, or ``None``.
        parent_id: The thread's first comment's id, for a reply; ``None`` for the first.
        person_id: Its author's id, or ``None``.
        person: Its author (``xlio.Person``: ``id``, ``display_name``, ``user_id``,
            ``provider_id``), or ``None`` when the id leads nowhere.
        date: The time written (``dT``), as written, or ``None``.
        done: The thread is resolved (on its first comment).
        text: The text.
    """

    ref: str
    id: str | None = None
    parent_id: str | None = None
    person_id: str | None = None
    person: xlio.Person | None = None
    date: str | None = None
    done: bool = False
    text: str = ""
