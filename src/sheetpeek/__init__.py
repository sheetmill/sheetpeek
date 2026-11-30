"""Render Excel workbooks as HTML, Markdown and terminal text, showing what Excel shows.

``read`` gives a :class:`Sheet`: the values Excel shows on opening, number formats, styles,
column widths, row heights and merged ranges of one worksheet. See ``ARCHITECTURE.md``.
"""

from __future__ import annotations

from sheetpeek._census import Presence
from sheetpeek._comment_model import Comment, NoteDraw, ThreadedComment
from sheetpeek._conditional_model import (
    Cfvo,
    ColorScale,
    ConditionalRule,
    DataBar,
    DataBarDraw,
    IconDraw,
    IconSet,
)
from sheetpeek._fill_border_model import (
    Borders,
    BorderStyle,
    Diagonal,
    Fill,
    Gradient,
    Pattern,
    PatternKind,
    RenderedBorders,
    Side,
    SlantedBorders,
)
from sheetpeek._filter_model import (
    AutoFilter,
    FilterButtonState,
    FilterColumn,
    SortBy,
    SortCondition,
)
from sheetpeek._hyperlink import Hyperlink, LinkSource
from sheetpeek._model import (
    Cell,
    CellKind,
    CellRange,
    CellStyle,
    CellValue,
    Column,
    Font,
    HorizontalAlignment,
    Row,
    Sheet,
    SheetState,
    VerticalAlignment,
)
from sheetpeek._notices import (
    FEATURES,
    SHOWN,
    Feature,
    Notice,
    NotShownWarning,
    Outcome,
    Reason,
    Support,
)
from sheetpeek._outline_model import Outline, OutlineMark, OutlineMarkKind, RenderedOutline
from sheetpeek._package import LimitError, PackageError, ReadLimits
from sheetpeek._picture_model import Image, Picture, PictureDraw
from sheetpeek._read import Book, open, read  # noqa: A004 - sheetpeek.open, like gzip.open
from sheetpeek._rendered import (
    Alignment,
    Gap,
    Mode,
    RangeEdge,
    RenderedCell,
    RenderedColumn,
    RenderedRow,
    RenderedSheet,
    SpillEdge,
    TextRun,
)
from sheetpeek._runs_model import TextSpan
from sheetpeek._sheets import NotAWorksheetError, SheetInfo
from sheetpeek._table_model import (
    DifferentialFormat,
    Table,
    TableStyle,
    TableStyleElement,
    TableStyleElementType,
    TableStyleInfo,
)
from sheetpeek._text_model import TextRule
from sheetpeek._view_model import SheetView
from sheetpeek.backends import Backend, notices, register_backend, render
from sheetpeek.backends.html._workbook import render_workbook

__version__ = "0.8.0"

__all__ = [
    "FEATURES",
    "SHOWN",
    "Alignment",
    "AutoFilter",
    "Backend",
    "Book",
    "BorderStyle",
    "Borders",
    "Cell",
    "CellKind",
    "CellRange",
    "CellStyle",
    "CellValue",
    "Cfvo",
    "ColorScale",
    "Column",
    "Comment",
    "ConditionalRule",
    "DataBar",
    "DataBarDraw",
    "Diagonal",
    "DifferentialFormat",
    "Feature",
    "Fill",
    "FilterButtonState",
    "FilterColumn",
    "Font",
    "Gap",
    "Gradient",
    "HorizontalAlignment",
    "Hyperlink",
    "IconDraw",
    "IconSet",
    "Image",
    "LimitError",
    "LinkSource",
    "Mode",
    "NotAWorksheetError",
    "NotShownWarning",
    "NoteDraw",
    "Notice",
    "Outcome",
    "Outline",
    "OutlineMark",
    "OutlineMarkKind",
    "PackageError",
    "Pattern",
    "PatternKind",
    "Picture",
    "PictureDraw",
    "Presence",
    "RangeEdge",
    "ReadLimits",
    "Reason",
    "RenderedBorders",
    "RenderedCell",
    "RenderedColumn",
    "RenderedOutline",
    "RenderedRow",
    "RenderedSheet",
    "Row",
    "Sheet",
    "SheetInfo",
    "SheetState",
    "SheetView",
    "Side",
    "SlantedBorders",
    "SortBy",
    "SortCondition",
    "SpillEdge",
    "Support",
    "Table",
    "TableStyle",
    "TableStyleElement",
    "TableStyleElementType",
    "TableStyleInfo",
    "TextRule",
    "TextRun",
    "TextSpan",
    "ThreadedComment",
    "VerticalAlignment",
    "__version__",
    "notices",
    "open",
    "read",
    "register_backend",
    "render",
    "render_workbook",
]
