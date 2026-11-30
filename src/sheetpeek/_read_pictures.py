"""A sheet's pictures from xlio's drawing (§4.22): what they are, their bytes left in the book."""

from __future__ import annotations

from typing import Any

import xlio

from sheetpeek._picture_model import Image, Picture


def read_pictures(source: xlio.Sheet, parts: Any) -> tuple[Picture, ...]:
    """The sheet's pictures in z-order, each able to read its image from ``parts`` on demand.

    Only ``xdr:pic`` objects: charts, shapes and the drawing's other objects are reported, not
    read (``_detect``). An image part the package lacks reads as no image.
    """
    drawing = source.drawing
    if drawing is None:
        return ()
    found = []
    for item in drawing.objects:
        picture = item.picture
        if item.kind != "picture" or picture is None:
            continue
        found.append(
            Picture(
                anchor=item.anchor,
                name=item.name,
                description=item.description,
                title=item.title,
                hidden=item.hidden,
                content_type=picture.content_type,
                link_target=picture.link_target,
                link_external=picture.link_external,
                crop=picture.crop,
                rotation=picture.rotation,
                flip_h=picture.flip_h,
                flip_v=picture.flip_v,
                _load=_loader(parts, picture.embed_part, picture.svg_part, picture.content_type),
            )
        )
    return tuple(found)


def _loader(parts: Any, embed: str | None, svg: str | None, media_type: str | None) -> Any:
    def load() -> Image | None:
        if embed is None and svg is None:
            return None
        data = _read(parts, embed)
        vector = _read(parts, svg)
        if data is None and vector is None:
            return None
        return Image(media_type, data or b"", vector)

    return load


def _read(parts: Any, name: str | None) -> bytes | None:
    if name is None:
        return None
    try:
        return bytes(parts.read(name))
    except KeyError:  # a relationship to a part the package lacks
        return None
