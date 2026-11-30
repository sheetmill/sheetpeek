"""The page's stylesheet and the Calibri font faces (``ARCHITECTURE.md`` §7.3)."""

from __future__ import annotations

# Calibri runs use a named face that is only Calibri or Carlito, installed locally, so that the
# letter-spacing computed for Calibri lands on Calibri's glyphs; without either, a local Arial
# or Helvetica (metric-compatible with each other and with Liberation Sans) scaled to Calibri's
# widths and given its vertical metrics, as Next.js builds fallback fonts.
_CALIBRI = "'sheetpeek-calibri', 'sheetpeek-calibri-fallback', sans-serif"
# size-adjust: Carlito's widths over Arial's on spreadsheet text (digits, numbers, labels),
# measured once; the overrides give the fallback Calibri's ascent 0.952 em and descent 0.269 em.
_FALLBACK_SIZE = {"regular": 91.6, "bold": 90.2, "italic": 91.4, "bold italic": 90.0}
_STYLE_NAMES = {  # style -> (CSS weight, CSS style, suffixes of the local font names)
    "regular": ("400", "normal", ("", "-Regular")),
    "bold": ("700", "normal", (" Bold", "-Bold")),
    "italic": ("400", "italic", (" Italic", "-Italic", " Oblique", "-Oblique")),
    "bold italic": ("700", "italic", (" Bold Italic", "-BoldItalic", " Bold Oblique")),
}
_LOCAL = ("Calibri", "Carlito")
_LOCAL_FALLBACK = ("Arial", "Helvetica", "Liberation Sans")


def _local(families: tuple[str, ...], suffixes: tuple[str, ...]) -> str:
    return ", ".join(f'local("{f}{s}")' for f in families for s in suffixes)


def _font_faces() -> str:
    rules = []
    for style, (weight, slant, suffixes) in _STYLE_NAMES.items():
        size = _FALLBACK_SIZE[style]
        rules.append(
            f'@font-face {{ font-family: "sheetpeek-calibri"; src: {_local(_LOCAL, suffixes)}; '
            f"font-weight: {weight}; font-style: {slant}; }}\n"
            '@font-face { font-family: "sheetpeek-calibri-fallback"; '
            f"src: {_local(_LOCAL_FALLBACK, suffixes)}; font-weight: {weight}; "
            f"font-style: {slant}; size-adjust: {size}%; "
            f"ascent-override: {95.2 / size * 100:.2f}%; "
            f"descent-override: {26.9 / size * 100:.2f}%; line-gap-override: 0%; }}\n"
        )
    return "".join(rules)


# Heading colors (§4.14, captured, headings_grid). Dark: paper 22, text 255, separators 86.
# Light: paper 247, separators 224,223,221 (next to the cells, where they fade in from the
# paper), text 94 (the darkest pixel of its anti-aliased glyphs).

# Calibri's and Carlito's vertical metrics in em: ascent and descent, and where the baseline
# sits in a 1 em line box (half the leading above the ascent).
_ASCENT, _DESCENT = 0.952, 0.269
_BASELINE = 0.8418

CSS = (
    _font_faces()
    + """\
.sheetpeek {
  --sheetpeek-paper: #ffffff;
  --sheetpeek-ink: #000000;
  --sheetpeek-grid: #d4d4d4;
  --sheetpeek-heading-paper: #f7f7f7;
  --sheetpeek-heading-ink: #5e5e5e;
  --sheetpeek-heading-grid: #e0dfdd;
  position: relative; display: inline-block; vertical-align: top;
  background: var(--sheetpeek-paper); color-scheme: light;
}
.sheetpeek[data-color-scheme="dark"] {
  --sheetpeek-heading-paper: #161616;
  --sheetpeek-heading-ink: #ffffff;
  --sheetpeek-heading-grid: #565656;
}
.sheetpeek.sp-nogrid { --sheetpeek-grid: transparent; }
.sheetpeek table {
  table-layout: fixed; border-collapse: separate; border-spacing: 0;
  border-right: 1px solid var(--sheetpeek-grid); border-bottom: 1px solid var(--sheetpeek-grid);
  color: var(--sheetpeek-ink);
}
.sheetpeek td {
  padding: 0; box-sizing: border-box;
  border-left: 1px solid var(--sheetpeek-grid); border-top: 1px solid var(--sheetpeek-grid);
}
.sheetpeek th {
  padding: 0; box-sizing: border-box; overflow: hidden; white-space: nowrap;
  font-size: calc(9pt * var(--sheetpeek-zoom, 1)); font-weight: normal;
  text-align: center; vertical-align: middle;
  background: var(--sheetpeek-heading-paper); color: var(--sheetpeek-heading-ink);
  border-left: 1px solid var(--sheetpeek-heading-grid);
  border-top: 1px solid var(--sheetpeek-heading-grid);
}
.sheetpeek .sp-crossed { border-left-color: transparent; }
.sheetpeek .sp-clip { position: absolute; overflow: hidden; }
.sheetpeek .sp-run {
  position: absolute; white-space: pre; line-height: 1;
  font-kerning: none; font-variant-ligatures: none;
}
.sheetpeek .sp-center { transform: translateX(-50%); }
.sheetpeek .sp-rule { position: absolute; height: 1px; background: currentColor; }
.sheetpeek .sp-rule.sp-double {
  height: 3px; box-sizing: border-box; background: none;
  border-top: 1px solid; border-bottom: 1px solid;
}
.sheetpeek a { color: inherit; text-decoration: inherit; }
.sheetpeek .sp-pictures { position: absolute; overflow: hidden; pointer-events: none; }
.sheetpeek .sp-picture {
  position: absolute; display: block; max-width: none; max-height: none; margin: 0;
  pointer-events: auto;
}
.sheetpeek .sp-placeholder { box-sizing: border-box; border: 1px solid #a6a6a6; }
.sheetpeek .sp-notes { position: absolute; overflow: hidden; pointer-events: none; }
.sheetpeek .sp-mark {
  position: absolute; display: block; max-width: none; margin: 0; image-rendering: pixelated;
}
.sheetpeek .sp-note-box {
  position: absolute; box-sizing: border-box; overflow: hidden; border-style: solid;
  color: #000000; white-space: pre-wrap; overflow-wrap: break-word; line-height: 1.2;
  padding: calc(3.6pt * var(--sheetpeek-zoom, 1)) calc(7.2pt * var(--sheetpeek-zoom, 1));
}
.sheetpeek .sp-note-line { position: absolute; height: 1px; transform-origin: 0 50%; }
.sheetpeek .sp-note-cell { position: absolute; pointer-events: auto; }
.sheetpeek .sp-hover .sp-hide { display: none; }
.sheetpeek .sp-hover:hover .sp-hide { display: block; }
.sheetpeek .sp-frame { position: absolute; overflow: hidden; }
.sheetpeek .sp-image {
  position: absolute; display: block; max-width: none; max-height: none; margin: 0;
}
"""
)
"""The stylesheet every page and fragment carries."""
