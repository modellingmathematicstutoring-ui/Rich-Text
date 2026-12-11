"""Data model shared by the editor and the .docx importer/exporter."""

from dataclasses import dataclass, field

DEFAULT_FORMAT = {
    "family": "Calibri",
    "size": 11,
    "bold": False,
    "italic": False,
    "underline": False,
    "strike": False,
    "color": "#000000",
}

FORMAT_KEYS = tuple(DEFAULT_FORMAT)


def normalize_format(fmt):
    """Return a format dict containing exactly the known keys."""
    out = dict(DEFAULT_FORMAT)
    for key in FORMAT_KEYS:
        if key in fmt and fmt[key] is not None:
            out[key] = fmt[key]
    return out


@dataclass
class Run:
    text: str
    fmt: dict = field(default_factory=lambda: dict(DEFAULT_FORMAT))


@dataclass
class Paragraph:
    align: str = "left"
    runs: list = field(default_factory=list)


def new_document():
    return [Paragraph(align="left", runs=[Run("", dict(DEFAULT_FORMAT))])]
