"""mxlbuilder — build 1C MXL spreadsheet layouts from Excel/Markdown/Word/HTML.

Public API:
    read_document(path)      — read .mxl (binary) or Template.xml
    write_document(doc, path)— write by extension (.mxl / .xml)
    fill_document(doc, values, repeat) — populate a copy of the layout
    check_data(doc, values, repeat) — report missing and unused parameters
"""
from pathlib import Path
from tempfile import NamedTemporaryFile

from .model import (  # noqa: F401
    Area, Cell, ColumnSet, Document, Drawing, Font, Format, Group, HeaderFooter,
    LangInfo, LanguageSettings, Line, Merge, NamedItem, Note, Picture, Row,
    VerticalUnmerge,
)
from .xml_mxl import read_xml, write_xml, save_xml  # noqa: F401
from .fill import check_data, fill_document  # noqa: F401

from .json_export import export_document, read_bytes
from .json_v2 import document_from_dict, compare_documents, read_confdb

__version__ = "0.2.0"


def read_document(path):
    """Read a spreadsheet document from .mxl (binary MOXCEL8) or .xml (dump)."""
    return read_bytes(Path(path).read_bytes())


def write_document(doc: Document, path) -> None:
    """Serialize fully, then atomically replace the destination on the same volume."""
    p = Path(path)
    if p.suffix.lower() == ".mxl":
        from .binary_mxl import write_binary
        data = write_binary(doc)
    else:
        data = write_xml(doc)
    atomic_write(p, data)


def atomic_write(path, data: bytes) -> None:
    dest = Path(path).resolve()
    tmp = NamedTemporaryFile(dir=dest.parent, delete=False)
    try:
        with tmp:
            tmp.write(data)
        Path(tmp.name).replace(dest)
    finally:
        Path(tmp.name).unlink(missing_ok=True)
