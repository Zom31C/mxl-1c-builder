"""mxlbuilder — build 1C MXL spreadsheet layouts from Excel/Markdown/Word/HTML.

Public API:
    read_document(path)      — read .mxl (binary) or Template.xml
    write_document(doc, path)— write by extension (.mxl / .xml)
    convert(source, target)  — xlsx/md/docx/html -> mxl/xml
"""
from .model import (  # noqa: F401
    Area, Cell, ColumnSet, Document, Drawing, Font, Format, Group, HeaderFooter,
    LangInfo, LanguageSettings, Line, Merge, NamedItem, Note, Picture, Row,
    VerticalUnmerge,
)
from .xml_mxl import read_xml, write_xml, save_xml  # noqa: F401

__version__ = "0.1.0"


def read_document(path):
    """Read a spreadsheet document from .mxl (binary MOXCEL8) or .xml (dump)."""
    from pathlib import Path
    p = Path(path)
    data = p.read_bytes()
    if data[:6] == b"MOXCEL":
        from .binary_mxl import read_binary
        return read_binary(data)
    return read_xml(data)


def write_document(doc: Document, path) -> None:
    from pathlib import Path
    p = Path(path)
    if p.suffix.lower() == ".mxl":
        from .binary_mxl import write_binary
        p.write_bytes(write_binary(doc))
    else:
        save_xml(doc, p)