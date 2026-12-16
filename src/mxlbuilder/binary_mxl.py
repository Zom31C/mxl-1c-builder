"""Read/write the binary MXL8 (.mxl) serialization of a 1C spreadsheet document.

File layout: ``MOXCEL\\0`` + version words (8, 1, sub) + UTF-8 BOM + body.
The body is one big object in the 1C bracket serialization (see v8serial).

Schema references: azubar/SpreadSheet docs/format-mxl.md + mxl_parser.rs,
verified against real 8.3 files (sub-versions 9..12) from the config corpus.

Cell object: {marker, formatIndex, payloads...} where marker is a bit mask:
  2  -> typed value {"S", str} / {"N", num} / {"B", 0|1} / {"D", ...}  (XML <v>)
  4  -> decryption: {"#", GUID, [addr]} (XML <r>) or cached display {"S", str} (XML <d>)
  16 -> localized text {n, hasText, {lang, text}...}                   (XML <tl>)
Payloads follow in ascending bit order; combinations sum (e.g. 20 = 4+16).
"""
from __future__ import annotations

import base64
import re
import struct
from pathlib import Path
from typing import Optional, Union

from .model import (
    Area, Cell, ColumnSet, Document, Drawing, Font, Format, Group, HeaderFooter, HorizontalUnmerge, LangInfo,
    LanguageSettings, Line, Merge, NamedItem, Note, Picture, Row, VerticalUnmerge,
)
from .v8serial import Atom, Value, V8ParseError, dump, parse

SIGNATURE = b"MOXCEL\x00"
BOM = b"\xef\xbb\xbf"
ZERO_GUID = "00000000-0000-0000-0000-000000000000"

# format bit -> XML tag (verified empirically on XML/binary pairs)
FORMAT_BITS: list[tuple[int, str]] = [
    (0, "font"),
    (1, "leftBorder"),
    (2, "topBorder"),
    (3, "rightBorder"),
    (4, "bottomBorder"),
    (5, "borderColor"),
    (6, "height"),
    (7, "width"),
    (8, "horizontalAlignment"),
    (9, "verticalAlignment"),
    (10, "textColor"),
    (11, "backColor"),
    (12, "pattern"),
    (13, "patternColor"),
    (14, "textPlacement"),
    (15, "fillType"),
    (16, "protection"),
    (17, "hidden"),
    (18, "textOrientation"),
    (19, "detailsUse"),
    (20, "bySelectedColumns"),
    (21, "markNegatives"),
    (26, "hyperLink"),
    (28, "autoMarkIncomplete"),
    (30, "indent"),
    (31, "autoIndent"),
    (35, "picIndex"),
    (36, "picHorizontalAlignment"),
    (37, "picVerticalAlignment"),
    (38, "pictureSizeMode"),
    (39, "textPosition"),
    (22, "containsValue"),
    (23, "valueType"),
    (24, "format"),
    (25, "controlType"),
]

DETAILS_USE = {0: "Cell", 1: "Row", 2: "WithoutProcessing"}
DETAILS_USE_REV = {v: k for k, v in DETAILS_USE.items()}
TEXT_POSITION = {0: "Auto", 1: "Top", 2: "Right", 3: "Bottom"}
TEXT_POSITION_REV = {v: k for k, v in TEXT_POSITION.items()}
PIC_SIZE = {0: "AutoSize", 1: "Proportionally", 2: "RealSize"}
PIC_SIZE_REV = {v: k for k, v in PIC_SIZE.items()}

# 1C system color references (binary kind 3 negative value -> XML style name),
# derived by voting across 300+ real XML/binary template pairs.
SYSTEM_COLORS: dict[int, str] = {
    -1: "style:FormBackColor",
    -3: "style:FormTextColor",
    -7: "style:ButtonBackColor",
    -10: "style:FieldBackColor",
    -11: "style:FieldTextColor",
    -13: "style:FieldAlternativeBackColor",
    -14: "style:FieldSelectionBackColor",
    -15: "style:FieldSelectedTextColor",
    -16: "style:SpecialTextColor",
    -17: "style:NegativeTextColor",
    -21: "style:ButtonTextColor",
    -22: "style:BorderColor",
    -23: "style:ToolTipBackColor",
    -24: "style:ToolTipTextColor",
    # report theme colors: stored as kind-3 refs (platform resolves to RGB on its
    # own export, but accepts the reference on read) — derived from the platform
    -25: "style:ReportHeaderBackColor",
    -26: "style:ReportGroup1BackColor",
    -27: "style:ReportGroup2BackColor",
    -28: "style:ReportLineColor",
}
SYSTEM_COLORS_REV = {v: k for k, v in SYSTEM_COLORS.items()}

from ._webcolors import WEB_COLORS, WEB_COLORS_REV

H_ALIGN = {0: "Left", 2: "Right", 4: "Justify", 6: "Center"}
H_ALIGN_REV = {v: k for k, v in H_ALIGN.items()}
V_ALIGN = {0: "Top", 8: "Bottom", 24: "Center"}
V_ALIGN_REV = {v: k for k, v in V_ALIGN.items()}
PLACEMENT = {0: "Auto", 1: "Cut", 2: "Block", 3: "Wrap"}
PLACEMENT_REV = {v: k for k, v in PLACEMENT.items()}
FILL = {0: "Text", 1: "Parameter", 2: "Template"}
FILL_REV = {v: k for k, v in FILL.items()}
LINE_KIND = {0: "None", 1: "Solid", 2: "Dotted", 3: "Double",
             4: "LargeDashed", 5: "ThinDashed", 6: "ThickDashed"}
LINE_KIND_REV = {v: k for k, v in LINE_KIND.items()}
PATTERN = {0: "Solid", 255: ""}
PATTERN_REV = {"Solid": 0, "": 255}
AREA_TYPE = {1: "Rows", 2: "Columns", 3: "Rectangle"}
AREA_TYPE_REV = {v: k for k, v in AREA_TYPE.items()}
TYPED_XSI = {"S": "xs:string", "N": "xs:decimal", "B": "xs:boolean", "D": "xs:dateTime"}
XSI_TYPED = {v: k for k, v in TYPED_XSI.items()}


class MxlError(ValueError):
    pass


def _num(v: Value) -> Optional[int]:
    if isinstance(v, bool):
        return int(v)
    if isinstance(v, int):
        return v
    if isinstance(v, str):
        try:
            return int(v)
        except ValueError:
            try:
                return int(float(v))
            except ValueError:
                return None
    if isinstance(v, Atom):
        try:
            return int(v.text)
        except ValueError:
            try:
                return int(float(v.text))
            except ValueError:
                return None
    return None


def _str(v: Value) -> Optional[str]:
    return v if isinstance(v, str) else None


def _is_list(v: Value) -> bool:
    return isinstance(v, list)


# ---------------------------------------------------------------------------
# Header
# ---------------------------------------------------------------------------

def check_header(data: bytes) -> tuple[int, bytes]:
    if len(data) < 16 or data[:6] != b"MOXCEL":
        raise MxlError("not an MXL file (missing MOXCEL signature)")
    if data[6:11] == b"\x00\x00\x00\x00\x00" and data[11] in (6, 7):
        raise MxlError("1C 7.7 binary MOXCEL is not supported")
    high, low, sub = struct.unpack("<HHH", data[7:13])
    if data[6] != 0 or high != 8 or low != 1:
        raise MxlError(f"unknown MXL variant (version {high}.{low}.{sub})")
    if data[13:16] != BOM:
        raise MxlError("corrupt MXL8: UTF-8 BOM not found after header")
    return sub, data[16:]


# ---------------------------------------------------------------------------
# Cells
# ---------------------------------------------------------------------------

def _typed_to_value(payload: list) -> Optional[tuple[str, str]]:
    if len(payload) >= 2 and isinstance(payload[0], str):
        kind = payload[0]
        xsi = TYPED_XSI.get(kind, "xs:string")
        val = payload[1]
        if isinstance(val, Atom):
            val = val.text
        if kind == "B":
            return (xsi, "true" if val else "false")
        if kind == "D" and str(val).isdigit() and 1 <= len(str(val)) <= 14:
            s = str(val).zfill(14)
            return (xsi, f"{s[:4]}-{s[4:6]}-{s[6:8]}T{s[8:10]}:{s[10:12]}:{s[12:]}")
        return (xsi, str(val))
    return None


def _loc_to_tl(loc: list) -> dict[str, str]:
    # {version, number of translations, {lang, text}...}
    if len(loc) >= 2 and (_num(loc[1]) or 0) > 0:
        out: dict[str, str] = {}
        for item in loc[2:]:
            if _is_list(item) and len(item) >= 2:
                lang, text = _str(item[0]), _str(item[1])
                if lang is not None:
                    out[lang] = text or ""
        return out
    return {}


def parse_cell(fields: list) -> Cell:
    if len(fields) < 2:
        return Cell()
    marker = _num(fields[0]) or 0
    cell = Cell(f=max(0, _num(fields[1]) or 0))
    j = 2
    if marker & 1:
        cell.binary_control = fields[j:j + 2]
        j += 2
    if marker & 2 and j < len(fields):
        payload = fields[j]
        j += 1
        if _is_list(payload) and payload:
            cell.typed = (str(payload[0]), payload[1] if len(payload) > 1 else None)
            cell.value = _typed_to_value(payload)
    if marker & 4 and j < len(fields):
        payload = fields[j]
        j += 1
        if _is_list(payload) and len(payload) >= 2 and payload[0] == "#":
            # {"#", GUID, [addr]}
            guid = payload[1].text if isinstance(payload[1], Atom) else str(payload[1])
            cell.ref_guid = guid
            addr = payload[2] if len(payload) > 2 else None
            if _is_list(addr) and addr:
                cell.r = _num(addr[0])
            elif isinstance(addr, str):
                cell.ref = addr
        elif _is_list(payload):
            cell.default = _typed_to_value(payload)
    if marker & 8 and j < len(fields):
        # bit 8: detail-parameter (расшифровка) name as a bare string payload
        dp = fields[j]
        j += 1
        if isinstance(dp, str):
            cell.detail_parameter = dp
    if marker & 64 and j < len(fields):
        cell.picture_parameter = _str(fields[j])
        j += 1
    if marker & 16 and j < len(fields):
        loc = fields[j]
        j += 1
        if _is_list(loc):
            tl = _loc_to_tl(loc)
            if "" in tl:
                # empty language code marks a parameter name (fillType=Parameter)
                cell.parameter = tl.pop("")
                cell.tl = tl or None
            else:
                cell.tl = tl
    if marker & 32:
        # A note follows localized text and precedes the rich-text flag.
        cell.binary_note = fields[j:j + 3]
        if len(cell.binary_note) == 3:
            title, _, anchor = cell.binary_note
            if (isinstance(title, list) and isinstance(anchor, list) and len(anchor) >= 12
                    and isinstance(anchor[0], list) and len(anchor[0]) >= 2 and anchor[1] == 6
                    and all(isinstance(n, int) for n in anchor[2:12])):
                cell.note = Note(
                    text=_loc_to_tl(title), format_index=_num(anchor[0][1]) or 0,
                    begin_column=anchor[2], begin_row=anchor[3],
                    begin_column_offset=anchor[4], begin_row_offset=anchor[5],
                    end_column=anchor[6], end_row=anchor[7],
                    end_column_offset=anchor[8], end_row_offset=anchor[9],
                    id=anchor[10], auto_size=bool(anchor[11]))
        j += 3
    if marker & 16:
        # v10+: trailing flag; 1 means a formatted-text (tfl) container follows
        if j < len(fields) and _num(fields[j]) == 1:
            j += 1
            if j < len(fields) and _is_list(fields[j]):
                wrapper = fields[j]
                tfl_loc = wrapper[1] if len(wrapper) > 1 and _is_list(wrapper[1]) else None
                if tfl_loc is not None:
                    cell.tfl = _loc_to_tl(tfl_loc)
    return cell


def cell_to_value(cell: Cell, version: int = 10) -> list:
    """Serialize a Cell back to the binary cell object."""
    marker = 0
    out: list = []
    if cell.binary_control is not None:
        marker |= 1
        out.extend(cell.binary_control)
    if cell.value is not None or (cell.typed is not None and cell.default is None and cell.r is None):
        if cell.typed is not None:
            marker |= 2
            kind, val = cell.typed
            if kind == "D" and isinstance(val, int):
                val = Atom(str(val).zfill(14))
            out.append([kind, val])
        elif cell.value is not None:
            marker |= 2
            kind = XSI_TYPED.get(cell.value[0], "S")
            val: object = cell.value[1]
            if kind == "N":
                try:
                    val = int(val)  # type: ignore[arg-type]
                except (TypeError, ValueError):
                    try:
                        val = float(val)  # type: ignore[arg-type]
                    except (TypeError, ValueError):
                        kind = "S"
            elif kind == "D" and re.fullmatch(r"\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d", str(val)):
                val = Atom(re.sub(r"\D", "", str(val)))
            elif kind == "B":
                val = 1 if val == "true" else 0
            out.append([kind, val])
    if cell.r is not None or cell.ref is not None:
        marker |= 4
        addr: object = [cell.r] if cell.r is not None else cell.ref
        out.append(["#", Atom(cell.ref_guid or ZERO_GUID), addr])
    elif cell.default is not None:
        marker |= 4
        kind = XSI_TYPED.get(cell.default[0], "S")
        val = cell.default[1]
        if kind == "N":
            try:
                val = int(val)
            except (TypeError, ValueError):
                kind = "S"
        elif kind == "B":
            val = 1 if val == "true" else 0
        out.append([kind, val])
    if cell.detail_parameter is not None:
        marker |= 8
        out.append(cell.detail_parameter)
    if cell.picture_parameter is not None:
        marker |= 64
        out.append(cell.picture_parameter)
    if cell.parameter is not None:
        marker |= 16
        loc: list = [1, 1, ["", cell.parameter]]
        if cell.tl:
            loc[1] = len(cell.tl) + 1
            for lang, text in cell.tl.items():
                loc.append([lang, text])
        out.append(loc)
        if version >= 10:
            out.append(0)
    elif cell.tfl is not None:
        from .parameters import _strip_markup
        marker |= 16
        plain = cell.tl if cell.tl else {l: _strip_markup(t) for l, t in cell.tfl.items()}
        if plain:
            tl_loc = [1, len(plain)]
            for lang, text in plain.items():
                tl_loc.append([lang, text])
        else:
            tl_loc = [1, 0]
        out.append(tl_loc)
        if version >= 10:
            out.append(1)  # formatted-text flag
            tfl_loc = [1, len(cell.tfl)]
            for lang, text in cell.tfl.items():
                tfl_loc.append([lang, text])
            out.append([1, tfl_loc, 1])
    elif cell.tl is not None:
        marker |= 16
        if cell.tl:
            loc = [1, len(cell.tl)]
            for lang, text in cell.tl.items():
                loc.append([lang, text])
            out.append(loc)
        else:
            out.append([1, 0])
        if version >= 10:
            out.append(0)
    if cell.binary_note is not None:
        marker |= 32
        if marker & 16 and version >= 10:
            pos = len(out) - (2 if cell.tfl is not None and cell.parameter is None else 1)
            out[pos:pos] = cell.binary_note
        else:
            out.extend(cell.binary_note)
    return [marker, cell.f] + out


# ---------------------------------------------------------------------------
# Formats / fonts / lines / colors
# ---------------------------------------------------------------------------

def parse_format(fields: list, colors: list[str], numfmts: Optional[list] = None,
                 patterns: Optional[list] = None, controls: Optional[list] = None) -> Format:
    fmt = Format()
    if not fields:
        return fmt
    flags = _num(fields[0]) or 0
    fmt.binary_raw = list(fields)
    vi = 1
    for bit in range(48):
        if not (flags >> bit) & 1:
            continue
        v = _num(fields[vi]) if vi < len(fields) else None
        vi += 1
        if v is None:
            continue
        tag = dict(FORMAT_BITS).get(bit)
        if tag is None:
            continue
        if tag in ("horizontalAlignment",):
            fmt.props[tag] = H_ALIGN.get(v, str(v))
        elif tag == "verticalAlignment":
            fmt.props[tag] = V_ALIGN.get(v, str(v))
        elif tag == "textPlacement":
            fmt.props[tag] = PLACEMENT.get(v, str(v))
        elif tag == "fillType":
            fmt.props[tag] = FILL.get(v, str(v))
        elif tag == "protection":
            fmt.props[tag] = "true" if v == 0 else "false"
        elif tag in ("bySelectedColumns", "markNegatives", "hyperLink", "autoMarkIncomplete", "hidden"):
            fmt.props[tag] = "true" if v == 1 else "false"
        elif tag == "detailsUse":
            fmt.props[tag] = DETAILS_USE.get(v, str(v))
        elif tag == "picHorizontalAlignment":
            fmt.props[tag] = H_ALIGN.get(v, str(v))
        elif tag == "picVerticalAlignment":
            fmt.props[tag] = V_ALIGN.get(v, str(v))
        elif tag == "pictureSizeMode":
            fmt.props[tag] = PIC_SIZE.get(v, str(v))
        elif tag == "textPosition":
            fmt.props[tag] = TEXT_POSITION.get(v, str(v))
        elif tag == "pattern":
            if v != 255:
                fmt.props[tag] = PATTERN.get(v, str(v))
        elif tag == "containsValue":
            fmt.props[tag] = "true" if v else "false"
        elif tag == "format":
            if numfmts is not None and 0 <= v < len(numfmts):
                fmt.props[tag] = numfmts[v]
            else:
                fmt.props["_b_" + tag] = v
        elif tag == "valueType":
            if patterns is not None and 0 <= v < len(patterns):
                entry = patterns[v]
                inner = entry[1] if len(entry) > 1 else ["S"]
                fmt.props[tag] = _pattern_to_vt(inner)
            else:
                fmt.props["_b_" + tag] = v
        elif tag == "controlType":
            if controls is not None and 0 <= v < len(controls):
                fmt.props[tag] = controls[v]
            else:
                fmt.props["_b_" + tag] = v
        elif tag in ("borderColor", "textColor", "backColor", "patternColor"):
            fmt.props[tag] = colors[v] if 0 <= v < len(colors) else f"sysref:{v}"
        elif tag == "font":
            fmt.props[tag] = str(v)
        else:
            fmt.props[tag] = str(v)
    return fmt


def format_to_value(fmt: Format, colors: list[str], use_raw: bool = True,
                    numfmts: Optional[list] = None, patterns: Optional[list] = None,
                    controls: Optional[list] = None) -> list:
    if use_raw and fmt.binary_raw is not None:
        return list(fmt.binary_raw)
    props = dict(fmt.props)
    # expand folded <border> into four sides (binary has no folded border bit)
    if "border" in props:
        b = props.pop("border")
        for side in ("leftBorder", "topBorder", "rightBorder", "bottomBorder"):
            props.setdefault(side, b)
    flags = 0
    values: list = []
    for bit, tag in sorted(FORMAT_BITS):
        if tag not in props:
            continue
        raw = props[tag]
        v: Optional[int]
        if tag == "horizontalAlignment":
            v = H_ALIGN_REV.get(str(raw))
        elif tag == "verticalAlignment":
            v = V_ALIGN_REV.get(str(raw))
        elif tag == "textPlacement":
            v = PLACEMENT_REV.get(str(raw))
        elif tag == "fillType":
            v = FILL_REV.get(str(raw))
        elif tag == "protection":
            v = 0 if str(raw) == "true" else 1
        elif tag in ("bySelectedColumns", "markNegatives", "hyperLink", "autoMarkIncomplete", "hidden"):
            v = 1 if str(raw) == "true" else 0
        elif tag == "detailsUse":
            v = DETAILS_USE_REV.get(str(raw))
        elif tag == "picHorizontalAlignment":
            v = H_ALIGN_REV.get(str(raw))
        elif tag == "picVerticalAlignment":
            v = V_ALIGN_REV.get(str(raw))
        elif tag == "pictureSizeMode":
            v = PIC_SIZE_REV.get(str(raw))
        elif tag == "textPosition":
            v = TEXT_POSITION_REV.get(str(raw))
        elif tag == "pattern":
            v = PATTERN_REV.get(str(raw), 0)
        elif tag == "format":
            if numfmts is None:
                continue
            v = _numfmt_index(numfmts, raw)
        elif tag == "containsValue":
            v = 1 if str(raw) == "true" else 0
        elif tag == "valueType":
            if patterns is None:
                continue
            inner = _vt_to_pattern(str(raw))
            entry = ["Pattern", inner]
            if entry in patterns:
                v = patterns.index(entry)
            else:
                patterns.append(entry)
                v = len(patterns) - 1
        elif tag == "controlType":
            if controls is None:
                continue
            guid = str(raw)
            if guid in controls:
                v = controls.index(guid)
            else:
                controls.append(guid)
                v = len(controls) - 1
        elif tag in ("editFormat", "mask"):
            continue  # auxiliary ml strings (bits not yet mapped)
        elif tag in ("borderColor", "textColor", "backColor", "patternColor"):
            v = colors.index(str(raw)) if str(raw) in colors else None
        else:
            v = raw if isinstance(raw, int) else _num(raw)
        if v is None:
            continue
        flags |= 1 << bit
        values.append(v)
    return [flags] + values


def _numfmt_index(numfmts: list, ml) -> int:
    """Add a localized format string to the numfmt table; return its 0-based index.
    Record form: [1, count, {lang, text}...]."""
    if isinstance(ml, dict):
        rec = [1, len(ml)]
        for lang, text in ml.items():
            rec.append([lang, text])
    else:
        rec = [1, 0]
    for i, existing in enumerate(numfmts):
        if existing == rec:
            return i
    numfmts.append(rec)
    return len(numfmts) - 1


def _numfmt_to_ml(rec: list) -> dict:
    return _loc_to_tl(rec)


# --- input-field value types: valueType XML <-> Pattern table entry ----------

def _vt_to_pattern(vt_xml: str) -> list:
    """Parse a <valueType> XML string into a Pattern inner list (['S'...]/['N'...]/...)."""
    from lxml import etree
    # the raw valueType string carries v8:/d4p1: prefixes without declarations
    # (root ns declarations are stripped on read); bind them before parsing
    s = vt_xml
    if "xmlns:v8" not in s:
        s = re.sub(r"^<valueType", '<valueType xmlns:v8="http://v8.1c.ru/8.1/data/core" '
                   'xmlns:d4p1="http://v8.1c.ru/8.1/data/enterprise/current-config"', s, count=1)
    try:
        el = etree.fromstring(s.encode("utf-8"))
    except Exception:
        return ["S"]
    V8 = "{http://v8.1c.ru/8.1/data/core}"
    types = [t.text for t in el.findall(V8 + "Type")]
    # composite types: take the first primitive (best-effort)
    tq = el.find(V8 + "StringQualifiers")
    nq = el.find(V8 + "NumberQualifiers")
    dq = el.find(V8 + "DateQualifiers")
    if "xs:string" in types:
        if tq is not None:
            ln = tq.find(V8 + "Length")
            al = tq.find(V8 + "AllowedLength")
            length = int(ln.text) if ln is not None and ln.text else 0
            allowed = 0 if (al is not None and al.text == "Fixed") else 1
            if length == 0 and allowed == 1:
                return ["S"]
            return ["S", length, allowed]
        return ["S"]
    if "xs:decimal" in types:
        if nq is not None:
            d = nq.find(V8 + "Digits"); f = nq.find(V8 + "FractionDigits"); s = nq.find(V8 + "AllowedSign")
            digits = int(d.text) if d is not None and d.text else 0
            frac = int(f.text) if f is not None and f.text else 0
            sign = 1 if (s is not None and s.text == "Nonnegative") else 0
            if digits == 0 and frac == 0 and sign == 0:
                return ["N"]
            return ["N", digits, frac, sign]
        return ["N"]
    if "xs:dateTime" in types:
        frac = "D"
        if dq is not None:
            df = dq.find(V8 + "DateFractions")
            if df is not None and df.text:
                frac = {"Date": "D", "Time": "T", "DateTime": "DT"}.get(df.text, "D")
        return ["D", frac]
    if "xs:boolean" in types:
        return ["B"]
    # reference / other types: keep a raw marker (best-effort)
    if types:
        return ["R", types[0]]
    return ["S"]


def _pattern_to_vt(inner: list) -> str:
    """Pattern inner list -> <valueType> XML string (platform form)."""
    if not inner:
        return "<valueType/>"
    kind = str(inner[0])
    if kind == "S":
        if len(inner) >= 3:
            length, allowed = inner[1], ("Fixed" if str(inner[2]) == "0" else "Variable")
            return ("<valueType><v8:Type>xs:string</v8:Type>"
                    f"<v8:StringQualifiers><v8:Length>{length}</v8:Length>"
                    f"<v8:AllowedLength>{allowed}</v8:AllowedLength></v8:StringQualifiers></valueType>")
        return ("<valueType><v8:Type>xs:string</v8:Type>"
                "<v8:StringQualifiers><v8:Length>0</v8:Length>"
                "<v8:AllowedLength>Variable</v8:AllowedLength></v8:StringQualifiers></valueType>")
    if kind == "N":
        if len(inner) >= 4:
            d, f, sign = inner[1], inner[2], ("Nonnegative" if str(inner[3]) == "1" else "Any")
        else:
            d, f, sign = "0", "0", "Any"
        return ("<valueType><v8:Type>xs:decimal</v8:Type>"
                f"<v8:NumberQualifiers><v8:Digits>{d}</v8:Digits>"
                f"<v8:FractionDigits>{f}</v8:FractionDigits><v8:AllowedSign>{sign}</v8:AllowedSign>"
                "</v8:NumberQualifiers></valueType>")
    if kind == "D":
        frac = {"D": "Date", "T": "Time", "DT": "DateTime"}.get(str(inner[1]) if len(inner) > 1 else "D", "Date")
        return ("<valueType><v8:Type>xs:dateTime</v8:Type>"
                f"<v8:DateQualifiers><v8:DateFractions>{frac}</v8:DateFractions></v8:DateQualifiers></valueType>")
    if kind == "B":
        return "<valueType><v8:Type>xs:boolean</v8:Type></valueType>"
    if kind == "R" and len(inner) > 1:
        return f'<valueType><v8:Type xmlns:d4p1="http://v8.1c.ru/8.1/data/enterprise/current-config">d4p1:{inner[1]}</v8:Type></valueType>'
    return "<valueType/>"


def parse_font(fields: list) -> Font:
    f = Font()
    f.binary_raw = list(fields)
    if len(fields) < 3 or _num(fields[0]) not in (6, 7):
        return f
    kind = _num(fields[1]) or 0

    def num(i: int) -> int:
        return _num(fields[i]) or 0 if i < len(fields) else 0

    if kind == 0:
        h = num(3)
        f.height = h / 10 if h > 0 else 10.0
        f.bold = num(7) >= 600
        f.italic = num(8) != 0
        f.underline = num(9) != 0
        f.strikeout = num(10) != 0
        if len(fields) > 16 and isinstance(fields[16], str):
            f.face = fields[16]
        if len(fields) > 18:
            f.scale = num(18) or 100
        return f
    # kinds 1-3: overrides by flag mask
    flags = num(2)
    vi = 3
    if vi < len(fields) and _is_list(fields[vi]):
        vi += 1

    def take(present: bool) -> Optional[int]:
        nonlocal vi
        if not present:
            return None
        v = _num(fields[vi]) if vi < len(fields) else None
        vi += 1
        return v

    if take(flags & 1):  # family
        if vi - 1 < len(fields) and isinstance(fields[vi - 1], str):
            f.face = fields[vi - 1]  # type: ignore[assignment]
    h = take(flags & 2)
    if h:
        f.height = h / 10
    w = take(flags & 4)
    if w is not None:
        f.bold = w >= 600
    it = take(flags & 8)
    if it is not None:
        f.italic = it != 0
    un = take(flags & 16)
    if un is not None:
        f.underline = un != 0
    st = take(flags & 32)
    if st is not None:
        f.strikeout = st != 0
    return f


def font_to_value(f: Font) -> list:
    if f.binary_raw is not None:
        return list(f.binary_raw)
    h = int(round(f.height * 10))
    return [7, 0, 3, h, 0, 0, 0, 700 if f.bold else 400,
            1 if f.italic else 0, 1 if f.underline else 0, 1 if f.strikeout else 0,
            0, 0, 0, 0, 34, f.face, 1, f.scale]


def parse_line(rec: list) -> Optional[Line]:
    if len(rec) < 5 or _num(rec[0]) != 4 or _num(rec[1]) != 0:
        return None
    kind = _num(rec[3]) or 0
    width = _num(rec[4]) or 0
    return Line(width=width, style=LINE_KIND.get(kind, "Solid"))


def line_to_value(ln: Line, guid: str = "f527dc88-1d39-40b3-bcbb-d98b690ead68") -> list:
    return [4, 0, [0], LINE_KIND_REV.get(ln.style, 1), ln.width, 0, Atom(guid), 0]


def parse_color(v: Value) -> Optional[str]:
    if not _is_list(v) or len(v) < 3 or _num(v[0]) != 3:
        return None
    kind = _num(v[1])
    inner = v[2]
    val = _num(inner[0]) if _is_list(inner) and inner else None
    if kind == 0 and val is not None and 0 <= val <= 0xFFFFFF:
        return "#{:02X}{:02X}{:02X}".format(val & 0xFF, (val >> 8) & 0xFF, (val >> 16) & 0xFF)
    if kind == 2 and val is not None and val in WEB_COLORS_REV:
        return "web:" + WEB_COLORS_REV[val]
    if kind == 3 and val is not None and val in SYSTEM_COLORS:
        return SYSTEM_COLORS[val]
    # custom config style: {3, 3, {0, GUID}} — keep the GUID so it round-trips
    if kind == 3 and val == 0 and _is_list(inner) and len(inner) > 1 and isinstance(inner[1], Atom):
        return "style:guid:" + inner[1].text
    return f"sysref:{val}"


def color_to_value(c: str) -> list:
    if c.startswith("#") and len(c) == 7:
        r, g, b = int(c[1:3], 16), int(c[3:5], 16), int(c[5:7], 16)
        return [3, 0, [r | (g << 8) | (b << 16)]]
    if c.startswith("web:"):
        idx = WEB_COLORS.get(c[4:])
        if idx is not None:
            return [3, 2, [idx]]
    if c.startswith("style:guid:"):
        return [3, 3, [0, Atom(c[11:])]]
    if c in SYSTEM_COLORS_REV:
        return [3, 3, [SYSTEM_COLORS_REV[c]]]
    if c.startswith("sysref:"):
        return [3, 3, [int(c[7:])]]
    return [3, 3, [-1]]


# ---------------------------------------------------------------------------
# Shape detectors for tail tables
# ---------------------------------------------------------------------------

def _column_group(v: Value) -> Optional[tuple[int, str, dict[int, int]]]:
    if not _is_list(v) or len(v) < 4:
        return None
    n = _num(v[0])
    npairs = _num(v[3])
    if n is None or npairs is None or npairs < 0 or len(v) != 4 + 2 * npairs:
        return None
    guid = v[2].text if isinstance(v[2], Atom) else str(v[2])
    cols: dict[int, int] = {}
    for k in range(npairs):
        col, fi = _num(v[4 + 2 * k]), _num(v[5 + 2 * k])
        # 1C uses column -1 for the default format of this column set.
        if col is None or fi is None or col < -1 or fi < 0:
            return None
        cols[col] = fi
    return n, guid, cols


def _merges_table(v: Value) -> Optional[list]:
    if not _is_list(v) or not v:
        return None
    n = _num(v[0])
    if n is None or n <= 0 or len(v) != n + 1:
        return None
    out = []
    for item in v[1:]:
        if not _is_list(item) or len(item) != 5:
            return None
        nums = [_num(x) for x in item]
        if any(x is None for x in nums):
            return None
        out.append(nums)
    return out


def _named_table(v: Value) -> Optional[list[tuple[str, list]]]:
    if not _is_list(v) or not v:
        return None
    n = _num(v[0])
    if n is None or n <= 0 or len(v) != 1 + 2 * n:
        return None
    out = []
    for k in range(n):
        name = v[1 + 2 * k]
        body = v[2 + 2 * k]
        if not isinstance(name, str) or not _is_list(body):
            return None
        out.append((name, body))
    return out


def _format_table(v: list, i: int) -> Optional[int]:
    """At root[i]: N followed by N {flags,...} all-int records then M font objects.
    M may be 0 (font-less formats). Format records are all-int (unlike numfmt
    records which nest {lang,text} lists, or Pattern records which start with a str)."""
    n = _num(v[i]) if i < len(v) else None
    if n is None or n <= 0 or n > 100000 or i + n + 1 >= len(v):
        return None
    for k in range(i + 1, i + 1 + n):
        rec = v[k]
        if not _is_list(rec) or not rec or not all(isinstance(x, int) for x in rec):
            return None
    j = i + n + 1
    m = _num(v[j])
    if m is None or m < 0 or m > 1000 or j + m >= len(v):
        return None
    for k in range(j + 1, j + 1 + m):
        if not _is_list(v[k]) or not v[k] or _num(v[k][0]) not in (6, 7):
            return None
    return j + 1 + m  # end index (after fonts; = numfmt count position)


def _color_table(v: list, i: int) -> Optional[tuple[list[str], int]]:
    n = _num(v[i]) if i < len(v) else None
    if n is None or n <= 0 or n > 10000 or i + n >= len(v):
        return None
    colors = []
    for k in range(i + 1, i + 1 + n):
        c = parse_color(v[k])
        if c is None:
            return None
        colors.append(c)
    return colors, i + 1 + n


def _line_table(v: list) -> list[Line]:
    for f in v:
        if not _is_list(f) or not f:
            continue
        n = _num(f[0])
        if n is None or not (1 <= n <= 100000) or len(f) != 1 + 3 * n:
            continue
        lines = []
        ok = True
        for k in range(n):
            rec = f[2 + 3 * k]
            ln = parse_line(rec) if _is_list(rec) else None
            if ln is None:
                ok = False
                break
            lines.append(ln)
        if ok and lines:
            return lines
    return []


# ---------------------------------------------------------------------------
# Reader
# ---------------------------------------------------------------------------

def read_binary(source: Union[str, Path, bytes]) -> Document:
    data = Path(source).read_bytes() if isinstance(source, (str, Path)) else source
    sub, body = check_header(data)
    try:
        text = body.decode("utf-8")
    except UnicodeDecodeError as e:
        raise MxlError(f"corrupt MXL8: body is not UTF-8 ({e})")
    top = parse(text)
    if not top or not _is_list(top[0]):
        raise MxlError("MXL8: root object not found")
    root: list = top[0]
    doc = Document()
    doc.binary_version = sub
    if len(root) > 13 and root[13] in (0, 1):
        doc.template_mode = bool(root[13])
    doc.binary_root = root  # keep for lossless re-writing / inspection

    # languages: {current, default, n, ?, (id, code, desc)..., flag?}
    lang = root[3] if len(root) > 3 and _is_list(root[3]) else []
    ls = LanguageSettings(current=None, default="ru", languages=[])
    if len(lang) >= 2:
        ls.current = _str(lang[0])
        ls.default = _str(lang[1]) or "ru"
    k = 4
    while k + 2 < len(lang) and _is_list(lang[k]) is False and isinstance(lang[k], str):
        ls.languages.append(LangInfo(id=lang[k], code=str(lang[k + 1]), description=str(lang[k + 2])))
        k += 3
    if not ls.languages:
        ls.languages = [LangInfo(id=ls.default or "ru", code="Русский", description="Русский")]
    doc.languages = ls

    doc.lines = _line_table(root)
    if len(root) > 5 and _is_list(root[5]):
        doc._raw_line_table = root[5]  # type: ignore[attr-defined]

    # rows: strictly count-driven, normally at index 15
    rows_start = 15
    parsed = _parse_rows(root, rows_start)
    if parsed is None:
        for start in range(3, min(40, len(root))):
            parsed = _parse_rows(root, start)
            if parsed and parsed[0]:
                rows_start = start
                break
    if parsed is None:
        raise MxlError("MXL8: row block not found")
    rows, i = parsed
    doc.rows = rows

    # tail: default column group, height, extra groups, row->group map
    colors: list[str] = []
    cg = _column_group(root[i]) if i < len(root) else None
    if cg is not None:
        n, guid, cols = cg
        main = ColumnSet(size=n, columns=cols, format_index=cols.pop(-1, None))
        doc.column_sets = [main]
        i += 1
        if i < len(root) and _num(root[i]) is not None:
            doc.height = _num(root[i]) or 0
            i += 1
        k = _num(root[i]) if i < len(root) else None
        if k is not None and 0 <= k <= 1000:
            groups = []
            ok = True
            for t in range(k):
                g = _column_group(root[i + 1 + t]) if i + 1 + t < len(root) else None
                if g is None:
                    ok = False
                    break
                groups.append(g)
            if ok:
                i += 1 + k
                for gn, gguid, gcols in groups:
                    doc.column_sets.append(ColumnSet(size=gn, columns=gcols, id=gguid,
                                                     format_index=gcols.pop(-1, None)))
                p = _num(root[i]) if i < len(root) else None
                if p is not None and 0 <= p <= 1000000 and i + 2 * p < len(root):
                    row_group_map: dict = {}
                    rows_by_index = {r.index: r for r in rows}
                    for t in range(p):
                        ridx = _num(root[i + 1 + 2 * t])
                        gidx = _num(root[i + 2 + 2 * t])
                        if ridx is None or gidx is None or not (0 <= gidx < len(groups)):
                            continue
                        cid = groups[gidx][1]
                        row_group_map[ridx] = cid
                        row = rows_by_index.get(ridx)
                        if row is not None:
                            row.columns_id = cid
                    doc._row_group_map = row_group_map  # type: ignore[attr-defined]
                    i += 1 + 2 * p

    # shape-scan the rest of the tail
    merge_index = None
    merges_done = named_done = formats_done = colors_done = False
    scan = i
    drawings_start = i  # drawings section sits between row_pairs and the merges table
    while scan < len(root):
        v = root[scan]
        if not merges_done:
            mt = _merges_table(v)
            # An empty main table can still precede whole-column/row merges.
            if (v == [0] and scan + 5 < len(root)
                    and all(isinstance(t, list) and t for t in root[scan + 1:scan + 4])
                    and isinstance(root[scan + 4], str) and isinstance(root[scan + 5], list)):
                mt = []
            if mt is not None:
                merge_index = scan
                for l, t, r, b, flag in mt:
                    if flag == 0 and l >= 0 and t >= 0 and r >= l and b >= t:
                        doc.merges.append(Merge(r=t, c=l, h=b - t, w=r - l))
                    elif flag == 2:
                        doc.vertical_unmerges.append(VerticalUnmerge(r=t, c=l, w=r - l, h=b - t))
                    elif flag == 1:
                        doc.horizontal_unmerges.append(HorizontalUnmerge(r=t, c=l, h=b - t, w=r - l))
                merges_done = True
                # preserve raw drawings section (v10+: between row_pairs and merges)
                doc._raw_drawings = root[drawings_start:scan]  # type: ignore[attr-defined]
                # preserve raw merge table (flag-0/2 interleaved) for lossless rewrite
                doc._raw_merges = v  # type: ignore[attr-defined]
                # preserve raw unmerge tables and print block for lossless rewrite
                doc._raw_vunmerge = root[scan + 1] if scan + 1 < len(root) else [0]  # type: ignore[attr-defined]
                doc._raw_hunmerge = root[scan + 2] if scan + 2 < len(root) else [0]  # type: ignore[attr-defined]
                # the separate v/h tables hold UNBOUND merges (whole-row c=-1 /
                # whole-column r=-1); records are {l,t,r,b,flag,GUID(columnsID)}
                for tbl in (doc._raw_vunmerge, doc._raw_hunmerge):
                    if _is_list(tbl) and tbl and isinstance(tbl[0], int):
                        for rec in tbl[1:1 + tbl[0]]:
                            if not _is_list(rec) or len(rec) < 5:
                                continue
                            l, t, r, b = (_num(rec[k]) for k in range(4))
                            if None in (l, t, r, b):
                                continue
                            guid = rec[5].text if len(rec) > 5 and isinstance(rec[5], Atom) else None
                            doc.merges.append(Merge(r=t, c=l, h=b - t, w=r - l,
                                                    columns_id=None if guid in (None, ZERO_GUID) else guid))
                doc._merge_signature = _merge_signature(doc)
                scan += 1
                continue
        if not named_done:
            nt = _named_table(v)
            if nt is not None:
                for name, body2 in nt:
                    ni = _named_from_body(name, body2)
                    if ni is not None:
                        doc.named_items.append(ni)
                named_done = True
                doc._raw_named = v  # type: ignore[attr-defined]
                scan += 1
                continue
        if not formats_done:
            end = _format_table(root, scan)
            if (end is None and merge_index is not None and scan == merge_index + 17
                    and root[scan:scan + 2] == [0, 0]):
                end = scan + 2
            if end is not None:
                n = _num(root[scan]) or 0
                # Opaque drawing/header data can reference unused palette slots.
                doc._raw_formats = root[scan + 1:scan + 1 + n]
                if merge_index is not None:
                    doc._raw_before_formats = root[merge_index + 4:scan]
                # colors are needed to resolve format color refs; find them first
                ct = None
                for s2 in range(end, len(root)):
                    ct = _color_table(root, s2)
                    if ct is not None:
                        break
                colors = ct[0] if ct else []
                if ct is not None:
                    cn = _num(root[s2]) or 0
                    doc._raw_color_records = root[s2 + 1:s2 + 1 + cn]  # type: ignore[attr-defined]
                    doc._raw_after_colors = root[ct[1]:]
                # numfmt table follows fonts: count + [1, hasText, {lang,text}...] records
                numfmts_ml: list = []
                nfcount = _num(root[end]) if end < len(root) else None
                nfcount = nfcount if (nfcount is not None and 0 <= nfcount <= 100000) else 0
                for k3 in range(end + 1, end + 1 + nfcount):
                    if k3 < len(root) and _is_list(root[k3]):
                        numfmts_ml.append(_numfmt_to_ml(root[k3]))
                    else:
                        numfmts_ml.append({})
                # Pattern (value types) table follows numfmt
                patterns: list = []
                pt_idx = end + 1 + nfcount
                pcount = _num(root[pt_idx]) if pt_idx < len(root) else None
                pcount = pcount if (pcount is not None and 0 <= pcount <= 100000) else 0
                for k3 in range(pt_idx + 1, pt_idx + 1 + pcount):
                    if k3 < len(root) and _is_list(root[k3]):
                        patterns.append(root[k3])
                # controls table follows Pattern
                controls: list = []
                ct_idx = pt_idx + 1 + pcount
                ccount = _num(root[ct_idx]) if ct_idx < len(root) else None
                ccount = ccount if (ccount is not None and 0 <= ccount <= 100000) else 0
                for k3 in range(ct_idx + 1, ct_idx + 1 + ccount):
                    if k3 < len(root):
                        g = root[k3]
                        controls.append(g.text if isinstance(g, Atom) else str(g))
                # raw auxiliary tables for lossless rewrite (indices in raw format
                # records refer to these exact tables, incl. unused entries)
                doc._raw_numfmt_table = root[end:end + 1 + nfcount]  # type: ignore[attr-defined]
                doc._raw_patterns_table = root[pt_idx:pt_idx + 1 + pcount]  # type: ignore[attr-defined]
                doc._raw_controls_table = root[ct_idx:ct_idx + 1 + ccount]  # type: ignore[attr-defined]
                for k2 in range(scan + 1, scan + 1 + n):
                    doc.formats.append(parse_format(root[k2], colors, numfmts_ml, patterns, controls))
                j = scan + 1 + n
                m = _num(root[j]) or 0
                for k2 in range(j + 1, j + 1 + m):
                    doc.fonts.append(parse_font(root[k2]))
                formats_done = True
                colors_done = ct is not None
                scan = end
                continue
        if not colors_done:
            ct = _color_table(root, scan)
            if ct is not None:
                colors = ct[0]
                colors_done = True
                scan = ct[1]
                continue
        scan += 1

    # default column format (root[4]) becomes the last palette entry when the
    # document references it as defaultFormatIndex (matches XML dumps)
    if len(root) > 4 and _is_list(root[4]):
        doc.binary_default_format = parse_format(root[4], colors)
    if not doc.height:
        doc.height = max((r.index for r in doc.rows), default=-1) + 1
    doc.vg_rows = doc.height
    _read_layout_blocks(doc)
    _canonicalize(doc)
    return doc


def _read_layout_blocks(doc: Document) -> None:
    """Expose the known parts of MOXCEL service records, retaining the originals."""
    for slot, rec in zip(("leftHeader", "leftFooter", "centerHeader", "centerFooter",
                          "rightHeader", "rightFooter"), doc.binary_root[7:13]):
        if isinstance(rec, list) and len(rec) >= 2 and rec != [0, 0]:
            cell = parse_cell(rec)
            doc.headers[slot] = HeaderFooter(f=cell.f, tl=cell.tl, tfl=cell.tfl)

    before = getattr(doc, "_raw_before_formats", [])
    if len(before) >= 3:
        area = before[2]
        if isinstance(area, list) and area and area[0] in (1, 2, 3):
            item = _named_from_body("", [1, area])
            if item:
                doc.print_area = item.area
        if isinstance(before[1], list) and before[1] and isinstance(before[1][0], list):
            settings = before[1][0]
            keys = ("paper", "pageOrientation", "scale", "collate", "copies", "perPage",
                    "topMargin", "leftMargin", "bottomMargin", "rightMargin", "headerSize",
                    "footerSize", "fitToPage", "blackAndWhite", "printerName", "paperSource",
                    "pageWidth", "pageHeight")
            for idx, pair in zip(settings[2::2], settings[3::2]):
                if (not isinstance(idx, int) or not 0 <= idx < len(keys)
                        or not isinstance(pair, list) or len(pair) < 2):
                    continue
                val = pair[1]
                if idx in (3, 12, 13):
                    val = "true" if val == 1 else "false"
                elif idx == 1:
                    val = "Landscape" if val == 2 else "Portrait"
                doc.print_settings[keys[idx]] = str(val)

    tail = getattr(doc, "_raw_after_colors", [])
    if tail and isinstance(tail[0], int) and 0 <= tail[0] < len(tail):
        for i, rec in enumerate(tail[1:1 + tail[0]]):
            if not isinstance(rec, list) or len(rec) < 8:
                continue
            pic = Picture(index=i)
            if rec[1] == 1 and isinstance(rec[2], list) and len(rec[2]) > 1:
                pic.ref = "uuid:" + str(rec[2][1])
            elif (rec[1] == 3 and isinstance(rec[7], list) and rec[7]
                  and isinstance(rec[7][0], list) and rec[7][0]):
                atom = rec[7][0][0]
                if isinstance(atom, Atom) and atom.text.startswith("#base64:"):
                    try:
                        pic.data = base64.b64decode("".join(atom.text[8:].split()), validate=True)
                    except ValueError:
                        pass  # retained verbatim in the service block
                    pic.b64_trailing = atom.text.endswith("\n")
                if rec[6] == 0:
                    pic.t = False
            doc.pictures.append(pic)

    block = getattr(doc, "_raw_drawings", [])
    if len(block) < 2 or not isinstance(block[1], int) or not 0 <= block[1] <= len(block) - 2:
        return
    pos = 2 + block[1]
    sizes = ("RealSize", "Stretch", "Proportionally", "Tile", "AutoSize")
    for z, rec in enumerate(block[2:pos], 1):
        if (not isinstance(rec, list) or len(rec) < 14 or rec[1] != 5
                or not isinstance(rec[0], list) or len(rec[0]) < 2
                or not all(isinstance(n, int) for n in rec[2:14]) or not 0 <= rec[12] < len(sizes)):
            continue
        doc.drawings.append(Drawing(
            id=rec[10], z_order=z, format_index=_num(rec[0][1]) or 0,
            begin_column=rec[2], begin_row=rec[3], begin_column_offset=rec[4], begin_row_offset=rec[5],
            end_column=rec[6], end_row=rec[7], end_column_offset=rec[8], end_row_offset=rec[9],
            picture_index=rec[11], picture_size=sizes[rec[12]], auto_size=bool(rec[13])))
    for groups in (doc.vg, doc.hg):
        if pos >= len(block) or not isinstance(block[pos], int):
            return
        count = block[pos]
        pos += 1
        if count < 0 or pos + count * 2 > len(block):
            return
        for rec in block[pos:pos + count * 2:2]:
            if (not isinstance(rec, list) or len(rec) < 6
                    or not all(isinstance(n, int) for n in rec[:3])):
                return
            title = _loc_to_tl(rec[3]) if isinstance(rec[3], list) else None
            groups.append(Group(b=rec[0], e=rec[1], t=title or None, o=False if rec[4] else None))
            if groups is doc.vg:
                doc.vg_levels = max(doc.vg_levels or 0, rec[2] + 1)
        pos += count * 2
    for breaks in (doc.vertical_page_breaks, doc.horizontal_page_breaks):
        if pos >= len(block) or not isinstance(block[pos], int):
            return
        count = block[pos]
        pos += 1
        if not 0 <= count <= len(block) - pos:
            return
        breaks.extend(v for v in block[pos:pos + count] if isinstance(v, int))
        pos += count


def _canonicalize(doc: Document) -> None:
    """Bring a binary-read document to the XML palette conventions:
    - format palette in document order (columns, then rows/cells), deduplicated,
      default format last; all references remapped;
    - unused lines pruned, border references remapped;
    - missing rows materialized as empty rows, consecutive empties collapsed.
    """
    # --- formats ---
    old_formats = doc.formats
    new_formats: list[Format] = []
    remap: dict[int, int] = {}
    by_key: dict[tuple, int] = {}

    def take(old_idx: int) -> int:
        if old_idx <= 0 or old_idx > len(old_formats):
            return 0
        if old_idx in remap:
            return remap[old_idx]
        fmt = old_formats[old_idx - 1]
        key = (fmt.key(), tuple(fmt.binary_raw or ()))
        if key not in by_key:
            new_formats.append(fmt)
            by_key[key] = len(new_formats)
        remap[old_idx] = by_key[key]
        return remap[old_idx]

    for cs in doc.column_sets:
        if cs.format_index:
            cs.format_index = take(cs.format_index)
        for col in sorted(cs.columns):
            fi = cs.columns[col]
            if fi > 0:
                cs.columns[col] = take(fi)
    for row in doc.rows:
        if row.f:
            row.f = take(row.f)
        for col, cell in row.cells:
            if cell.f:
                # The empty language code can also hold literal text. Only
                # parameter formats instruct 1C to interpret it as a name.
                if (cell.parameter is not None and 0 < cell.f <= len(old_formats)
                        and old_formats[cell.f - 1].fill_type in (None, "Text")):
                    cell.tl = {"": cell.parameter, **(cell.tl or {})}
                    cell.parameter = None
                cell.f = take(cell.f)
            if cell.note:
                cell.note.format_index = take(cell.note.format_index)
    for hf in doc.headers.values():
        hf.f = take(hf.f)
    for drawing in doc.drawings:
        drawing.format_index = take(drawing.format_index)
    if doc.binary_default_format is not None:
        df = doc.binary_default_format
        key = df.key()
        idx = None
        for i, existing in enumerate(new_formats):
            if existing.key() == key:
                idx = i + 1
                break
        if idx is None:
            new_formats.append(df)
            idx = len(new_formats)
        doc.default_format_index = idx
    doc.formats = new_formats

    # --- lines: prune unused, remap ---
    used: list[int] = []
    for fmt in doc.formats:
        for tag in ("leftBorder", "topBorder", "rightBorder", "bottomBorder", "border", "drawingBorder"):
            v = fmt.props.get(tag)
            if v is not None:
                li = int(v)
                if li not in used:
                    used.append(li)
    if used and len(used) < len(doc.lines):
        doc._line_indices = used
        lremap = {old: new for new, old in enumerate(used)}
        doc.lines = [doc.lines[old] for old in used if old < len(doc.lines)]
        for fmt in doc.formats:
            for tag in ("leftBorder", "topBorder", "rightBorder", "bottomBorder", "border", "drawingBorder"):
                v = fmt.props.get(tag)
                if v is not None and int(v) in lremap:
                    fmt.props[tag] = str(lremap[int(v)])

    # Represent gaps directly. Large sparse documents need no dense row array.
    by_index = {r.index: r for r in doc.rows}
    for idx, cid in getattr(doc, "_row_group_map", {}).items():
        if idx not in by_index:
            by_index[idx] = Row(index=idx, empty=True, columns_id=cid)
    doc.rows = []
    start = 0
    for idx in sorted(by_index):
        if idx > start:
            doc.rows.append(Row(index=start, index_to=idx - 1 if idx - start > 1 else None, empty=True))
        doc.rows.append(by_index[idx])
        start = idx + 1
    if start < doc.height:
        doc.rows.append(Row(index=start, index_to=doc.height - 1 if doc.height - start > 1 else None,
                            empty=True))


def _merge_signature(doc: Document) -> tuple:
    return tuple(tuple((m.r, m.c, m.h, m.w, getattr(m, "columns_id", None)) for m in group)
                 for group in (doc.merges, doc.vertical_unmerges, doc.horizontal_unmerges))


def _named_from_body(name: str, body: list) -> Optional[NamedItem]:
    # {kind, {type, beginCol, beginRow, endCol, endRow, GUID}, flag}
    if len(body) >= 2 and _num(body[0]) == 1 and _is_list(body[1]) and len(body[1]) >= 5:
        a = body[1]
        atype = _num(a[0]) or 1
        guid = a[5].text if len(a) > 5 and isinstance(a[5], Atom) else None
        area = Area(
            type=AREA_TYPE.get(atype, "Rectangle"),
            begin_row=_num(a[2]) if _num(a[2]) is not None else -1,
            end_row=_num(a[4]) if _num(a[4]) is not None else -1,
            begin_column=_num(a[1]) if _num(a[1]) is not None else -1,
            end_column=_num(a[3]) if _num(a[3]) is not None else -1,
            columns_id=None if guid in (None, ZERO_GUID) else guid,
        )
        return NamedItem(name=name, area=area)
    if len(body) >= 2 and _num(body[0]) == 2:
        return NamedItem(name=name, drawing_id=_num(body[1]))
    return None


def _parse_rows(root: list, start: int) -> Optional[tuple[list[Row], int]]:
    i = start
    n = _num(root[i]) if i < len(root) else None
    if n is None or not (0 <= n <= 1000000):
        return None
    i += 1
    rows: list[Row] = []
    prev = -1
    for _ in range(n):
        if i + 2 >= len(root):
            return None
        ridx, rfmt, ncells = _num(root[i]), _num(root[i + 1]), _num(root[i + 2])
        if ridx is None or rfmt is None or ncells is None:
            return None
        if ridx <= prev or ridx < 0 or not (0 <= ncells <= 100000):
            return None
        prev = ridx
        i += 3
        row = Row(index=ridx, f=max(0, rfmt))
        for _ in range(ncells):
            if i + 1 >= len(root):
                return None
            col = _num(root[i])
            if col is None or col < 0 or not _is_list(root[i + 1]):
                return None
            row.cells.append((col, parse_cell(root[i + 1])))
            i += 2
        rows.append(row)
    return rows, i


# ---------------------------------------------------------------------------
# Writer (built on the observed v10 layout; refined against the 1C oracle)
# ---------------------------------------------------------------------------

def write_binary(doc: Document, version: Optional[int] = None) -> bytes:
    """Serialize a Document to binary MXL8 (MOXCEL), v8.1.10 layout.

    The layout was reconstructed from real platform files and is validated by
    having the platform read the result back (scripts/oracle.py). Unknown
    service fields use the constants observed in platform-generated files.
    """
    from .model import ColumnSet
    if version is None:
        version = doc.binary_version or 10
    # work on copies so the input document is not mutated (cell.f / row.f / columns remap)
    import copy as _copy
    doc = _copy.copy(doc)
    doc.rows = [_copy.copy(r) for r in doc.rows]
    for r in doc.rows:
        r.cells = [(c, _copy.copy(cell)) for c, cell in r.cells]
    doc.column_sets = [_copy.copy(cs) for cs in doc.column_sets]
    for cs in doc.column_sets:
        cs.columns = dict(cs.columns)

    # ---- palettes in binary order: row/cell formats first (by use), then column formats
    # Build a fresh palette following first-use order over rows then columns.
    raw_mode = doc.binary_root is not None
    original = getattr(doc, "_raw_formats", []) if raw_mode else []
    raw_indices = {tuple(record): i for i, record in enumerate(original, 1)}
    formats: list[Format] = []
    fmap: dict[int, int] = {}  # doc 1-based index -> binary 1-based index

    def take_fmt(idx: int) -> int:
        if idx <= 0 or idx > len(doc.formats):
            return 0
        if idx in fmap:
            return fmap[idx]
        f = doc.formats[idx - 1]
        old = raw_indices.get(tuple(f.binary_raw or ()))
        if old is not None:
            fmap[idx] = old
        else:
            formats.append(f)
            fmap[idx] = len(original) + len(formats)
        return fmap[idx]

    # rows first (row format then cells), matching binary table order
    row_refs: list[tuple[int, int, list[tuple[int, Cell]]]] = []
    for r in doc.rows:
        if r.empty and not r.cells and not r.f:
            continue
        rf = take_fmt(r.f) if r.f else 0
        cells = [(c, cell) for c, cell in r.cells]
        for c, cell in cells:
            cell.f = take_fmt(cell.f) if cell.f else 0
        end = r.index_to if r.index_to is not None else r.index
        row_refs.extend((index, rf, cells) for index in range(r.index, end + 1))
    # column groups
    main = doc.column_sets[0] if doc.column_sets else ColumnSet()
    extra = doc.column_sets[1:]
    def group_value(cs: ColumnSet) -> list:
        pairs = [-1, take_fmt(cs.format_index)] if cs.format_index is not None else []
        for col in sorted(cs.columns):
            fi = cs.columns[col]
            bfi = take_fmt(fi) if fi else 0
            pairs.extend([col, bfi])
        guid = cs.id or ZERO_GUID
        return [cs.size, 0, Atom(guid), len(pairs) // 2] + pairs
    default_group = group_value(main)
    extra_groups = [group_value(cs) for cs in extra]
    # row -> extra group map
    gid = {cs.id: i for i, cs in enumerate(extra)}
    row_pairs = []
    for r in doc.rows:
        if r.columns_id and r.columns_id in gid:
            end = r.index_to if r.index_to is not None else r.index
            for index in range(r.index, end + 1):
                row_pairs.extend([index, gid[r.columns_id]])

    # ---- colors palette: platform always starts with default system colors
    # (-1 FormBackColor, -3 FormTextColor), then colors used by formats.
    color_records = list(getattr(doc, "_raw_color_records", [])) if raw_mode else []
    colors = [parse_color(c) for c in color_records] or ["style:FormBackColor", "style:FormTextColor"]
    for f in formats + [doc.format(doc.default_format_index)]:
        if not f:
            continue
        for tag in ("borderColor", "textColor", "backColor", "patternColor"):
            c = f.props.get(tag)
            if isinstance(c, str) and c not in colors:
                colors.append(c)
    # ---- lines palette
    lines = list(doc.lines)

    # ---- format records (rebuilt from props so palette indices stay consistent)
    # Keep indices referenced by raw records, then allocate new entries.
    numfmts = getattr(doc, "_raw_numfmt_table", [0])[1:] if raw_mode else []
    patterns = getattr(doc, "_raw_patterns_table", [0])[1:] if raw_mode else []
    controls = [str(g) for g in getattr(doc, "_raw_controls_table", [0])[1:]] if raw_mode else []
    fmt_records = list(original)
    line_indices = getattr(doc, "_line_indices", None) if raw_mode else None
    for f in formats:
        if line_indices and f.binary_raw is None:
            f = Format(props=f.props.copy())
            for key in ("leftBorder", "topBorder", "rightBorder", "bottomBorder", "border", "drawingBorder"):
                if key in f.props:
                    f.props[key] = str(line_indices[int(f.props[key])])
        fmt_records.append(format_to_value(f, colors, use_raw=raw_mode, numfmts=numfmts,
                                           patterns=patterns, controls=controls))
    # default column format (root[4]): use doc default format or width 72
    if raw_mode and len(doc.binary_root) > 4:
        default_col_format = doc.binary_root[4]
    else:
        deffmt = doc.format(doc.default_format_index) if doc.default_format_index else None
        if deffmt is None:
            deffmt = Format()
            deffmt.props["width"] = "72"
        default_col_format = format_to_value(deffmt, colors, use_raw=False, numfmts=numfmts,
                                            patterns=patterns, controls=controls)

    # ---- fonts
    fonts = list(doc.fonts)
    font_records = [font_to_value(f) for f in fonts]

    # ---- line table
    if raw_mode and getattr(doc, "_raw_line_table", None) is not None:
        line_table = doc._raw_line_table
    else:
        line_table = [len(lines)]
        for ln in lines:
            line_table.extend([1, line_to_value(ln), 0])

    # ---- merges / unmerges
    # unbound merges (whole-column r=-1 / whole-row c=-1) live in the separate
    # h/v tables with a columnsID GUID; regular merges/unmerges in the main table
    merge_recs = []
    hunmerge_recs = []
    vunmerge_recs = []
    for m in doc.merges:
        if m.r == -1:
            hunmerge_recs.append([m.c, -1, m.c + m.w, -1, 0, Atom(m.columns_id or ZERO_GUID)])
        elif m.c == -1:
            vunmerge_recs.append([-1, m.r, -1, m.r + m.h, 0, Atom(m.columns_id or ZERO_GUID)])
        else:
            merge_recs.append([m.c, m.r, m.c + m.w, m.r + m.h, 0])
    for vu in doc.vertical_unmerges:
        merge_recs.append([vu.c, vu.r, vu.c + vu.w, vu.r + vu.h, 2])
    for hu in doc.horizontal_unmerges:
        merge_recs.append([hu.c, hu.r, hu.c + hu.w, hu.r + hu.h, 1])
    merges_table = [len(merge_recs)] + merge_recs
    hunmerge_table = [len(hunmerge_recs)] + hunmerge_recs
    vunmerge_table = [len(vunmerge_recs)] + vunmerge_recs

    # ---- named items
    named_recs = []
    for ni in sorted(doc.named_items, key=lambda n: n.name.lower()):
        if ni.drawing_id is not None:
            # drawings are not encoded in reconstruct mode; emitting a reference
            # without drawing data would be a dangling ref the platform rejects
            if not raw_mode:
                continue
            named_recs.extend([ni.name, [2, ni.drawing_id, 0]])
        elif ni.area is not None:
            a = ni.area
            named_recs.extend([ni.name, [1, [
                AREA_TYPE_REV.get(a.type, 3),
                a.begin_column, a.begin_row, a.end_column, a.end_row,
                Atom(a.columns_id or ZERO_GUID),
            ], 0]])
    named_table = [len(named_recs) // 2] + named_recs
    if raw_mode and hasattr(doc, "_raw_named"):
        # Preserve platform flags on unchanged items and unknown object types.
        current = {ni.name: ni for ni in doc.named_items}
        originals = _named_table(doc._raw_named) or []
        by_name = dict(originals)
        for i in range(1, len(named_table), 2):
            name = named_table[i]
            body = by_name.get(name)
            if body is not None and _named_from_body(name, body) == current[name]:
                named_table[i + 1] = body
        for name, body in originals:
            if name not in current and _named_from_body(name, body) is None:
                named_table.extend([name, body])
                named_table[0] += 1

    # ---- rows block
    rows_block = [len(row_refs)]
    for ridx, rf, cells in row_refs:
        rows_block.extend([ridx, rf, len(cells)])
        for col, cell in cells:
            rows_block.extend([col, cell_to_value(cell, version)])

    # ---- language: {current, default, 1, nLangs, (id,code,desc)..., flag}
    ls = doc.languages
    lang = [ls.current or ls.default, ls.default, 1, len(ls.languages)]
    for li in ls.languages:
        lang.extend([li.id, li.code, li.description])
    if raw_mode and len(doc.binary_root[3]) == len(lang) + 1:
        lang.append(doc.binary_root[3][-1])
    elif version >= 10:
        lang.append(1)

    # ---- print settings block
    ps = doc.print_settings
    def nval(tag, default=1000):
        return ["N", int(ps.get(tag, default))]
    print_inner = [0, 6, 6,
                   nval("topMargin"), 7, nval("leftMargin"), 8,
                   nval("bottomMargin"), 9, nval("rightMargin"), 10,
                   nval("headerSize"), 11, nval("footerSize")]
    print_block = [print_inner]

    # ---- auxiliary tables (numeric formats, value types, controls)
    numfmt_table = [len(numfmts)] + numfmts
    valuetypes_table = [len(patterns)] + patterns
    controls_table = [len(controls)] + [Atom(g) for g in controls]
    color_records.extend(color_to_value(c) for c in colors[len(color_records):])

    # ---- assemble root (v10 layout)
    root: list = [8, 1, version, lang, default_col_format, line_table, 0]
    root += doc.binary_root[7:15] if raw_mode else [[0, 0]] * 6 + [1, 2]
    root[13] = int(doc.template_mode)
    root += rows_block
    root += [default_group, doc.height, len(extra_groups)]
    root += extra_groups
    root += [len(row_pairs) // 2] + row_pairs
    raw_drawings = getattr(doc, "_raw_drawings", None) if raw_mode else None
    root += raw_drawings if raw_drawings is not None else [0, 0, 0, 0, 0, 0]
    if raw_mode and getattr(doc, "_merge_signature", None) == _merge_signature(doc):
        root += [doc._raw_merges, doc._raw_vunmerge, doc._raw_hunmerge]
    else:
        root += [merges_table, vunmerge_table, hunmerge_table]
    root.append(named_table)
    if raw_mode and hasattr(doc, "_raw_before_formats"):
        root += doc._raw_before_formats
    else:
        root += ["", print_block, [0, -1, -1, -1, -1, Atom(ZERO_GUID)]]
        root += [0, 0, 0, 0, 0, 0, 0, 1, 0, 1]
    root += [len(fmt_records)] + fmt_records
    root += [len(font_records)] + font_records
    root += numfmt_table + valuetypes_table + controls_table
    root += [len(color_records)] + color_records
    if raw_mode and hasattr(doc, "_raw_after_colors"):
        root += doc._raw_after_colors
    else:
        root += [0, 0, 0, "", 0]
        root += [[3, 0, 0, 100, 1, 1, 0, 1, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", 0, 0, 0, 0, 0, 0, 0]]
        root += [[0], 0, 0, 0, 1, 0] if version >= 10 else [[0], 0]

    body = dump(root)
    header = SIGNATURE + struct.pack("<HHH", 8, 1, version) + BOM
    return header + body.encode("utf-8")


def save_binary(doc: Document, path: Union[str, Path]) -> None:
    Path(path).write_bytes(write_binary(doc))
