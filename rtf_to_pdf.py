#!/usr/bin/env python3
"""A small educational RTF -> PDF codec.

The goal of the semester project is to show the complete pipeline:

    RTF bytes -> tokenizer -> parser -> document model -> layout -> PDF bytes

This implementation intentionally avoids ReportLab, PyPDF, wkhtmltopdf, etc.
It uses only Python's standard library and writes the PDF object structure
itself. TrueType fonts are embedded so Turkish text renders correctly.
"""

from __future__ import annotations

from dataclasses import dataclass, field
import argparse
import os
import re
import struct
import zlib


DEFAULT_FONT_CANDIDATES = {
    (False, False): [
        "/Applications/Microsoft Word.app/Contents/Resources/DFonts/Aptos.ttf",
        "C:/Windows/Fonts/aptos.ttf",
        "/System/Library/Fonts/Supplemental/Arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf",
    ],
    (True, False): [
        "/Applications/Microsoft Word.app/Contents/Resources/DFonts/Aptos-Bold.ttf",
        "C:/Windows/Fonts/aptosbd.ttf",
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/truetype/liberation2/LiberationSans-Bold.ttf",
    ],
    (False, True): [
        "/Applications/Microsoft Word.app/Contents/Resources/DFonts/Aptos-Italic.ttf",
        "C:/Windows/Fonts/aptosi.ttf",
        "/System/Library/Fonts/Supplemental/Arial Italic.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Oblique.ttf",
        "/usr/share/fonts/truetype/liberation2/LiberationSans-Italic.ttf",
    ],
    (True, True): [
        "/Applications/Microsoft Word.app/Contents/Resources/DFonts/Aptos-Bold-Italic.ttf",
        "C:/Windows/Fonts/aptosbi.ttf",
        "/System/Library/Fonts/Supplemental/Arial Bold Italic.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-BoldOblique.ttf",
        "/usr/share/fonts/truetype/liberation2/LiberationSans-BoldItalic.ttf",
    ],
}

LOCAL_FONT_FILENAMES = {
    (False, False): ["Aptos.ttf", "DejaVuSans.ttf", "LiberationSans-Regular.ttf"],
    (True, False): ["Aptos-Bold.ttf", "DejaVuSans-Bold.ttf", "LiberationSans-Bold.ttf"],
    (False, True): ["Aptos-Italic.ttf", "DejaVuSans-Oblique.ttf", "LiberationSans-Italic.ttf"],
    (True, True): [
        "Aptos-Bold-Italic.ttf",
        "DejaVuSans-BoldOblique.ttf",
        "LiberationSans-BoldItalic.ttf",
    ],
}

DESTINATIONS = {
    "fonttbl",
    "colortbl",
    "stylesheet",
    "info",
    "object",
    "xmlnstbl",
    "rsidtbl",
    "listtable",
    "listoverridetable",
    "datastore",
    "themedata",
    "colorschememapping",
    "latentstyles",
    "panose",
    "generator",
    "fontemb",
    "fontfile",
    "revtbl",
    "pnseclvl",
    "pntxta",
    "pntxtb",
    "mmathPr",
}

CONTROL_RE = re.compile(r"^([a-zA-Z]+)(-?\d+)?$")


@dataclass
class RtfState:
    bold: bool = False
    italic: bool = False
    underline: bool = False
    font_size: float = 12.0
    align: str = "left"
    indent_left: float = 0.0
    indent_right: float = 0.0
    first_line_indent: float = 0.0
    spacing_before: float = 0.0
    spacing_after: float = 8.0
    line_spacing: float = 13.9
    codepage: str = "cp1254"
    uc_skip: int = 1

    def copy(self) -> "RtfState":
        return RtfState(
            bold=self.bold,
            italic=self.italic,
            underline=self.underline,
            font_size=self.font_size,
            align=self.align,
            indent_left=self.indent_left,
            indent_right=self.indent_right,
            first_line_indent=self.first_line_indent,
            spacing_before=self.spacing_before,
            spacing_after=self.spacing_after,
            line_spacing=self.line_spacing,
            codepage=self.codepage,
            uc_skip=self.uc_skip,
        )


@dataclass(frozen=True)
class TextStyle:
    bold: bool = False
    italic: bool = False
    underline: bool = False
    font_size: float = 12.0


@dataclass
class Span:
    text: str
    style: TextStyle


@dataclass
class Paragraph:
    spans: list[Span] = field(default_factory=list)
    align: str = "left"
    indent_left: float = 0.0
    indent_right: float = 0.0
    first_line_indent: float = 0.0
    spacing_before: float = 0.0
    spacing_after: float = 8.0
    line_spacing: float = 13.9

    def add_text(self, text: str, style: TextStyle) -> None:
        if not text:
            return
        if self.spans and self.spans[-1].style == style:
            self.spans[-1].text += text
        else:
            self.spans.append(Span(text, style))

    def is_empty(self) -> bool:
        return not any(span.text.strip() for span in self.spans)


@dataclass
class ImageBlock:
    data: bytes
    image_type: str
    pixel_width: int
    pixel_height: int
    width_pt: float
    height_pt: float
    align: str = "center"


@dataclass
class TableBlock:
    rows: list[list[str]]


@dataclass
class Document:
    paragraphs: list[Paragraph] = field(default_factory=list)
    elements: list[Paragraph | ImageBlock | TableBlock] = field(default_factory=list)
    page_width: float = 595.3
    page_height: float = 841.9
    margin_left: float = 70.85
    margin_right: float = 70.85
    margin_top: float = 70.85
    margin_bottom: float = 70.85


@dataclass
class Token:
    kind: str
    value: str = ""
    name: str = ""
    param: int | None = None


def tokenize_rtf(data: bytes) -> list[Token]:
    """Tokenize raw RTF bytes while preserving 8-bit escaped text."""
    text = data.decode("latin1")
    tokens: list[Token] = []
    i = 0
    while i < len(text):
        ch = text[i]
        if ch == "{":
            tokens.append(Token("open", ch))
            i += 1
        elif ch == "}":
            tokens.append(Token("close", ch))
            i += 1
        elif ch == "\\":
            i += 1
            if i >= len(text):
                break
            if text[i] == "'":
                if i + 2 < len(text):
                    tokens.append(Token("hex", text[i + 1 : i + 3]))
                    i += 3
                else:
                    i = len(text)
            elif text[i].isalpha():
                start = i
                while i < len(text) and text[i].isalpha():
                    i += 1
                if i < len(text) and text[i] == "-":
                    i += 1
                while i < len(text) and text[i].isdigit():
                    i += 1
                raw = text[start:i]
                match = CONTROL_RE.match(raw)
                if match:
                    name, param = match.groups()
                    tokens.append(
                        Token("control", raw, name, int(param) if param is not None else None)
                    )
                if i < len(text) and text[i] == " ":
                    i += 1
            else:
                tokens.append(Token("symbol", text[i]))
                i += 1
        else:
            start = i
            while i < len(text) and text[i] not in "{}\\":
                i += 1
            tokens.append(Token("text", text[start:i]))
    return tokens


class RtfParser:
    def __init__(self) -> None:
        self.document = Document()
        self.state = RtfState()
        self.paragraph = self.new_paragraph()
        self.stack: list[tuple[RtfState, bool, bool]] = []
        self.skip_destination = False
        self.just_opened_group = False
        self.ignorable_group = False
        self.unicode_fallback_to_skip = 0
        self.depth = 0
        self.image_capture: dict[str, object] | None = None

    def new_paragraph(self) -> Paragraph:
        return Paragraph(
            align=self.state.align,
            indent_left=self.state.indent_left,
            indent_right=self.state.indent_right,
            first_line_indent=self.state.first_line_indent,
            spacing_before=self.state.spacing_before,
            spacing_after=self.state.spacing_after,
            line_spacing=self.state.line_spacing,
        )

    def update_empty_paragraph_format(self) -> None:
        if self.paragraph.is_empty():
            self.paragraph.align = self.state.align
            self.paragraph.indent_left = self.state.indent_left
            self.paragraph.indent_right = self.state.indent_right
            self.paragraph.first_line_indent = self.state.first_line_indent
            self.paragraph.spacing_before = self.state.spacing_before
            self.paragraph.spacing_after = self.state.spacing_after
            self.paragraph.line_spacing = self.state.line_spacing

    def parse(self, data: bytes) -> Document:
        for token in tokenize_rtf(data):
            self.handle(token)
        self.finish_paragraph(force=False)
        return self.document

    def handle(self, token: Token) -> None:
        if token.kind == "open":
            self.depth += 1
            self.stack.append((self.state.copy(), self.skip_destination, self.ignorable_group))
            self.state = self.state.copy()
            self.just_opened_group = True
            self.ignorable_group = False
            return

        if token.kind == "close":
            if self.image_capture and self.depth == self.image_capture["depth"]:
                self.finish_image_capture()
                if self.stack:
                    self.state, self.skip_destination, self.ignorable_group = self.stack.pop()
                self.depth -= 1
                return
            if self.stack:
                self.state, self.skip_destination, self.ignorable_group = self.stack.pop()
            self.depth -= 1
            self.just_opened_group = False
            return

        if self.image_capture:
            self.handle_image_token(token)
            return

        if token.kind == "symbol" and token.value == "*":
            self.ignorable_group = True
            return

        if token.kind == "control":
            if self.just_opened_group and (
                token.name in DESTINATIONS or self.ignorable_group
            ):
                self.skip_destination = True
            self.just_opened_group = False

            if token.name == "pict":
                self.start_image_capture()
                return
            self.handle_document_setting(token)
            if self.skip_destination:
                return
            self.handle_control(token)
            return

        self.just_opened_group = False
        if self.skip_destination:
            return

        if self.unicode_fallback_to_skip:
            self.unicode_fallback_to_skip -= 1
            return

        if token.kind == "hex":
            try:
                byte = bytes([int(token.value, 16)])
                self.add_text(byte.decode(self.state.codepage, errors="replace"))
            except ValueError:
                pass
        elif token.kind == "text":
            value = token.value.replace("\r", "").replace("\n", "")
            if value:
                raw = value.encode("latin1", errors="ignore")
                self.add_text(raw.decode(self.state.codepage, errors="replace"))
        elif token.kind == "symbol":
            symbols = {
                "{": "{",
                "}": "}",
                "\\": "\\",
                "~": " ",
                "-": "-",
                "_": "-",
            }
            self.add_text(symbols.get(token.value, ""))

    def handle_document_setting(self, token: Token) -> None:
        if token.param is None:
            return
        points = token.param / 20.0
        if token.name == "paperw":
            self.document.page_width = points
        elif token.name == "paperh":
            self.document.page_height = points
        elif token.name == "margl":
            self.document.margin_left = points
        elif token.name == "margr":
            self.document.margin_right = points
        elif token.name == "margt":
            self.document.margin_top = points
        elif token.name == "margb":
            self.document.margin_bottom = points
        elif token.name == "ansicpg":
            if token.param == 1254:
                self.state.codepage = "cp1254"
            elif token.param == 1252:
                self.state.codepage = "cp1252"
            elif token.param == 65001:
                self.state.codepage = "utf-8"

    def handle_control(self, token: Token) -> None:
        name = token.name
        param = token.param
        if name == "par":
            self.finish_paragraph(force=True)
        elif name in {"line", "row"}:
            self.finish_paragraph(force=True)
        elif name in {"tab", "cell"}:
            self.add_text("    " if name == "tab" else "    |    ")
        elif name == "b":
            self.state.bold = param != 0
        elif name == "i":
            self.state.italic = param != 0
        elif name == "ul":
            self.state.underline = param != 0
        elif name == "ulnone":
            self.state.underline = False
        elif name == "fs" and param:
            self.state.font_size = max(6.0, param / 2.0)
        elif name == "plain":
            self.state.bold = False
            self.state.italic = False
            self.state.underline = False
            self.state.font_size = 12.0
        elif name == "pard":
            self.reset_paragraph_format()
        elif name == "ql":
            self.set_align("left")
        elif name == "qr":
            self.set_align("right")
        elif name == "qc":
            self.set_align("center")
        elif name == "qj":
            self.set_align("justify")
        elif name in {"li", "ri", "fi", "sb", "sa", "sl"} and param is not None:
            self.set_paragraph_measure(name, param)
        elif name == "uc" and param is not None:
            self.state.uc_skip = max(0, param)
        elif name == "u" and param is not None:
            codepoint = param if param >= 0 else param + 65536
            self.add_text(chr(codepoint))
            self.unicode_fallback_to_skip = self.state.uc_skip
        elif name == "emdash":
            self.add_text("-")
        elif name == "endash":
            self.add_text("-")
        elif name == "bullet":
            self.add_text("*")
        elif name == "lquote":
            self.add_text("'")
        elif name == "rquote":
            self.add_text("'")
        elif name == "ldblquote":
            self.add_text('"')
        elif name == "rdblquote":
            self.add_text('"')

    def set_align(self, align: str) -> None:
        self.state.align = align
        self.update_empty_paragraph_format()

    def reset_paragraph_format(self) -> None:
        self.state.align = "left"
        self.state.indent_left = 0.0
        self.state.indent_right = 0.0
        self.state.first_line_indent = 0.0
        self.state.spacing_before = 0.0
        self.state.spacing_after = 8.0
        self.state.line_spacing = 13.9
        self.update_empty_paragraph_format()

    def set_paragraph_measure(self, name: str, value: int) -> None:
        points = value / 20.0
        if name == "li":
            self.state.indent_left = points
        elif name == "ri":
            self.state.indent_right = points
        elif name == "fi":
            self.state.first_line_indent = points
        elif name == "sb":
            self.state.spacing_before = max(0.0, points)
        elif name == "sa":
            self.state.spacing_after = max(0.0, points)
        elif name == "sl":
            self.state.line_spacing = max(0.0, abs(points))
        self.update_empty_paragraph_format()

    def add_text(self, text: str) -> None:
        style = TextStyle(
            bold=self.state.bold,
            italic=self.state.italic,
            underline=self.state.underline,
            font_size=self.state.font_size,
        )
        self.paragraph.add_text(text, style)

    def finish_paragraph(self, force: bool) -> None:
        if force or not self.paragraph.is_empty():
            self.document.paragraphs.append(self.paragraph)
            self.document.elements.append(self.paragraph)
        self.paragraph = self.new_paragraph()

    def start_image_capture(self) -> None:
        self.finish_paragraph(force=False)
        self.image_capture = {
            "depth": self.depth,
            "format": "",
            "hex": [],
            "meta": {},
        }

    def handle_image_token(self, token: Token) -> None:
        assert self.image_capture is not None
        meta = self.image_capture["meta"]
        if token.kind == "control":
            if token.name in {"jpegblip", "pngblip"}:
                self.image_capture["format"] = token.name
            elif token.name in {
                "picw",
                "pich",
                "picwgoal",
                "pichgoal",
                "picscalex",
                "picscaley",
            }:
                meta[token.name] = token.param
        elif token.kind == "text" and self.image_capture["format"]:
            stripped = "".join(token.value.split())
            if stripped and all(ch in "0123456789abcdefABCDEF" for ch in stripped):
                self.image_capture["hex"].append(stripped)

    def finish_image_capture(self) -> None:
        assert self.image_capture is not None
        image_hex = "".join(self.image_capture["hex"])
        meta = self.image_capture["meta"]
        try:
            data = bytes.fromhex(image_hex)
        except ValueError:
            self.image_capture = None
            return

        image_type = str(self.image_capture["format"])
        if image_type == "jpegblip":
            offset = data.find(b"\xff\xd8")
            if offset >= 0:
                data = data[offset:]
            pixel_width, pixel_height = jpeg_dimensions(data)
            kind = "jpeg"
        elif image_type == "pngblip":
            offset = data.find(b"\x89PNG\r\n\x1a\n")
            if offset >= 0:
                data = data[offset:]
            pixel_width, pixel_height = png_dimensions(data)
            kind = "png"
        else:
            self.image_capture = None
            return

        width_pt = float(meta.get("picwgoal") or meta.get("picw") or 0) / 20.0
        height_pt = float(meta.get("pichgoal") or meta.get("pich") or 0) / 20.0
        scale_x = float(meta.get("picscalex") or 100) / 100.0
        scale_y = float(meta.get("picscaley") or 100) / 100.0
        if width_pt <= 0 or height_pt <= 0:
            width_pt = pixel_width * 0.75
            height_pt = pixel_height * 0.75
        width_pt *= scale_x
        height_pt *= scale_y
        self.document.elements.append(
            ImageBlock(data, kind, pixel_width, pixel_height, width_pt, height_pt)
        )
        self.image_capture = None


def jpeg_dimensions(data: bytes) -> tuple[int, int]:
    if not data.startswith(b"\xff\xd8"):
        raise ValueError("Invalid JPEG data")
    pos = 2
    while pos + 9 < len(data):
        while pos < len(data) and data[pos] != 0xFF:
            pos += 1
        while pos < len(data) and data[pos] == 0xFF:
            pos += 1
        if pos >= len(data):
            break
        marker = data[pos]
        pos += 1
        if marker in {0xD8, 0xD9} or 0xD0 <= marker <= 0xD7:
            continue
        if pos + 2 > len(data):
            break
        length = struct.unpack_from(">H", data, pos)[0]
        if marker in {
            0xC0,
            0xC1,
            0xC2,
            0xC3,
            0xC5,
            0xC6,
            0xC7,
            0xC9,
            0xCA,
            0xCB,
            0xCD,
            0xCE,
            0xCF,
        }:
            height = struct.unpack_from(">H", data, pos + 3)[0]
            width = struct.unpack_from(">H", data, pos + 5)[0]
            return width, height
        pos += length
    raise ValueError("Could not read JPEG dimensions")


def png_dimensions(data: bytes) -> tuple[int, int]:
    if not data.startswith(b"\x89PNG\r\n\x1a\n") or data[12:16] != b"IHDR":
        raise ValueError("Invalid PNG data")
    width, height = struct.unpack_from(">II", data, 16)
    return width, height


class TrueTypeFont:
    def __init__(self, path: str) -> None:
        self.path = path
        with open(path, "rb") as fh:
            self.data = fh.read()
        self.tables = self.read_table_directory()
        self.units_per_em = self.u16("head", 18)
        self.bbox = (
            self.i16("head", 36),
            self.i16("head", 38),
            self.i16("head", 40),
            self.i16("head", 42),
        )
        self.ascent = self.i16("hhea", 4)
        self.descent = self.i16("hhea", 6)
        self.cap_height = self.ascent
        self.num_hmetrics = self.u16("hhea", 34)
        self.num_glyphs = self.u16("maxp", 4)
        self.advances = self.read_advances()
        self.cmap_offset = self.find_cmap_format4()
        self.name = self.postscript_name()

    def read_table_directory(self) -> dict[str, tuple[int, int]]:
        if self.data[:4] == b"ttcf":
            raise ValueError("TTC collections are not supported; use a .ttf font file.")
        num_tables = struct.unpack_from(">H", self.data, 4)[0]
        tables: dict[str, tuple[int, int]] = {}
        pos = 12
        for _ in range(num_tables):
            tag = self.data[pos : pos + 4].decode("latin1")
            offset = struct.unpack_from(">I", self.data, pos + 8)[0]
            length = struct.unpack_from(">I", self.data, pos + 12)[0]
            tables[tag] = (offset, length)
            pos += 16
        return tables

    def table_pos(self, tag: str, rel: int = 0) -> int:
        return self.tables[tag][0] + rel

    def u16(self, tag: str, rel: int) -> int:
        return struct.unpack_from(">H", self.data, self.table_pos(tag, rel))[0]

    def i16(self, tag: str, rel: int) -> int:
        return struct.unpack_from(">h", self.data, self.table_pos(tag, rel))[0]

    def read_advances(self) -> list[int]:
        hmtx = self.tables["hmtx"][0]
        advances: list[int] = []
        pos = hmtx
        last = 0
        for _ in range(self.num_hmetrics):
            last = struct.unpack_from(">H", self.data, pos)[0]
            advances.append(last)
            pos += 4
        while len(advances) < self.num_glyphs:
            advances.append(last)
        return advances

    def find_cmap_format4(self) -> int:
        cmap = self.tables["cmap"][0]
        count = struct.unpack_from(">H", self.data, cmap + 2)[0]
        best_offset: int | None = None
        for i in range(count):
            platform, encoding, offset = struct.unpack_from(">HHI", self.data, cmap + 4 + i * 8)
            fmt = struct.unpack_from(">H", self.data, cmap + offset)[0]
            if fmt == 4 and (platform, encoding) in {(3, 1), (3, 0), (0, 3), (0, 4)}:
                return cmap + offset
            if fmt == 4:
                best_offset = cmap + offset
        if best_offset is None:
            raise ValueError(f"No cmap format 4 table found in {self.path}")
        return best_offset

    def glyph_id(self, codepoint: int) -> int:
        table = self.cmap_offset
        seg_count = struct.unpack_from(">H", self.data, table + 6)[0] // 2
        end_pos = table + 14
        start_pos = end_pos + 2 * seg_count + 2
        delta_pos = start_pos + 2 * seg_count
        range_pos = delta_pos + 2 * seg_count
        for i in range(seg_count):
            end_code = struct.unpack_from(">H", self.data, end_pos + 2 * i)[0]
            if codepoint > end_code:
                continue
            start_code = struct.unpack_from(">H", self.data, start_pos + 2 * i)[0]
            if codepoint < start_code:
                return 0
            delta = struct.unpack_from(">h", self.data, delta_pos + 2 * i)[0]
            roff_addr = range_pos + 2 * i
            roff = struct.unpack_from(">H", self.data, roff_addr)[0]
            if roff == 0:
                return (codepoint + delta) & 0xFFFF
            glyph_addr = roff_addr + roff + 2 * (codepoint - start_code)
            if glyph_addr + 2 > table + struct.unpack_from(">H", self.data, table + 2)[0]:
                return 0
            glyph = struct.unpack_from(">H", self.data, glyph_addr)[0]
            if glyph:
                glyph = (glyph + delta) & 0xFFFF
            return glyph
        return 0

    def width(self, text: str, size: float) -> float:
        total = 0
        for ch in text:
            glyph = self.glyph_id(ord(ch))
            advance = self.advances[glyph] if glyph < len(self.advances) else self.units_per_em // 2
            total += advance * size / self.units_per_em
        return total

    def pdf_width(self, codepoint: int) -> int:
        glyph = self.glyph_id(codepoint)
        advance = self.advances[glyph] if glyph < len(self.advances) else self.units_per_em // 2
        return round(advance * 1000 / self.units_per_em)

    def postscript_name(self) -> str:
        if "name" not in self.tables:
            return os.path.splitext(os.path.basename(self.path))[0].replace(" ", "")
        offset, _ = self.tables["name"]
        count = struct.unpack_from(">H", self.data, offset + 2)[0]
        string_offset = struct.unpack_from(">H", self.data, offset + 4)[0]
        fallback = os.path.splitext(os.path.basename(self.path))[0]
        for i in range(count):
            rec = offset + 6 + i * 12
            platform, _, _, name_id, length, off = struct.unpack_from(">HHHHHH", self.data, rec)
            if name_id != 6:
                continue
            raw = self.data[offset + string_offset + off : offset + string_offset + off + length]
            try:
                if platform in {0, 3}:
                    return raw.decode("utf-16-be").replace(" ", "")
                return raw.decode("macroman").replace(" ", "")
            except UnicodeDecodeError:
                continue
        return fallback.replace(" ", "")


class FontRegistry:
    def __init__(self, paths: dict[tuple[bool, bool], str]) -> None:
        self.fonts = {style: TrueTypeFont(path) for style, path in paths.items()}
        self.used_codepoints: dict[tuple[bool, bool], set[int]] = {style: set() for style in paths}

    def key(self, style: TextStyle) -> tuple[bool, bool]:
        return (style.bold, style.italic)

    def font(self, style: TextStyle) -> TrueTypeFont:
        return self.fonts[self.key(style)]

    def text_width(self, text: str, style: TextStyle) -> float:
        return self.font(style).width(text, style.font_size)

    def mark_used(self, text: str, style: TextStyle) -> None:
        self.used_codepoints[self.key(style)].update(ord(ch) for ch in text)


@dataclass
class LayoutRun:
    text: str
    style: TextStyle
    width: float


@dataclass
class LayoutLine:
    runs: list[LayoutRun]
    width: float
    height: float
    align: str
    available_width: float
    indent: float = 0.0


@dataclass
class LayoutImage:
    image: ImageBlock
    x: float
    y: float
    width: float
    height: float


@dataclass
class LayoutTable:
    table: TableBlock
    x: float
    y: float
    width: float


@dataclass
class LayoutPage:
    lines: list[tuple[float, float, LayoutLine]] = field(default_factory=list)
    images: list[LayoutImage] = field(default_factory=list)
    tables: list[LayoutTable] = field(default_factory=list)


def split_span_text(text: str) -> list[str]:
    return re.findall(r"\S+|\s+", text.replace("\r", " ").replace("\n", " "))


class LayoutEngine:
    def __init__(self, document: Document, fonts: FontRegistry) -> None:
        self.document = document
        self.fonts = fonts
        self.content_width = (
            document.page_width - document.margin_left - document.margin_right
        )
        self.first_baseline_offset = 11.2

    def page_start_y(self) -> float:
        return self.document.page_height - self.document.margin_top - self.first_baseline_offset

    def layout(self) -> list[LayoutPage]:
        pages = [LayoutPage()]
        y = self.page_start_y()

        for element in self.document.elements:
            if isinstance(element, ImageBlock):
                image_width = min(element.width_pt, self.content_width)
                if abs(self.content_width - image_width) <= 5.0:
                    image_width = self.content_width
                ratio = image_width / element.width_pt if element.width_pt else 1.0
                image_height = element.height_pt * ratio
                y -= 15.0
                if y - image_height < self.document.margin_bottom:
                    pages.append(LayoutPage())
                    y = self.page_start_y()
                x = self.document.margin_left + max(0, (self.content_width - image_width) / 2)
                pages[-1].images.append(
                    LayoutImage(element, x, y - image_height, image_width, image_height)
                )
                y -= image_height + 10
                continue

            if isinstance(element, TableBlock):
                table_height = self.table_height(element)
                if y - table_height < self.document.margin_bottom:
                    pages.append(LayoutPage())
                    y = self.page_start_y()
                x = self.document.margin_left
                pages[-1].tables.append(LayoutTable(element, x, y, self.content_width))
                self.mark_table_fonts(element)
                y -= table_height
                continue

            paragraph = element
            lines = self.layout_paragraph(paragraph)
            if not lines:
                y -= max(10.0, paragraph.line_spacing)
                continue
            y -= paragraph.spacing_before
            for line in lines:
                if y < self.document.margin_bottom + 2.0:
                    pages.append(LayoutPage())
                    y = self.page_start_y()
                x = self.document.margin_left + paragraph.indent_left + line.indent
                if line.align == "center":
                    x += max(0, (line.available_width - line.width) / 2)
                elif line.align == "right":
                    x += max(0, line.available_width - line.width)
                pages[-1].lines.append((x, y, line))
                y -= line.height
            y -= paragraph.spacing_after
        return pages

    def layout_paragraph(self, paragraph: Paragraph) -> list[LayoutLine]:
        lines: list[LayoutLine] = []
        current: list[LayoutRun] = []
        width = 0.0
        height = max(14.0, paragraph.line_spacing)
        available_width = self.paragraph_width(paragraph, first_line=True)

        def flush() -> None:
            nonlocal current, width, height, available_width
            while current and current[-1].text.isspace():
                width -= current[-1].width
                current.pop()
            if current:
                is_first_line = not lines
                indent = paragraph.first_line_indent if is_first_line else 0.0
                lines.append(LayoutLine(current, width, height, paragraph.align, available_width, indent))
            current = []
            width = 0.0
            height = max(14.0, paragraph.line_spacing)
            available_width = self.paragraph_width(paragraph, first_line=not lines)

        for span in paragraph.spans:
            for token in split_span_text(span.text):
                if token.isspace():
                    token = " "
                token_width = self.fonts.text_width(token, span.style)
                if not current and token.isspace():
                    continue
                if current and width + token_width > available_width and not token.isspace():
                    flush()
                self.fonts.mark_used(token, span.style)
                current.append(LayoutRun(token, span.style, token_width))
                width += token_width
                height = max(height, span.style.font_size * 1.41, paragraph.line_spacing)
        flush()
        if paragraph.align == "justify" and lines:
            for line in lines[:-1]:
                line.align = "justify"
            lines[-1].align = "left"
        return lines

    def paragraph_width(self, paragraph: Paragraph, first_line: bool) -> float:
        first_indent = paragraph.first_line_indent if first_line else 0.0
        width = self.content_width - paragraph.indent_left - paragraph.indent_right - first_indent
        return max(36.0, width)

    def table_height(self, table: TableBlock) -> float:
        if not table.rows:
            return 0.0
        return 41.9 + max(0, len(table.rows) - 1) * 27.0

    def mark_table_fonts(self, table: TableBlock) -> None:
        regular = TextStyle(font_size=12.0)
        bold = TextStyle(bold=True, font_size=12.0)
        for row_index, row in enumerate(table.rows):
            for col_index, cell in enumerate(row):
                style = bold if (row_index == len(table.rows) - 1 and col_index == 0) or (
                    row_index == 0 and col_index == len(row) - 1
                ) else regular
                self.fonts.mark_used(cell, style)


def pdf_name(name: str) -> bytes:
    safe = re.sub(r"[^A-Za-z0-9_.-]", "", name)
    return f"/{safe}".encode("ascii")


class PdfWriter:
    def __init__(self, document: Document, pages: list[LayoutPage], fonts: FontRegistry) -> None:
        self.document = document
        self.pages = pages
        self.fonts = fonts
        self.objects: list[bytes] = []
        self.font_object_ids: dict[tuple[bool, bool], int] = {}
        self.image_object_ids: dict[int, int] = {}
        self.image_resource_names: dict[int, str] = {}
        self.font_resource_names: dict[tuple[bool, bool], str] = {
            (False, False): "F1",
            (True, False): "F2",
            (False, True): "F3",
            (True, True): "F4",
        }

    def add_object(self, body: bytes) -> int:
        self.objects.append(body)
        return len(self.objects)

    def reserve_object(self) -> int:
        self.objects.append(b"")
        return len(self.objects)

    def set_object(self, object_id: int, body: bytes) -> None:
        self.objects[object_id - 1] = body

    def build(self) -> bytes:
        catalog_id = self.reserve_object()
        pages_id = self.reserve_object()
        self.build_fonts()
        self.build_images()

        page_ids: list[int] = []
        for page in self.pages:
            content_id = self.add_object(self.stream_object(self.page_content(page)))
            resources = self.font_resources()
            page_body = (
                b"<< /Type /Page "
                + f"/Parent {pages_id} 0 R ".encode("ascii")
                + f"/MediaBox [0 0 {self.document.page_width:.2f} {self.document.page_height:.2f}] ".encode(
                    "ascii"
                )
                + resources
                + f" /Contents {content_id} 0 R >>".encode("ascii")
            )
            page_ids.append(self.add_object(page_body))

        kids = b" ".join(f"{pid} 0 R".encode("ascii") for pid in page_ids)
        self.set_object(
            pages_id,
            b"<< /Type /Pages /Kids [" + kids + f"] /Count {len(page_ids)} >>".encode("ascii"),
        )
        self.set_object(catalog_id, f"<< /Type /Catalog /Pages {pages_id} 0 R >>".encode("ascii"))
        return self.serialize()

    def build_fonts(self) -> None:
        for key, font in self.fonts.fonts.items():
            used = self.fonts.used_codepoints[key] or {32}
            font_file_id = self.add_object(self.stream_object(font.data, compress=True))
            descriptor_id = self.add_object(self.font_descriptor(font, font_file_id))
            cid_map_id = self.add_object(self.stream_object(self.cid_to_gid_map(font, used), compress=True))
            unicode_id = self.add_object(self.stream_object(self.to_unicode_cmap(used), compress=True))
            descendant_id = self.add_object(
                self.descendant_font(font, descriptor_id, cid_map_id, used)
            )
            type0_id = self.add_object(
                b"<< /Type /Font /Subtype /Type0 /BaseFont "
                + pdf_name(font.name)
                + b" /Encoding /Identity-H /DescendantFonts ["
                + f"{descendant_id} 0 R".encode("ascii")
                + b"] /ToUnicode "
                + f"{unicode_id} 0 R".encode("ascii")
                + b" >>"
            )
            self.font_object_ids[key] = type0_id

    def build_images(self) -> None:
        images: list[ImageBlock] = []
        seen: set[int] = set()
        for page in self.pages:
            for placed in page.images:
                key = id(placed.image)
                if key not in seen:
                    seen.add(key)
                    images.append(placed.image)
        for index, image in enumerate(images, start=1):
            object_id = self.add_object(self.image_object(image))
            key = id(image)
            self.image_object_ids[key] = object_id
            self.image_resource_names[key] = f"Im{index}"

    def image_object(self, image: ImageBlock) -> bytes:
        if image.image_type != "jpeg":
            raise ValueError("Only JPEG images are currently supported in PDF output")
        header = (
            b"<< /Type /XObject /Subtype /Image"
            + f" /Width {image.pixel_width} /Height {image.pixel_height}".encode("ascii")
            + b" /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode"
            + f" /Length {len(image.data)} >>\nstream\n".encode("ascii")
        )
        return header + image.data + b"\nendstream"

    def font_descriptor(self, font: TrueTypeFont, font_file_id: int) -> bytes:
        x_min, y_min, x_max, y_max = font.bbox
        scale = 1000 / font.units_per_em
        flags = 32
        italic_angle = -12 if "Italic" in font.name else 0
        if "Bold" in font.name:
            flags |= 262144
        return (
            b"<< /Type /FontDescriptor /FontName "
            + pdf_name(font.name)
            + f" /Flags {flags} /FontBBox [{x_min*scale:.0f} {y_min*scale:.0f} {x_max*scale:.0f} {y_max*scale:.0f}]".encode(
                "ascii"
            )
            + f" /ItalicAngle {italic_angle} /Ascent {font.ascent*scale:.0f} /Descent {font.descent*scale:.0f}".encode(
                "ascii"
            )
            + f" /CapHeight {font.cap_height*scale:.0f} /StemV {120 if 'Bold' in font.name else 80}".encode(
                "ascii"
            )
            + f" /FontFile2 {font_file_id} 0 R >>".encode("ascii")
        )

    def descendant_font(
        self, font: TrueTypeFont, descriptor_id: int, cid_map_id: int, used: set[int]
    ) -> bytes:
        widths = self.width_array(font, used)
        return (
            b"<< /Type /Font /Subtype /CIDFontType2 /BaseFont "
            + pdf_name(font.name)
            + b" /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >>"
            + f" /FontDescriptor {descriptor_id} 0 R".encode("ascii")
            + f" /CIDToGIDMap {cid_map_id} 0 R /DW 500 /W {widths} >>".encode("ascii")
        )

    def width_array(self, font: TrueTypeFont, used: set[int]) -> str:
        parts: list[str] = []
        for codepoint in sorted(cp for cp in used if cp <= 0xFFFF):
            parts.append(f"{codepoint} [{font.pdf_width(codepoint)}]")
        return "[" + " ".join(parts) + "]"

    def cid_to_gid_map(self, font: TrueTypeFont, used: set[int]) -> bytes:
        max_cid = max([32, *(cp for cp in used if cp <= 0xFFFF)])
        data = bytearray((max_cid + 1) * 2)
        for cp in used:
            if cp <= 0xFFFF:
                gid = font.glyph_id(cp)
                struct.pack_into(">H", data, cp * 2, gid)
        return bytes(data)

    def to_unicode_cmap(self, used: set[int]) -> bytes:
        cps = sorted(cp for cp in used if cp <= 0xFFFF)
        lines = [
            "/CIDInit /ProcSet findresource begin",
            "12 dict begin",
            "begincmap",
            "/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def",
            "/CMapName /Adobe-Identity-UCS def",
            "/CMapType 2 def",
            "1 begincodespacerange",
            "<0000> <FFFF>",
            "endcodespacerange",
        ]
        for start in range(0, len(cps), 100):
            chunk = cps[start : start + 100]
            lines.append(f"{len(chunk)} beginbfchar")
            for cp in chunk:
                lines.append(f"<{cp:04X}> <{cp:04X}>")
            lines.append("endbfchar")
        lines.extend(["endcmap", "CMapName currentdict /CMap defineresource pop", "end", "end"])
        return ("\n".join(lines) + "\n").encode("ascii")

    def font_resources(self) -> bytes:
        entries = []
        for key, object_id in self.font_object_ids.items():
            name = self.font_resource_names[key]
            entries.append(f"/{name} {object_id} 0 R".encode("ascii"))
        resources = b"/Resources << /Font << " + b" ".join(entries) + b" >>"
        if self.image_object_ids:
            image_entries = []
            for key, object_id in self.image_object_ids.items():
                name = self.image_resource_names[key]
                image_entries.append(f"/{name} {object_id} 0 R".encode("ascii"))
            resources += b" /XObject << " + b" ".join(image_entries) + b" >>"
        return resources + b" >>"

    def page_content(self, page: LayoutPage) -> bytes:
        commands: list[bytes] = [
            b"q",
            b"1 1 1 rg",
            f"0 0 {self.document.page_width:.2f} {self.document.page_height:.2f} re f".encode(
                "ascii"
            ),
            b"Q",
        ]
        for placed in page.images:
            name = self.image_resource_names[id(placed.image)]
            commands.extend(
                [
                    b"q",
                    f"{placed.width:.2f} 0 0 {placed.height:.2f} {placed.x:.2f} {placed.y:.2f} cm".encode(
                        "ascii"
                    ),
                    f"/{name} Do".encode("ascii"),
                    b"Q",
                ]
            )
        for table in page.tables:
            commands.extend(self.table_content(table))
        commands.extend(
            [
            b"BT",
            b"0 0 0 rg",
            ]
        )
        for x, y, line in page.lines:
            cursor = x
            extra_space = 0.0
            if line.align == "justify" and line.available_width > line.width:
                space_count = sum(1 for run in line.runs if run.text == " ")
                if space_count:
                    extra_space = (line.available_width - line.width) / space_count
            for run in line.runs:
                if not run.text:
                    continue
                key = self.fonts.key(run.style)
                font_name = self.font_resource_names[key]
                commands.append(f"/{font_name} {run.style.font_size:.2f} Tf".encode("ascii"))
                commands.append(f"1 0 0 1 {cursor:.2f} {y:.2f} Tm".encode("ascii"))
                commands.append(b"<" + run.text.encode("utf-16-be").hex().upper().encode("ascii") + b"> Tj")
                if run.style.underline and not run.text.isspace():
                    underline_y = y - max(1.0, run.style.font_size * 0.08)
                    commands.append(b"ET")
                    commands.append(
                        f"0 0 0 RG {max(0.4, run.style.font_size * 0.05):.2f} w {cursor:.2f} {underline_y:.2f} m {cursor + run.width:.2f} {underline_y:.2f} l S".encode(
                            "ascii"
                        )
                    )
                    commands.append(b"BT")
                    commands.append(b"0 0 0 rg")
                cursor += run.width + (extra_space if run.text == " " else 0.0)
        commands.append(b"ET")
        return b"\n".join(commands)

    def table_content(self, table: LayoutTable) -> list[bytes]:
        commands: list[bytes] = []
        row_heights = [41.9] + [27.0] * max(0, len(table.table.rows) - 1)
        col_width = table.width / 4.0
        top = table.y + 10.0
        bottom = top - sum(row_heights)
        x_positions = [table.x + col_width * i for i in range(5)]

        commands.extend([b"q", b"0.55 G", b"0.5 w"])
        for x in x_positions:
            commands.append(f"{x:.2f} {bottom:.2f} m {x:.2f} {top:.2f} l S".encode("ascii"))
        cursor_y = top
        commands.append(f"{table.x:.2f} {cursor_y:.2f} m {table.x + table.width:.2f} {cursor_y:.2f} l S".encode("ascii"))
        for height in row_heights:
            cursor_y -= height
            commands.append(
                f"{table.x:.2f} {cursor_y:.2f} m {table.x + table.width:.2f} {cursor_y:.2f} l S".encode("ascii")
            )
        commands.append(b"Q")

        commands.extend([b"BT", b"0 0 0 rg"])
        regular = TextStyle(font_size=12.0)
        bold = TextStyle(bold=True, font_size=12.0)
        for row_index, row in enumerate(table.table.rows):
            for col_index, cell in enumerate(row[:4]):
                if not cell:
                    continue
                style = bold if (row_index == len(table.table.rows) - 1 and col_index == 0) or (
                    row_index == 0 and col_index == len(row) - 1
                ) else regular
                font_name = self.font_resource_names[self.fonts.key(style)]
                cell_x = table.x + col_width * col_index + 1.0
                if row_index == 0:
                    lines = self.wrap_table_cell(cell, style, col_width - 4.0)
                    if len(lines) == 1:
                        y_values = [table.y - 17.0]
                    else:
                        y_values = [table.y - 1.3, table.y - 18.3]
                    for line, text_y in zip(lines[:2], y_values):
                        commands.append(f"/{font_name} {style.font_size:.2f} Tf".encode("ascii"))
                        commands.append(f"1 0 0 1 {cell_x:.2f} {text_y:.2f} Tm".encode("ascii"))
                        commands.append(
                            b"<" + line.encode("utf-16-be").hex().upper().encode("ascii") + b"> Tj"
                        )
                else:
                    text_y = table.y - 45.3 - (row_index - 1) * 27.0
                    commands.append(f"/{font_name} {style.font_size:.2f} Tf".encode("ascii"))
                    commands.append(f"1 0 0 1 {cell_x:.2f} {text_y:.2f} Tm".encode("ascii"))
                    commands.append(
                        b"<" + cell.encode("utf-16-be").hex().upper().encode("ascii") + b"> Tj"
                    )
        commands.append(b"ET")
        return commands

    def wrap_table_cell(self, text: str, style: TextStyle, max_width: float) -> list[str]:
        words = text.split()
        if not words:
            return []
        lines: list[str] = []
        current = words[0]
        for word in words[1:]:
            candidate = current + " " + word
            if self.fonts.text_width(candidate, style) <= max_width:
                current = candidate
            else:
                lines.append(current)
                current = word
        lines.append(current)
        return lines

    def stream_object(self, data: bytes, compress: bool = True) -> bytes:
        if compress:
            compressed = zlib.compress(data)
            return (
                f"<< /Length {len(compressed)} /Filter /FlateDecode >>\nstream\n".encode("ascii")
                + compressed
                + b"\nendstream"
            )
        return f"<< /Length {len(data)} >>\nstream\n".encode("ascii") + data + b"\nendstream"

    def serialize(self) -> bytes:
        output = bytearray(b"%PDF-1.7\n%\xe2\xe3\xcf\xd3\n")
        offsets = [0]
        for idx, body in enumerate(self.objects, start=1):
            offsets.append(len(output))
            output.extend(f"{idx} 0 obj\n".encode("ascii"))
            output.extend(body)
            output.extend(b"\nendobj\n")
        xref = len(output)
        output.extend(f"xref\n0 {len(self.objects) + 1}\n".encode("ascii"))
        output.extend(b"0000000000 65535 f \n")
        for offset in offsets[1:]:
            output.extend(f"{offset:010d} 00000 n \n".encode("ascii"))
        output.extend(
            f"trailer\n<< /Size {len(self.objects) + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n".encode(
                "ascii"
            )
        )
        return bytes(output)


def convert(input_path: str, output_path: str, font_paths: dict[tuple[bool, bool], str]) -> Document:
    with open(input_path, "rb") as fh:
        rtf_bytes = fh.read()
    document = RtfParser().parse(rtf_bytes)
    document.paragraphs = [p for p in document.paragraphs if not p.is_empty()]
    document.elements = [
        e for e in document.elements if not isinstance(e, Paragraph) or not e.is_empty()
    ]
    document.elements = coalesce_table_paragraphs(document.elements)
    fonts = FontRegistry(font_paths)
    pages = LayoutEngine(document, fonts).layout()
    pdf_bytes = PdfWriter(document, pages, fonts).build()
    with open(output_path, "wb") as fh:
        fh.write(pdf_bytes)
    return document


def coalesce_table_paragraphs(
    elements: list[Paragraph | ImageBlock | TableBlock],
) -> list[Paragraph | ImageBlock | TableBlock]:
    coalesced: list[Paragraph | ImageBlock | TableBlock] = []
    index = 0
    while index < len(elements):
        element = elements[index]
        if isinstance(element, Paragraph):
            rows: list[list[str]] = []
            cursor = index
            while cursor < len(elements) and isinstance(elements[cursor], Paragraph):
                text = paragraph_text(elements[cursor])
                if "|" not in text:
                    break
                cells = [part.strip() for part in text.split("|")]
                while cells and cells[-1] == "":
                    cells.pop()
                if len(cells) >= 4:
                    rows.append(cells[:4])
                    cursor += 1
                else:
                    break
            if len(rows) >= 2:
                coalesced.append(TableBlock(rows))
                index = cursor
                continue
        coalesced.append(element)
        index += 1
    return coalesced


def paragraph_text(paragraph: Paragraph) -> str:
    return "".join(span.text for span in paragraph.spans).strip()


def local_font_candidates(style: tuple[bool, bool], font_dir: str | None) -> list[str]:
    roots = []
    if font_dir:
        roots.append(os.path.abspath(font_dir))
    env_dir = os.environ.get("RTF_TO_PDF_FONT_DIR")
    if env_dir:
        roots.append(os.path.abspath(env_dir))
    roots.append(os.path.join(os.getcwd(), "fonts"))
    roots.append(os.path.join(os.path.dirname(os.path.abspath(__file__)), "fonts"))

    candidates: list[str] = []
    seen: set[str] = set()
    for root in roots:
        for filename in LOCAL_FONT_FILENAMES[style]:
            path = os.path.join(root, filename)
            if path not in seen:
                candidates.append(path)
                seen.add(path)
    return candidates


def resolve_default_fonts(font_dir: str | None = None) -> dict[tuple[bool, bool], str]:
    fonts: dict[tuple[bool, bool], str] = {}
    missing: list[str] = []
    for style, candidates in DEFAULT_FONT_CANDIDATES.items():
        for path in [*local_font_candidates(style, font_dir), *candidates]:
            if os.path.exists(path):
                fonts[style] = path
                break
        else:
            missing.append("/".join(["bold" if style[0] else "regular", "italic" if style[1] else "roman"]))
    if missing:
        raise SystemExit(
            "Could not find TrueType fonts for: "
            + ", ".join(missing)
            + ". Install Arial, DejaVu Sans, or Liberation Sans."
        )
    return fonts


def main() -> None:
    parser = argparse.ArgumentParser(description="Convert a simple RTF document to PDF.")
    parser.add_argument("input", help="Input .rtf file")
    parser.add_argument("output", help="Output .pdf file")
    parser.add_argument(
        "--font-dir",
        help="Directory containing regular/bold/italic/bold-italic TTF files such as Aptos.ttf.",
    )
    args = parser.parse_args()

    document = convert(args.input, args.output, resolve_default_fonts(args.font_dir))
    print(f"Wrote {args.output}")
    print(f"Parsed {len(document.paragraphs)} paragraphs")


if __name__ == "__main__":
    main()
