"""Read HWP 5.0 binary sections and HWPX XML body sections."""

import posixpath
import re
import struct
import xml.etree.ElementTree as ET
import zipfile
import zlib
from dataclasses import dataclass
from itertools import count
from urllib.parse import unquote


_HWP_PARAGRAPH = 66
_HWP_TEXT = 67
_HWP_CONTROL = 71
_HWP_LIST = 72
_HWP_TABLE = 77
_HWP_LONG_CONTROLS = frozenset((*range(1, 10), 11, 12, *range(14, 24)))
_SECTION_LIMIT = 128 * 1024 * 1024
_HWPX_SECTION = re.compile(r"Contents/section([0-9]+)\.xml", re.IGNORECASE)
_XML_SPACES = {
    "tab": "\t", "lineBreak": "\n", "br": "\n", "nbSpace": " ",
    "fwSpace": " ", "hyphen": "-", "hypen": "-",
}


def _hwp_records(data):
    """Read tag, depth and payload from each HWP record header."""
    offset = 0
    while offset < len(data):
        if len(data) - offset < 4:
            raise ValueError("The HWP record header is truncated.")
        header = struct.unpack_from("<I", data, offset)[0]
        offset += 4
        size = header >> 20
        if size == 0xFFF:
            if len(data) - offset < 4:
                raise ValueError("The HWP record length field is truncated.")
            size = struct.unpack_from("<I", data, offset)[0]
            offset += 4
        end = offset + size
        if end > len(data):
            raise ValueError("The HWP record body is truncated.")
        yield header & 0x3FF, (header >> 10) & 0x3FF, data[offset:end]
        offset = end


def _hwp_paragraph(payload):
    # HWP figure and field controls are eight UTF-16 code units, including
    # their binary parameters. Decode only the text after removing those bytes.
    if len(payload) % 2:
        raise ValueError("The HWP paragraph has an invalid UTF-16 data length.")
    clean = bytearray()
    offset = 0
    while offset < len(payload):
        code = struct.unpack_from("<H", payload, offset)[0]
        if code in _HWP_LONG_CONTROLS:
            if offset + 16 > len(payload):
                raise ValueError("The HWP paragraph contains a truncated control character.")
            if code == 9:
                clean.extend(b"\t\x00")
            elif code == 11:
                clean.extend(b" \x00")
            offset += 16
            continue
        if code >= 32 or code == 10:
            clean.extend(payload[offset:offset + 2])
        elif code == 24:
            clean.extend(b"-\x00")
        elif code in (30, 31):
            clean.extend(b" \x00")
        offset += 2
    return clean.decode("utf-16le")


@dataclass
class _HwpTable:
    level: int
    number: int
    has_definition: bool = False
    dimensions: tuple[int, int] | None = None
    cell: tuple[int, int] | None = None


def _hwp_section(data, section):
    prefix = f"Section {section}"
    paragraph = 0
    table_numbers = count(1)
    tables = []
    for tag, level, payload in _hwp_records(data):
        # A record at the table control's depth ends that control. The table
        # definition and the cell-list headers are children of the control.
        while tables and level <= tables[-1].level:
            tables.pop()
        if tag == _HWP_CONTROL and payload[:4] == b" lbt":
            tables.append(_HwpTable(level, next(table_numbers)))
        elif tag == _HWP_TABLE and tables and level == tables[-1].level + 1:
            table = tables[-1]
            table.has_definition = True
            if len(payload) >= 8:
                table.dimensions = struct.unpack_from("<HH", payload, 4)
        elif tag == _HWP_LIST and tables and level == tables[-1].level + 1:
            table = tables[-1]
            # The table's caption, where present, precedes its definition or
            # has a different list header layout. Cell addresses are 0-based.
            table.cell = None
            if table.has_definition and len(payload) >= 32:
                # The published layout has a six-byte list header. Hancom
                # also writes a padded eight-byte header in actual files.
                address_offset = 8 if len(payload) >= 34 else 6
                column, row = struct.unpack_from("<HH", payload, address_offset)
                if table.dimensions is None or (row < table.dimensions[0] and column < table.dimensions[1]):
                    table.cell = (row + 1, column + 1)
        elif tag == _HWP_PARAGRAPH:
            paragraph += 1
        elif tag == _HWP_TEXT:
            text = _hwp_paragraph(payload)
            if not text.strip():
                continue
            if tables and tables[-1].cell is not None:
                table = tables[-1]
                row, column = table.cell
                yield f"{prefix} · Table {table.number} · Row {row}, Column {column}", text
            else:
                yield f"{prefix} · Paragraph {max(paragraph, 1)}", text


def _read_hwp_section(ole, entry, compressed):
    if ole.get_size(entry) > _SECTION_LIMIT:
        raise ValueError("The HWP body section exceeds 128 MiB.")
    with ole.openstream(entry) as stream:
        data = stream.read()
    if not compressed:
        return data
    inflater = zlib.decompressobj(-zlib.MAX_WBITS)
    try:
        data = inflater.decompress(data, _SECTION_LIMIT + 1)
    except zlib.error as exc:
        raise ValueError("The compressed HWP body is corrupt.") from exc
    if len(data) > _SECTION_LIMIT:
        raise ValueError("The HWP body section exceeds 128 MiB.")
    if not inflater.eof:
        raise ValueError("The compressed HWP body is truncated.")
    return data


def extract_hwp(path):
    """Yield (location, text) from unprotected HWP 5.x paragraph records."""
    import olefile

    with open(path, "rb") as source:
        if not olefile.isOleFile(source):
            raise ValueError("Expected an HWP 5.0 OLE document.")
        source.seek(0)
        with olefile.OleFileIO(source) as ole:
            if not ole.exists("FileHeader"):
                raise ValueError("The HWP 5.0 file header is missing.")
            with ole.openstream("FileHeader") as stream:
                header = stream.read(40)
            if len(header) < 40 or header[:32].rstrip(b"\x00") != b"HWP Document File":
                raise ValueError("The HWP 5.0 file signature is invalid.")
            if header[35] != 5:
                raise ValueError("Only HWP 5.0 documents are supported.")
            flags = struct.unpack_from("<I", header, 36)[0]
            if flags & ((1 << 1) | (1 << 2) | (1 << 4) | (1 << 8) | (1 << 10)):
                raise ValueError("Password-protected, distribution-only, and DRM-protected HWP files are unsupported.")
            sections = []
            for entry in ole.listdir(streams=True, storages=False):
                if len(entry) == 2 and entry[0].casefold() == "bodytext":
                    match = re.fullmatch(r"Section([0-9]+)", entry[1], re.IGNORECASE)
                    if match:
                        sections.append((int(match[1]), entry))
            if not sections:
                raise ValueError("The HWP BodyText section is missing.")
            for section, entry in sorted(sections):
                data = _read_hwp_section(ole, entry, bool(flags & 1))
                yield from _hwp_section(data, section + 1)


class _NoDtdTreeBuilder(ET.TreeBuilder):
    def doctype(self, name, pubid, system):
        raise ValueError("HWPX XML document type declarations are unsupported.")


def _hwpx_xml(archive, name):
    info = archive.getinfo(name)
    if info.flag_bits & 1:
        raise ValueError("Password-protected HWPX documents are unsupported.")
    if info.file_size > _SECTION_LIMIT:
        raise ValueError("The HWPX XML entry exceeds 128 MiB.")
    parser = ET.XMLParser(target=_NoDtdTreeBuilder())
    try:
        with archive.open(info) as source:
            return ET.parse(source, parser=parser).getroot()
    except ET.ParseError as exc:
        raise ValueError(f"Could not read HWPX XML ({name}).") from exc


def _xml_name(node):
    return node.tag.rsplit("}", 1)[-1]


def _hwpx_sections(archive):
    # Hancom writes standard section names. The package spine, if available,
    # describes their reading order; use numerical names for minimal packages.
    names = archive.namelist()
    sections = {}
    for name in names:
        match = _HWPX_SECTION.fullmatch(name)
        if match:
            sections[name] = int(match[1])
    if not sections:
        raise ValueError("The HWPX body section (Contents/sectionN.xml) is missing.")
    manifest_name = next((name for name in names if name.casefold() == "meta-inf/manifest.xml"), None)
    if manifest_name:
        manifest = _hwpx_xml(archive, manifest_name)
        if any(_xml_name(node) == "encryption-data" for node in manifest.iter()):
            raise ValueError("Password-protected HWPX documents are unsupported.")
    package_name = next((name for name in names if name.casefold() == "contents/content.hpf"), None)
    ordered = []
    if package_name:
        package = _hwpx_xml(archive, package_name)
        items = {}
        for node in package.iter():
            if _xml_name(node) != "item":
                continue
            href = unquote(node.get("href", ""))
            for name in (href, posixpath.normpath(posixpath.join(posixpath.dirname(package_name), href))):
                if name in sections:
                    items[node.get("id")] = name
                    break
        for node in package.iter():
            if _xml_name(node) == "itemref" and node.get("idref") in items:
                ordered.append(items[node.get("idref")])
    return list(dict.fromkeys(ordered + sorted(sections, key=sections.get)))


def _hwpx_children(node):
    for child in node:
        if _xml_name(child) != "switch":
            yield child
            continue
        # Switch cases are alternate serializations of the same content.
        branch = next((part for part in child if _xml_name(part) == "default"), None)
        if branch is None:
            branch = next(iter(child), None)
        if branch is not None:
            yield from _hwpx_children(branch)


def _hwpx_text(node):
    parts = [node.text or ""]
    for child in _hwpx_children(node):
        name = _xml_name(child)
        parts.append(_XML_SPACES[name] if name in _XML_SPACES else _hwpx_text(child))
        parts.append(child.tail or "")
    return "".join(parts)


def _hwpx_inline(node):
    for child in _hwpx_children(node):
        name = _xml_name(child)
        if name == "t":
            yield _hwpx_text(child)
        elif name in _XML_SPACES:
            yield _XML_SPACES[name]
        elif name == "tbl":
            yield child
        elif name in ("run", "ctrl"):
            yield from _hwpx_inline(child)


def _hwpx_table(table, prefix, table_numbers):
    number = next(table_numbers)
    rows = (node for node in _hwpx_children(table) if _xml_name(node) == "tr")
    for row_index, row in enumerate(rows, 1):
        cells = (node for node in _hwpx_children(row) if _xml_name(node) == "tc")
        for column_index, cell in enumerate(cells, 1):
            row_number, column_number = row_index, column_index
            paragraphs = []
            nested_tables = []
            for child in _hwpx_children(cell):
                name = _xml_name(child)
                if name == "cellAddr":
                    try:
                        address = int(child.attrib["rowAddr"]), int(child.attrib["colAddr"])
                        if min(address) >= 0:
                            row_number, column_number = address[0] + 1, address[1] + 1
                    except (KeyError, ValueError):
                        pass
                if name == "subList":
                    paragraphs.extend(node for node in _hwpx_children(child) if _xml_name(node) == "p")
                elif name == "p":
                    paragraphs.append(child)
            lines = []
            for paragraph in paragraphs:
                text, tables = _hwpx_paragraph(paragraph)
                if text.strip():
                    lines.append(text)
                nested_tables.extend(tables)
            if lines:
                yield f"{prefix} · Table {number} · Row {row_number}, Column {column_number}", "\n".join(lines)
            for nested in nested_tables:
                yield from _hwpx_table(nested, prefix, table_numbers)


def _hwpx_paragraph(paragraph):
    parts = []
    tables = []
    for item in _hwpx_inline(paragraph):
        if isinstance(item, str):
            parts.append(item)
        else:
            parts.append(" ")
            tables.append(item)
    return "".join(parts), tables


def extract_hwpx(path):
    """Yield (location, text) from HWPX body paragraphs and table cells."""
    with zipfile.ZipFile(path) as archive:
        for section_number, name in enumerate(_hwpx_sections(archive), 1):
            section = _hwpx_xml(archive, name)
            if _xml_name(section) not in ("sec", "section"):
                raise ValueError(f"The HWPX body section XML is invalid ({name}).")
            prefix = f"Section {section_number}"
            paragraph_number = 0
            table_numbers = count(1)
            for node in _hwpx_children(section):
                if _xml_name(node) == "p":
                    paragraph_number += 1
                    text, tables = _hwpx_paragraph(node)
                    if text.strip():
                        yield f"{prefix} · Paragraph {paragraph_number}", text
                    for table in tables:
                        yield from _hwpx_table(table, prefix, table_numbers)
                elif _xml_name(node) == "tbl":
                    yield from _hwpx_table(node, prefix, table_numbers)
