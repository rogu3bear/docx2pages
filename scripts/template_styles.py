#!/usr/bin/env python3
"""
Read paragraph styles from a .pages template without opening Pages.

Pages offers no scripting access to paragraph styles, so the font, size and
colour of each named style are read from the template file. A .pages file is a
ZIP archive (or a folder holding Index.zip) whose Index/*.iwa members are
Snappy-compressed streams of protobuf messages. Only the few fields needed here
are decoded; Apple does not document the format, so any surprise raises
TemplateStyleError and the caller falls back to its own defaults.

Colour components are used as sRGB. Display P3 colours come out slightly less
saturated than in Pages.
"""

import io
import os
import struct
import zipfile
from typing import Any, Dict, Iterator, List, Optional, Tuple

PARAGRAPH_STYLE = 2022  # message type of a paragraph style


class TemplateStyleError(Exception):
    """The template's styles could not be read."""


def _varint(data: bytes, pos: int) -> Tuple[int, int]:
    value = shift = 0
    while True:
        byte = data[pos]
        pos += 1
        value |= (byte & 0x7F) << shift
        if byte < 0x80:
            return value, pos
        shift += 7


def _snappy(data: bytes) -> bytes:
    size, pos = _varint(data, 0)
    out = bytearray()
    while pos < len(data):
        tag = data[pos]
        pos += 1
        kind = tag & 3
        if kind == 0:
            length = tag >> 2
            if length >= 60:
                extra = length - 59
                length = int.from_bytes(data[pos:pos + extra], 'little')
                pos += extra
            length += 1
            out += data[pos:pos + length]
            pos += length
            continue
        if kind == 1:
            length = ((tag >> 2) & 7) + 4
            offset = ((tag >> 5) << 8) | data[pos]
            pos += 1
        else:
            width = 2 if kind == 2 else 4
            length = (tag >> 2) + 1
            offset = int.from_bytes(data[pos:pos + width], 'little')
            pos += width
        if not 0 < offset <= len(out):
            raise ValueError('bad Snappy copy offset')
        for _ in range(length):
            out.append(out[-offset])
    if len(out) != size:
        raise ValueError('bad Snappy length')
    return bytes(out)


def _decompress_iwa(data: bytes) -> bytes:
    out = bytearray()
    pos = 0
    while pos < len(data):
        if data[pos] != 0:
            raise ValueError('unknown IWA chunk')
        length = int.from_bytes(data[pos + 1:pos + 4], 'little')
        out += _snappy(data[pos + 4:pos + 4 + length])
        pos += 4 + length
    return bytes(out)


def _fields(data: bytes) -> Dict[int, Any]:
    """Decode one protobuf message, keeping the last value of each field."""
    result: Dict[int, Any] = {}
    for number, value in _all_fields(data):
        result[number] = value
    return result


def _all_fields(data: bytes) -> Iterator[Tuple[int, Any]]:
    pos = 0
    value: Any
    while pos < len(data):
        key, pos = _varint(data, pos)
        wire = key & 7
        if wire == 0:
            value, pos = _varint(data, pos)
        elif wire == 1:
            value, pos = data[pos:pos + 8], pos + 8
        elif wire == 2:
            length, pos = _varint(data, pos)
            value, pos = data[pos:pos + length], pos + length
        elif wire == 5:
            value, pos = struct.unpack('<f', data[pos:pos + 4])[0], pos + 4
        else:
            raise ValueError('unknown protobuf wire type')
        yield key >> 3, value


def _objects(data: bytes) -> Iterator[Tuple[int, int, bytes]]:
    """Yield (object id, message type, message) from a decompressed IWA stream."""
    pos = 0
    while pos < len(data):
        length, pos = _varint(data, pos)
        header = list(_all_fields(data[pos:pos + length]))
        pos += length
        identifier = next(v for n, v in header if n == 1)
        for number, value in header:
            if number == 2:
                info = _fields(value)
                yield identifier, info[1], data[pos:pos + info[3]]
                pos += info[3]


def _iwa_members(path: str) -> List[bytes]:
    if os.path.isdir(path):
        path = os.path.join(path, 'Index.zip')
    with zipfile.ZipFile(path) as archive:
        names = archive.namelist()
        if 'Index.zip' in names:
            with zipfile.ZipFile(io.BytesIO(archive.read('Index.zip'))) as inner:
                return [inner.read(n) for n in inner.namelist()
                        if n.endswith('.iwa') and 'Stylesheet' in n]
        return [archive.read(n) for n in names
                if n.endswith('.iwa') and 'Stylesheet' in n]


def _hex_color(data: bytes) -> Optional[str]:
    color = _fields(data)
    if color.get(1) == 1 and all(n in color for n in (3, 4, 5)):
        parts = [color[3], color[4], color[5]]
    elif color.get(1) == 3 and 11 in color:
        parts = [color[11]] * 3
    else:
        return None
    return '#' + ''.join(f'{round(min(max(p, 0.0), 1.0) * 255):02x}' for p in parts)


def read_template_styles(path: str) -> Dict[str, Dict[str, Any]]:
    """
    Return {lower-case style name: {font, size, bold, italic, color}}.

    A key is absent when neither the style nor its parents set it.
    """
    try:
        messages: Dict[int, Dict[int, Any]] = {}
        for member in _iwa_members(path):
            for identifier, kind, body in _objects(_decompress_iwa(member)):
                if kind == PARAGRAPH_STYLE:
                    messages[identifier] = _fields(body)

        styles: Dict[str, Dict[str, Any]] = {}
        for message in messages.values():
            name = _fields(message[1]).get(1, b'').decode('utf-8').lower()
            if name and name not in styles:
                styles[name] = _resolve(message, messages)
    except (OSError, zipfile.BadZipFile, ValueError, IndexError, KeyError, RuntimeError,
            TypeError, StopIteration, NotImplementedError, struct.error) as error:
        raise TemplateStyleError(f'cannot read styles from template: {error}') from error
    if not styles:
        raise TemplateStyleError('template contains no paragraph styles')
    return styles


def _resolve(message: Dict[int, Any], messages: Dict[int, Dict[int, Any]]) -> Dict[str, Any]:
    style: Dict[str, Any] = {}
    seen = set()
    current: Optional[Dict[int, Any]] = message
    while current is not None and id(current) not in seen:
        seen.add(id(current))
        chars = _fields(current.get(11, b''))
        if 1 in chars:
            style.setdefault('bold', bool(chars[1]))
        if 2 in chars:
            style.setdefault('italic', bool(chars[2]))
        if 3 in chars:
            style.setdefault('size', chars[3])
        if 5 in chars:
            style.setdefault('font', chars[5].decode('utf-8'))
        if 7 in chars:
            color = _hex_color(chars[7])
            if color:
                style.setdefault('color', color)
        parent = _fields(current[1]).get(3)
        current = messages.get(_fields(parent)[1]) if parent else None
    return style


def select_styles(styles: Dict[str, Dict[str, Any]]) -> Dict[Any, Dict[str, Any]]:
    """
    Choose a template style for 'body', 'title', 'subtitle' and levels 1 to 9.

    Follows buildStyleMap in pages_writer.js, including its fallbacks.
    """
    body = next((styles[n] for n in ('body', 'body text', 'normal') if n in styles), None)
    if body is None:
        raise TemplateStyleError("template has no 'Body', 'Body Text' or 'Normal' style")
    headings = {n: styles[f'heading {n}'] for n in range(1, 10) if f'heading {n}' in styles}
    if 1 not in headings and 'heading' in styles:
        headings[1] = styles['heading']
    deepest = max(headings, default=1)

    selected: Dict[Any, Dict[str, Any]] = {
        level: headings.get(min(level, deepest), headings.get(1, body))
        for level in range(1, 10)
    }
    selected['body'] = body
    selected['title'] = styles.get('title', headings.get(1, body))
    selected['subtitle'] = styles.get('subtitle', body)
    return selected


def to_css(style: Dict[str, Any]) -> str:
    """Return CSS declarations for a style."""
    css = []
    if 'font' in style:
        font = ''.join(c for c in style['font'] if c.isalnum() or c in ' -_.')
        css.append(f"font-family: '{font}';")
    if 'size' in style:
        # textutil maps 1 CSS pixel to 1 point, and 1 CSS point to 1.33 points.
        css.append(f"font-size: {style['size']:g}px;")
    css.append(f"font-weight: {'bold' if style.get('bold') else 'normal'};")
    css.append(f"font-style: {'italic' if style.get('italic') else 'normal'};")
    if 'color' in style:
        css.append(f"color: {style['color']};")
    return ' '.join(css)
