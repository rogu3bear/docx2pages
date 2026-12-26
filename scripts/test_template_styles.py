#!/usr/bin/env python3
"""
Tests for template_styles.py and for its use by html_writer.py.

The templates are built here, so no Pages installation is needed.

Run with: python3 scripts/test_template_styles.py
"""

import json
import re
import struct
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPTS))

from html_writer import json_to_html
from template_styles import (TemplateStyleError, _snappy, read_template_styles,
                             select_styles, to_css)


def varint(value):
    out = bytearray()
    while value > 0x7F:
        out.append(value & 0x7F | 0x80)
        value >>= 7
    out.append(value)
    return bytes(out)


def field(number, value):
    if isinstance(value, float):
        return varint(number << 3 | 5) + struct.pack('<f', value)
    if isinstance(value, bytes):
        return varint(number << 3 | 2) + varint(len(value)) + value
    return varint(number << 3) + varint(value)


def style_object(identifier, name, parent=None, **props):
    info = field(1, name.encode())
    if parent:
        info += field(3, field(1, parent))
    chars = b''
    if 'bold' in props:
        chars += field(1, int(props['bold']))
    if 'italic' in props:
        chars += field(2, int(props['italic']))
    if 'size' in props:
        chars += field(3, props['size'])
    if 'font' in props:
        chars += field(5, props['font'].encode())
    if 'rgb' in props:
        r, g, b = props['rgb']
        chars += field(7, field(1, 1) + field(3, r) + field(4, g) + field(5, b))
    body = field(1, info) + field(11, chars)
    header = field(1, identifier) + field(2, field(1, 2022) + field(3, len(body)))
    return varint(len(header)) + header + body


def iwa(data):
    literal = bytes([61 << 2]) + (len(data) - 1).to_bytes(2, 'little') + data
    chunk = varint(len(data)) + literal
    return b'\0' + len(chunk).to_bytes(3, 'little') + chunk


STYLES = [
    style_object(1, 'Body', font='Georgia', size=11.0, bold=False, italic=False,
                 rgb=(0.0, 0.0, 0.0)),
    style_object(2, 'Title', font='Didot-Bold', size=30.0, bold=True, rgb=(1.0, 0.0, 0.0)),
    style_object(3, 'Heading', font='Futura-Medium', size=18.0, rgb=(0.0, 0.2, 0.4)),
    style_object(4, 'Heading 2', parent=3, size=16.0),
]


class TemplateCase(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.dir = Path(folder.name)

    def template(self, objects=None):
        path = self.dir / 'template.pages'
        with zipfile.ZipFile(path, 'w') as archive:
            archive.writestr('Index/DocumentStylesheet.iwa',
                             iwa(b''.join(STYLES if objects is None else objects)))
        return str(path)

    def html(self, blocks, template):
        source, target = self.dir / 'blocks.json', self.dir / 'out.html'
        source.write_text(json.dumps({'blocks': blocks}))
        json_to_html(str(source), str(target), template)
        return target


class TestReadTemplate(TemplateCase):
    def test_reads_font_size_and_color(self):
        self.assertEqual(
            read_template_styles(self.template())['title'],
            {'font': 'Didot-Bold', 'size': 30.0, 'bold': True, 'color': '#ff0000'})

    def test_style_inherits_from_parent(self):
        heading = read_template_styles(self.template())['heading 2']
        self.assertEqual(heading, {'font': 'Futura-Medium', 'size': 16.0, 'color': '#003366'})

    def test_reads_folder_with_inner_archive(self):
        package = self.dir / 'folder.pages'
        package.mkdir()
        Path(self.template()).rename(package / 'Index.zip')
        self.assertIn('body', read_template_styles(str(package)))

    def test_reads_nested_archive(self):
        inner = Path(self.template()).read_bytes()
        outer = self.dir / 'outer.pages'
        with zipfile.ZipFile(outer, 'w') as archive:
            archive.writestr('Index.zip', inner)
        self.assertIn('body', read_template_styles(str(outer)))

    def test_snappy_copies(self):
        # literal "ab", then an overlapping copy of 6 bytes at offset 2
        self.assertEqual(_snappy(bytes([8, 1 << 2]) + b'ab' + bytes([2 << 2 | 1, 2])),
                         b'abababab')

    def test_unreadable_templates_raise_one_error(self):
        not_zip = self.dir / 'bad.pages'
        not_zip.write_bytes(b'not a zip')
        damaged = self.dir / 'damaged.pages'
        with zipfile.ZipFile(damaged, 'w') as archive:
            archive.writestr('Index/DocumentStylesheet.iwa', b'\0\x05\0\0\xff\xff\xff')
        old = self.dir / 'old.pages'
        with zipfile.ZipFile(old, 'w') as archive:
            archive.writestr('index.xml', '<x/>')
        for path in (not_zip, damaged, old, self.dir / 'missing.pages'):
            with self.subTest(path.name), self.assertRaises(TemplateStyleError):
                read_template_styles(str(path))


class TestSelectStyles(TemplateCase):
    def test_fallbacks(self):
        chosen = select_styles({'normal': {'size': 1}, 'heading 1': {'size': 2},
                                'heading 3': {'size': 3}})
        self.assertEqual([chosen[k]['size'] for k in ('body', 'title', 'subtitle', 1, 2, 3, 9)],
                         [1, 2, 1, 2, 2, 3, 3])

    def test_body_style_required(self):
        with self.assertRaises(TemplateStyleError):
            select_styles({'title': {}})

    def test_font_name_cannot_escape_css(self):
        self.assertNotIn('<', to_css({'font': "A';}</style><b>"}))


class TestHtmlWithTemplate(TemplateCase):
    BLOCKS = [{'type': 'title', 'text': 'Top'},
              {'type': 'heading', 'level': 1, 'text': 'One'},
              {'type': 'heading', 'level': 4, 'text': 'Deep'},
              {'type': 'paragraph', 'text': 'Words'}]

    def test_template_styles_reach_the_html(self):
        html = self.html(self.BLOCKS, self.template()).read_text()
        self.assertRegex(html, r"<h1 style=\"font-family: 'Didot-Bold'; font-size: 30px;.*#ff0000")
        self.assertRegex(html, r"<h4 style=\"font-family: 'Futura-Medium'; font-size: 16px;")
        self.assertIn("p, li, td, th { font-family: 'Georgia'; font-size: 11px;", html)

    @unittest.skipUnless(sys.platform == 'darwin', 'textutil is part of macOS')
    def test_sizes_and_fonts_survive_rtf_conversion(self):
        html = self.html(self.BLOCKS, self.template())
        rtf = subprocess.run(['textutil', '-convert', 'rtf', '-stdout', str(html)],
                             check=True, capture_output=True, text=True).stdout
        self.assertIn('Didot-Bold', rtf)
        self.assertIn('Georgia', rtf)
        # RTF sizes are half points
        self.assertEqual(re.findall(r'\\fs(\d+)', rtf), ['60', '36', '32', '22'])

    def test_command_reports_unreadable_template_separately(self):
        source = self.dir / 'blocks.json'
        source.write_text('{"blocks": []}')
        bad = self.dir / 'bad.pages'
        bad.write_text('no')
        run = subprocess.run([sys.executable, str(SCRIPTS / 'html_writer.py'), str(source),
                              str(self.dir / 'o.html'), str(bad)], capture_output=True, text=True)
        self.assertEqual(run.returncode, 3)
        self.assertIn('cannot read styles from template', run.stderr)


if __name__ == '__main__':
    unittest.main(verbosity=2)
