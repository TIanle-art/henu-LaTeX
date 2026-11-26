# -*- coding: utf-8 -*-
"""基于 Python 标准库 (zipfile + xml.etree.ElementTree) 的轻量 OOXML 读写辅助模块。
无需安装 python-docx 或 lxml，任何 Python 3 环境开箱即用，同时完整保留 Word 命名空间声明。
"""
import io
import re
import shutil
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'm': 'http://schemas.openxmlformats.org/officeDocument/2006/math',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
    'mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
    'o': 'urn:schemas-microsoft-com:office:office',
    'v': 'urn:schemas-microsoft-com:vml',
    'w10': 'urn:schemas-microsoft-com:office:word',
    'w14': 'http://schemas.microsoft.com/office/word/2010/wordml',
    'w15': 'http://schemas.microsoft.com/office/word/2012/wordml',
    'wp14': 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing',
    'wps': 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
    'wpc': 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas',
    'wpg': 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup',
    'wpi': 'http://schemas.microsoft.com/office/word/2010/wordprocessingInk',
    'wne': 'http://schemas.microsoft.com/office/word/2006/wordml',
    'xml': 'http://www.w3.org/XML/1998/namespace',
}

for _pfx, _uri in NS.items():
    if _pfx != 'xml':
        ET.register_namespace(_pfx, _uri)


def qn(tag: str) -> str:
    if ':' in tag:
        pfx, local = tag.split(':', 1)
        return f'{{{NS[pfx]}}}{local}'
    return tag


def make(tag: str, attrs: dict | None = None) -> ET.Element:
    el = ET.Element(qn(tag))
    if attrs:
        for k, v in attrs.items():
            el.set(qn(k), str(v))
    return el


def parse_docx_xml(docx_path: str | Path, member: str) -> tuple[ET.Element, list[tuple[str, str]]]:
    with zipfile.ZipFile(docx_path, 'r') as zf:
        raw = zf.read(member)
    text_head = raw[:2048].decode('utf-8', errors='ignore')
    m_open = re.search(r'<[a-zA-Z0-9_:]+[^>]*>', text_head)
    orig_ns = re.findall(r'xmlns:([a-zA-Z0-9_]+)="([^"]*)"', m_open.group(0)) if m_open else []
    for pfx, uri in orig_ns:
        if pfx != 'xml':
            ET.register_namespace(pfx, uri)
    for _, (pfx, uri) in ET.iterparse(io.BytesIO(raw), events=['start-ns']):
        if pfx and pfx != 'xml':
            ET.register_namespace(pfx, uri)
    return ET.fromstring(raw), orig_ns


def serialize_xml(root: ET.Element, orig_ns: list[tuple[str, str]]) -> bytes:
    xml_str = ET.tostring(root, encoding='unicode')
    m_open = re.search(r'^<[a-zA-Z0-9_:]+[^>]*>', xml_str)
    if m_open and orig_ns:
        open_tag = m_open.group(0)
        missing = []
        for pfx, uri in orig_ns:
            if f'xmlns:{pfx}=' not in open_tag:
                missing.append(f'xmlns:{pfx}="{uri}"')
        if missing:
            patched = open_tag[:-1] + ' ' + ' '.join(missing) + '>'
            xml_str = patched + xml_str[len(open_tag):]
    header = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    return (header + xml_str).encode('utf-8')


def update_docx_xmls(docx_path: str | Path, updates: dict[str, bytes]) -> None:
    docx_path = Path(docx_path)
    tmp = docx_path.with_suffix('.tmp.docx')
    with zipfile.ZipFile(docx_path, 'r') as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.namelist():
            data = updates[item] if item in updates else zin.read(item)
            zout.writestr(item, data)
    shutil.move(str(tmp), str(docx_path))
