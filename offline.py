"""Local document conversion. No application automation or molecular perception."""
from collections import Counter
from pathlib import Path
from io import BytesIO
from lxml import etree as ET
from storage import parse

ELEMENTS = {0x8001:'page',0x8002:'group',0x8003:'fragment',0x8004:'n',
            0x8005:'b',0x8006:'t',0x8007:'graphic',0x8008:'curve',
            0x8009:'embeddedobject',0x800D:'scheme',0x800E:'step',0x8021:'arrow'}


def assign_object_ids(root):
    """CDX can use zero for anonymous objects. CDXML readers may require IDs."""
    used = {int(v) for v in root.xpath('//@id') if v.isdecimal()}
    candidate = 1
    for obj in root.iter():
        if obj.tag in ('font', 'CDXML') or obj.get('id') != '0':
            continue
        while candidate in used:
            candidate += 1
        obj.set('id', str(candidate))
        used.add(candidate)


def document_xml(data):
    from pycdxml.cdxml_converter import ChemDrawDocument
    counts = Counter()
    source, _ = parse(data,counts)
    doc = ChemDrawDocument.from_bytes(BytesIO(source))
    assign_object_ids(doc.cdxml.getroot())
    raw = doc.to_cdxml().encode('utf-8')
    root = ET.fromstring(raw,ET.XMLParser(no_network=True,resolve_entities=False))
    if root.tag != 'CDXML' or root.find('.//page') is None:
        raise ValueError('未生成有效的 CDXML 页面')
    actual = Counter(x.tag for x in root.iter())
    for tag,element in ELEMENTS.items():
        if actual[element] != counts[tag]:
            raise ValueError(f'对象数量不符 {element} ({counts[tag]} → {actual[element]})')
    return raw


def offline(cdx):
    path = Path(cdx)
    raw = document_xml(path.read_bytes())
    with path.with_suffix('.cdxml').open('xb') as out:
        out.write(raw)


