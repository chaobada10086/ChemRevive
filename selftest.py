"""Run on Windows with python selftest.py."""
from struct import pack
from tempfile import TemporaryDirectory
from pathlib import Path
from zipfile import ZipFile
from storage import SIGN, parse, extract, build, storage, defaults, GUID
from office import Package, ns, relpath, base
import pythoncom


def comment(chunk):
    data = b'CDIF\0'+chunk
    pad = bytes(-len(data)%4)
    block = b'EMF+'+pack('<HHII',0x4003,0,12+len(data)+len(pad),len(data))+data+pad
    return pack('<III',70,len(block)+12,len(block))+block


def test():
    from offline import document_xml
    from lxml import etree as ET
    def obj(tag,number,children=b''):
        return pack('<HI',tag,number)+children+bytes(2)
    text = obj(0x8006,4,pack('<HHH',0x0700,6,0)+b'Test')
    page = obj(0x8001,1,obj(0x8021,2)+obj(0x8021,3)+text)
    diagram = SIGN+bytes(10)+obj(0x8000,0,page)+bytes(2)
    root = ET.fromstring(document_xml(diagram))
    assert len(root.findall('.//arrow'))==2
    assert root.findtext('.//t/s')=='Test' and root.find('.//n') is None
    print('PASS: offline CDXML multi-arrow drawing without atoms')
    cdx = SIGN+bytes(10)+pack('<HIHHI',0x8001,42,1,65535,5001)+bytes(5001)+bytes(4)
    emf = comment(cdx[:11])+comment(cdx[11:]+bytes(3))
    assert extract(emf)==(cdx,1)
    for fn,bad in [(parse,cdx[:-1]),(parse,b'X'+cdx[1:]),(extract,emf[:-4]),(extract,bytes(8))]:
        try:
            fn(bad)
        except ValueError:
            continue
        raise AssertionError('accepted corrupt data')
    blob = build(cdx)
    assert storage(blob)==dict(defaults,CONTENTS=cdx)
    with TemporaryDirectory() as folder:
        tmp = Path(folder)
        path = tmp/'check.bin'
        path.write_bytes(blob)
        st = pythoncom.StgOpenStorage(str(path),None,16)
        assert str(st.Stat(1)[8]).lower().strip('{}')==str(__import__('uuid').UUID(bytes_le=GUID))
        del st
        for word in [True,False]:
            part = 'word/document.xml' if word else 'ppt/slides/slide1.xml'
            src = tmp/('test.docx' if word else 'test.pptx')
            decl = ' '.join(f'xmlns:{k}="{v}"' for k,v in ns.items())
            pic = ('<w:drawing><wp:inline><wp:extent cx="127000" cy="254000"/><a:blip r:embed="rId1"/></wp:inline></w:drawing>'
                   if word else '<p:pic><p:nvPicPr><p:cNvPr id="6" name="image"/></p:nvPicPr><p:blipFill><a:blip r:embed="rId1"/></p:blipFill><p:spPr><a:xfrm><a:off x="10" y="20"/><a:ext cx="100" cy="200"/></a:xfrm></p:spPr></p:pic>')
            with ZipFile(src,'w') as z:
                z.writestr('[Content_Types].xml',f'<Types xmlns="{base}package/2006/content-types"/>')
                z.writestr(part,f'<root {decl}>{pic}</root>')
                z.writestr(relpath(part),f'<Relationships xmlns="{base}package/2006/relationships"><Relationship Id="rId1" Target="/media/a.emf" Type="{ns["r"]}/image"/></Relationships>')
                z.writestr('media/a.emf',emf)
            before = src.read_bytes()
            pkg = Package(src)
            assert pkg.items[0].state==2
            out = pkg.repair(src.with_stem('result'))
            assert src.read_bytes()==before
            assert Package(out).items[0].state==0
            with ZipFile(out) as old,ZipFile(src,'w') as new:
                for key in old.namelist():
                    new.writestr(key,b'' if key.endswith('.bin') else old.read(key))
            damaged = Package(src)
            assert damaged.items[0].state==1
            result = damaged.repair(out)
            assert result!=out and Package(result).items[0].data==cdx
    print('PASS: EMF+, CDX, OLE streams/CLSID, DOCX/PPTX recovery and copy protection')


if __name__=='__main__':
    test()

