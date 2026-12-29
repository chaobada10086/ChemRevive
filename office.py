import os
import posixpath as pp
import re
import tempfile
from urllib.parse import unquote
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from dataclasses import dataclass
from lxml import etree as E
from storage import PROG, build, storage, extract, parse, names

base = 'http://schemas.openxmlformats.org/'
ns = dict(w=base+'wordprocessingml/2006/main', wp=base+'drawingml/2006/wordprocessingDrawing',
          p=base+'presentationml/2006/main', a=base+'drawingml/2006/main',
          r=base+'officeDocument/2006/relationships', v='urn:schemas-microsoft-com:vml',
          o='urn:schemas-microsoft-com:office:office', mc=base+'markup-compatibility/2006',
          p14='http://schemas.microsoft.com/office/powerpoint/2010/main')
mime = 'application/vnd.openxmlformats-officedocument.oleObject'
states = ['正常', 'OLE 损坏', '退化为纯图', '不可恢复', '已修复']


def q(key):
    pre, name = key.split(':')
    return '{'+ns[pre]+'}'+name


def xml(raw):
    root = E.fromstring(raw, E.XMLParser(resolve_entities=False, no_network=True))
    if root.getroottree().docinfo.doctype:
        raise ValueError('不支持 DTD')
    return root


def sub(parent, key, **attrs):
    return E.SubElement(parent, q(key), attrs)


def relpath(part):
    return pp.join(pp.dirname(part), '_rels', pp.basename(part)+'.rels')


def target(part, rel):
    if rel is not None and rel.get('TargetMode') != 'External':
        return pp.normpath(pp.join('/', pp.dirname(part), unquote(rel.get('Target','')))).lstrip('/')


@dataclass
class Item:
    part: str
    node: object
    location: str
    rid: str
    size: int
    binary: str = ''
    state: int = 3
    data: bytes = b''
    count: int = 0
    reason: str = ''


def available(path, index):
    return path if not index else path.with_stem(f'{path.stem}_{index}')


def publish(tmp, path):
    for i in range(10000):
        try:
            dest = available(path, i)
            os.rename(tmp, dest)  # Windows refuses existing destinations
            return dest
        except FileExistsError:
            continue
    raise FileExistsError(path)


class Package:
    def __init__(self, source):
        self.source = Path(source)
        self.word = self.source.suffix.lower() == '.docx'
        self.folder = 'word' if self.word else 'ppt'
        self.items, self.trees, self.meta = [], {}, {}
        self.check = self.stamp()
        with ZipFile(self.source) as z:
            self.files = set(z.namelist())
            if len(self.files) != len(z.infolist()):
                raise ValueError('文档包含重复 ZIP 条目')
            self.load(z, '[Content_Types].xml')
            if self.word:
                parts = ['word/document.xml']+sorted(x for x in self.files if re.fullmatch(
                    r'word/((header|footer)\d+|footnotes|endnotes)\.xml', x))
            elif 'ppt/presentation.xml' in self.files:
                main = 'ppt/presentation.xml'
                refs = {x.get('Id'):target(main,x) for x in self.load(z,relpath(main))}
                parts = [refs[x.get(q('r:id'))] for x in self.load(z,main).findall('./p:sldIdLst/p:sldId', ns)]
            else:
                parts = sorted((x for x in self.files if re.fullmatch(r'ppt/slides/slide\d+\.xml',x)),
                               key=lambda s:int(re.search(r'\d+',s)[0]))
            for page, part in enumerate(parts, 1):
                self.scan(z, part, page)

    def stamp(self):
        st = self.source.stat()
        return st.st_size, st.st_mtime_ns, st.st_ino

    def load(self,z,key):
        if key not in self.trees:
            self.trees[key] = xml(z.read(key))
        return self.trees[key]

    def scan(self,z,part,page):
        root = self.load(z,part)
        rels = {x.get('Id'):x for x in self.load(z,relpath(part))} if relpath(part) in self.files else {}
        def resolve(rid):
            return target(part,rels.get(rid))
        def read(path):
            if path not in self.files:
                return b''
            try:
                return z.read(path)
            except Exception:
                return b''
        choice = '//*[self::w:object or self::w:drawing]' if self.word else '//*[self::p:oleObj or self::p:pic]'
        idx = 0
        for node in root.xpath(choice,namespaces=ns):
            if node.xpath('ancestor::w:object|ancestor::p:oleObj|ancestor::mc:Fallback[../mc:Choice]',namespaces=ns):
                continue
            ole = node.find('.//o:OLEObject',ns) if self.word else (node if node.tag == q('p:oleObj') else None)
            if ole is not None:
                prog = ole.get('ProgID',ole.get('progId','')).lower()
                if (prog and 'chemdraw' not in prog) or ole.get('Type') == 'Link' or ole.find('p:link',ns) is not None:
                    continue
            container = node
            if not self.word and ole is not None:
                frame = node.xpath('ancestor::p:graphicFrame[1]',namespaces=ns)
                if frame:
                    container = frame[0]
            ids = container.xpath('.//v:imagedata/@r:id|.//a:blip/@r:embed',namespaces=ns)
            rid = next((i for i in ids if (resolve(i) or '').lower().endswith('.emf')), ids[0] if ids else '')
            if not rid and ole is None:
                continue
            preview = read(resolve(rid))
            idx += 1
            label = ('正文' if part=='word/document.xml' else Path(part).stem) if self.word else f'幻灯片 {page}'
            item = Item(part,node,f'{label} · {idx}',rid,len(preview))
            if ole is not None:
                ref = rels.get(ole.get(q('r:id')))
                if ref is not None and ref.get('TargetMode')=='External':
                    continue
                item.binary = target(part,ref) or ''
                try:
                    streams = storage(read(item.binary))
                    item.data,item.count = parse(streams['CONTENTS'])
                    item.state = 0
                    if all(streams.get(k) for k in names) and len(streams[names[0]])==20 and len(streams[names[2]])==6:
                        self.meta = {k:streams[k] for k in names}
                except (ValueError,OSError):
                    pass
            if item.state and preview and (resolve(rid) or '').lower().endswith('.emf'):
                try:
                    item.data,item.count = extract(preview)
                    item.state = 1 if ole is not None else 2
                except ValueError as e:
                    item.reason = str(e)
            if item.state==3 and not item.reason:
                item.reason = '无有效 CDX 或 EMF 预览'
            self.items.append(item)

    def repair(self,dest):
        if self.check != self.stamp():
            raise ValueError('原文件已变化，请重新扫描')
        dest = Path(dest)
        if dest.suffix.lower()!=self.source.suffix.lower() or dest.resolve()==self.source.resolve():
            raise ValueError('请选择同格式的新文件名')
        changes, dirty = {}, set()
        ct = self.trees['[Content_Types].xml']
        def content(path):
            for el in ct:
                if el.get('PartName')=='/'+path:
                    if el.get('ContentType')!=mime:
                        el.set('ContentType',mime)
                        dirty.add('[Content_Types].xml')
                    return
            old = next((x for x in ct if x.get('Extension','').lower()=='bin'),None)
            if old is None:
                E.SubElement(ct,'{'+ct.nsmap[ct.prefix]+'}Default',Extension='bin',ContentType=mime)
            elif old.get('ContentType')!=mime:
                E.SubElement(ct,'{'+ct.nsmap[ct.prefix]+'}Override',PartName='/'+path,ContentType=mime)
            else:
                return
            dirty.add('[Content_Types].xml')
        number = 1
        used = {v for root in self.trees.values() for x in root.iter() for v in x.attrib.values()}
        for i,it in enumerate(self.items,1):
            if it.state not in (1,2):
                continue
            path = it.binary
            if path and path in changes:
                if storage(changes[path])['CONTENTS'] != it.data:
                    raise ValueError('共享 OLE 的预览数据冲突')
                continue
            if not path:
                while True:
                    path = f'{self.folder}/embeddings/oleObject{number}.bin'
                    number += 1
                    if path not in self.files and path not in changes and not any(x.binary==path for x in self.items):
                        break
                key = relpath(it.part)
                rels = self.trees[key]
                n = 1
                while f'rId{n}' in used:
                    n += 1
                rid = f'rId{n}'
                used.add(rid)
                E.SubElement(rels,E.QName(rels).namespace.join(['{','}Relationship']),Id=rid,
                             Type=ns['r']+'/oleObject',Target=pp.relpath(path,pp.dirname(it.part)))
                dirty.update([key,it.part])
                if it.state==1:
                    obj = it.node.find('.//o:OLEObject',ns) if self.word else it.node
                    obj.set(q('r:id'),rid)
                elif self.word:
                    word_object(it,rid,used,i)
                else:
                    ppt_object(it,rid,used)
            if not re.fullmatch(self.folder+r'/embeddings/[^/]+\.bin',path,re.I):
                raise ValueError('OLE 目标位置异常')
            content(path)
            changes[path] = build(it.data,self.meta)
        if not changes:
            return
        for key in dirty:
            root = self.trees[key]
            if self.word and key.startswith('word/') and key.endswith('.xml'):
                normalize_type(root)
            changes[key] = E.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True)
            xml(changes[key])
        with tempfile.TemporaryDirectory(dir=dest.parent) as temp:
            tmp = Path(temp)/dest.name
            with ZipFile(self.source) as src, ZipFile(tmp,'w',ZIP_DEFLATED) as out:
                out.comment = src.comment
                for info in src.infolist():
                    if info.filename not in changes:
                        out.writestr(info,src.read(info))
                for key,raw in changes.items():
                    out.writestr(key,raw)
            verify = Package(tmp)
            if [(x.data, x.state==3) for x in verify.items]!=[(x.data,x.state==3) for x in self.items] or any(x.state in (1,2) for x in verify.items):
                raise ValueError('文档回读校验失败')
            if self.check != self.stamp():
                raise ValueError('原文件已变化')
            return publish(tmp,dest)


def word_object(it,rid,used,i):
    ext = it.node.find('.//wp:extent',ns)
    if ext is None:
        raise ValueError('缺少图片尺寸')
    x,y = (int(ext.get(k)) for k in ('cx','cy'))
    obj = E.Element(q('w:object'),nsmap={k:ns[k] for k in ['w','v','o','r']})
    for k,v in zip(('w:dxaOrig','w:dyaOrig'),(x,y)):
        obj.set(q(k),str(round(v/635)))
    num = 1024+i
    while f'_x0000_i{num}' in used or f'_{1200000000+num}' in used:
        num += 1
    sid,oid = f'_x0000_i{num}',f'_{1200000000+num}'
    used.update([sid,oid])
    style = f'width:{x/12700:.8f}pt;height:{y/12700:.8f}pt'
    anchor = it.node.find('wp:anchor',ns)
    if anchor is not None:
        style += ';position:absolute'
        for axis,side,direction in [('H','left','horizontal'),('V','top','vertical')]:
            pos = anchor.find('wp:position'+axis,ns)
            if pos is not None:
                style += f';mso-position-{direction}-relative:'+pos.get('relativeFrom','margin')
                offset = pos.findtext('wp:posOffset',namespaces=ns)
                if offset:
                    style += f';margin-{side}:{int(offset)/12700:.8f}pt'
                else:
                    style += f';mso-position-{direction}:'+pos.findtext('wp:align',side,ns)
    shape = sub(obj,'v:shape',id=sid,type='#_x0000_t75',style=style)
    shape.set(q('o:ole'),'')
    sub(shape,'v:imagedata').set(q('r:id'),it.rid)
    sub(obj,'o:OLEObject',Type='Embed',ProgID=PROG,ShapeID=sid,DrawAspect='Content',ObjectID=oid).set(q('r:id'),rid)
    it.node.getparent().replace(it.node,obj)


def normalize_type(root):
    first = root.find('.//w:object',ns)
    types = root.xpath('.//v:shapetype[@id="_x0000_t75"]',namespaces=ns)
    for t in types:
        t.getparent().remove(t)
    if types:
        t = types[0]
    else:
        t = E.Element(q('v:shapetype'),id='_x0000_t75',coordsize='21600,21600',
                      path='m@4@5l@4@11@9@11@9@5xe',filled='f',stroked='f')
        t.set(q('o:spt'),'75')
        t.set(q('o:preferrelative'),'t')
        sub(t,'v:stroke',joinstyle='miter')
        formulas = sub(t,'v:formulas')
        for eq in ['if lineDrawn pixelLineWidth 0','sum @0 1 0','sum 0 0 @1','prod @2 1 2',
                   'prod @3 21600 pixelWidth','prod @3 21600 pixelHeight','sum @0 0 1',
                   'prod @6 1 2','prod @7 21600 pixelWidth','sum @8 21600 0',
                   'prod @7 21600 pixelHeight','sum @10 21600 0']:
            sub(formulas,'v:f',eqn=eq)
        sub(t,'v:path',extrusionok='f',gradientshapeok='t').set(q('o:connecttype'),'rect')
        sub(t,'o:lock',aspectratio='t').set(q('v:ext'),'edit')
    first.insert(0,t)


def ppt_object(it,rid,used):
    pic = it.node
    xf = pic.find('p:spPr/a:xfrm',ns)
    if xf is None:
        raise ValueError('缺少幻灯片图片位置')
    frame = E.Element(q('p:graphicFrame'),nsmap={k:ns[k] for k in ['p','a','r','mc','p14']})
    nv = sub(frame,'p:nvGraphicFramePr')
    old = pic.find('p:nvPicPr/p:cNvPr',ns)
    from copy import deepcopy
    nv.append(deepcopy(old))
    n = 2
    while str(n) in used:
        n += 1
    used.add(str(n))
    old.set('id',str(n))
    sub(nv,'p:cNvGraphicFramePr')
    extra = pic.find('p:nvPicPr/p:nvPr',ns)
    nv.append(deepcopy(extra) if extra is not None else E.Element(q('p:nvPr')))
    trans = sub(frame,'p:xfrm')
    for child in ['a:off','a:ext']:
        trans.append(deepcopy(xf.find(child,ns)))
    data = sub(sub(frame,'a:graphic'),'a:graphicData',uri=base+'presentationml/2006/ole')
    alt = sub(data,'mc:AlternateContent')
    choice = sub(alt,'mc:Choice',Requires='p14')
    ext = xf.find('a:ext',ns)
    attrs = dict(name='ChemDraw Drawing',progId=PROG,imgW=ext.get('cx'),imgH=ext.get('cy'))
    for parent in [choice,sub(alt,'mc:Fallback')]:
        ole = sub(parent,'p:oleObj',**attrs)
        ole.set(q('r:id'),rid)
        sub(ole,'p:embed')
    pic.getparent().replace(pic,frame)
    choice[0].append(pic)
