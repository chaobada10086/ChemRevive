import ctypes as c
import tempfile
import uuid
from pathlib import Path
from struct import pack, unpack_from

PROG = 'ChemDraw.Document.6.0'
GUID = uuid.UUID('41ba6d21-a02e-11ce-8fd9-0020afd1f20c').bytes_le
SIGN = b'VjCD0100\x04\x03\x02\x01'


def parse(data, objects=None):
    if not data.startswith(SIGN):
        raise ValueError('CDX 签名错误')
    pos, depth, count = 22, 1, 0

    def read(n=2):
        nonlocal pos
        if pos + n > len(data):
            raise ValueError('CDX 截断')
        pos += n
        return unpack_from('<H' if n == 2 else '<I', data, pos-n)[0]

    while depth:
        tag = read()
        if not tag:
            depth -= 1
        elif tag & 0x8000:
            read(4)
            depth += 1
            if objects is not None:
                objects[tag] += 1
            count += 1
        else:
            size = read()
            size = read(4) if size == 65535 else size
            pos += size
    return data[:pos], count


def extract(data):
    parts = []
    pos = 0
    while pos < len(data):
        if len(data)-pos < 8:
            raise ValueError('EMF 记录截断')
        kind, size = unpack_from('<II', data, pos)
        end = pos + size
        if size < 8 or end > len(data) or size % 4:
            raise ValueError('EMF 记录长度错误')
        if kind == 70 and size >= 16 and data[pos+12:pos+16] == b'EMF+':
            stop = pos+12+unpack_from('<I', data, pos+8)[0]
            i = pos+16
            if not i <= stop <= end:
                raise ValueError('EMF+ 长度错误')
            while i < stop:
                if i+12 > stop:
                    raise ValueError('EMF+ 记录截断')
                t, _, n, length = unpack_from('<HHII', data, i)
                if n < 12 or i+n > stop or length > n-12 or n % 4:
                    raise ValueError('EMF+ 记录长度错误')
                if t == 0x4003 and length >= 5 and data[i+12:i+17] == b'CDIF\0':
                    parts.append(data[i+17:i+12+length])
                i += n
        pos = end
    return parse(b''.join(parts))


P, U, B = c.c_void_p, c.c_uint32, c.byref
dll = c.OleDLL('ole32')
names = ('\1Ole', '\1CompObj', '\3ObjInfo')


def lp(s):
    return pack('<I', len(s)+1)+s+b'\0'


defaults = dict(zip(names, (
    pack('<5I', 0x02000001, 0, 0, 0, 0),
    pack('<III', 0xfffe0001, 0xa03, 0xffffffff)+GUID+lp(b'ChemDraw Drawing')
    +lp(b'ChemDraw Drawing')+lp(PROG.encode())+pack('<4I', 0x71b239f4, 0, 0, 0),
    b'\0\0\3\0\0\0'
)))


def call(obj, index, types=(), *args):
    address = c.cast(obj, c.POINTER(c.POINTER(P)))[0][index]
    result = c.WINFUNCTYPE(c.c_long, P, *types)(address)(obj, *args)
    if result < 0:
        raise OSError(f'OLE {result & 0xffffffff:08X}')


def storage(blob=None, streams=None):
    writing = streams is not None
    dll.CoInitializeEx(None, 2)
    try:
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder)/'ole.bin'
            root = P()
            if writing:
                dll.StgCreateDocfile(str(path), 0x1012, 0, B(root))
            else:
                path.write_bytes(blob)
                dll.StgOpenStorage(str(path), None, 0x10, None, 0, B(root))
            result = {}
            try:
                if writing:
                    call(root, 15, (P,), GUID)
                for key in (*names, 'CONTENTS'):
                    stream = P()
                    try:
                        if writing:
                            call(root, 3, (c.c_wchar_p,U,U,U,P), key, 0x1012, 0, 0, B(stream))
                        else:
                            call(root, 4, (c.c_wchar_p,P,U,U,P), key, None, 0x10, 0, B(stream))
                        done = U()
                        if writing:
                            raw = streams[key]
                            call(stream, 4, (P,U,P), raw, len(raw), B(done))
                            if done.value != len(raw):
                                raise OSError('OLE 写入不完整')
                            call(stream, 8, (U,), 0)
                        else:
                            buf = c.create_string_buffer(65536)
                            raw = bytearray()
                            while True:
                                call(stream, 3, (P,U,P), buf, len(buf), B(done))
                                raw.extend(buf.raw[:done.value])
                                if len(raw) > len(blob):
                                    raise ValueError('OLE 流长度异常')
                                if done.value < len(buf):
                                    break
                            result[key] = bytes(raw)
                    except OSError:
                        if writing or key == 'CONTENTS':
                            raise
                    finally:
                        if stream:
                            call(stream, 2)
                if writing:
                    call(root, 9, (U,), 0)
            finally:
                call(root, 2)
            return path.read_bytes() if writing else result
    finally:
        dll.CoUninitialize()


def build(cdx, meta=None):
    streams = {**(meta or defaults), 'CONTENTS': cdx}
    blob = storage(streams=streams)
    if storage(blob) != streams:
        raise ValueError('OLE 回读校验失败')
    return blob

