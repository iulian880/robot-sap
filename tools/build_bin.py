"""Rebuild vbaProject.bin: same project metadata, new module sources, no compiled cache."""
import struct, sys, os, re
import olefile
from oletools.olevba import decompress_stream
import ovba, cfb

def read_dir_records(d):
    pos = 0
    recs = []
    while pos < len(d):
        rid, size = struct.unpack('<HI', d[pos:pos + 6])
        if rid == 0x0009:
            data = d[pos + 6:pos + 12]; pos += 12
        else:
            data = d[pos + 6:pos + 6 + size]; pos += 6 + size
        recs.append([rid, data])
    return recs

def rec_bytes(rid, data, size=None):
    if size is None:
        size = len(data)
    return struct.pack('<HI', rid, size) + data

def module_records(name, doc):
    nm = name.encode('cp1252'); nu = name.encode('utf-16-le')
    out = b''
    out += rec_bytes(0x0019, nm)
    out += rec_bytes(0x0047, nu)
    out += rec_bytes(0x001A, nm) + rec_bytes(0x0032, nu)
    out += rec_bytes(0x001C, b'') + rec_bytes(0x0048, b'')
    out += rec_bytes(0x0031, struct.pack('<I', 0))
    out += rec_bytes(0x001E, struct.pack('<I', 0))
    out += rec_bytes(0x002C, b'\xff\xff')
    out += rec_bytes(0x0022 if doc else 0x0021, b'')
    out += rec_bytes(0x002B, b'')
    return out

def build(src_bin, sources, out_path, new_modules=(), new_docs=()):
    """sources: dict module name -> source text (str). new_modules: names of standard modules to add."""
    o = olefile.OleFileIO(src_bin)
    d = decompress_stream(bytearray(o.openstream('VBA/dir').read()))
    recs = read_dir_records(d)
    # rebuild dir: patch MODULEOFFSET -> 0, bump module count, insert new modules before terminator
    existing = [bytes(r[1]).decode('cp1252') for r in recs if r[0] == 0x0019]
    for r in recs:
        if r[0] == 0x0031:
            r[1] = struct.pack('<I', 0)
        if r[0] == 0x000F:
            r[1] = struct.pack('<H', len(existing) + len(new_modules) + len(new_docs))
    newdir = b''
    for rid, data in recs:
        if rid == 0x0010:
            for nm in new_modules:
                newdir += module_records(nm, False)
            for nm in new_docs:
                newdir += module_records(nm, True)
        if rid == 0x0009:
            newdir += struct.pack('<HI', rid, 4) + bytes(data)
        else:
            newdir += rec_bytes(rid, bytes(data))
    # PROJECT stream
    proj = o.openstream('PROJECT').read().decode('cp1252')
    lines = proj.split('\r\n')
    out_lines = []
    for ln in lines:
        if ln.startswith(('CMG=', 'DPB=', 'GC=')):
            continue
        out_lines.append(ln)
        if ln.startswith('Module=Flux'):
            for nm in new_modules:
                out_lines.append('Module=' + nm)
            for nm in new_docs:
                out_lines.append('Document=' + nm + '/&H00000000')
        if ln.startswith('Flux=0, 0, 0, 0, C'):
            for nm in list(new_modules) + list(new_docs):
                out_lines.append(nm + '=0, 0, 0, 0, C')
    proj = '\r\n'.join(out_lines)
    all_names = existing + list(new_modules) + list(new_docs)
    wm = b''.join(n.encode('cp1252') + b'\0' + n.encode('utf-16-le') + b'\0\0' for n in all_names) + b'\0\0'

    root = cfb.Entry('Root Entry', 5)
    root.children.append(cfb.Entry('PROJECT', 2, proj.encode('cp1252')))
    root.children.append(cfb.Entry('PROJECTwm', 2, wm))
    vba = cfb.Entry('VBA', 1)
    root.children.append(vba)
    vba.children.append(cfb.Entry('dir', 2, ovba.compress(newdir)))
    vba.children.append(cfb.Entry('_VBA_PROJECT', 2, b'\xcc\x61\xff\xff\x00\x00\x00'))
    for n in all_names:
        if n not in sources:
            raise SystemExit('missing source for ' + n)
        text = sources[n].replace('\r\n', '\n').replace('\n', '\r\n')
        if not text.endswith('\r\n'):
            text += '\r\n'
        vba.children.append(cfb.Entry(n, 2, ovba.compress(text.encode('cp1252'))))
    open(out_path, 'wb').write(cfb.write(root))

if __name__ == '__main__':
    src_bin, srcdir, out_path = sys.argv[1:4]
    new_modules = sys.argv[4].split(',') if len(sys.argv) > 4 and sys.argv[4] else []
    new_docs = sys.argv[5].split(',') if len(sys.argv) > 5 and sys.argv[5] else []
    sources = {}
    for fn in os.listdir(srcdir):
        if fn.endswith(('.bas', '.cls')):
            sources[fn.rsplit('.', 1)[0]] = open(os.path.join(srcdir, fn), encoding='utf-8').read()
    build(src_bin, sources, out_path, new_modules, new_docs)
    print('wrote', out_path, os.path.getsize(out_path))
