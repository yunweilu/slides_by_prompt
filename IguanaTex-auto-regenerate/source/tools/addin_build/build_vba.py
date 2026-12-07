import sys, struct, olefile
tools, src_bin, repo, out_bin = sys.argv[1:5]
sys.path.insert(0, tools)
import ovba, cfb_write
from split import split_source
ole = olefile.OleFileIO(src_bin)
REPLACE = {'LatexForm': 'LatexForm.frm', 'Utils': 'Utils.bas', 'AppEventHandler': 'AppEventHandler.cls'}
NEW = ('AutoRegenerate', 'AutoRegenerate.bas')

def repo_text(fn): return open(repo + '/' + fn, 'rb').read().decode('cp1252')
def crlf(s): return s.replace('\r\n', '\n').replace('\n', '\r\n')

recs = ovba.parse_dir(ovba.decompress(ole.openstream('VBA/dir').read()))
# module list with stream names and offsets
mods, cur = [], None
for i, (rid, p) in enumerate(recs):
    if rid == 0x0019: cur = {'name': p.decode('cp1252'), 'first': i}; mods.append(cur)
    elif rid == 0x001A: cur['stream'] = p.decode('cp1252')
    elif rid == 0x0031: cur['offset'] = struct.unpack('<I', p)[0]
    elif rid == 0x002B: cur['last'] = i

module_streams = {}
for m in mods:
    raw = ole.openstream('VBA/' + m['stream']).read()
    text = ovba.decompress(raw[m['offset']:]).decode('cp1252')
    if m['name'] in REPLACE:
        hdr, _ = split_source(text)
        _, body = split_source(repo_text(REPLACE[m['name']]))
        text = crlf('\n'.join(hdr) + '\n' + body)
    module_streams[m['stream']] = ovba.compress(text.encode('cp1252'))
hdr_new, body_new = split_source(repo_text(NEW[1]))
module_streams[NEW[0]] = ovba.compress(crlf('\n'.join(hdr_new) + '\n' + body_new).encode('cp1252'))

# dir: all offsets -> 0 (streams now hold only source), module count +1, append new module
new_recs = []
for rid, p in recs:
    if rid == 0x0031: p = struct.pack('<I', 0)
    if rid == 0x000F: p = struct.pack('<H', struct.unpack('<H', p)[0] + 1)
    new_recs.append((rid, p))
tmpl = next(m for m in mods if m['name'] == 'ExportVBA')
name = NEW[0]
mod_recs = []
for rid, p in recs[tmpl['first']:tmpl['last'] + 1]:
    if rid in (0x0019, 0x001A): p = name.encode('cp1252')
    elif rid in (0x0047, 0x0032): p = name.encode('utf-16-le')
    elif rid in (0x001C, 0x0048): p = b''
    elif rid in (0x0031, 0x001E): p = struct.pack('<I', 0)
    elif rid == 0x002C: p = struct.pack('<H', 0xFFFF)
    mod_recs.append((rid, p))
assert [r for r, _ in mod_recs][0] == 0x0019 and [r for r, _ in mod_recs][-1] == 0x002B
assert new_recs[-1][0] == 0x0010
new_recs = new_recs[:-1] + mod_recs + new_recs[-1:]
dir_stream = ovba.compress(ovba.build_dir(new_recs))
assert ovba.decompress(dir_stream) == ovba.build_dir(new_recs)

project = ole.openstream('PROJECT').read()
assert project.count(b'Module=Macros\r\n') == 1
project = project.replace(b'Module=Macros\r\n', b'Module=Macros\r\nModule=AutoRegenerate\r\n')
wm = ole.openstream('PROJECTwm').read()
assert wm.endswith(b'\x00\x00')
wm = wm[:-2] + name.encode('cp1252') + b'\x00' + name.encode('utf-16-le') + b'\x00\x00' + b'\x00\x00'

# rebuild the tree, dropping the compiled caches
def build(path):
    nodes = []
    for e in ole.listdir(streams=True, storages=True):
        if e[:-1] != path: continue
        p = '/'.join(e); nm = e[-1]
        if ole.get_type(p) == olefile.STGTY_STORAGE:
            clsid = ole.getclsid(p)
            n = cfb_write.Node(nm, None, bytes.fromhex(_clsid_bytes(clsid)) if clsid else b'\x00' * 16)
            n.children = build(e)
        else:
            if p.startswith('VBA/__SRP_'): continue
            if p == 'VBA/_VBA_PROJECT': data = bytes([0xCC, 0x61, 0xFF, 0xFF, 0x00, 0x00, 0x00])
            elif p == 'VBA/dir': data = dir_stream
            elif p == 'PROJECT': data = project
            elif p == 'PROJECTwm': data = wm
            elif e[0] == 'VBA' and nm in module_streams: data = module_streams[nm]
            else: data = ole.openstream(p).read()
            n = cfb_write.Node(nm, data)
        nodes.append(n)
    if path == ['VBA']:
        nodes.append(cfb_write.Node(name, module_streams[name]))
    return nodes

def _clsid_bytes(s):
    # olefile prints CLSIDs as XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX; on disk the first three fields are little-endian
    a, b, c, d, e = s.split('-')
    return (bytes.fromhex(a)[::-1] + bytes.fromhex(b)[::-1] + bytes.fromhex(c)[::-1] + bytes.fromhex(d) + bytes.fromhex(e)).hex()

cfb_write.write(build([]), out_bin)
print('wrote', out_bin)
