import sys, struct, olefile
tools, old_bin, new_bin, repo = sys.argv[1:5]
sys.path.insert(0, tools); import ovba
from split import split_source
a, b = olefile.OleFileIO(old_bin), olefile.OleFileIO(new_bin)
la = {'/'.join(e) for e in a.listdir(streams=True, storages=True)}
lb = {'/'.join(e) for e in b.listdir(streams=True, storages=True)}
print('removed:', sorted(x for x in la - lb if not x.startswith('VBA/__SRP_')), '+', sum(x.startswith('VBA/__SRP_') for x in la - lb), 'SRP')
print('added:', sorted(lb - la))
bad = 0
for p in sorted(la & lb):
    if a.get_type(p) == olefile.STGTY_STORAGE:
        if a.getclsid(p) != b.getclsid(p): print('CLSID differs', p); bad += 1
    elif not p.startswith('VBA/') and p not in ('PROJECT', 'PROJECTwm'):
        if a.openstream(p).read() != b.openstream(p).read(): print('stream differs', p); bad += 1
print('form/other streams identical' if bad == 0 else f'{bad} problems')
recs = ovba.parse_dir(ovba.decompress(b.openstream('VBA/dir').read()))
mods = []; cur = None
for rid, p in recs:
    if rid == 0x0019: cur = {'name': p.decode()}; mods.append(cur)
    elif rid == 0x001A: cur['stream'] = p.decode()
    elif rid == 0x0031: cur['offset'] = struct.unpack('<I', p)[0]
    elif rid == 0x000F: print('PROJECTMODULES =', struct.unpack('<H', p)[0])
print(len(mods), 'modules in dir')
ok = 0
for m in mods:
    text = ovba.decompress(b.openstream('VBA/' + m['stream']).read()[m['offset']:]).decode('cp1252')
    for e in ('.bas', '.cls', '.frm'):
        try: ref = open(f"{repo}/{m['name']}{e}", 'rb').read().decode('cp1252'); break
        except FileNotFoundError: pass
    h1, b1 = split_source(text); h2, b2 = split_source(ref)
    if b1.rstrip() == b2.rstrip() and h1[0] == f'Attribute VB_Name = "{m["name"]}"': ok += 1
    else: print('MISMATCH', m['name'])
print(ok, 'modules match the repo working tree')
print('PROJECT has AutoRegenerate:', b'Module=AutoRegenerate' in b.openstream('PROJECT').read())
print('PROJECTwm tail:', b.openstream('PROJECTwm').read()[-40:])
print('_VBA_PROJECT:', b.openstream('VBA/_VBA_PROJECT').read().hex())
