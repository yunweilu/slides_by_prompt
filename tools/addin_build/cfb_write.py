"""Minimal Compound File Binary (v3, 512-byte sectors) writer."""
import struct
ENDOFCHAIN, FREESECT, FATSECT, NOSTREAM = 0xFFFFFFFE, 0xFFFFFFFF, 0xFFFFFFFD, 0xFFFFFFFF
SS, MSS, CUTOFF = 512, 64, 4096

class Node:
    def __init__(self, name, data=None, clsid=b'\x00' * 16):
        self.name, self.data, self.clsid, self.children = name, data, clsid, []
    @property
    def is_storage(self): return self.data is None

def _key(n): return (len(n.name), n.name.upper())

def write(root_children, path):
    root = Node('Root Entry'); root.children = root_children
    entries = []
    def collect(n):
        n.idx = len(entries); entries.append(n)
        for c in n.children: collect(c)
    collect(root)
    # big streams and mini streams
    big, mini = [], []
    for n in entries[1:]:
        if not n.is_storage:
            (mini if len(n.data) < CUTOFF else big).append(n)
    ministream = bytearray(); minifat = []
    for n in mini:
        if not n.data:
            n.start = ENDOFCHAIN; continue
        n.start = len(ministream) // MSS
        cnt = -(-len(n.data) // MSS)
        minifat += [n.start + i + 1 for i in range(cnt - 1)] + [ENDOFCHAIN]
        ministream += n.data.ljust(cnt * MSS, b'\x00')
    sectors = []  # list of 512-byte blobs; FAT chain info collected separately
    chains = []   # (first_sector, count)
    def add_blob(data):
        if not data: return ENDOFCHAIN
        cnt = -(-len(data) // SS); first = len(sectors)
        padded = data.ljust(cnt * SS, b'\x00')
        for i in range(cnt): sectors.append(padded[i * SS:(i + 1) * SS])
        chains.append((first, cnt)); return first
    for n in big: n.start = add_blob(n.data)
    root.start = add_blob(bytes(ministream)) if ministream else ENDOFCHAIN
    root.data_len = len(ministream)
    mf_bytes = b''.join(struct.pack('<I', v) for v in minifat)
    first_minifat = add_blob(mf_bytes) if minifat else ENDOFCHAIN
    n_minifat = -(-len(mf_bytes) // SS)
    # directory, with each storage's children as a balanced binary tree (all black)
    def build_tree(nodes):
        if not nodes: return NOSTREAM
        mid = len(nodes) // 2; n = nodes[mid]
        n.left, n.right = build_tree(nodes[:mid]), build_tree(nodes[mid + 1:])
        return n.idx
    for n in entries:
        n.left = n.right = NOSTREAM
    for n in entries:
        n.child = build_tree(sorted(n.children, key=_key)) if n.is_storage else NOSTREAM
    root.left = root.right = NOSTREAM
    dir_bytes = bytearray()
    for n in entries:
        name = n.name.encode('utf-16-le') + b'\x00\x00'
        assert len(name) <= 64, n.name
        etype = 5 if n is root else (1 if n.is_storage else 2)
        if n is root: start, size = root.start, root.data_len
        elif n.is_storage: start, size = 0, 0
        else: start, size = n.start, len(n.data)
        dir_bytes += name.ljust(64, b'\x00') + struct.pack('<HBB', len(name), etype, 1)
        dir_bytes += struct.pack('<III', n.left, n.right, n.child) + n.clsid
        dir_bytes += struct.pack('<IQQIQ', 0, 0, 0, start, size)
    while len(dir_bytes) % SS: dir_bytes += (b'\x00' * 64 + struct.pack('<HBB', 0, 0, 0) +
        struct.pack('<III', NOSTREAM, NOSTREAM, NOSTREAM) + b'\x00' * 16 + struct.pack('<IQQIQ', 0, 0, 0, 0, 0))
    first_dir = add_blob(bytes(dir_bytes))
    # FAT
    n_data = len(sectors); n_fat = 1
    while -(-(n_data + n_fat) // 128) > n_fat: n_fat += 1
    assert n_fat <= 109, "DIFAT sectors not supported"
    fat = [FREESECT] * (n_fat * 128)
    for first, cnt in chains:
        for i in range(cnt): fat[first + i] = first + i + 1 if i < cnt - 1 else ENDOFCHAIN
    for i in range(n_fat): fat[n_data + i] = FATSECT
    fat_bytes = b''.join(struct.pack('<I', v) for v in fat)
    difat = [n_data + i for i in range(n_fat)] + [FREESECT] * (109 - n_fat)
    header = (bytes.fromhex('D0CF11E0A1B11AE1') + b'\x00' * 16 +
              struct.pack('<HHHHH', 0x3E, 3, 0xFFFE, 9, 6) + b'\x00' * 6 +
              struct.pack('<IIIIIIIII', 0, n_fat, first_dir, 0, CUTOFF, first_minifat, n_minifat, ENDOFCHAIN, 0) +
              b''.join(struct.pack('<I', v) for v in difat))
    assert len(header) == 512
    with open(path, 'wb') as f:
        f.write(header); f.write(b''.join(sectors)); f.write(fat_bytes)
