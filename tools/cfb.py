"""Minimal Compound File Binary (OLE2) writer, v3, 512-byte sectors."""
import struct

ENDOFCHAIN = 0xFFFFFFFE
FREESECT = 0xFFFFFFFF
FATSECT = 0xFFFFFFFD
NOSTREAM = 0xFFFFFFFF
SEC = 512
MINI = 64

class Entry:
    def __init__(self, name, kind, data=b''):
        self.name, self.kind, self.data = name, kind, data  # kind: 1 storage, 2 stream, 5 root
        self.children = []
        self.left = self.right = self.child = NOSTREAM
        self.sid = None
        self.start = ENDOFCHAIN
        self.size = 0

def _key(e):
    return (len(e.name), e.name.upper())

def _build_tree(entries):
    """Return sid of root of a balanced BST over entries (sorted)."""
    if not entries:
        return NOSTREAM
    entries = sorted(entries, key=_key)
    mid = len(entries) // 2
    root = entries[mid]
    root.left = _build_tree(entries[:mid])
    root.right = _build_tree(entries[mid + 1:])
    return root.sid

def write(root: Entry) -> bytes:
    # assign sids in DFS order
    all_entries = []
    def visit(e):
        e.sid = len(all_entries)
        all_entries.append(e)
        for c in e.children:
            visit(c)
    visit(root)
    for e in all_entries:
        if e.kind in (1, 5):
            e.child = _build_tree(e.children)

    streams = [e for e in all_entries if e.kind == 2]
    # mini stream
    mini_data = bytearray()
    mini_fat = []
    for e in streams:
        e.size = len(e.data)
        if 0 < e.size < 4096:
            nsec = (e.size + MINI - 1) // MINI
            e.start = len(mini_fat)
            for i in range(nsec):
                mini_fat.append(len(mini_fat) + 1 if i < nsec - 1 else ENDOFCHAIN)
            mini_data += e.data + b'\0' * (nsec * MINI - e.size)
    # pad mini stream to sector
    if len(mini_data) % SEC:
        mini_data += b'\0' * (SEC - len(mini_data) % SEC)

    # directory
    n_dir = len(all_entries)
    n_dir_pad = (n_dir + 3) // 4 * 4
    dir_sectors = n_dir_pad // 4

    minifat_bytes = b''.join(struct.pack('<I', v) for v in mini_fat)
    if len(minifat_bytes) % SEC:
        minifat_bytes += b'\xff' * (SEC - len(minifat_bytes) % SEC)
    minifat_sectors = len(minifat_bytes) // SEC

    big = [e for e in streams if e.size >= 4096]
    big_sectors = sum((e.size + SEC - 1) // SEC for e in big)
    mini_sectors = len(mini_data) // SEC

    # FAT sizing: sectors = fat + dir + minifat + ministream + big
    data_sectors = dir_sectors + minifat_sectors + mini_sectors + big_sectors
    n_fat = 1
    while (n_fat + data_sectors) > n_fat * (SEC // 4):
        n_fat += 1
    assert n_fat <= 109
    total = n_fat + data_sectors
    fat = [FREESECT] * (n_fat * (SEC // 4))
    for i in range(n_fat):
        fat[i] = FATSECT
    cur = n_fat
    def chain(nsec):
        nonlocal cur
        start = cur
        for i in range(nsec):
            fat[cur] = cur + 1 if i < nsec - 1 else ENDOFCHAIN
            cur += 1
        return start if nsec else ENDOFCHAIN
    first_dir = chain(dir_sectors)
    first_minifat = chain(minifat_sectors)
    first_mini = chain(mini_sectors)
    root.start = first_mini
    root.size = len(mini_data) if mini_fat else 0
    if not mini_fat:
        root.start = ENDOFCHAIN
    body = bytearray()
    for e in big:
        nsec = (e.size + SEC - 1) // SEC
        e.start = chain(nsec)
        body += e.data + b'\0' * (nsec * SEC - e.size)

    # directory entries
    dirbytes = bytearray()
    for e in all_entries:
        name = e.name.encode('utf-16-le') + b'\0\0'
        rec = name + b'\0' * (64 - len(name))
        rec += struct.pack('<HBB', len(name), e.kind, 1)  # color black
        rec += struct.pack('<III', e.left, e.right, e.child)
        rec += b'\0' * 16  # clsid
        rec += struct.pack('<I', 0)  # state
        rec += b'\0' * 16  # times
        rec += struct.pack('<IQ', e.start if e.kind != 1 else 0, e.size if e.kind != 1 else 0)
        assert len(rec) == 128
        dirbytes += rec
    for _ in range(n_dir_pad - n_dir):
        rec = b'\0' * 64 + struct.pack('<HBB', 0, 0, 0) + struct.pack('<III', NOSTREAM, NOSTREAM, NOSTREAM) + b'\0' * 16 + b'\0' * 4 + b'\0' * 16 + struct.pack('<IQ', 0, 0)
        dirbytes += rec

    header = bytearray()
    header += bytes.fromhex('D0CF11E0A1B11AE1') + b'\0' * 16
    header += struct.pack('<HHHHH', 0x003E, 0x0003, 0xFFFE, 9, 6)
    header += b'\0' * 6
    header += struct.pack('<IIIIIIIII', 0, n_fat, first_dir, 0, 4096, first_minifat, minifat_sectors, ENDOFCHAIN, 0)
    difat = [i for i in range(n_fat)] + [FREESECT] * (109 - n_fat)
    header += b''.join(struct.pack('<I', v) for v in difat)
    assert len(header) == 512

    fatbytes = b''.join(struct.pack('<I', v) for v in fat)
    out = bytes(header) + fatbytes + bytes(dirbytes) + minifat_bytes + bytes(mini_data) + bytes(body)
    assert len(out) == SEC * (1 + total), (len(out), total)
    return out
