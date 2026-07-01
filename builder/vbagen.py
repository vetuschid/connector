"""
Pure-Python generator for an Excel VBA project binary (vbaProject.bin).

Implements just enough of:
  [MS-OVBA] - VBA source compression, the 'dir' stream, module streams,
              PROJECT / PROJECTwm streams, project-protection encryption.
  [MS-CFB]  - a minimal Compound File Binary writer (512-byte sectors,
              64-byte mini sectors) able to hold the storages/streams above.

The output is validated structurally with olefile + oletools.olevba in
selftest() below; correctness of the compressor is proven by round-tripping
through oletools' reference decompress_stream().
"""

import struct

# ---------------------------------------------------------------------------
# [MS-OVBA] 2.4.1  RLE compression of a stream ("CompressedContainer")
# ---------------------------------------------------------------------------
# We only ever compress small streams (dir + module sources, all well under a
# few KB). Each such stream fits in a single CompressedChunk. We emit tokens as
# plain literals (no back-references) which is spec-valid and always decompresses
# byte-for-byte. Full 4096-byte chunks (which cannot fit an all-literal encoding)
# fall back to a raw chunk. A partial chunk in the 3641..4095 "forbidden zone"
# would fit neither scheme, so we assert it never occurs (our data is tiny).

def _compress_chunk(chunk):
    """chunk: <= 4096 bytes decompressed. Returns the 2-byte header + data."""
    n = len(chunk)
    assert 0 < n <= 4096
    literal_size = n + (n + 7) // 8          # 1 flag byte per 8 data bytes
    if literal_size <= 4096:
        # Compressed chunk, flag=1, all-literal token sequences.
        out = bytearray()
        i = 0
        while i < n:
            group = chunk[i:i + 8]
            out.append(0x00)                  # FlagByte: all 8 tokens are literals
            out.extend(group)
            i += 8
        data = bytes(out)
        size = len(data) + 2                  # includes the 2-byte header
        header = 0xB000 | (size - 3)          # 0b1011 -> flag=1, signature=011
        return struct.pack('<H', header) + data
    else:
        # Raw chunk (flag=0) must contain exactly 4096 bytes.
        assert n == 4096, "partial chunk in forbidden size zone (%d)" % n
        header = 0x3000 | 0x0FFF              # 0b0011 -> flag=0, signature=011
        return struct.pack('<H', header) + chunk


def compress(data):
    """[MS-OVBA] CompressedContainer for the given decompressed bytes."""
    out = bytearray(b'\x01')                  # SignatureByte
    i = 0
    while i < len(data):
        out += _compress_chunk(data[i:i + 4096])
        i += 4096
    return bytes(out)


# ---------------------------------------------------------------------------
# [MS-OVBA] 2.4.3  Data (project protection) encryption
# ---------------------------------------------------------------------------
# Only exercised by Excel when a user opens the VBE project-properties dialog on
# a protected project; a normal open + macro run never decrypts these. We emit
# spec-shaped, internally-consistent values for an UNPROTECTED project.

def _crypt(data, projkey=0x00, seed=0x00):
    version = 2
    out = bytearray([seed])
    version_enc = seed ^ version
    projkey_enc = seed ^ projkey
    out.append(version_enc)
    out.append(projkey_enc)
    byte1, byte2, unenc1 = projkey_enc, version_enc, projkey
    ignored = (seed & 6) >> 1
    for _ in range(ignored):
        temp = 0
        enc = (temp ^ ((byte2 + unenc1) & 0xFF)) & 0xFF
        byte2, byte1, unenc1 = byte1, enc, temp
        out.append(enc)
    for b in struct.pack('<I', len(data)):
        enc = (b ^ ((byte2 + unenc1) & 0xFF)) & 0xFF
        byte2, byte1, unenc1 = byte1, enc, b
        out.append(enc)
    for b in data:
        enc = (b ^ ((byte2 + unenc1) & 0xFF)) & 0xFF
        byte2, byte1, unenc1 = byte1, enc, b
        out.append(enc)
    return bytes(out)


def _decrypt(enc, projkey=0x00):
    seed = enc[0]
    version_enc = enc[1]
    projkey_enc = enc[2]
    byte1, byte2, unenc1 = projkey_enc, version_enc, (seed ^ projkey_enc)
    idx = 3
    ignored = (seed & 6) >> 1
    for _ in range(ignored):
        e = enc[idx]; idx += 1
        temp = (e ^ ((byte2 + unenc1) & 0xFF)) & 0xFF
        byte2, byte1, unenc1 = byte1, e, temp
    lb = bytearray()
    for _ in range(4):
        e = enc[idx]; idx += 1
        b = (e ^ ((byte2 + unenc1) & 0xFF)) & 0xFF
        byte2, byte1, unenc1 = byte1, e, b
        lb.append(b)
    length = struct.unpack('<I', bytes(lb))[0]
    out = bytearray()
    for _ in range(length):
        e = enc[idx]; idx += 1
        b = (e ^ ((byte2 + unenc1) & 0xFF)) & 0xFF
        byte2, byte1, unenc1 = byte1, e, b
        out.append(b)
    return bytes(out)


def enc_hex(data):
    return _crypt(data).hex().upper()


# ---------------------------------------------------------------------------
# [MS-CFB]  Minimal Compound File writer
# ---------------------------------------------------------------------------
SECTOR = 512
MINISECTOR = 64
MINI_CUTOFF = 4096
FREESECT = 0xFFFFFFFF
ENDOFCHAIN = 0xFFFFFFFE
FATSECT = 0xFFFFFFFD
NOSTREAM = 0xFFFFFFFF

# object types
T_STORAGE = 0x01
T_STREAM = 0x02
T_ROOT = 0x05


class Entry:
    def __init__(self, name, otype, data=b'', clsid=b'\x00' * 16):
        self.name = name
        self.otype = otype
        self.data = data
        self.clsid = clsid
        self.left = NOSTREAM
        self.right = NOSTREAM
        self.child = NOSTREAM
        self.start = 0
        self.size = 0
        self.id = None


def _cmp_key(name):
    # [MS-CFB] 2.6.4 sibling ordering: by length, then upper-cased UTF-16 units.
    u = name.upper()
    return (len(u), u)


def _build_tree(entries, ids):
    """Return root id of a balanced BST over the given child ids."""
    if not ids:
        return NOSTREAM
    ids = sorted(ids, key=lambda i: _cmp_key(entries[i].name))
    def build(lo, hi):
        if lo > hi:
            return NOSTREAM
        mid = (lo + hi) // 2
        e = entries[ids[mid]]
        e.left = build(lo, mid - 1)
        e.right = build(mid + 1, hi)
        return ids[mid]
    return build(0, len(ids) - 1)


def build_cfb(root_children, storages):
    """
    root_children : list[Entry] directly under the root storage
    storages      : dict[Entry -> list[Entry]] mapping a storage entry to its
                    child stream/storage entries.
    Returns the vbaProject.bin bytes.
    """
    # 1. Assemble the flat entry list (id 0 = Root Entry).
    root = Entry('Root Entry', T_ROOT)
    entries = [root]

    def add(e):
        e.id = len(entries)
        entries.append(e)
        return e.id

    for e in root_children:
        add(e)
    for st, kids in storages.items():
        for k in kids:
            if k.id is None:
                add(k)

    # 2. Tree links.
    root.child = _build_tree(entries, [e.id for e in root_children])
    for st, kids in storages.items():
        st.child = _build_tree(entries, [k.id for k in kids])

    # 3. Separate streams into mini (<4096) and big; build the mini stream.
    mini_stream = bytearray()
    minifat = []                       # one entry per 64-byte mini sector

    def alloc_mini(data):
        start = len(mini_stream) // MINISECTOR
        nsec = (len(data) + MINISECTOR - 1) // MINISECTOR
        for j in range(nsec):
            minifat.append(len(minifat) + 1 if j < nsec - 1 else ENDOFCHAIN)
        padded = data + b'\x00' * (nsec * MINISECTOR - len(data))
        mini_stream.extend(padded)
        return start

    big_streams = []                   # (entry, data)
    for e in entries:
        if e.otype == T_STREAM:
            if len(e.data) == 0:
                e.start = ENDOFCHAIN
                e.size = 0
            elif len(e.data) < MINI_CUTOFF:
                e.start = alloc_mini(e.data)
                e.size = len(e.data)
            else:
                big_streams.append(e)
                e.size = len(e.data)
        else:
            e.start = 0
            e.size = 0

    # pad mini stream to a full 512 sector boundary
    if len(mini_stream) % SECTOR:
        mini_stream.extend(b'\x00' * (SECTOR - len(mini_stream) % SECTOR))

    # 4. Lay out regular sectors:  [big streams][mini stream][minifat][dir][fat]
    sectors = []                       # list of 512-byte payloads
    fat_chains = []                    # (start_index, count) needing ENDOFCHAIN chains

    def add_sectors(blob):
        first = len(sectors)
        assert len(blob) % SECTOR == 0
        for off in range(0, len(blob), SECTOR):
            sectors.append(blob[off:off + SECTOR])
        return first, (len(blob) // SECTOR)

    for e in big_streams:
        blob = e.data + b'\x00' * (-len(e.data) % SECTOR)
        first, cnt = add_sectors(blob)
        e.start = first
        fat_chains.append((first, cnt))

    if len(mini_stream) > 0:
        first, cnt = add_sectors(bytes(mini_stream))
        root.start = first
        root.size = len(mini_stream)   # size incl. padding is fine for root
        fat_chains.append((first, cnt))
    else:
        root.start = ENDOFCHAIN
        root.size = 0

    # MiniFAT sectors
    if minifat:
        mf = bytearray()
        for v in minifat:
            mf += struct.pack('<I', v)
        # pad to sector with FREESECT
        while len(mf) % SECTOR:
            mf += struct.pack('<I', FREESECT)
        minifat_first, minifat_cnt = add_sectors(bytes(mf))
        fat_chains.append((minifat_first, minifat_cnt))
    else:
        minifat_first, minifat_cnt = ENDOFCHAIN, 0

    # Directory sectors (128 bytes/entry, 4 entries/sector)
    while len(entries) % 4:
        entries.append(Entry('', 0x00))     # unused entry
    dir_blob = bytearray()
    for e in entries:
        nm = e.name.encode('utf-16-le')
        nm = nm[:62]
        namelen = len(nm) + 2 if e.otype != 0x00 else 0
        nm = nm + b'\x00' * (64 - len(nm))
        rec = bytearray()
        rec += nm
        rec += struct.pack('<H', namelen)
        rec += struct.pack('<B', e.otype)
        rec += struct.pack('<B', 0x01)                 # color: black
        rec += struct.pack('<I', e.left)
        rec += struct.pack('<I', e.right)
        rec += struct.pack('<I', e.child)
        rec += e.clsid
        rec += struct.pack('<I', 0)                    # state bits
        rec += struct.pack('<Q', 0)                    # creation time
        rec += struct.pack('<Q', 0)                    # modified time
        rec += struct.pack('<I', e.start & 0xFFFFFFFF)
        rec += struct.pack('<Q', e.size)
        assert len(rec) == 128
        dir_blob += rec
    dir_first, dir_cnt = add_sectors(bytes(dir_blob))
    fat_chains.append((dir_first, dir_cnt))

    # 5. FAT.  Number of FAT sectors depends on total sector count -> iterate.
    n_nonfat = len(sectors)
    fat_cnt = 1
    while True:
        total = n_nonfat + fat_cnt
        need = (total * 4 + SECTOR - 1) // SECTOR
        if need == fat_cnt:
            break
        fat_cnt = need
    fat_first = len(sectors)           # FAT sectors placed last
    total_sectors = n_nonfat + fat_cnt

    fat = [FREESECT] * (fat_cnt * (SECTOR // 4))
    # chains for streams/dir/minifat/ministream (sequential runs)
    for first, cnt in fat_chains:
        for j in range(cnt):
            fat[first + j] = (first + j + 1) if j < cnt - 1 else ENDOFCHAIN
    # mark FAT sectors themselves
    for j in range(fat_cnt):
        fat[fat_first + j] = FATSECT

    fat_blob = bytearray()
    for v in fat:
        fat_blob += struct.pack('<I', v)
    for off in range(0, len(fat_blob), SECTOR):
        sectors.append(bytes(fat_blob[off:off + SECTOR]))

    # 6. Header (512 bytes)
    hdr = bytearray()
    hdr += b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1'         # signature
    hdr += b'\x00' * 16                                # CLSID
    hdr += struct.pack('<H', 0x003E)                   # minor version
    hdr += struct.pack('<H', 0x0003)                   # major version (v3 = 512)
    hdr += struct.pack('<H', 0xFFFE)                   # byte order
    hdr += struct.pack('<H', 0x0009)                   # sector shift (512)
    hdr += struct.pack('<H', 0x0006)                   # mini sector shift (64)
    hdr += b'\x00' * 6                                 # reserved
    hdr += struct.pack('<I', 0)                        # num dir sectors (v3=0)
    hdr += struct.pack('<I', fat_cnt)                  # num FAT sectors
    hdr += struct.pack('<I', dir_first)                # first dir sector
    hdr += struct.pack('<I', 0)                        # transaction sig
    hdr += struct.pack('<I', MINI_CUTOFF)              # mini stream cutoff
    hdr += struct.pack('<I', minifat_first)            # first minifat sector
    hdr += struct.pack('<I', minifat_cnt)              # num minifat sectors
    hdr += struct.pack('<I', ENDOFCHAIN)              # first DIFAT sector
    hdr += struct.pack('<I', 0)                        # num DIFAT sectors
    difat = [FREESECT] * 109
    for j in range(fat_cnt):
        difat[j] = fat_first + j
    for v in difat:
        hdr += struct.pack('<I', v)
    assert len(hdr) == 512

    return bytes(hdr) + b''.join(sectors)


# ---------------------------------------------------------------------------
# selftest
# ---------------------------------------------------------------------------
if __name__ == '__main__':
    import olefile
    from oletools.olevba import decompress_stream

    # compressor round-trips through the reference decompressor
    for sample in [b'', b'A', b'Hello VBA world!\r\n' * 3,
                   bytes(range(256)) * 5, b'x' * 5000]:
        c = compress(sample)
        d = bytes(decompress_stream(bytearray(c)))
        assert d == sample, ('compress roundtrip failed', len(sample))
    print('compress: OK')

    assert _decrypt(_crypt(b'\x00\x00\x00\x00')) == b'\x00\x00\x00\x00'
    assert _decrypt(_crypt(b'\x00')) == b'\x00'
    print('crypt: OK')

    # build a tiny CFB with two mini streams under a VBA storage and verify
    vba = Entry('VBA', T_STORAGE)
    s1 = Entry('dir', T_STREAM, compress(b'hello dir stream'))
    s2 = Entry('modReject', T_STREAM, compress(b'Attribute VB_Name="modReject"\r\n'))
    proj = Entry('PROJECT', T_STREAM, b'ID="{x}"\r\n')
    blob = build_cfb([vba, proj], {vba: [s1, s2]})
    open('/tmp/_test.bin', 'wb').write(blob)

    ole = olefile.OleFileIO('/tmp/_test.bin')
    print('streams:', ole.listdir())
    got = bytes(decompress_stream(bytearray(ole.openstream('VBA/dir').read())))
    assert got == b'hello dir stream', got
    got2 = ole.openstream('PROJECT').read()
    assert got2 == b'ID="{x}"\r\n'
    ole.close()
    print('cfb: OK')
