"""
Assemble a complete vbaProject.bin from a list of modules, using vbagen's
compression + CFB primitives.  Builds the 'dir' stream, per-module streams,
PROJECT / PROJECTwm / _VBA_PROJECT streams.
"""
import struct
from vbagen import (compress, enc_hex, build_cfb, Entry,
                    T_STORAGE, T_STREAM)

CP = 'cp1252'
PROJECT_ID = '{9A9E0A94-6B0D-4E3F-8B2A-1C0000000001}'

# GUIDs used in document-module VB_Base attributes
GUID_WORKSHEET = '{00020820-0000-0000-C000-000000000046}'
GUID_WORKBOOK = '{00020819-0000-0000-C000-000000000046}'

# Standard registered references every Excel VBA project carries. Excel resolves
# these by GUID+version from the registry; the path/description are informational.
REFERENCES = [
    ('stdole', '*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#'
               'C:\\Windows\\System32\\stdole2.tlb#OLE Automation'),
    ('Office', '*\\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.8#0#'
               'C:\\Program Files\\Common Files\\Microsoft Shared\\OFFICE16\\MSO.DLL#'
               'Microsoft Office 16.0 Object Library'),
]


def _rec(rid, payload, size=None):
    """Id(2) + Size(4) + payload, unless size overridden (fixed-size records)."""
    if size is None:
        size = len(payload)
    return struct.pack('<H', rid) + struct.pack('<I', size) + payload


def _build_dir(project_name, modules):
    b = bytearray()
    # ---- PROJECTINFORMATION ----
    b += _rec(0x0001, struct.pack('<I', 0x03))          # SYSKIND = Win64
    b += _rec(0x0002, struct.pack('<I', 0x0409))        # LCID
    b += _rec(0x0014, struct.pack('<I', 0x0409))        # LCIDINVOKE
    b += _rec(0x0003, struct.pack('<H', 1252))          # CODEPAGE
    b += _rec(0x0004, project_name.encode(CP))          # NAME
    # DOCSTRING (empty) + unicode reserved 0x0040
    b += _rec(0x0005, b'') + struct.pack('<H', 0x0040) + struct.pack('<I', 0)
    # HELPFILEPATH (empty) + reserved 0x003D
    b += _rec(0x0006, b'') + struct.pack('<H', 0x003D) + struct.pack('<I', 0)
    b += _rec(0x0007, struct.pack('<I', 0))             # HELPCONTEXT
    b += _rec(0x0008, struct.pack('<I', 0))             # LIBFLAGS
    # VERSION: fixed Reserved size 4, then major(4)+minor(2)
    b += struct.pack('<H', 0x0009) + struct.pack('<I', 4) + \
        struct.pack('<I', 1) + struct.pack('<H', 0)
    # CONSTANTS (empty) + reserved 0x003C
    b += _rec(0x000C, b'') + struct.pack('<H', 0x003C) + struct.pack('<I', 0)

    # ---- PROJECTREFERENCES ----
    for name, libid in REFERENCES:
        nm = name.encode(CP)
        nmu = name.encode('utf-16-le')
        b += _rec(0x0016, nm)                            # REFERENCENAME
        b += struct.pack('<H', 0x003E) + struct.pack('<I', len(nmu)) + nmu
        lib = libid.encode(CP)
        payload = struct.pack('<I', len(lib)) + lib + struct.pack('<I', 0) + \
            struct.pack('<H', 0)
        b += struct.pack('<H', 0x000D) + struct.pack('<I', len(payload)) + payload

    # ---- PROJECTMODULES ----
    b += _rec(0x000F, struct.pack('<H', len(modules)))   # count
    b += _rec(0x0013, struct.pack('<H', 0xFFFF))         # PROJECTCOOKIE
    for m in modules:
        nm = m['name'].encode(CP)
        nmu = m['name'].encode('utf-16-le')
        sn = m['name'].encode(CP)
        snu = m['name'].encode('utf-16-le')
        b += _rec(0x0019, nm)                            # MODULENAME
        b += _rec(0x0047, nmu)                           # MODULENAMEUNICODE
        # MODULESTREAMNAME + reserved 0x0032 + unicode
        b += _rec(0x001A, sn) + struct.pack('<H', 0x0032) + \
            struct.pack('<I', len(snu)) + snu
        # MODULEDOCSTRING (empty) + reserved 0x0048
        b += _rec(0x001C, b'') + struct.pack('<H', 0x0048) + struct.pack('<I', 0)
        b += _rec(0x0031, struct.pack('<I', 0))          # MODULEOFFSET = 0
        b += _rec(0x001E, struct.pack('<I', 0))          # MODULEHELPCONTEXT
        b += _rec(0x002C, struct.pack('<H', 0xFFFF))     # MODULECOOKIE
        mtype = 0x0022 if m['type'] == 'document' else 0x0021
        b += _rec(mtype, b'')                            # MODULETYPE (size 0)
        b += _rec(0x002B, b'')                           # module Terminator
    # ---- dir Terminator ----
    b += struct.pack('<H', 0x0010) + struct.pack('<I', 0)
    return bytes(b)


def _project_stream(project_name, modules):
    lines = ['ID="%s"' % PROJECT_ID]
    for m in modules:
        if m['type'] == 'document':
            lines.append('Document=%s/&H00000000' % m['name'])
        else:
            lines.append('Module=%s' % m['name'])
    lines += [
        'Name="%s"' % project_name,
        'HelpContextID="0"',
        'VersionCompatible32="393222000"',
        'CMG="%s"' % enc_hex(b'\x00\x00\x00\x00'),   # protection state: none
        'DPB="%s"' % enc_hex(b'\x00'),               # password: none
        'GC="%s"' % enc_hex(b'\xff'),                # visibility: visible
        '',
        '[Host Extender Info]',
        '&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000',
        '',
        '[Workspace]',
    ]
    for m in modules:
        lines.append('%s=0, 0, 0, 0, C' % m['name'])
    return ('\r\n'.join(lines) + '\r\n').encode(CP)


def _projectwm(modules):
    out = bytearray()
    for m in modules:
        out += m['name'].encode(CP) + b'\x00'
        out += m['name'].encode('utf-16-le') + b'\x00\x00'
    out += b'\x00\x00'
    return bytes(out)


def build_vba_project(project_name, modules):
    """
    modules: list of dicts with keys name, type ('standard'|'document'), code
             (full module source incl. Attribute lines, LF-separated).
    """
    dir_stream = compress(_build_dir(project_name, modules))

    vba = Entry('VBA', T_STORAGE)
    kids = [Entry('_VBA_PROJECT', T_STREAM, b'\xcc\x61\xff\xff\x00\x00\x00'),
            Entry('dir', T_STREAM, dir_stream)]
    for m in modules:
        src = m['code'].replace('\n', '\r\n').encode(CP)
        kids.append(Entry(m['name'], T_STREAM, compress(src)))

    proj = Entry('PROJECT', T_STREAM, _project_stream(project_name, modules))
    wm = Entry('PROJECTwm', T_STREAM, _projectwm(modules))
    return build_cfb([vba, proj, wm], {vba: kids})


# ---------------------------------------------------------------------------
def _demo_modules():
    ws_attr = ('Attribute VB_Name = "%s"\n'
               'Attribute VB_Base = "0%s"\n'
               'Attribute VB_GlobalNameSpace = False\n'
               'Attribute VB_Creatable = False\n'
               'Attribute VB_PredeclaredId = True\n'
               'Attribute VB_Exposed = True\n'
               'Attribute VB_TemplateDerived = True\n'
               'Attribute VB_Customizable = True\n')

    def doc(name, guid, body=''):
        return {'name': name, 'type': 'document',
                'code': ws_attr % (name, guid) + body}

    std = ('Attribute VB_Name = "modReject"\n'
           "Public Sub RejectCandidate()\n"
           "    MsgBox \"hi\"\n"
           "End Sub\n")
    return [
        doc('ThisWorkbook', GUID_WORKBOOK),
        doc('shWeights', GUID_WORKSHEET),
        doc('shAll', GUID_WORKSHEET,
            "Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, "
            "Cancel As Boolean)\n    Cancel = True\nEnd Sub\n"),
        doc('shArchive', GUID_WORKSHEET),
        {'name': 'modReject', 'type': 'standard', 'code': std},
    ]


if __name__ == '__main__':
    import olefile
    from oletools.olevba import VBA_Project

    mods = _demo_modules()
    blob = build_vba_project('VBAProject', mods)
    open('/tmp/_vba.bin', 'wb').write(blob)

    ole = olefile.OleFileIO('/tmp/_vba.bin')
    # constructor parses the dir stream; raises on malformed structure
    proj = VBA_Project(ole, '', 'PROJECT', 'VBA/dir', relaxed=False)
    proj.parse_project_stream()
    print('module count:', len(proj.modules), proj.modules)
    print('codepage:', proj.codepage)
    seen = {}
    for path, fname, code in proj.parse_modules():
        seen[fname] = code
        assert ('VB_Name = "%s"' % fname.rsplit('.', 1)[0]) in code, fname
    print('extracted modules:', sorted(seen))
    ole.close()
    print('ALL OK')
