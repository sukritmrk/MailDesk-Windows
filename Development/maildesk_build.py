"""Rebuild the bundled MailDesk executable with a source-level import adapter."""

import argparse
import ctypes
import os
from pathlib import Path
import struct
import subprocess
import sys
import tempfile
import zlib


COOKIE = struct.Struct('!8sIIII64s')
ENTRY = struct.Struct('!IIIIBc')
MAGIC = b'MEI\x0c\x0b\n\x0b\x0e'


def compile_script(runtime, source, output):
    with os.add_dll_directory(str(runtime)):
        python = ctypes.CDLL(str(runtime / 'python314.dll'))
        python.Py_Initialize()
        script = (
            'import marshal\n'
            f'with open({str(source)!r}, "rb") as source_file:\n'
            f'    compiled = compile(source_file.read(), {source.name!r}, "exec")\n'
            f'with open({str(output)!r}, "wb") as output_file:\n'
            '    marshal.dump(compiled, output_file)\n'
        )
        if python.PyRun_SimpleString(script.encode('utf-8')):
            raise RuntimeError('Could not compile the import adapter')


def build(original, source, output):
    binary = original.read_bytes()
    cookie_at = binary.rfind(MAGIC)
    magic, length, toc_offset, toc_length, version, dll = COOKIE.unpack_from(binary, cookie_at)
    if version != 314 or cookie_at + COOKIE.size != len(binary):
        raise ValueError('Expected the unsigned MailDesk bundle with Python 3.14')
    archive_at = len(binary) - length
    toc_at = archive_at + toc_offset
    entries = []
    while toc_at < archive_at + toc_offset + toc_length:
        size, offset, stored, raw, compressed, kind = ENTRY.unpack_from(binary, toc_at)
        name = binary[toc_at + ENTRY.size:toc_at + size]
        data = binary[archive_at + offset:archive_at + offset + stored]
        entries.append((name, data, raw, compressed, kind))
        toc_at += size

    with tempfile.TemporaryDirectory(prefix='maildesk-build-') as folder:
        runtime = Path(folder)
        for name, data, _, compressed, _ in entries:
            filename = name.rstrip(b'\0')
            if filename in (b'python314.dll', b'base_library.zip'):
                target = 'python314.zip' if filename == b'base_library.zip' else filename.decode()
                (runtime / target).write_bytes(zlib.decompress(data) if compressed else data)
        (runtime / 'python314._pth').write_text('python314.zip\n', encoding='ascii')
        compiled = runtime / 'adapter.mar'
        subprocess.run([sys.executable, __file__, '--compile', str(runtime), str(source), str(compiled)], check=True)
        adapter = compiled.read_bytes()

    data = bytearray()
    toc = bytearray()
    for name, payload, raw, compressed, kind in entries:
        if kind == b's' and name.rstrip(b'\0') == b'app':
            # Store the original entry point as a resource for the adapter.
            resource_name = b'maildesk_original.mar'
            resource_name += b'\0' * (16 - (ENTRY.size + len(resource_name)) % 16)
            toc += ENTRY.pack(ENTRY.size + len(resource_name), len(data), len(payload), raw, compressed, b'x')
            toc += resource_name
            data += payload
            payload, raw, compressed = zlib.compress(adapter), len(adapter), 1
        toc += ENTRY.pack(ENTRY.size + len(name), len(data), len(payload), raw, compressed, kind)
        toc += name
        data += payload

    catalog = source.with_name('maildesk_languages.tsv')
    if catalog.is_file():
        name = catalog.name.encode('ascii')
        name += b'\0' * (16 - (ENTRY.size + len(name)) % 16)
        translations = catalog.read_bytes()
        toc += ENTRY.pack(ENTRY.size + len(name), len(data), len(translations),
                          len(translations), 0, b'x')
        toc += name
        data += translations

    # Stage next to the destination so a locked or failed update leaves the
    # current executable intact.
    with tempfile.TemporaryDirectory(prefix='maildesk-update-', dir=output.parent) as folder:
        staged = Path(folder) / output.name
        staged.write_bytes(binary[:archive_at] + data + toc + COOKIE.pack(
            magic, len(data) + len(toc) + COOKIE.size, len(data), len(toc), version, dll
        ))
        try:
            staged.replace(output)
        except PermissionError as exc:
            raise SystemExit(f'Could not update {output}. Close MailDesk and try again.') from exc


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--compile', action='store_true')
    parser.add_argument('paths', nargs='*', type=lambda value: Path(value).resolve(),
                        metavar='PATH', help='Optional original, adapter and output paths')
    args = parser.parse_args()
    if len(args.paths) != 3 and (args.compile or args.paths):
        parser.error('provide exactly three paths, or omit them to update MailDesk.exe')
    if args.compile:
        compile_script(*args.paths)
    elif args.paths:
        build(*args.paths)
    else:
        development = Path(__file__).resolve().parent
        build(development / 'MailDesk-Base.exe',
              development / 'maildesk_flexible_import.py',
              development.parent / 'MailDesk.exe')
