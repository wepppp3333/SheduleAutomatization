"""Bounded, offline inspection of cinema mail attachments. No extraction to arbitrary paths."""
import hashlib
import io
import math
from pathlib import PurePosixPath, PureWindowsPath
import re
import shutil
import stat
import subprocess
import tempfile
import threading
import zipfile

from defusedxml import ElementTree as ET

MAX_ATTACHMENT = 25 * 1024 * 1024
MAX_XML = 2 * 1024 * 1024
MAX_ARCHIVE_XML = 20 * 1024 * 1024
MAX_MEMBERS = 100


def safe_parts(name):
    normalized = name.replace('\\', '/')
    path = PurePosixPath(normalized)
    if (not normalized or path.is_absolute() or PureWindowsPath(name).drive
            or any(p in ('', '.', '..') or ':' in p for p in normalized.split('/'))
            or any(ord(c) < 32 for c in name)):
        raise ValueError('Unsafe attachment path')
    for part in path.parts:
        if part.endswith((' ', '.')) or re.search(r'[<>"|?*]', part):
            raise ValueError('Unsafe Windows file name')
        if part.split('.')[0].upper() in {'CON', 'PRN', 'AUX', 'NUL', *(f'COM{i}' for i in range(1, 10)), *(f'LPT{i}' for i in range(1, 10))}:
            raise ValueError('Reserved Windows file name')
    return path.parts


def torrent_metadata(data):
    if len(data) > MAX_ATTACHMENT:
        raise ValueError('Torrent attachment too large')
    tokens = 0
    info_slice = None

    def parse(pos, depth=0):
        nonlocal tokens, info_slice
        tokens += 1
        if depth > 30 or tokens > 200000 or pos >= len(data):
            raise ValueError('Invalid or excessively complex torrent')
        marker = data[pos:pos+1]
        if marker == b'i':
            end = data.index(b'e', pos)
            raw = data[pos+1:end]
            if not re.fullmatch(rb'-?(0|[1-9][0-9]*)', raw) or len(raw) > 20:
                raise ValueError('Invalid torrent integer')
            return int(raw), end + 1
        if marker in (b'l', b'd'):
            result = [] if marker == b'l' else {}
            pos += 1
            while data[pos:pos+1] != b'e':
                value, pos = parse(pos, depth+1)
                if marker == b'l':
                    result.append(value)
                else:
                    if not isinstance(value, bytes) or value in result:
                        raise ValueError('Invalid torrent dictionary')
                    start = pos
                    child, pos = parse(pos, depth+1)
                    result[value] = child
                    if depth == 0 and value == b'info':
                        info_slice = data[start:pos]
            return result, pos + 1
        end = data.index(b':', pos)
        raw = data[pos:end]
        if not re.fullmatch(rb'(0|[1-9][0-9]*)', raw) or len(raw) > 10:
            raise ValueError('Invalid torrent string')
        size = int(raw)
        if end + 1 + size > len(data):
            raise ValueError('Truncated torrent string')
        return data[end+1:end+1+size], end+1+size

    try:
        root, end = parse(0)
        info = root[b'info']
        if end != len(data) or not isinstance(info, dict) or info_slice is None:
            raise ValueError('Invalid torrent structure')
        name = info.get(b'name.utf-8', info[b'name']).decode('utf-8')
        if len(safe_parts(name)) != 1:
            raise ValueError('Invalid torrent root')
        files = []
        if b'files' in info:
            for entry in info[b'files']:
                parts = entry.get(b'path.utf-8', entry[b'path'])
                decoded = [p.decode('utf-8') for p in parts]
                for part in decoded:
                    if len(safe_parts(part)) != 1:
                        raise ValueError('Invalid torrent path component')
                path = '/'.join(decoded)
                safe_parts(path)
                length = entry[b'length']
                if type(length) is not int or length < 0:
                    raise ValueError('Invalid torrent file size')
                files.append((path, length))
        else:
            files = [(name, info[b'length'])]
        total = sum(length for _, length in files)
        if total <= 0 or total > 100 * 1024**4 or len({p.casefold() for p, _ in files}) != len(files):
            raise ValueError('Invalid torrent size or duplicate paths')
        piece_length = info[b'piece length']
        pieces = info[b'pieces']
        if type(piece_length) is not int or piece_length <= 0 or not isinstance(pieces, bytes):
            raise ValueError('Invalid torrent piece metadata')
        if len(pieces) != math.ceil(total / piece_length) * 20:
            raise ValueError('Torrent piece count does not match size')
        return {'name': name, 'size': total, 'infohash': hashlib.sha1(info_slice).hexdigest(),
                'file_count': len(files), 'paths': [p for p, _ in files]}
    except (KeyError, IndexError, TypeError, UnicodeError) as exc:
        raise ValueError('Malformed torrent') from exc


def kdm_metadata(data):
    if len(data) > MAX_XML:
        raise ValueError('KDM XML too large')
    root = ET.fromstring(data)
    if root.tag != '{http://www.smpte-ra.org/schemas/430-3/2006/ETM}DCinemaSecurityMessage':
        raise ValueError('XML is not a supported KDM')
    values = {e.tag.split('}')[-1]: e.text for e in root.iter()}
    fields = ('ContentTitleText', 'CompositionPlaylistId', 'ContentKeysNotValidBefore', 'ContentKeysNotValidAfter')
    if not all(values.get(f) for f in fields):
        raise ValueError('KDM is missing required metadata')
    from datetime import datetime
    start, end = [datetime.fromisoformat(values[f].replace('Z', '+00:00')) for f in fields[2:]]
    if start.tzinfo is None or end.tzinfo is None or start >= end:
        raise ValueError('Invalid KDM validity interval')
    return {f: values[f] for f in fields}


def _bounded_run(command, limit, timeout=30):
    process = subprocess.Popen(command, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
                               stdin=subprocess.DEVNULL)
    output = []
    errors = []

    def read():
        try:
            output.append(process.stdout.read(limit + 1))
        except Exception as exc:
            errors.append(exc)

    reader = threading.Thread(target=read, daemon=True)
    reader.start()
    reader.join(timeout)
    if reader.is_alive() or (output and len(output[0]) > limit):
        process.kill()
        process.wait()
        reader.join()
        process.stdout.close()
        raise ValueError('Archive command exceeded limits')
    try:
        code = process.wait(timeout=5)
    except subprocess.TimeoutExpired:
        process.kill()
        process.wait()
        raise ValueError('Archive command timed out')
    finally:
        process.stdout.close()
    if errors or code or not output:
        raise ValueError('Cannot read archive; it may be damaged or encrypted')
    return output[0]


def archive_kdms(data, filename, seven_zip=None):
    if len(data) > MAX_ATTACHMENT:
        raise ValueError('Archive attachment too large')
    suffix = PurePosixPath(filename.replace('\\', '/')).suffix.lower()
    members = []
    if zipfile.is_zipfile(io.BytesIO(data)):
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            entries = archive.infolist()
            if len(entries) > MAX_MEMBERS:
                raise ValueError('Too many archive members')
            total = 0
            for entry in entries:
                safe_parts(entry.filename.rstrip('/') if entry.is_dir() else entry.filename)
                if stat.S_ISLNK(entry.external_attr >> 16) or entry.flag_bits & 1:
                    raise ValueError('Links and encrypted archive members are not allowed')
                if entry.is_dir() or not entry.filename.lower().endswith(('.xml', '.kdm')):
                    continue
                total += entry.file_size
                if entry.file_size > MAX_XML or total > MAX_ARCHIVE_XML:
                    raise ValueError('Archive XML size limit exceeded')
                with archive.open(entry) as source:
                    content = source.read(MAX_XML + 1)
                members.append((entry.filename, content))
    elif suffix in ('.rar', '.7z'):
        if not (data.startswith(b'Rar!\x1a\x07') or data.startswith(b'7z\xbc\xaf\x27\x1c')):
            raise ValueError('Archive signature does not match its extension')
        executable = seven_zip or shutil.which('7z') or shutil.which('7zz')
        if not executable:
            raise ValueError('7-Zip is required to read RAR/7z archives')
        with tempfile.TemporaryDirectory() as folder:
            from pathlib import Path
            archive = Path(folder) / ('attachment' + suffix)
            archive.write_bytes(data)
            listing = _bounded_run([str(executable), 'l', '-slt', '-ba', '-sccUTF-8',
                                    '-p__no_password__', str(archive)], 256 * 1024).decode('utf-8-sig')
            entries = []
            for block in re.split(r'\r?\n\s*\r?\n', listing.strip()):
                record = dict(line.split(' = ', 1) for line in block.splitlines() if ' = ' in line)
                if 'Path' in record:
                    entries.append(record)
            if not entries or len(entries) > MAX_MEMBERS:
                raise ValueError('Invalid archive member list')
            total = 0
            for entry in entries:
                name = entry['Path']
                safe_parts(name.rstrip('/'))
                if (entry.get('Encrypted') == '+' or 'Symbolic Link' in entry or 'Hard Link' in entry
                        or 'Reparse' in entry):
                    raise ValueError('Encrypted or linked archive member')
                if entry.get('Folder') == '+' or not name.lower().endswith(('.xml', '.kdm')):
                    continue
                size = int(entry.get('Size', '-1'))
                total += size
                if size < 0 or size > MAX_XML or total > MAX_ARCHIVE_XML:
                    raise ValueError('Archive XML size limit exceeded')
                content = _bounded_run([str(executable), 'x', '-so', '-spd', '-y',
                                        '-p__no_password__', str(archive), name], MAX_XML)
                if len(content) != size:
                    raise ValueError('Archive member size mismatch')
                members.append((name, content))
    else:
        raise ValueError('Unsupported or invalid archive')
    if not members:
        raise ValueError('Archive contains no KDM XML')
    names = set()
    result = []
    for name, content in members:
        # Flatten only validated XML into an archive-specific destination directory.
        basename = safe_parts(name)[-1]
        if basename.casefold() in names:
            raise ValueError('Duplicate KDM filename inside archive')
        names.add(basename.casefold())
        result.append((basename, content, kdm_metadata(content)))
    return result
