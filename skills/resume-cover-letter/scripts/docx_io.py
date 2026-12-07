#!/usr/bin/env python3
"""Open a .docx with limits, before any script parses it.

A .docx is a ZIP archive of XML files, and an applicant's file might come from a third party.
Every script opens a .docx through open_docx(), which refuses:
- an XML parser (Expat) older than 2.7.2, which Python's XML documentation lists as open to
  the billion-laughs, quadratic-blowup, and large-token attacks;
- a member that unpacks to more than 20 MB, or an archive that unpacks to more than 100 MB;
- a member larger than 1 MB that unpacks to more than 100 times its packed size.

A refusal raises DocxRefused (a ValueError). Each script reports it as NOT RUN, which blocks the gate.
A member whose name contains "..", a backslash path, or an absolute path is refused before any script copies the archive.
"""
import os, re, zipfile

MAX_MEMBER_BYTES = 20 * 1024 * 1024
MAX_TOTAL_BYTES = 100 * 1024 * 1024
MAX_RATIO = 100
RATIO_FLOOR_BYTES = 1024 * 1024
MIN_EXPAT = (2, 7, 2)


class DocxRefused(ValueError):
    """The file was not opened; the message says why."""


def expat_version():
    """The Expat version as a tuple, or None when it cannot be read."""
    try:
        import pyexpat
        m = re.search(r'(\d+)\.(\d+)\.(\d+)', pyexpat.EXPAT_VERSION)
        return tuple(int(x) for x in m.groups()) if m else None
    except Exception:
        return None


def unsafe_member(filename):
    """True when a zip member name could be written outside the archive by an unsafe unzip tool."""
    raw = str(filename).replace('\\', '/')
    if raw.startswith('/') or re.match(r'^[A-Za-z]:/', raw):
        return True
    return any(part == '..' for part in raw.split('/'))


def open_docx(path):
    """Return a zipfile.ZipFile for path, or raise DocxRefused."""
    name = os.path.basename(str(path))
    version = expat_version()
    if version is not None and version < MIN_EXPAT:
        raise DocxRefused(f'this Python uses Expat {".".join(map(str, version))}; reading a .docx needs Expat '
                          f'{".".join(map(str, MIN_EXPAT))} or later (update Python).')
    try:
        archive = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, zipfile.LargeZipFile) as error:
        raise DocxRefused(f'{name} is not a readable .docx file ({error}).')
    total = 0
    for info in archive.infolist():
        if unsafe_member(info.filename):
            raise DocxRefused(f'{name}: the part "{info.filename}" is not a safe member name. The file was not opened.')
        total += info.file_size
        if info.file_size > MAX_MEMBER_BYTES:
            raise DocxRefused(f'{name}: the part "{info.filename}" unpacks to {info.file_size / 1048576:.0f} MB; '
                              f'the limit is {MAX_MEMBER_BYTES // 1048576} MB. The file was not opened.')
        if info.file_size > RATIO_FLOOR_BYTES and info.compress_size and \
                info.file_size / info.compress_size > MAX_RATIO:
            raise DocxRefused(f'{name}: the part "{info.filename}" unpacks to more than {MAX_RATIO} times its packed '
                              'size. The file was not opened.')
    if total > MAX_TOTAL_BYTES:
        raise DocxRefused(f'{name} unpacks to {total / 1048576:.0f} MB; the limit is '
                          f'{MAX_TOTAL_BYTES // 1048576} MB. The file was not opened.')
    return archive
