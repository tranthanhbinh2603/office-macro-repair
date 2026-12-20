from __future__ import annotations

import argparse
import concurrent.futures
import ctypes
import hashlib
import io
import multiprocessing
import os
import re
import shutil
import stat
import struct
import subprocess
import sys
import tempfile
import threading
import time
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Iterable
from dataclasses import dataclass, field
from typing import Any, cast
from urllib.parse import unquote

from defusedxml.common import DefusedXmlException
from defusedxml.ElementTree import fromstring as safe_fromstring

try:
    import olefile as _olefile
except Exception:
    _olefile = None
APP_NAME = "Office Macro Repair"
APP_VERSION = "1.5.9"
CT_DOCX = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
)
CT_DOCM = "application/vnd.ms-word.document.macroEnabled.main+xml"
CT_DOTX = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"
)
CT_DOTM = "application/vnd.ms-word.template.macroEnabledTemplate.main+xml"
CT_XLSM = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
CT_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
MACRO_MAIN_CT = {
    CT_DOCM,
    CT_DOTM,
    "application/vnd.ms-word.document.macroEnabledTemplate.main+xml",
}
TEMPLATE_MAIN_CT = {CT_DOTX, CT_DOTM}
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
DROP_REL_TYPES = (
    "vbaproject",
    "vbadata",
    "customui",
    "ui/extensibility",
    "attachedtemplate",
)
DROP_PART_PREFIX = (
    "word/vbaproject",
    "word/vbadata",
    "customui/",
    "_xmlsignatures/",
    "word/webextensions/",
    "xl/vbaproject",
    "xl/vbadata",
)
WARN_PART_PREFIX = ("word/embeddings/", "word/activex/")
OFFICE_EXT_IN = {".docx", ".docm", ".doc", ".xlsm", ".xls"}
WORD_EXT_OUT = ".docx"
EXCEL_EXT_OUT = ".xlsx"
QUARANTINE_NAME = "_quarantine_docx"


def _office_ext_of_name(name: str) -> str:
    low = name.lower()
    if low.endswith(".tmp"):
        stem = low[:-4]
        for ext in sorted(OFFICE_EXT_IN, key=len, reverse=True):
            if stem.endswith(ext):
                return ext
    return os.path.splitext(low)[1]


def _is_office_tmp_name(name: str) -> bool:
    low = name.lower()
    return low.endswith(".tmp") and _office_ext_of_name(name) in OFFICE_EXT_IN


RE_B64_BLOB = re.compile(b"[A-Za-z0-9+/]{65536,}={0,2}")
RE_M0YV_XML_PAYLOAD = re.compile(
    b"^\\s*<([A-Za-z][A-Za-z0-9_-]{0,15})>\\s*([A-Za-z0-9+/=\\r\\n\\t ]{65536,})\\s*</\\1>\\s*$"
)
RE_PCPP = re.compile(b"<pcpp\\b", re.IGNORECASE)
RE_CUSTOMUI_ONLOAD = re.compile(
    b"onLoad\\s*=\\s*(?:\\\"([^\\\"]+)\\\"|'([^']+)')", re.IGNORECASE
)
RE_DDE_FIELD = re.compile(
    b"(?:DDEAUTO|DDE|INCLUDETEXT|INCLUDEPICTURE)\\s", re.IGNORECASE
)
RE_ALTCHUNK = b"<w:altChunk"


def hp(p: os.PathLike | str) -> str:
    s = os.path.abspath(os.fspath(p))
    if os.name != "nt":
        return s
    s = os.path.normpath(s)
    if s.startswith("\\\\?\\"):
        return s
    if s.startswith("\\\\"):
        return "\\\\?\\UNC\\" + s[2:]
    if len(s) >= 240:
        return "\\\\?\\" + s
    return s


def ensure_writable(path: str) -> None:
    try:
        p = hp(path)
        if os.path.exists(p) and (not os.access(p, os.W_OK)):
            os.chmod(p, stat.S_IWRITE | stat.S_IREAD)
    except OSError:
        pass


def unique_path(path: str) -> str:
    if not os.path.exists(hp(path)):
        return path
    base, ext = os.path.splitext(path)
    for i in range(1, 1000):
        cand = f"{base} ({i}){ext}"
        if not os.path.exists(hp(cand)):
            return cand
    raise RuntimeError(f"không tìm được tên trống cho {path}")


class Log:
    def __init__(self, quiet: bool = False):
        self.quiet = quiet
        self.lines: list[str] = []
        self.lock = threading.Lock()

    def __call__(self, msg: str = "", level: str = "info") -> None:
        prefix = {
            "info": "",
            "ok": "[+] ",
            "warn": "[!] ",
            "err": "[x] ",
            "skip": "[-] ",
        }.get(level, "")
        line = f"{prefix}{msg}"
        with self.lock:
            self.lines.append(line)
            if not self.quiet:
                try:
                    print(line, flush=True)
                except Exception:
                    pass


def _read_part(zf: zipfile.ZipFile, name: str) -> bytes:
    return zf.read(name)


def _local_tag(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _is_m0yv_xml_blob(data: bytes) -> bool:
    body = data
    if body.startswith(b"\xef\xbb\xbf"):
        body = body[3:]
    body = body.rstrip(b"\x00\r\n\t ")
    if RE_M0YV_XML_PAYLOAD.match(body):
        return True
    return bool(RE_PCPP.search(body[:4096]) and len(body) >= 65536)


def _is_m0yv_customxml(name: str, data: bytes) -> bool:
    low = name.replace("\\", "/").lower()
    if not (low.startswith(("customxml/", "xl/customxml/"))):
        return False
    if not low.endswith(".xml"):
        return False
    return _is_m0yv_xml_blob(data)


def _ole_m0yv_payloads(path: str) -> list[str]:
    if _olefile is None:
        return []
    try:
        with open(hp(path), "rb") as f:
            data = f.read()
        ole = _olefile.OleFileIO(io.BytesIO(data))
    except Exception:
        return []
    parts: list[str] = []
    try:
        for entry in ole.listdir():
            if len(entry) < 2:
                continue
            if entry[0].lower() != "msodatastore" or entry[-1].lower() != "item":
                continue
            try:
                blob = ole.openstream(entry).read()
            except Exception:
                continue
            if _is_m0yv_xml_blob(blob):
                parts.append("/".join(entry))
    except Exception:
        pass
    finally:
        try:
            ole.close()
        except Exception:
            pass
    return parts


def _is_m0yv_customui(name: str, data: bytes, loader_names: Iterable[str]) -> bool:
    low = name.replace("\\", "/").lower()
    if not (low.startswith("customui/") and low.endswith(".xml")):
        return False
    if len(data) > 2048:
        return False
    m = RE_CUSTOMUI_ONLOAD.search(data)
    if not m:
        return False
    cb = (m.group(1) or m.group(2) or b"").decode("latin-1", "ignore")
    if cb.lower() in {n.lower() for n in loader_names}:
        return True
    if cb.lower() == "onribbonload":
        lowtxt = data.lower()
        has_children = any(
            tok in lowtxt
            for tok in (
                b"<tab",
                b"<ribbon",
                b"<group",
                b"<button",
                b"<menu",
                b"<splitbutton",
                b"<togglebutton",
                b"<combo",
                b"<drop",
            )
        )
        if not has_children and len(data) < 512:
            return True
    return False


def _ovba_decompress(data: bytes) -> bytes:
    if not data or data[0] != 1:
        raise ValueError("missing container signature")
    out = bytearray()
    pos = 1
    n = len(data)
    while pos < n:
        if pos + 2 > n:
            raise ValueError("truncated chunk header")
        chunk_start = pos
        hdr = data[pos] | data[pos + 1] << 8
        pos += 2
        size = (hdr & 4095) + 3
        sig = hdr >> 12 & 7
        flag = hdr >> 15 & 1
        if sig != 3:
            raise ValueError("bad chunk sig")
        end = min(n, chunk_start + size)
        if flag == 0:
            if size != 4098:
                raise ValueError("bad raw chunk size")
            out += data[pos : pos + 4096]
            pos += 4096
            continue
        if size > 4098:
            raise ValueError("chunk too big")
        chunk_out_start = len(out)
        while pos < end:
            fb = data[pos]
            pos += 1
            for bit in range(8):
                if pos >= end:
                    break
                if fb >> bit & 1:
                    if pos + 2 > end:
                        raise ValueError("truncated token")
                    tok = data[pos] | data[pos + 1] << 8
                    pos += 2
                    diff = len(out) - chunk_out_start
                    bit_count = max((diff - 1).bit_length() if diff > 1 else 0, 4)
                    length_mask = 65535 >> bit_count
                    length = (tok & length_mask) + 3
                    offset = ((tok & (65535 ^ length_mask)) >> 16 - bit_count) + 1
                    src = len(out) - offset
                    if offset == 0 or src < chunk_out_start:
                        raise ValueError("bad copy offset")
                    for k in range(length):
                        out.append(out[src + k])
                else:
                    out.append(data[pos])
                    pos += 1
        if len(out) - chunk_out_start > 4096:
            raise ValueError("chunk overflow")
    return bytes(out)


def _ovba_compress_chunk(chunk: bytes) -> bytes | None:
    n = len(chunk)
    payload = bytearray()
    pos = 0
    positions: dict = {}
    while pos < n:
        flag = 0
        toks = []
        for bit in range(8):
            if pos >= n:
                break
            if pos >= 3 and pos + 3 <= n:
                key = chunk[pos : pos + 3]
                cands = positions.get(key)
            else:
                cands = None
            best_len = 0
            best_off = 0
            if cands:
                diff = pos
                bit_count = max((diff - 1).bit_length() if diff > 1 else 0, 4)
                max_len = min((65535 >> bit_count) + 3, n - pos)
                max_off = min(pos, 1 << bit_count)
                for prev in reversed(cands[-64:]):
                    off = pos - prev
                    if off <= 0 or off > max_off:
                        continue
                    l = 3
                    while l < max_len and chunk[prev + l] == chunk[pos + l]:
                        l += 1
                    if l > best_len:
                        best_len = l
                        best_off = off
                        if best_len == max_len:
                            break
            if best_len >= 3:
                diff = pos
                bit_count = max((diff - 1).bit_length() if diff > 1 else 0, 4)
                token = best_off - 1 << 16 - bit_count | best_len - 3
                flag |= 1 << bit
                toks.append(struct.pack("<H", token))
                step = best_len
            else:
                toks.append(bytes([chunk[pos]]))
                step = 1
            for k in range(step):
                p = pos + k
                if p + 3 <= n:
                    key = chunk[p : p + 3]
                    lst = positions.setdefault(key, [])
                    lst.append(p)
                    if len(lst) > 256:
                        del lst[:128]
            pos += step
        payload.append(flag)
        for t in toks:
            payload += t
        if len(payload) + 2 > 4098:
            return None
    header = 45056 | len(payload) - 1
    return struct.pack("<H", header) + bytes(payload)


def _ovba_encode(source: bytes) -> bytes:
    out = bytearray(b"\x01")
    n = len(source)
    i = 0
    while i < n:
        chunk = source[i : i + 4096]
        enc = _ovba_compress_chunk(chunk)
        if enc is None:
            if len(chunk) != 4096:
                j = 0
                while j < len(chunk):
                    sub = chunk[j : j + 512]
                    enc2 = _ovba_compress_chunk(sub)
                    if enc2 is None:
                        raise ValueError("không nén được chunk VBA")
                    out += enc2
                    j += len(sub)
                i += len(chunk)
                continue
            enc = b"\xff?" + chunk
        out += enc
        i += len(chunk)
    return bytes(out)


def _ovba_encode_raw(source: bytes) -> bytes:
    pad = -len(source) % 4096
    src = source + b" " * pad
    out = bytearray(b"\x01")
    for i in range(0, len(src), 4096):
        out += b"\xff?" + src[i : i + 4096]
    return bytes(out)


def _dir_module_offsets(dir_bytes: bytes) -> dict:
    out = {}
    name_records = []
    start = 0
    while True:
        i = dir_bytes.find(b"\x19\x00", start)
        if i < 0 or i + 6 > len(dir_bytes):
            break
        start = i + 1
        size = struct.unpack_from("<I", dir_bytes, i + 2)[0]
        if not 1 <= size <= 128 or i + 6 + size > len(dir_bytes):
            continue
        raw_name = dir_bytes[i + 6 : i + 6 + size]
        if not all(32 <= b < 127 for b in raw_name):
            continue
        name_records.append((i, i + 6 + size, raw_name.decode("latin-1").lower()))
    pat = b"1\x00\x04\x00\x00\x00"
    for idx, (_rec_i, data_end, name) in enumerate(name_records):
        limit = (
            name_records[idx + 1][0] if idx + 1 < len(name_records) else len(dir_bytes)
        )
        p = dir_bytes.find(pat, data_end, limit)
        if p < 0:
            continue
        if p + 10 <= len(dir_bytes):
            out[name] = (p + 6, struct.unpack_from("<I", dir_bytes, p + 6)[0])
    return out


def _find_module_source_ex(stream: bytes):
    n = len(stream)
    exact = []
    loose = []
    start = 0
    while True:
        off = stream.find(b"\x01", start)
        if off < 0 or off + 3 > n:
            break
        start = off + 1
        pos = off + 1
        ends = []
        while pos + 2 <= n:
            hdr = stream[pos] | stream[pos + 1] << 8
            if hdr >> 12 & 7 != 3:
                break
            size = (hdr & 4095) + 3
            if size < 3 or size > 4098 or (hdr >> 15 & 1 == 0 and size != 4098):
                break
            if pos + size > n:
                break
            pos += size
            ends.append(pos)
        if not ends:
            continue
        if pos == n:
            exact.append((off, n))
        else:
            loose.append((off, ends[-1]))
    for off, end in exact + loose:
        try:
            dec = _ovba_decompress(stream[off:end])
        except Exception:
            continue
        head = dec[:200]
        if any(
            m in head
            for m in (
                b"Attribute VB_Name",
                b"Option ",
                b"Sub ",
                b"Function ",
                b"Private ",
                b"Public ",
            )
        ):
            return off, dec, end
    return None, None, None


def _find_module_source(stream: bytes):
    off, src, _end = _find_module_source_ex(stream)
    return off, src


PROC_START_RE = re.compile(
    b"^\\s*(?:(?:Public|Private|Friend)\\s+)?(?:Static\\s+)?(?:Sub|Function|Property\\s+(?:Get|Let|Set))\\s+([A-Za-z_][A-Za-z0-9_]*)\\b",
    re.IGNORECASE,
)
PROC_END_RE = re.compile(b"^\\s*End\\s+(?:Sub|Function|Property)\\b", re.IGNORECASE)
M0YV_COMMENT_RE = re.compile(
    b"(?:hej amiko|detektosignaturon|FuckIndustry|PE-infektilo|makroviruso|DILDO|29A|vi pensas, ke vi devas|car gi degeneris|kie dosierinfektilo|sufoki)",
    re.IGNORECASE,
)
M0YV_API_RE = re.compile(
    b"\\b(?:VirtualAlloc|VirtualProtect|RtlMoveMemory|CreateThread|WaitForSingleObject)\\b"
)
M0YV_CONST_RE = re.compile(
    b"^\\s*(?:Public\\s+|Private\\s+)?Const\\s+(?:MEM_COMMIT|MEM_RESERVE|PAGE_READWRITE|PAGE_EXECUTE_READ|PAGE_EXECUTE_READWRITE)\\b",
    re.IGNORECASE,
)
M0YV_RIBBON_RE = re.compile(
    b"^\\s*(?:Public|Private|Dim)\\s+ribbon\\s+As\\s+IRibbonUI\\b", re.IGNORECASE
)


def _clean_vba_module_source(
    src: bytes, extra_loader_names: Iterable[str] = ()
) -> tuple[bytes, list[str]]:
    lines = src.splitlines(keepends=True)

    def content(ln: bytes) -> bytes:
        return ln.rstrip(b"\r\n")

    procs = []
    i = 0
    while i < len(lines):
        m = PROC_START_RE.match(content(lines[i]))
        if m:
            name = m.group(1).decode("latin-1")
            j = i + 1
            depth = 0
            while j < len(lines):
                c = content(lines[j])
                if PROC_START_RE.match(c):
                    depth += 1
                elif PROC_END_RE.match(c):
                    if depth == 0:
                        break
                    depth -= 1
                j += 1
            if j < len(lines):
                procs.append((i, j, name))
                i = j + 1
                continue
        i += 1
    loader_ranges = []
    loader_names = []
    for a, b, name in procs:
        body = b"".join(lines[a : b + 1])
        if (b"CustomXMLParts" in body or b"CustomXMLPart" in body) and (
            b"VirtualAlloc" in body
            or b"RtlMoveMemory" in body
            or b"CreateThread" in body
            or (b"MSXML2.DOMDocument" in body)
            or (b"bin.base64" in body)
        ):
            loader_ranges.append((a, b))
            loader_names.append(name)
    marked = [False] * len(lines)
    any_marker = False
    for a, b in loader_ranges:
        for k in range(a, b + 1):
            marked[k] = True
        any_marker = True
    k = 0
    while k < len(lines):
        c = content(lines[k])
        if re.match(b"^\\s*#If\\s+Win64\\b", c, re.IGNORECASE):
            depth = 1
            j = k + 1
            while j < len(lines):
                cj = content(lines[j])
                if re.match(b"^\\s*#If\\b", cj, re.IGNORECASE):
                    depth += 1
                elif re.match(b"^\\s*#End\\s+If\\b", cj, re.IGNORECASE):
                    depth -= 1
                    if depth == 0:
                        break
                j += 1
            if j < len(lines):
                block = b"".join(lines[k : j + 1])
                if (
                    b'Lib "kernel32"' in block
                    and M0YV_API_RE.search(block)
                    and (b"Declare" in block)
                ):
                    for t in range(k, j + 1):
                        marked[t] = True
                    any_marker = True
                k = j + 1
                continue
        k += 1
    for idx, ln in enumerate(lines):
        c = content(ln)
        if M0YV_CONST_RE.match(c) or M0YV_RIBBON_RE.match(c):
            marked[idx] = True
            any_marker = True
    idx = 0
    while idx < len(lines):
        if content(lines[idx]).lstrip().startswith(b"'"):
            j = idx
            while j < len(lines) and content(lines[j]).lstrip().startswith(b"'"):
                j += 1
            if any(M0YV_COMMENT_RE.search(content(lines[t])) for t in range(idx, j)):
                for t in range(idx, j):
                    marked[t] = True
                any_marker = True
            idx = j
        else:
            idx += 1
    all_names = []
    for n in list(loader_names) + list(extra_loader_names):
        if n and n not in all_names:
            all_names.append(n)
    if not any_marker and (not all_names):
        return src, []
    kept = (
        [ln for idx, ln in enumerate(lines) if not marked[idx]]
        if any_marker
        else list(lines)
    )

    def is_call_line(line_bytes: bytes) -> bool:
        s = line_bytes.strip()
        for name in all_names:
            nb = re.escape(name.encode("latin-1"))
            if re.match(b"^(?:Call\\s+)?" + nb + b"\\s*(?:\\(\\))?$", s, re.IGNORECASE):
                return True
        return False

    kept2 = []
    for ln in kept:
        c = content(ln)
        if is_call_line(c):
            continue
        kept2.append(ln)
    return b"".join(kept2), loader_names


def _has_genuine_vba_code(src: bytes) -> bool:
    for ln in src.splitlines():
        s = ln.strip()
        if not s:
            continue
        if s.startswith(b"Attribute "):
            continue
        if re.match(b"^Option\\s+\\w+", s, re.IGNORECASE):
            continue
        if s.startswith(b"'"):
            continue
        if re.match(b"^Rem\\b", s, re.IGNORECASE):
            continue
        return True
    return False


def _read_cfb_streams(vba_bytes: bytes):
    if _olefile is None:
        raise RuntimeError("thiếu thư viện olefile")
    ole = _olefile.OleFileIO(io.BytesIO(vba_bytes))
    streams = {}
    for entry in ole.listdir(streams=True, storages=False):
        streams[tuple(entry)] = ole.openstream(entry).read()
    storages = {()}
    for entry in ole.listdir(streams=False, storages=True):
        storages.add(tuple(entry))
    return streams, storages


def _rebuild_cfb(streams: dict, storages: set) -> bytes:
    if os.name != "nt":
        raise RuntimeError("không dựng được CFB ngoài Windows")
    from ctypes import wintypes

    ole32 = ctypes.windll.ole32
    try:
        ole32.CoInitialize(None)
    except Exception:
        pass
    hr_t = ctypes.c_long
    ole32.StgCreateDocfile.argtypes = [
        wintypes.LPCWSTR,
        wintypes.DWORD,
        wintypes.DWORD,
        ctypes.POINTER(ctypes.c_void_p),
    ]
    ole32.StgCreateDocfile.restype = hr_t
    stgm = 4096 | 2 | 16

    def vcall(obj, idx, restype, argtypes, *args):
        vtbl = ctypes.cast(
            ctypes.cast(obj, ctypes.POINTER(ctypes.c_void_p))[0],
            ctypes.POINTER(ctypes.c_void_p),
        )
        fn = ctypes.WINFUNCTYPE(restype, ctypes.c_void_p, *argtypes)(vtbl[idx])
        return fn(obj, *args)

    fd, tmp = tempfile.mkstemp(prefix=".docr_cfb_", suffix=".bin")
    os.close(fd)
    os.unlink(tmp)
    root = None
    created = {}
    try:
        root = ctypes.c_void_p()
        hr = ole32.StgCreateDocfile(tmp, stgm, 0, ctypes.byref(root))
        if hr < 0:
            raise OSError("StgCreateDocfile lỗi %#x" % (hr & 4294967295))
        created[()] = root
        for sp in sorted(storages, key=len):
            if not sp:
                continue
            parent = created[sp[:-1]]
            child = ctypes.c_void_p()
            hr = vcall(
                parent,
                5,
                hr_t,
                [
                    wintypes.LPCWSTR,
                    wintypes.DWORD,
                    wintypes.DWORD,
                    wintypes.DWORD,
                    ctypes.POINTER(ctypes.c_void_p),
                ],
                sp[-1],
                stgm,
                0,
                0,
                ctypes.byref(child),
            )
            if hr < 0:
                raise OSError("CreateStorage lỗi %#x" % (hr & 4294967295))
            created[sp] = child
        for path, data in streams.items():
            parent = created[path[:-1]]
            stm = ctypes.c_void_p()
            hr = vcall(
                parent,
                3,
                hr_t,
                [
                    wintypes.LPCWSTR,
                    wintypes.DWORD,
                    wintypes.DWORD,
                    wintypes.DWORD,
                    ctypes.POINTER(ctypes.c_void_p),
                ],
                path[-1],
                stgm,
                0,
                0,
                ctypes.byref(stm),
            )
            if hr < 0:
                raise OSError("CreateStream lỗi %#x" % (hr & 4294967295))
            try:
                if data:
                    buf = ctypes.create_string_buffer(data, len(data))
                    written = wintypes.ULONG(0)
                    hr = vcall(
                        stm,
                        4,
                        hr_t,
                        [
                            ctypes.c_void_p,
                            wintypes.ULONG,
                            ctypes.POINTER(wintypes.ULONG),
                        ],
                        buf,
                        len(data),
                        ctypes.byref(written),
                    )
                    if hr < 0 or written.value != len(data):
                        raise OSError("Write stream lỗi %#x" % (hr & 4294967295))
            finally:
                vcall(stm, 2, wintypes.ULONG, [])
        for sp, ptr in reversed(list(created.items())):
            hr = vcall(ptr, 9, hr_t, [wintypes.DWORD], 0)
            if hr < 0:
                raise OSError("Commit storage lỗi %#x" % (hr & 4294967295))
            vcall(ptr, 2, wintypes.ULONG, [])
            created.pop(sp, None)
        root = None
        with open(tmp, "rb") as f:
            return f.read()
    finally:
        for ptr in list(created.values()):
            try:
                vcall(ptr, 2, wintypes.ULONG, [])
            except Exception:
                pass
        try:
            if os.path.exists(tmp):
                os.unlink(tmp)
        except OSError:
            pass


def _analyze_vba_project(vba_bytes: bytes) -> dict:
    info: dict[str, Any] = {
        "ok": False,
        "error": None,
        "m0yv": False,
        "legit": False,
        "changed": False,
        "clean": None,
        "loader_names": [],
        "modules": [],
    }
    if _olefile is None:
        info["error"] = "thiếu olefile"
        return info
    try:
        streams, storages = _read_cfb_streams(vba_bytes)
    except Exception as e:
        info["error"] = "không đọc được vbaProject.bin: %s" % e
        return info
    info["ok"] = True
    module_paths = []
    for path in streams:
        if len(path) == 2 and path[0].lower() == "vba":
            nm = path[1]
            if nm.lower() in ("_vba_project", "dir") or nm.lower().startswith("__srp_"):
                continue
            module_paths.append(path)
    parsed = []
    unparsed_m0yv_modules: list[str] = []
    stream_trailing = []
    loader_union: list[str] = []
    for path in module_paths:
        off, src, end = _find_module_source_ex(streams[path])
        if src is None:
            raw_mod = streams[path]
            if any(
                tok in raw_mod
                for tok in (
                    b"VirtualAlloc",
                    b"RtlMoveMemory",
                    b"CreateThread",
                    b"CustomXMLParts",
                    b"MSXML2",
                )
            ):
                unparsed_m0yv_modules.append(path[1])
            continue
        if end is not None and end < len(streams[path]):
            stream_trailing.append(path)
        cleaned, names = _clean_vba_module_source(src)
        for n in names:
            if n not in loader_union:
                loader_union.append(n)
        parsed.append((path, off, src, cleaned))
    modules = []
    any_m0yv = False
    any_legit = False
    new_streams = {}
    for path, _off, src, _cleaned1 in parsed:
        cleaned, names = _clean_vba_module_source(src, loader_union)
        changed = cleaned != src
        if changed or names:
            any_m0yv = True
        genuine = _has_genuine_vba_code(cleaned)
        if genuine:
            any_legit = True
        modules.append(
            {
                "name": path[1],
                "changed": changed,
                "genuine": genuine,
                "has_loader": bool(names),
                "stream_trailing": path in stream_trailing,
            }
        )
        if changed or path in stream_trailing:
            new_streams[path] = _ovba_encode(cleaned)
    if unparsed_m0yv_modules:
        any_m0yv = True
        info["error"] = (
            "module VBA chỉ có p-code không có source nên không làm sạch được: "
            + ", ".join(unparsed_m0yv_modules)
        )
    info["m0yv"] = any_m0yv
    info["legit"] = any_legit
    info["changed"] = any(new_streams)
    info["modules"] = modules
    info["loader_names"] = loader_union
    trailing = False
    if len(vba_bytes) >= 32:
        sector_shift = struct.unpack_from("<H", vba_bytes, 30)[0]
        if sector_shift in (9, 12):
            trailing = len(vba_bytes) % (1 << sector_shift) != 0
    if any_legit and (new_streams or trailing) and (not unparsed_m0yv_modules):
        try:
            streams2 = dict(streams)
            if new_streams:
                dir_path = next(
                    (
                        p
                        for p in streams
                        if len(p) == 2
                        and p[0].lower() == "vba"
                        and (p[1].lower() == "dir")
                    ),
                    None,
                )
                if dir_path is None:
                    raise RuntimeError("không thấy stream VBA/dir")
                dir_dec = _ovba_decompress(streams[dir_path])
                offs = _dir_module_offsets(dir_dec)
                for path in new_streams:
                    mname = path[1].lower()
                    if mname not in offs:
                        raise RuntimeError(
                            f"không thấy MODULEOFFSET của module {path[1]} trong dir"
                        )
                    pos, _old = offs[mname]
                    dir_dec = dir_dec[:pos] + struct.pack("<I", 0) + dir_dec[pos + 4 :]
                streams2.update(new_streams)
                streams2[dir_path] = _ovba_encode(dir_dec)
            info["clean"] = _rebuild_cfb(streams2, storages)
        except Exception as e:
            info["error"] = "không dựng lại được vbaProject.bin: %s" % e
    return info


def _main_part_ct(ct_xml: bytes, part_name: str = "word/document.xml") -> str | None:
    try:
        root = safe_fromstring(ct_xml)
    except ET.ParseError, DefusedXmlException:
        return None
    want = part_name.lstrip("/").lower()
    for el in root:
        if _local_tag(el.tag) == "Override":
            pn = (el.get("PartName") or "").lstrip("/").lower()
            if pn == want:
                return el.get("ContentType")
    return None


def _is_ole(data: bytes) -> bool:
    return data[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def _ole_kind(data: bytes) -> str:
    if b"EncryptedPackage" in data[:8192] + data[-8192:]:
        return "encrypted"
    return "ole"


def _classify_embedded_part(_name: str, data: bytes) -> tuple[bool, str]:
    if _is_ole(data):
        if _olefile is None:
            return False, "OLE"
        try:
            ole = _olefile.OleFileIO(io.BytesIO(data))
            try:
                entries = ole.listdir(streams=True, storages=True)
                for e in entries:
                    joined = "/".join(x.lower() for x in e)
                    if "vba" in joined or "macro" in joined:
                        return False, "OLE có thành phần VBA/macro"
                cls = ""
                for e in entries:
                    if e and e[-1].lower() == "\x01compobj":
                        raw = ole.openstream(e).read()
                        cls = " ".join(
                            m.decode("latin-1", "replace")
                            for m in re.findall(b"[ -~]{3,}", raw)
                        )
                        break
                low_cls = cls.lower()
                if "equation" in low_cls or "mathtype" in low_cls:
                    return True, "equation"
                if "pbrush" in low_cls or "bitmap image" in low_cls:
                    return True, "paint"
                if (
                    not low_cls
                    or "package" in low_cls
                    or "word.document" in low_cls
                    or ("excel.sheet" in low_cls)
                ):
                    return False, "OLE " + (cls[:70] or "không rõ lớp")
                return False, "OLE " + cls[:70]
            finally:
                ole.close()
        except Exception:
            return False, "OLE không đọc được"
    if data[:4] == b"PK\x03\x04":
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as zf:
                names = zf.namelist()
                for n in names:
                    ln = n.lower()
                    if any(
                        k in ln
                        for k in (
                            "vbaproject",
                            "vbadata",
                            "customui",
                            "webextension",
                            "activex",
                            "externallink",
                        )
                    ):
                        return False, f"OOXML nhúng có {n}"
                    if (
                        ln.startswith(("customxml/", "xl/customxml/"))
                        and ln.endswith(".xml")
                        and _is_m0yv_customxml(n, zf.read(n))
                    ):
                        return False, f"OOXML nhúng có payload m0yv ({n})"
                ct_name = next(
                    (n for n in names if n.lower() == "[content_types].xml"), None
                )
                if ct_name:
                    ct = zf.read(ct_name).lower()
                    if b"macroenabled" in ct or b"vbaproject" in ct:
                        return False, "OOXML nhúng khai báo macroEnabled"
                return True, "OOXML nhúng"
        except Exception:
            return False, "ZIP nhúng hỏng"
    if data[:4] == b"%PDF":
        return False, "PDF nhúng"
    if data[:2] == b"BM" or data[:8] == b"\x89PNG\r\n\x1a\n" or data[:2] == b"\xff\xd8":
        return True, "ảnh nhúng"
    return False, "part nhúng không nhận dạng"


@dataclass
class Finding:
    path: str
    kind: str
    reasons: list[str] = field(default_factory=list)
    ext: str = ""
    family: str = "word"
    main_part: str = "word/document.xml"
    main_ct: str | None = None
    m0yv: bool = False
    legit_vba: bool = False
    payload_parts: list[str] = field(default_factory=list)
    customui_parts: list[str] = field(default_factory=list)
    loader_names: list[str] = field(default_factory=list)


def inspect(path: str) -> Finding:
    ext = os.path.splitext(path)[1].lower()
    eff_ext = _office_ext_of_name(os.path.basename(path))
    try:
        with open(hp(path), "rb") as f:
            head = f.read(8)
    except OSError as e:
        if isinstance(e, FileNotFoundError) or getattr(e, "winerror", None) in (2, 3):
            return Finding(path, "missing", [f"đã biến mất: {e}"], ext)
        return Finding(path, "broken", [f"không đọc được: {e}"], ext)
    if not head:
        return Finding(path, "empty", ["file rỗng 0 byte"], ext)
    if head.startswith(b"{\\rtf"):
        fam = "excel" if eff_ext == ".xls" else "word"
        main = "xl/workbook.xml" if fam == "excel" else "word/document.xml"
        return Finding(path, "legacy", ["RTF"], ext, fam, main)
    if _is_ole(head):
        with open(hp(path), "rb") as f:
            data = f.read(16384)
        if _ole_kind(data) == "encrypted":
            return Finding(path, "encrypted", ["OLE/CFB mã hoá bằng mật khẩu"], ext)
        ole_payloads = _ole_m0yv_payloads(path) if eff_ext in (".doc", ".xls") else []
        if eff_ext == ".xls":
            ole_reasons = [
                ".xls nhị phân (OLE/CFB) -> convert qua Excel, macro bị disable"
            ]
            if ole_payloads:
                ole_reasons.append(
                    "OLE MsoDataStore payload m0yv: " + ", ".join(ole_payloads)
                )
            return Finding(
                path,
                "legacy",
                ole_reasons,
                ext,
                "excel",
                "xl/workbook.xml",
                None,
                bool(ole_payloads),
                False,
                ole_payloads,
            )
        ole_reasons = [".doc nhị phân (OLE/CFB) -> convert qua Word, macro bị disable"]
        if ole_payloads:
            ole_reasons.append(
                "OLE MsoDataStore payload m0yv: " + ", ".join(ole_payloads)
            )
        return Finding(
            path,
            "legacy",
            ole_reasons,
            ext,
            "word",
            "word/document.xml",
            None,
            bool(ole_payloads),
            False,
            ole_payloads,
        )
    if head[:4] != b"PK\x03\x04":
        if eff_ext == ".xls":
            return Finding(
                path,
                "legacy",
                [
                    ".xls định dạng cũ (không phải OLE/OOXML) -> convert qua Excel, macro bị disable"
                ],
                ext,
                "excel",
                "xl/workbook.xml",
            )
        return Finding(path, "broken", ["không phải ZIP/OOXML"], ext)
    try:
        with zipfile.ZipFile(hp(path)) as zf:
            names = zf.namelist()
            low_map: dict[str, str] = {}
            for n in names:
                low_map.setdefault(n.lower(), n)
            if "word/document.xml" in low_map:
                family = "word"
                main_part = "word/document.xml"
            elif "xl/workbook.xml" in low_map:
                family = "excel"
                main_part = "xl/workbook.xml"
            else:
                stub_reasons = ["ZIP nhưng không có word/document.xml"]
                if any(n.lower().startswith("drs/") for n in names):
                    stub_reasons = [
                        "file rỗng: chỉ có part drs/ (Office down-rev drawing stub), không có word/document.xml — nội dung không tồn tại trong file"
                    ]
                elif any(
                    n.lower() in ("[content_types].xml", "_rels/.rels") for n in names
                ):
                    stub_reasons = [
                        "package không có main document part (file bị cắt/đóng gói sai)"
                    ]
                return Finding(path, "stub", stub_reasons, ext)
            ct_name = low_map.get("[content_types].xml")
            ct = zf.read(ct_name) if ct_name else b""
            main_ct = _main_part_ct(ct, main_part)
            reasons: list[str] = []
            kind = "clean"
            m0yv = False
            legit = False
            payload_parts: list[str] = []
            customui_parts: list[str] = []
            loader_names: list[str] = []

            def add_reason(s: str) -> None:
                if s not in reasons:
                    reasons.append(s)

            vba_name = low_map.get("word/vbaproject.bin") or low_map.get(
                "xl/vbaproject.bin"
            )
            has_vba = bool(vba_name)
            if vba_name:
                add_reason(f"có {vba_name}")
                if _olefile is None:
                    return Finding(
                        path,
                        "broken",
                        [
                            f"có {vba_name} nhưng thiếu thư viện olefile (pip install olefile) — không phân tích được VBA"
                        ],
                        ext,
                    )
                try:
                    vinfo = _analyze_vba_project(zf.read(vba_name))
                except Exception as e:
                    vinfo = {"ok": False, "error": str(e)}
                if vinfo.get("ok"):
                    legit = bool(vinfo.get("legit"))
                    loader_names = list(vinfo.get("loader_names") or [])
                    if vinfo.get("m0yv"):
                        m0yv = True
                        add_reason("VBA bị chèn code m0yv (loader/khai báo độc hại)")
                    if legit:
                        add_reason("có VBA thật (module còn code sau khi bỏ m0yv)")
            for n in names:
                low = n.lower()
                if low.startswith(("customxml/", "xl/customxml/")) and low.endswith(
                    ".xml"
                ):
                    blob = zf.read(n)
                    if _is_m0yv_customxml(n, blob):
                        payload_parts.append(n)
                        m0yv = True
                        add_reason(f"customXml payload m0yv: {n} ({len(blob)} B)")
                elif low.startswith("customui/") and low.endswith(".xml"):
                    blob = zf.read(n)
                    if _is_m0yv_customui(n, blob, loader_names):
                        customui_parts.append(n)
                        m0yv = True
                        add_reason(f"customUI m0yv: {n}")
            if family == "word":
                genuine_docm = (
                    ext == ".docm"
                    and main_ct in MACRO_MAIN_CT
                    and has_vba
                    and legit
                    and (not m0yv)
                    and (not payload_parts)
                    and (not customui_parts)
                )
                if genuine_docm:
                    kind = "clean"
                    add_reason(
                        "docm có VBA thật, không thấy dấu hiệu m0yv — giữ nguyên"
                    )
                else:
                    if main_ct in MACRO_MAIN_CT:
                        add_reason(
                            f"main part = {str(main_ct).rsplit('/', 1)[-1]} (docm)"
                        )
                        kind = "macro"
                    if any(n.lower().startswith("customui/") for n in names):
                        add_reason("có customUI (ribbon callback onLoad)")
                        kind = "macro"
                    if has_vba:
                        kind = "macro"
                    if m0yv or payload_parts or customui_parts:
                        kind = "macro"
                    if kind == "clean" and main_ct in TEMPLATE_MAIN_CT:
                        kind = "template"
                        add_reason("main part là template")
                    if (
                        kind == "clean"
                        and ext != WORD_EXT_OUT
                        and not _is_office_tmp_name(os.path.basename(path))
                    ):
                        kind = "template"
                        add_reason(f"đuôi {ext} -> cần .docx")
                    if kind != "clean" and (not reasons):
                        add_reason("cần chuẩn hoá sang docx")
            elif eff_ext == ".xls":
                if m0yv or payload_parts or customui_parts:
                    kind = "macro"
                    add_reason("xls thực chất là OOXML có dấu hiệu m0yv — cần xử lý")
                elif main_ct == CT_XLSM or has_vba:
                    kind = "macro"
                    add_reason(
                        "xls thực chất là OOXML macro-enabled — dựng lại an toàn"
                    )
                else:
                    kind = "template"
                    add_reason("xls thực chất là package OOXML (xlsx) — đổi đuôi .xlsx")
            elif m0yv or payload_parts or customui_parts:
                kind = "macro"
                add_reason("cần xử lý m0yv")
            elif main_ct == CT_XLSM or has_vba:
                kind = "clean"
                add_reason("xlsm không có dấu hiệu m0yv — giữ nguyên")
            else:
                kind = "clean"
            return Finding(
                path,
                kind,
                reasons,
                ext,
                family,
                main_part,
                main_ct,
                m0yv,
                legit,
                payload_parts,
                customui_parts,
                loader_names,
            )
    except zipfile.BadZipFile as e:
        return Finding(path, "broken", [f"zip hỏng: {e}"], ext)
    except OSError as e:
        return Finding(path, "broken", [f"lỗi đọc: {e}"], ext)


@dataclass
class BuildStats:
    dropped: list[str] = field(default_factory=list)
    patched: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


def _fix_content_types(
    ct_xml: bytes,
    dropped_low: set,
    stats: BuildStats,
    existing_low: set | None = None,
    *,
    _family: str = "word",
    main_part: str = "word/document.xml",
    keep_vba: bool = False,
    target_main_ct: str = CT_DOCX,
    vba_part: str | None = None,
) -> bytes:
    ET.register_namespace("", CT_NS)
    try:
        root = safe_fromstring(ct_xml)
    except (ET.ParseError, DefusedXmlException) as e:
        raise ValueError(f"[Content_Types].xml hỏng: {e}") from e
    main_low = main_part.lstrip("/").lower()
    vba_low = (vba_part or "").lstrip("/").lower()
    main_found = False
    vba_default = False
    vba_override = False
    for el in list(root):
        tag = _local_tag(el.tag)
        if tag == "Override":
            part = (el.get("PartName") or "").lstrip("/")
            lowpart = part.lower()
            ctype = el.get("ContentType") or ""
            if lowpart in dropped_low:
                root.remove(el)
                continue
            if not keep_vba and (
                ctype == "application/vnd.ms-office.vbaProject"
                or ctype.startswith("application/vnd.ms-office.vba")
            ):
                root.remove(el)
                stats.dropped.append(f"Override {part} (vbaProject)")
                continue
            if lowpart == main_low:
                main_found = True
                if ctype != target_main_ct:
                    el.set("ContentType", target_main_ct)
                    stats.patched.append(
                        f"ContentType {part}: {ctype.rsplit('/', 1)[-1]} -> {target_main_ct.rsplit('/', 1)[-1]}"
                    )
                continue
            if (
                keep_vba
                and vba_low
                and (lowpart == vba_low)
                and ctype == "application/vnd.ms-office.vbaProject"
            ):
                vba_override = True
            if existing_low is not None and lowpart and (lowpart not in existing_low):
                root.remove(el)
                stats.dropped.append(f"Override {part} (part không tồn tại)")
        elif tag == "Default":
            ext = (el.get("Extension") or "").lower()
            ctype = el.get("ContentType") or ""
            if ext == "bin" and ctype == "application/vnd.ms-office.vbaProject":
                if not keep_vba:
                    root.remove(el)
                    stats.dropped.append("Default bin vbaProject")
                else:
                    vba_default = True
    if not main_found:
        ET.SubElement(
            root,
            f"{{{CT_NS}}}Override",
            {"PartName": "/" + main_part, "ContentType": target_main_ct},
        )
        stats.warnings.append(f"không thấy Override main part ({main_part}), chèn mới")
    if keep_vba and vba_low and (not vba_default) and (not vba_override):
        ET.SubElement(
            root,
            f"{{{CT_NS}}}Override",
            {
                "PartName": "/" + (vba_part or "").lstrip("/"),
                "ContentType": "application/vnd.ms-office.vbaProject",
            },
        )
        stats.patched.append("thêm Override vbaProject")
    body = ET.tostring(root, encoding="utf-8", xml_declaration=False)
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + body


def _rels_base_dir(rels_name: str) -> str:
    d = rels_name.replace("\\", "/")
    d = d.rsplit("/", 2)[0] if "/_rels/" in d else ""
    return d.strip("/")


def _fix_rels(
    rels_xml: bytes,
    rels_name: str,
    dropped_targets_low: set,
    stats: BuildStats,
    existing_low: set | None = None,
    drop_rel_types: tuple[str, ...] = DROP_REL_TYPES,
) -> bytes:
    import posixpath

    ET.register_namespace("", REL_NS)
    root = safe_fromstring(rels_xml)
    base = _rels_base_dir(rels_name)
    removed = []
    dangling_dropped = 0
    for rel in list(root):
        rtype = (rel.get("Type") or "").lower()
        target = (rel.get("Target") or "").lstrip("/")
        tlow = target.lower()
        resolved = tlow
        if rel.get("TargetMode") != "External" and tlow:
            resolved = (
                posixpath.normpath(posixpath.join(base, tlow)).lower().lstrip("/")
            )
        bean = any(t in rtype for t in drop_rel_types) if drop_rel_types else False
        gone = resolved in dropped_targets_low or tlow in dropped_targets_low
        dangling = False
        if (
            existing_low is not None
            and rel.get("TargetMode") != "External"
            and resolved
        ):
            cands = {resolved, tlow, unquote(resolved), unquote(tlow)}
            cands = {c.lstrip("/") for c in cands if c}
            dangling = not cands & existing_low
        if bean or gone or dangling:
            root.remove(rel)
            kind = rel.get("Type", "").rsplit("/", 1)[-1]
            if dangling and (not bean) and (not gone):
                stats.dropped.append(
                    f"rel {rel.get('Id')} ({kind}) -> {target} (part không tồn tại)"
                )
                dangling_dropped += 1
            else:
                removed.append((rel.get("Id"), kind, target))
    if not removed and (not dangling_dropped):
        return rels_xml
    for rid, kind, target in removed:
        stats.dropped.append(f"rel {rid} ({kind}) -> {target}")
    body = ET.tostring(root, encoding="utf-8", xml_declaration=False)
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + body


def _strip_attached_template(part: str, data: bytes, stats: BuildStats) -> bytes:
    if part == "word/settings.xml":
        new = re.sub(b"<w:attachedTemplate\\b[^>]*/>", b"", data)
        if new != data:
            stats.dropped.append("settings.xml: w:attachedTemplate")
        return new
    return data


def _clean_document_markup(part: str, data: bytes, stats: BuildStats) -> bytes:
    if part in ("word/document.xml", "word/document2.xml") or re.match(
        "word/(header|footer)\\d*\\.xml$", part
    ):
        if RE_DDE_FIELD.search(data):
            stats.warnings.append(
                f"{part}: có field DDE/INCLUDETEXT (giữ nguyên nội dung, chỉ cảnh báo)"
            )
        if RE_ALTCHUNK in data:
            stats.warnings.append(f"{part}: có w:altChunk (kiểm tra thủ công)")
    return data


def build_clean_package(
    src_bytes: bytes,
    stats: BuildStats,
    *,
    family: str = "word",
    main_part: str = "word/document.xml",
    keep_macros: bool = False,
    payload_parts: Iterable[str] = (),
    customui_parts: Iterable[str] = (),
    clean_vba_bytes: bytes | None = None,
    vba_part_name: str | None = None,
) -> bytes:
    zin = zipfile.ZipFile(io.BytesIO(src_bytes))
    infos = zin.infolist()
    names = [i.filename for i in infos]
    low_map: dict[str, str] = {}
    for n in names:
        low_map.setdefault(n.lower(), n)
    for n in names:
        low = n.lower()
        if low.startswith("word/embeddings/"):
            safe, desc = _classify_embedded_part(n, zin.read(n))
            if not safe:
                stats.warnings.append(
                    f"có part nhúng {n} ({desc}) — giữ nguyên, cần kiểm tra thủ công"
                )
        elif low.startswith(("word/activex/", "xl/activex/")):
            stats.warnings.append(
                f"có part nhúng {n} (ActiveX) — giữ nguyên, cần kiểm tra thủ công"
            )
    drop: set = set()
    replacements: dict = {}
    if keep_macros:
        wanted_drop = {n.lower() for n in list(payload_parts) + list(customui_parts)}
        for n in names:
            if n.lower() in wanted_drop:
                drop.add(n)
                stats.dropped.append(f"part {n} (m0yv)")
        if clean_vba_bytes is not None and vba_part_name:
            actual = low_map.get(vba_part_name.lower())
            if actual:
                replacements[actual.lower()] = clean_vba_bytes
    else:
        for n in names:
            low = n.lower()
            if low.startswith(DROP_PART_PREFIX):
                drop.add(n)
                stats.dropped.append(f"part {n}")
        payload_low = {n.lower() for n in payload_parts}
        for n in names:
            low = n.lower()
            if n in drop:
                continue
            if low.startswith(("customxml/", "xl/customxml/")) and low.endswith(".xml"):
                blob = zin.read(n)
                if low in payload_low or _is_m0yv_customxml(n, blob):
                    drop.add(n)
                    stats.dropped.append(f"part {n} (m0yv payload, {len(blob)} B)")
    drop_low_now = {d.lower() for d in drop}
    for n in names:
        if not n.lower().endswith(".rels"):
            continue
        low = n.lower()
        if low == "_rels/.rels":
            continue
        base = low.replace("_rels/", "").removesuffix(".rels")
        if base in drop_low_now:
            drop.add(n)
            stats.dropped.append(f"part {n}")
    out = io.BytesIO()
    kept_low = {n.lower() for n in names if n not in drop}
    dropped_low_parts = {d.lstrip("/").lower() for d in drop}
    vba_kept = None
    if keep_macros:
        for ln in kept_low:
            if ln in ("word/vbaproject.bin", "xl/vbaproject.bin"):
                vba_kept = low_map.get(ln, ln)
                break
    if keep_macros:
        target_main_ct = CT_DOCM if family == "word" else CT_XLSM
    else:
        target_main_ct = CT_DOCX if family == "word" else CT_XLSX
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zout:
        for info in infos:
            name = info.filename
            if name in drop:
                continue
            low = name.lower()
            data = replacements[low] if low in replacements else zin.read(name)
            if low == "[content_types].xml":
                data = _fix_content_types(
                    data,
                    dropped_low_parts,
                    stats,
                    kept_low,
                    _family=family,
                    main_part=main_part,
                    keep_vba=keep_macros,
                    target_main_ct=target_main_ct,
                    vba_part=vba_kept,
                )
            elif low.endswith(".rels"):
                data = _fix_rels(
                    data,
                    name,
                    dropped_low_parts,
                    stats,
                    kept_low,
                    drop_rel_types=() if keep_macros else DROP_REL_TYPES,
                )
            elif low == "word/settings.xml" and (not keep_macros):
                data = _strip_attached_template(name, data, stats)
            data = _clean_document_markup(name, data, stats)
            zi = zipfile.ZipInfo(name, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = info.external_attr or 384 << 16
            zout.writestr(zi, data)
    return out.getvalue()


def validate_package_data(
    data: bytes,
    *,
    _family: str = "word",
    main_part: str = "word/document.xml",
    expected_main_ct: str | None = None,
    keep_vba: bool = False,
) -> tuple[bool, list[str]]:
    problems: list[str] = []
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            bad = zf.testzip()
            if bad:
                problems.append(f"zip CRC lỗi: {bad}")
            names = zf.namelist()
            low = {n.lower() for n in names}
            if main_part.lower() not in low:
                problems.append(f"thiếu {main_part}")
            for n in names:
                if n.lower().endswith((".xml", ".rels")):
                    try:
                        safe_fromstring(zf.read(n))
                    except (ET.ParseError, DefusedXmlException) as e:
                        problems.append(f"XML hỏng {n}: {e}")
            ct_name = next(
                (n for n in names if n.lower() == "[content_types].xml"), None
            )
            if ct_name is None:
                problems.append("thiếu [Content_Types].xml")
            elif expected_main_ct is not None:
                ct = _main_part_ct(zf.read(ct_name), main_part)
                if ct != expected_main_ct:
                    problems.append(f"main content type = {ct}")
            if keep_vba:
                vba_name = next(
                    (
                        n
                        for n in names
                        if n.lower() in ("word/vbaproject.bin", "xl/vbaproject.bin")
                    ),
                    None,
                )
                if not vba_name:
                    problems.append("thiếu vbaProject.bin")
                else:
                    vinfo = _analyze_vba_project(zf.read(vba_name))
                    if not vinfo.get("ok"):
                        problems.append(
                            "vbaProject.bin không đọc được: %s" % vinfo.get("error")
                        )
                    elif vinfo.get("m0yv"):
                        problems.append("VBA vẫn còn code m0yv")
            elif any(n.lower().startswith(DROP_PART_PREFIX) for n in names):
                problems.append("vẫn còn part thực thi")
            for n in names:
                low_n = n.lower()
                if (
                    low_n.startswith(("customxml/", "xl/customxml/"))
                    and low_n.endswith(".xml")
                    and _is_m0yv_customxml(n, zf.read(n))
                ):
                    problems.append(f"vẫn còn payload m0yv: {n}")
    except (zipfile.BadZipFile, OSError) as e:
        problems.append(f"không mở lại được: {e}")
    return not problems, problems


def validate_package(path: str) -> tuple[bool, list[str]]:
    try:
        with open(hp(path), "rb") as f:
            data = f.read()
    except OSError as e:
        return False, [f"không mở lại được: {e}"]
    family = "word"
    main_part = "word/document.xml"
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            low = {n.lower() for n in zf.namelist()}
            if "xl/workbook.xml" in low and "word/document.xml" not in low:
                family = "excel"
                main_part = "xl/workbook.xml"
    except zipfile.BadZipFile:
        pass
    expected = CT_DOCX if family == "word" else CT_XLSX
    return validate_package_data(
        data,
        _family=family,
        main_part=main_part,
        expected_main_ct=expected,
        keep_vba=False,
    )


_COM_VT_I4 = 3
_COM_VT_R8 = 5
_COM_VT_BSTR = 8
_COM_VT_DISPATCH = 9
_COM_VT_ERROR = 10
_COM_VT_BOOL = 11
_COM_DISPATCH_METHOD = 1
_COM_DISPATCH_PROPERTYGET = 2
_COM_DISPATCH_PROPERTYPUT = 4
_COM_DISPID_PROPERTYPUT = -3
_COM_CLSCTX_LOCAL_SERVER = 4
_COM_COINIT_APARTMENTTHREADED = 2
_COM_RETRY_HRS = (2147549185, 2147549450, 2147549451)
_COM_API = None
_COM_API_LOCK = threading.Lock()
_COM_CONVERT_LOCK = threading.Lock()


class _ComError(Exception):
    def __init__(self, what: str, hr: int):
        super().__init__("%s (HRESULT %#010x)" % (what, hr & 4294967295))
        self.hr = hr


class _ComGuid(ctypes.Structure):
    _fields_ = [
        ("Data1", ctypes.c_uint32),
        ("Data2", ctypes.c_uint16),
        ("Data3", ctypes.c_uint16),
        ("Data4", ctypes.c_ubyte * 8),
    ]


class _ComVariantValue(ctypes.Union):
    _fields_ = [
        ("llVal", ctypes.c_int64),
        ("lVal", ctypes.c_int32),
        ("wVal", ctypes.c_uint16),
        ("boolVal", ctypes.c_int16),
        ("bstrVal", ctypes.c_void_p),
        ("pdispVal", ctypes.c_void_p),
        ("punkVal", ctypes.c_void_p),
        ("doubleVal", ctypes.c_double),
        ("_pad", ctypes.c_byte * 16),
    ]


class _ComVariant(ctypes.Structure):
    _fields_ = [
        ("vt", ctypes.c_uint16),
        ("wReserved1", ctypes.c_uint16),
        ("wReserved2", ctypes.c_uint16),
        ("wReserved3", ctypes.c_uint16),
        ("val", _ComVariantValue),
    ]


class _ComDispParams(ctypes.Structure):
    _fields_ = [
        ("rgvarg", ctypes.c_void_p),
        ("rgdispidNamedArgs", ctypes.c_void_p),
        ("cArgs", ctypes.c_uint),
        ("cNamedArgs", ctypes.c_uint),
    ]


_COM_IID_IDISPATCH = _ComGuid(
    132096, 0, 0, (ctypes.c_ubyte * 8)(192, 0, 0, 0, 0, 0, 0, 70)
)
_COM_IID_NULL = _ComGuid()


class _ComPtr:
    __slots__ = ("ptr",)

    def __init__(self, ptr=0):
        self.ptr = int(ptr or 0)

    def __bool__(self):
        return bool(self.ptr)

    def release(self):
        p = self.ptr
        self.ptr = 0
        if p:
            try:
                _com_fn(p, 2, ctypes.c_uint32)(p)
            except Exception:
                pass


def _com_api():
    global _COM_API
    if _COM_API is None:
        with _COM_API_LOCK:
            if _COM_API is None:
                ole32 = ctypes.windll.ole32
                oleaut32 = ctypes.windll.oleaut32
                ole32.CoInitializeEx.argtypes = [ctypes.c_void_p, ctypes.c_uint32]
                ole32.CoInitializeEx.restype = ctypes.c_int32
                ole32.CoUninitialize.argtypes = []
                ole32.CoUninitialize.restype = None
                ole32.CLSIDFromProgID.argtypes = [ctypes.c_wchar_p, ctypes.c_void_p]
                ole32.CLSIDFromProgID.restype = ctypes.c_int32
                ole32.CoCreateInstance.argtypes = [
                    ctypes.c_void_p,
                    ctypes.c_void_p,
                    ctypes.c_uint32,
                    ctypes.c_void_p,
                    ctypes.c_void_p,
                ]
                ole32.CoCreateInstance.restype = ctypes.c_int32
                oleaut32.SysAllocString.argtypes = [ctypes.c_wchar_p]
                oleaut32.SysAllocString.restype = ctypes.c_void_p
                oleaut32.SysFreeString.argtypes = [ctypes.c_void_p]
                oleaut32.SysFreeString.restype = None
                _COM_API = (ole32, oleaut32)
    return _COM_API


def _com_fn(ptr: int, index: int, restype, *argtypes):
    vtbl = ctypes.cast(ctypes.c_void_p(ptr), ctypes.POINTER(ctypes.c_void_p))[0]
    fnptr = ctypes.cast(ctypes.c_void_p(vtbl), ctypes.POINTER(ctypes.c_void_p))[index]
    return ctypes.WINFUNCTYPE(restype, ctypes.c_void_p, *argtypes)(fnptr)


def _com_create(ole32, progid: str) -> _ComPtr:
    clsid = _ComGuid()
    hr = ole32.CLSIDFromProgID(progid, ctypes.byref(clsid))
    if hr < 0:
        raise _ComError("không tìm thấy COM %s" % progid, hr)
    out = ctypes.c_void_p()
    hr = ole32.CoCreateInstance(
        ctypes.byref(clsid),
        None,
        _COM_CLSCTX_LOCAL_SERVER,
        ctypes.byref(_COM_IID_IDISPATCH),
        ctypes.byref(out),
    )
    if hr < 0 or not out.value:
        raise _ComError("không khởi tạo được COM %s" % progid, hr)
    return _ComPtr(out.value)


def _com_invoke(
    ptr: int,
    name: str,
    flags: int,
    *args,
    want_result: bool = False,
    prop_put: bool = False,
) -> Any:
    oleaut32 = _com_api()[1]
    fn_id = _com_fn(
        ptr,
        5,
        ctypes.c_int32,
        ctypes.c_void_p,
        ctypes.c_void_p,
        ctypes.c_uint,
        ctypes.c_uint32,
        ctypes.c_void_p,
    )
    names = (ctypes.c_wchar_p * 1)(name)
    dispid = ctypes.c_int32()
    hr = fn_id(
        ptr,
        ctypes.byref(_COM_IID_NULL),
        ctypes.cast(names, ctypes.c_void_p),
        1,
        0,
        ctypes.byref(dispid),
    )
    if hr < 0:
        raise _ComError("GetIDsOfNames(%s)" % name, hr)
    keep = []
    n = len(args)
    arr = (_ComVariant * (n if n else 1))()
    for i, value in enumerate(args):
        var = _ComVariant()
        if isinstance(value, bool):
            var.vt = _COM_VT_BOOL
            var.val.boolVal = -1 if value else 0
        elif isinstance(value, int):
            var.vt = _COM_VT_I4
            var.val.lVal = value
        elif isinstance(value, float):
            var.vt = _COM_VT_R8
            var.val.doubleVal = value
        elif isinstance(value, str):
            b = oleaut32.SysAllocString(value)
            keep.append(b)
            var.vt = _COM_VT_BSTR
            var.val.bstrVal = b
        elif isinstance(value, _ComPtr):
            var.vt = _COM_VT_DISPATCH
            var.val.pdispVal = value.ptr
        elif value is None:
            var.vt = _COM_VT_ERROR
            var.val.lVal = -2147352572
        else:
            raise TypeError("unsupported variant %r" % (type(value),))
        arr[n - 1 - i] = var
    params = _ComDispParams()
    params.rgvarg = ctypes.cast(arr, ctypes.c_void_p) if n else None
    params.cArgs = n
    named = (ctypes.c_int32 * 1)(_COM_DISPID_PROPERTYPUT)
    if prop_put and n == 1:
        params.rgdispidNamedArgs = ctypes.cast(named, ctypes.c_void_p)
        params.cNamedArgs = 1
    fn_inv = _com_fn(
        ptr,
        6,
        ctypes.c_int32,
        ctypes.c_int32,
        ctypes.c_void_p,
        ctypes.c_uint32,
        ctypes.c_uint16,
        ctypes.c_void_p,
        ctypes.c_void_p,
        ctypes.c_void_p,
        ctypes.c_void_p,
    )
    result = _ComVariant()
    try:
        for _attempt in range(20):
            hr = fn_inv(
                ptr,
                dispid.value,
                ctypes.byref(_COM_IID_NULL),
                0,
                flags,
                ctypes.byref(params),
                ctypes.byref(result) if want_result else None,
                None,
                None,
            )
            if hr & 4294967295 not in _COM_RETRY_HRS:
                break
            time.sleep(0.05)
    finally:
        for b in keep:
            if b:
                oleaut32.SysFreeString(b)
    if hr < 0:
        raise _ComError("Invoke(%s flags=%d)" % (name, flags), hr)
    if not want_result:
        return None
    if result.vt == _COM_VT_DISPATCH:
        return _ComPtr(result.val.pdispVal)
    if result.vt == _COM_VT_BSTR:
        s = ctypes.wstring_at(result.val.bstrVal) if result.val.bstrVal else ""
        oleaut32.SysFreeString(result.val.bstrVal)
        return s
    if result.vt == _COM_VT_BOOL:
        return bool(result.val.boolVal)
    if result.vt == _COM_VT_I4:
        return result.val.lVal
    if result.vt == 0:
        return None
    return result


def _com_get(obj: Any, name: str) -> Any:
    return _com_invoke(obj.ptr, name, _COM_DISPATCH_PROPERTYGET, want_result=True)


def _com_put(obj: Any, name: str, value) -> None:
    _com_invoke(obj.ptr, name, _COM_DISPATCH_PROPERTYPUT, value, prop_put=True)


def _com_method(obj: Any, name: str, *args, want_result: bool = False) -> Any:
    return _com_invoke(
        obj.ptr, name, _COM_DISPATCH_METHOD, *args, want_result=want_result
    )


def _process_pids(exe_name: str) -> set[int]:
    if os.name != "nt":
        return set()
    try:
        k32 = ctypes.windll.kernel32

        class PROCESSENTRY32W(ctypes.Structure):
            _fields_ = [
                ("dwSize", ctypes.c_uint32),
                ("cntUsage", ctypes.c_uint32),
                ("th32ProcessID", ctypes.c_uint32),
                ("th32DefaultHeapID", ctypes.c_size_t),
                ("th32ModuleID", ctypes.c_uint32),
                ("cntThreads", ctypes.c_uint32),
                ("th32ParentProcessID", ctypes.c_uint32),
                ("pcPriClassBase", ctypes.c_int32),
                ("dwFlags", ctypes.c_uint32),
                ("szExeFile", ctypes.c_wchar * 260),
            ]

        k32.CreateToolhelp32Snapshot.argtypes = [ctypes.c_uint32, ctypes.c_uint32]
        k32.CreateToolhelp32Snapshot.restype = ctypes.c_void_p
        k32.Process32FirstW.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        k32.Process32FirstW.restype = ctypes.c_int
        k32.Process32NextW.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        k32.Process32NextW.restype = ctypes.c_int
        k32.CloseHandle.argtypes = [ctypes.c_void_p]
        k32.CloseHandle.restype = ctypes.c_int
        snap = k32.CreateToolhelp32Snapshot(2, 0)
        invalid = ctypes.c_void_p(-1).value
        if not snap or snap == invalid:
            return set()
        try:
            pe = PROCESSENTRY32W()
            pe.dwSize = ctypes.sizeof(pe)
            exe_low = exe_name.lower()
            prefix = "." not in exe_low
            out = set()
            ok = k32.Process32FirstW(snap, ctypes.byref(pe))
            while ok:
                ename = pe.szExeFile.lower()
                match = ename.startswith(exe_low) if prefix else ename == exe_low
                if match:
                    out.add(int(pe.th32ProcessID))
                ok = k32.Process32NextW(snap, ctypes.byref(pe))
            return out
        finally:
            k32.CloseHandle(snap)
    except Exception:
        return set()


def _winword_pids() -> set[int]:
    return _process_pids("winword.exe")


def _terminate_pid(pid: int) -> bool:
    try:
        k32 = ctypes.windll.kernel32
        k32.OpenProcess.argtypes = [ctypes.c_uint32, ctypes.c_int, ctypes.c_uint32]
        k32.OpenProcess.restype = ctypes.c_void_p
        k32.TerminateProcess.argtypes = [ctypes.c_void_p, ctypes.c_uint]
        k32.TerminateProcess.restype = ctypes.c_int
        k32.CloseHandle.argtypes = [ctypes.c_void_p]
        k32.CloseHandle.restype = ctypes.c_int
        h = k32.OpenProcess(1, False, int(pid))
        if h:
            try:
                k32.TerminateProcess(h, 1)
            finally:
                k32.CloseHandle(h)
            return True
    except Exception:
        pass
    return False


def _word_convert_core(src: str, dst: str, state: dict) -> tuple[bool, str]:
    ole32, _oleaut32 = _com_api()
    hr_init = ole32.CoInitializeEx(None, _COM_COINIT_APARTMENTTHREADED)
    if hr_init < 0:
        return False, "CoInitializeEx lỗi %#010x" % (hr_init & 4294967295)
    app: Any = None
    docs: Any = None
    doc: Any = None
    try:
        app = _com_create(ole32, "Word.Application")
        _com_put(app, "Visible", False)
        _com_put(app, "DisplayAlerts", 0)
        _com_put(app, "AutomationSecurity", 3)
        docs = _com_get(app, "Documents")
        doc = _com_method(docs, "Open", src, False, True, want_result=True)
        try:
            aw = _com_get(doc, "ActiveWindow")
            try:
                hwnd = _com_get(aw, "Hwnd")
                if isinstance(hwnd, int) and hwnd:
                    pid = ctypes.c_uint32(0)
                    u32 = ctypes.windll.user32
                    u32.GetWindowThreadProcessId(
                        ctypes.c_void_p(hwnd), ctypes.byref(pid)
                    )
                    if pid.value and int(pid.value) not in state.get(
                        "existing_pids", set()
                    ):
                        state["pid"] = int(pid.value)
            finally:
                aw.release()
        except Exception:
            pass
        _com_method(doc, "SaveAs2", dst, 16)
        _com_method(doc, "Close", 0)
        doc.release()
        doc = None
        _com_method(app, "Quit", 0)
        app.release()
        app = None
        return True, ""
    except _ComError as e:
        return False, str(e)
    except Exception as e:
        return False, "%s: %s" % (type(e).__name__, e)
    finally:
        if doc is not None:
            try:
                _com_method(doc, "Close", 0)
            except Exception:
                pass
            doc.release()
        if docs is not None:
            docs.release()
        if app is not None:
            try:
                _com_method(app, "Quit", 0)
            except Exception:
                pass
            app.release()
        try:
            ole32.CoUninitialize()
        except Exception:
            pass


def _excel_convert_core(src: str, dst: str, state: dict) -> tuple[bool, str]:
    ole32, _oleaut32 = _com_api()
    hr_init = ole32.CoInitializeEx(None, _COM_COINIT_APARTMENTTHREADED)
    if hr_init < 0:
        return False, "CoInitializeEx lỗi %#010x" % (hr_init & 4294967295)
    app: Any = None
    wbs: Any = None
    wb: Any = None
    try:
        app = _com_create(ole32, "Excel.Application")
        _com_put(app, "Visible", False)
        _com_put(app, "DisplayAlerts", False)
        _com_put(app, "AutomationSecurity", 3)
        try:
            hwnd = _com_get(app, "Hwnd")
            if isinstance(hwnd, int) and hwnd:
                pid = ctypes.c_uint32(0)
                u32 = ctypes.windll.user32
                u32.GetWindowThreadProcessId(ctypes.c_void_p(hwnd), ctypes.byref(pid))
                if pid.value and int(pid.value) not in state.get(
                    "existing_pids", set()
                ):
                    state["pid"] = int(pid.value)
        except Exception:
            pass
        wbs = _com_get(app, "Workbooks")
        wb = _com_method(wbs, "Open", src, 0, True, want_result=True)
        _com_method(wb, "SaveAs", dst, 51)
        _com_method(wb, "Close", False)
        wb.release()
        wb = None
        _com_method(app, "Quit")
        app.release()
        app = None
        return True, ""
    except _ComError as e:
        return False, str(e)
    except Exception as e:
        return False, "%s: %s" % (type(e).__name__, e)
    finally:
        if wb is not None:
            try:
                _com_method(wb, "Close", False)
            except Exception:
                pass
            wb.release()
        if wbs is not None:
            wbs.release()
        if app is not None:
            try:
                _com_method(app, "Quit")
            except Exception:
                pass
            app.release()
        try:
            ole32.CoUninitialize()
        except Exception:
            pass


def _office_convert_exec_locked(
    core, src: str, dst: str, timeout: int, exe_name: str, label: str
) -> tuple[bool, str]:
    result = {}
    before = _process_pids(exe_name)
    state = {"existing_pids": set(before)}

    def worker():
        try:
            result["ok"], result["err"] = core(src, dst, state)
        except Exception as e:
            result["ok"], result["err"] = (False, "%s: %s" % (type(e).__name__, e))

    th = threading.Thread(target=worker, name="%s-convert" % label.lower(), daemon=True)
    th.start()
    th.join(timeout)
    if th.is_alive():
        killed = False
        pid = state.get("pid")
        if isinstance(pid, int) and pid:
            killed = _terminate_pid(pid)
        if not killed:
            for proc_id in _process_pids(exe_name) - before:
                _terminate_pid(proc_id)
        th.join(2.0)
        return False, "%s quá thời gian chờ (%d giây)" % (label, timeout)
    return bool(result.get("ok")), result.get("err", "lỗi không rõ")


class _ComConvertGate:
    _MUTEX_NAME = "Local\\OfficeMacroRepair_COM_Convert"

    def __enter__(self):
        _COM_CONVERT_LOCK.acquire()
        self._h = None
        if os.name == "nt":
            try:
                k32 = ctypes.windll.kernel32
                k32.CreateMutexW.argtypes = [
                    ctypes.c_void_p,
                    ctypes.c_int,
                    ctypes.c_wchar_p,
                ]
                k32.CreateMutexW.restype = ctypes.c_void_p
                k32.WaitForSingleObject.argtypes = [ctypes.c_void_p, ctypes.c_uint32]
                k32.WaitForSingleObject.restype = ctypes.c_uint32
                k32.ReleaseMutex.argtypes = [ctypes.c_void_p]
                k32.ReleaseMutex.restype = ctypes.c_int
                k32.CloseHandle.argtypes = [ctypes.c_void_p]
                k32.CloseHandle.restype = ctypes.c_int
                h = k32.CreateMutexW(None, False, self._MUTEX_NAME)
                if h:
                    rc = k32.WaitForSingleObject(h, 4294967295)
                    if rc in (0, 128):
                        self._h = h
                    else:
                        k32.CloseHandle(h)
            except Exception:
                pass
        return self

    def __exit__(self, exc_type, exc, tb):
        if self._h:
            try:
                k32 = ctypes.windll.kernel32
                k32.ReleaseMutex(self._h)
                k32.CloseHandle(self._h)
            except Exception:
                pass
            self._h = None
        _COM_CONVERT_LOCK.release()
        return False


def _office_convert_exec(
    core, src: str, dst: str, timeout: int, exe_name: str, label: str
) -> tuple[bool, str]:
    with _ComConvertGate():
        return _office_convert_exec_locked(core, src, dst, timeout, exe_name, label)


def _word_convert_exec(src: str, dst: str, timeout: int) -> tuple[bool, str]:
    return _office_convert_exec(
        _word_convert_core, src, dst, timeout, "winword.exe", "Word"
    )


def _excel_convert_exec(src: str, dst: str, timeout: int) -> tuple[bool, str]:
    return _office_convert_exec(
        _excel_convert_core, src, dst, timeout, "excel.exe", "Excel"
    )


def _office_path_ok(path: str) -> bool:
    ap = os.path.abspath(path)
    return len(ap) < 240 and (not ap.startswith("\\\\?\\"))


def _office_convert_staged(
    src: str, dst: str, timeout: int, runner, out_suffix: str
) -> tuple[bool, str]:
    stage_dir = None
    try:
        src_abs = os.path.abspath(src)
        dst_abs = os.path.abspath(dst)
        src_ok = _office_path_ok(src_abs)
        dst_ok = _office_path_ok(dst_abs)
        use_src = src_abs
        use_dst = dst_abs
        if not src_ok or not dst_ok:
            stage_dir = tempfile.mkdtemp(prefix="docr_o_")
            if not src_ok:
                ext = os.path.splitext(src_abs)[1].lower()
                if ext not in (
                    ".doc",
                    ".docx",
                    ".docm",
                    ".rtf",
                    ".xls",
                    ".xlsx",
                    ".xlsm",
                    ".xlsb",
                ):
                    ext = ".doc" if out_suffix == ".docx" else ".xls"
                use_src = os.path.join(stage_dir, "in" + ext)
                shutil.copy2(hp(src_abs), use_src)
            if not dst_ok:
                use_dst = os.path.join(stage_dir, "out" + out_suffix)
        ok, err = runner(use_src, use_dst, timeout)
        if ok and use_dst != dst_abs:
            with open(use_dst, "rb") as f:
                data = f.read()
            ensure_writable(dst_abs)
            with open(hp(dst_abs), "wb") as f:
                f.write(data)
        return ok, err
    except Exception as e:
        return False, "%s: %s" % (type(e).__name__, e)
    finally:
        if stage_dir:
            shutil.rmtree(stage_dir, ignore_errors=True)


def _progid_available(progid: str) -> bool:
    if os.name != "nt":
        return False
    try:
        ole32, _ = _com_api()
        hr_init = ole32.CoInitializeEx(None, _COM_COINIT_APARTMENTTHREADED)
        try:
            clsid = _ComGuid()
            return ole32.CLSIDFromProgID(progid, ctypes.byref(clsid)) >= 0
        finally:
            if hr_init >= 0:
                try:
                    ole32.CoUninitialize()
                except Exception:
                    pass
    except Exception:
        return False


def _app_root(app: _ComPtr) -> tuple[Any, Any]:
    try:
        maybe = _com_get(app, "Application")
        if isinstance(maybe, _ComPtr) and maybe.ptr:
            if maybe.ptr == app.ptr:
                maybe.release()
                return app, None
            return maybe, maybe
    except Exception:
        pass
    return app, None


def _textmaker_convert_core(src: str, dst: str, state: dict) -> tuple[bool, str]:
    ole32, _oleaut32 = _com_api()
    hr_init = ole32.CoInitializeEx(None, _COM_COINIT_APARTMENTTHREADED)
    if hr_init < 0:
        return False, "CoInitializeEx lỗi %#010x" % (hr_init & 4294967295)
    owns = not state.get("existing_pids")
    app: Any = None
    root: Any = None
    extra_root: Any = None
    docs: Any = None
    doc: Any = None
    try:
        app = _com_create(ole32, "TextMaker.Application")
        root, extra_root = _app_root(app)
        docs = _com_get(root, "Documents")
        doc = _com_method(docs, "Open", src, False, want_result=True)
        _com_method(doc, "SaveAs", dst, 17)
        _com_method(doc, "Close", 0)
        doc.release()
        doc = None
        if owns:
            try:
                _com_method(root, "Quit")
            except Exception:
                pass
        if extra_root is not None:
            extra_root.release()
            extra_root = None
        app.release()
        app = None
        root = None
        return True, ""
    except _ComError as e:
        return False, str(e)
    except Exception as e:
        return False, "%s: %s" % (type(e).__name__, e)
    finally:
        if doc is not None:
            try:
                _com_method(doc, "Close", 0)
            except Exception:
                pass
            doc.release()
        if docs is not None:
            docs.release()
        if owns and root is not None:
            try:
                _com_method(root, "Quit")
            except Exception:
                pass
        if extra_root is not None:
            extra_root.release()
        if app is not None:
            app.release()
        try:
            ole32.CoUninitialize()
        except Exception:
            pass


def _planmaker_convert_core(src: str, dst: str, state: dict) -> tuple[bool, str]:
    ole32, _oleaut32 = _com_api()
    hr_init = ole32.CoInitializeEx(None, _COM_COINIT_APARTMENTTHREADED)
    if hr_init < 0:
        return False, "CoInitializeEx lỗi %#010x" % (hr_init & 4294967295)
    owns = not state.get("existing_pids")
    app: Any = None
    root: Any = None
    extra_root: Any = None
    wbs: Any = None
    wb: Any = None
    try:
        app = _com_create(ole32, "PlanMaker.Application")
        root, extra_root = _app_root(app)
        wbs = _com_get(root, "Workbooks")
        wb = _com_method(wbs, "Open", src, False, want_result=True)
        _com_method(wb, "SaveAs", dst, 23)
        _com_method(wb, "Close", 0)
        wb.release()
        wb = None
        if owns:
            try:
                _com_method(root, "Quit")
            except Exception:
                pass
        if extra_root is not None:
            extra_root.release()
            extra_root = None
        app.release()
        app = None
        root = None
        return True, ""
    except _ComError as e:
        return False, str(e)
    except Exception as e:
        return False, "%s: %s" % (type(e).__name__, e)
    finally:
        if wb is not None:
            try:
                _com_method(wb, "Close", 0)
            except Exception:
                pass
            wb.release()
        if wbs is not None:
            wbs.release()
        if owns and root is not None:
            try:
                _com_method(root, "Quit")
            except Exception:
                pass
        if extra_root is not None:
            extra_root.release()
        if app is not None:
            app.release()
        try:
            ole32.CoUninitialize()
        except Exception:
            pass


def _textmaker_convert_exec(src: str, dst: str, timeout: int) -> tuple[bool, str]:
    return _office_convert_exec(
        _textmaker_convert_core, src, dst, timeout, "textmaker", "TextMaker"
    )


def _planmaker_convert_exec(src: str, dst: str, timeout: int) -> tuple[bool, str]:
    return _office_convert_exec(
        _planmaker_convert_core, src, dst, timeout, "planmaker", "PlanMaker"
    )


_DOC2DOCX_PATCHED = False


def _patch_doc2docx_leniency() -> bool:
    global _DOC2DOCX_PATCHED
    if _DOC2DOCX_PATCHED:
        return True
    try:
        import importlib

        conv: Any = importlib.import_module("doc2docx.converter")
        fn: Any = importlib.import_module("doc2docx.msdoc.footnotes")
        en: Any = importlib.import_module("doc2docx.msdoc.endnotes")
        ht: Any = importlib.import_module("doc2docx.msdoc.header_textboxes")
        sec: Any = importlib.import_module("doc2docx.msdoc.sections")
        sprm: Any = importlib.import_module("doc2docx.msdoc.sprm")
        ctr: Any = importlib.import_module("doc2docx.cfb.container")
        errs: Any = importlib.import_module("doc2docx.errors")
        invalid_word = errs.InvalidWordDocument
        invalid_cfb = errs.InvalidCompoundFile
    except Exception:
        return False

    def _lenient_load_fat(self: Any) -> tuple[int, ...]:
        values: list[int] = []
        entries_per_sector = self.header.sector_size // 4
        for sector_id in self._fat_sector_ids:
            sector = self._sector(sector_id)
            values.extend(struct.unpack_from(f"<{entries_per_sector}I", sector, 0))
        if len(values) < self._sector_count:
            values.extend([ctr.FREESECT] * (self._sector_count - len(values)))
        for sector_id in self._fat_sector_ids:
            if values[sector_id] != ctr.FATSECT:
                raise invalid_cfb(
                    f"FAT sector {sector_id} is not marked FATSECT in the FAT"
                )
        return tuple(values)

    ctr.CompoundFile._load_fat = _lenient_load_fat

    orig_read_footnotes = fn.read_footnotes

    def _lenient_read_footnotes(*args: Any, **kwargs: Any) -> Any:
        try:
            return orig_read_footnotes(*args, **kwargs)
        except Exception as e:
            if isinstance(e, invalid_word):
                low = str(e).lower()
                if "footnote" in low or "plcffnd" in low or "ccpftn" in low:
                    return fn.FootnoteCollection()
            raise

    conv.read_footnotes = _lenient_read_footnotes

    orig_read_endnotes = en.read_endnotes

    def _lenient_read_endnotes(*args: Any, **kwargs: Any) -> Any:
        try:
            return orig_read_endnotes(*args, **kwargs)
        except Exception as e:
            if isinstance(e, invalid_word):
                low = str(e).lower()
                if "endnote" in low or "plcfend" in low or "ccpedn" in low:
                    return en.EndnoteCollection()
            raise

    conv.read_endnotes = _lenient_read_endnotes

    orig_read_shape_anchors = ht.read_shape_anchors

    def _lenient_read_shape_anchors(*args: Any, **kwargs: Any) -> Any:
        try:
            return orig_read_shape_anchors(*args, **kwargs)
        except Exception as e:
            if isinstance(e, invalid_word):
                msg = str(e)
                if (
                    "repeats shape id" in msg
                    or "anchor CP values are not increasing" in msg
                    or "anchor CP points beyond" in msg
                ):
                    return {}
            raise

    ht.read_shape_anchors = _lenient_read_shape_anchors
    conv.read_shape_anchors = _lenient_read_shape_anchors

    orig_parse_cssa = sprm._parse_cssa

    def _lenient_parse_cssa(operand: bytes) -> Any:
        try:
            return orig_parse_cssa(operand)
        except Exception as e:
            if not (isinstance(e, invalid_word) and "cell margin exceeds" in str(e)):
                raise
            first_cell, limit_cell, side_flags, width_type, _width = struct.unpack_from(
                "<BBBBH", operand, 1
            )
            sides = tuple(
                name for mask, name in sprm._CELL_MARGIN_SIDES if side_flags & mask
            )
            return first_cell, limit_cell, sides, 1440 if width_type == 3 else None

    sprm._parse_cssa = _lenient_parse_cssa

    orig_char_mods = sprm.apply_character_modifiers

    def _lenient_char_modifiers(modifiers: Any, *args: Any, **kwargs: Any) -> Any:
        clean = []
        for mod in modifiers:
            if mod.opcode == 0x4852 and len(mod.operand) >= 2:
                scale = struct.unpack_from("<H", mod.operand, 0)[0]
                if not (1 <= scale <= 600):
                    continue
            clean.append(mod)
        return orig_char_mods(tuple(clean), *args, **kwargs)

    for mod_name, mod_obj in list(sys.modules.items()):
        if (
            mod_name.startswith("doc2docx")
            and getattr(mod_obj, "apply_character_modifiers", None) is orig_char_mods
        ):
            cast(Any, mod_obj).apply_character_modifiers = _lenient_char_modifiers

    orig_sec_mods = sec._apply_section_modifiers

    def _lenient_sec_modifiers(
        section: Any, modifiers: Any, *args: Any, **kwargs: Any
    ) -> Any:
        mods = list(modifiers)
        col_count = 1
        for mod in mods:
            if mod.opcode == 0x500B and len(mod.operand) >= 2:
                col_count = struct.unpack_from("<H", mod.operand, 0)[0] + 1
        clean = []
        for mod in mods:
            op, operand = mod.opcode, mod.operand
            if op == 0xF204 and len(operand) >= 3:
                idx = operand[0]
                spacing = struct.unpack_from("<H", operand, 1)[0]
                if idx > 43 or spacing > 31680 or idx >= max(0, col_count - 1):
                    continue
            elif op == 0xF203 and len(operand) >= 3:
                idx = operand[0]
                width = struct.unpack_from("<H", operand, 1)[0]
                if idx > 43 or not 718 <= width <= 31680:
                    continue
            clean.append(mod)
        return orig_sec_mods(section, tuple(clean), *args, **kwargs)

    sec._apply_section_modifiers = _lenient_sec_modifiers
    _DOC2DOCX_PATCHED = True
    return True


def _doc2docx_exec(src: str, dst: str, _timeout: int = 300) -> tuple[bool, str]:
    try:
        from doc2docx import convert as _doc2docx_convert
    except Exception as e:
        return False, "thiếu thư viện doc2docx (%s)" % e
    try:
        _patch_doc2docx_leniency()
        _doc2docx_convert(src, dst)
        if not os.path.exists(hp(dst)):
            return False, "doc2docx không tạo được file đầu ra"
        return True, ""
    except Exception as e:
        return False, "%s: %s" % (type(e).__name__, e)


_XLS_BORDER_STYLES = {
    1: "thin",
    2: "medium",
    3: "dashed",
    4: "dotted",
    5: "thick",
    6: "double",
    7: "hair",
    8: "mediumDashed",
    9: "dashDot",
    10: "mediumDashDot",
    11: "dashDotDot",
    12: "mediumDashDotDot",
    13: "slantDashDot",
}
_XLS_FILL_PATTERNS = {
    2: "mediumGray",
    3: "darkGray",
    4: "lightGray",
    5: "darkHorizontal",
    6: "darkVertical",
    7: "darkDown",
    8: "darkUp",
    9: "darkGrid",
    10: "darkTrellis",
    11: "lightHorizontal",
    12: "lightVertical",
    13: "lightDown",
    14: "lightUp",
    15: "lightGrid",
    16: "lightTrellis",
    17: "gray125",
    18: "gray0625",
}
_XLS_H_ALIGN = {
    1: "left",
    2: "center",
    3: "right",
    4: "fill",
    5: "justify",
    6: "centerContinuous",
    7: "distributed",
}
_XLS_V_ALIGN = {0: "top", 1: "center", 2: "bottom", 3: "justify", 4: "distributed"}


def _xls_color(book, idx):
    try:
        rgb = book.colour_map.get(int(idx))
    except Exception:
        rgb = None
    if not isinstance(rgb, tuple) or len(rgb) != 3:
        return None
    try:
        r, g, b = (max(0, min(255, int(v))) for v in rgb)
    except Exception:
        return None
    return "FF%02X%02X%02X" % (r, g, b)


def _xls_clean_text(s: str) -> str:
    return re.sub("[\\x00-\\x08\\x0b\\x0c\\x0e-\\x1f]", "", s)


def _xls_safe_sheet_title(title: str, used: set) -> str:
    t = re.sub("[\\[\\]\\:\\*\\?\\/\\\\]", "_", title or "Sheet").strip("'") or "Sheet"
    t = t[:31]
    base = t
    i = 1
    while t.lower() in used:
        suffix = "_%d" % i
        t = base[: 31 - len(suffix)] + suffix
        i += 1
    used.add(t.lower())
    return t


def _decode_text_blob(raw: bytes) -> str:
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        try:
            return raw.decode("utf-16")
        except Exception:
            pass
    head = raw[:4096].decode("ascii", "ignore")
    m = re.search("charset\\s*=\\s*[\\\"']?([A-Za-z0-9_\\-]+)", head, re.IGNORECASE)
    encs = ["utf-8-sig"]
    if m:
        encs.insert(0, m.group(1).lower())
    encs += ["cp1258", "cp1252", "latin-1"]
    for enc in encs:
        try:
            s = raw.decode(enc)
            if "\x00" not in s[:200]:
                return s
        except Exception:
            continue
    return raw.decode("latin-1", "replace")


def _text_cell_value(text: str):
    s = text.strip()
    if not s:
        return None
    if re.fullmatch("[+-]?(?:\\d+\\.?\\d*|\\.\\d+)", s):
        if len(s) > 1 and s[0] == "0" and s[1].isdigit():
            return s
        try:
            return int(s) if re.fullmatch("[+-]?\\d+", s) else float(s)
        except Exception:
            return s
    return s


def _html_tables_to_workbook(raw: bytes, Workbook):
    from html.parser import HTMLParser

    class TableCollector(HTMLParser):
        def __init__(self):
            super().__init__(convert_charrefs=True)
            self.tables = []
            self._stack = []
            self._row = None
            self._cell = None

        def handle_starttag(
            self, tag: str, attrs: list[tuple[str, str | None]]
        ) -> None:
            tag_low = tag.lower()
            if tag_low == "table":
                self._stack.append([])
            elif tag_low == "tr" and self._stack:
                self._row = []
            elif tag_low in ("td", "th") and self._row is not None:
                a = dict(attrs)
                try:
                    cs = max(1, int(a.get("colspan") or "1"))
                except Exception:
                    cs = 1
                try:
                    rs = max(1, int(a.get("rowspan") or "1"))
                except Exception:
                    rs = 1
                self._cell = [[], cs, rs]
            elif tag_low == "br" and self._cell is not None:
                self._cell[0].append("\n")

        def handle_endtag(self, tag: str) -> None:
            tag_low = tag.lower()
            if (
                tag_low in ("td", "th")
                and self._cell is not None
                and (self._row is not None)
            ):
                text = re.sub("[ \\t\\r\\f\\v]+", " ", "".join(self._cell[0])).strip()
                self._row.append((text, self._cell[1], self._cell[2]))
                self._cell = None
            elif tag_low == "tr" and self._row is not None and self._stack:
                if self._row:
                    self._stack[-1].append(self._row)
                self._row = None
            elif tag_low == "table" and self._stack:
                t = self._stack.pop()
                if t:
                    self.tables.append(t)

        def handle_data(self, data: str) -> None:
            if self._cell is not None:
                self._cell[0].append(data)

    parser = TableCollector()
    parser.feed(_decode_text_blob(raw))
    if not parser.tables:
        return None
    wb = Workbook()
    used: set[str] = set()
    first = True
    ws: Any = None
    for rows in parser.tables:
        if first:
            ws = wb.active
            ws.title = _xls_safe_sheet_title("Sheet1", used)
            first = False
        else:
            ws = wb.create_sheet(
                title=_xls_safe_sheet_title("Sheet%d" % (len(used) + 1), used)
            )
        grid = {}
        merges = []
        for rr, row in enumerate(rows):
            cc = 0
            for text, cs, rs in row:
                while (rr, cc) in grid:
                    cc += 1
                for dr in range(rs):
                    for dc in range(cs):
                        grid[rr + dr, cc + dc] = text if dr == 0 and dc == 0 else None
                if cs > 1 or rs > 1:
                    merges.append((rr, rr + rs, cc, cc + cs))
                cc += cs
        for (rr, cc), text in grid.items():
            if text:
                ws.cell(row=rr + 1, column=cc + 1, value=_text_cell_value(text))
        for r0, r1, c0, c1 in merges:
            try:
                ws.merge_cells(
                    start_row=r0 + 1, end_row=r1, start_column=c0 + 1, end_column=c1
                )
            except Exception:
                pass
    return wb


def _ss_attr(el, name: str):
    for k, v in el.attrib.items():
        if k.rsplit("}", 1)[-1] == name:
            return v
    return None


def _xml_color(val):
    if not val:
        return None
    v = val.strip().lstrip("#")
    if re.fullmatch("[0-9A-Fa-f]{6}", v):
        return "FF" + v.upper()
    return None


def _spreadsheetml_to_workbook(raw: bytes, Workbook):
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    text = _decode_text_blob(raw)
    if "urn:schemas-microsoft-com:office:spreadsheet" not in text:
        return None
    try:
        root = safe_fromstring(raw)
    except Exception:
        try:
            root = safe_fromstring(text)
        except Exception:
            return None
    wb = Workbook()
    used: set[str] = set()

    def child(el, tag_name):
        return next((c for c in list(el) if c.tag.rsplit("}", 1)[-1] == tag_name), None)

    def children(el, tag_name):
        return [c for c in list(el) if c.tag.rsplit("}", 1)[-1] == tag_name]

    styles = {}
    styles_el = next(
        (c for c in root.iter() if c.tag.rsplit("}", 1)[-1] == "Styles"), None
    )
    if styles_el is not None:
        for st in children(styles_el, "Style"):
            sid = _ss_attr(st, "ID")
            if not sid:
                continue
            kwargs = {}
            nf = child(st, "NumberFormat")
            if nf is not None:
                kwargs["number_format"] = _ss_attr(nf, "Format")
            fo = child(st, "Font")
            if fo is not None:
                font_size = _ss_attr(fo, "Size")
                kwargs["font"] = Font(
                    name=_ss_attr(fo, "FontName"),
                    size=float(font_size) if font_size else None,
                    bold=_ss_attr(fo, "Bold") in ("1", "true", "True"),
                    italic=_ss_attr(fo, "Italic") in ("1", "true", "True"),
                    underline="single"
                    if _ss_attr(fo, "Underline") in ("1", "true", "True", "Single")
                    else None,
                    color=_xml_color(_ss_attr(fo, "Color")),
                )
            it = child(st, "Interior")
            if it is not None:
                pat = (_ss_attr(it, "Pattern") or "").lower()
                col = _xml_color(_ss_attr(it, "Color"))
                if pat == "solid" and col:
                    kwargs["fill"] = PatternFill(
                        fill_type="solid", start_color=col, end_color=col
                    )
            align_el = child(st, "Alignment")
            if align_el is not None:
                hmap = {
                    "left": "left",
                    "center": "center",
                    "right": "right",
                    "justify": "justify",
                    "fill": "fill",
                    "distributed": "distributed",
                }
                vmap = {
                    "top": "top",
                    "center": "center",
                    "bottom": "bottom",
                    "justify": "justify",
                    "distributed": "distributed",
                }
                kwargs["alignment"] = Alignment(
                    horizontal=hmap.get(
                        (_ss_attr(align_el, "Horizontal") or "").lower()
                    ),
                    vertical=vmap.get((_ss_attr(align_el, "Vertical") or "").lower()),
                    wrap_text=_ss_attr(align_el, "WrapText") in ("1", "true", "True"),
                )
            borders_el = child(st, "Borders")
            if borders_el is not None:
                sides = {}
                for b in children(borders_el, "Border"):
                    pos = (_ss_attr(b, "Position") or "").lower()
                    if pos in ("left", "right", "top", "bottom", "diagonal"):
                        col = _xml_color(_ss_attr(b, "Color")) or "FF000000"
                        sides[pos] = Side(style="thin", color=col)
                if sides:
                    kwargs["border"] = Border(**sides)
            styles[sid] = kwargs
    sheets = children(root, "Worksheet")
    if not sheets:
        sheets = [c for c in root.iter() if c.tag.rsplit("}", 1)[-1] == "Worksheet"]
    first = True
    for ws_el in sheets:
        name = _ss_attr(ws_el, "Name") or "Sheet"
        ws: Any
        if first:
            ws = wb.active
            ws.title = _xls_safe_sheet_title(name, used)
            first = False
        else:
            ws = wb.create_sheet(title=_xls_safe_sheet_title(name, used))
        table = next(
            (c for c in ws_el.iter() if c.tag.rsplit("}", 1)[-1] == "Table"), None
        )
        if table is None:
            continue
        for col_el in children(table, "Column"):
            idx = int(_ss_attr(col_el, "Index") or 1)
            width = _ss_attr(col_el, "Width")
            if width:
                try:
                    ws.column_dimensions[get_column_letter(idx)].width = float(width)
                except Exception:
                    pass
        row_no = 1
        for row_el in children(table, "Row"):
            ridx = _ss_attr(row_el, "Index")
            if ridx:
                try:
                    row_no = int(ridx)
                except Exception:
                    pass
            col_no = 1
            for cell_el in children(row_el, "Cell"):
                cidx = _ss_attr(cell_el, "Index")
                if cidx:
                    try:
                        col_no = int(cidx)
                    except Exception:
                        pass
                data_node = child(cell_el, "Data")
                value: Any = None
                if data_node is not None and data_node.text is not None:
                    type_name = _ss_attr(data_node, "Type") or "String"
                    t = type_name.lower()
                    raw_val = data_node.text or ""
                    if t == "number":
                        try:
                            value = float(raw_val) if "." in raw_val else int(raw_val)
                        except Exception:
                            value = raw_val
                    elif t == "boolean":
                        value = raw_val.strip().lower() in ("1", "true")
                    elif t == "datetime":
                        try:
                            value = __import__("datetime").datetime.fromisoformat(
                                raw_val.replace("Z", "+00:00")
                            )
                        except Exception:
                            value = raw_val
                    else:
                        value = raw_val
                c = ws.cell(row=row_no, column=col_no)
                if value is not None:
                    c.value = value
                style_id = _ss_attr(cell_el, "StyleID")
                if style_id and style_id in styles:
                    for k, v in styles[style_id].items():
                        if k == "number_format":
                            c.number_format = v
                        else:
                            setattr(c, k, v)
                ma = _ss_attr(cell_el, "MergeAcross")
                md = _ss_attr(cell_el, "MergeDown")
                if ma or md:
                    try:
                        ws.merge_cells(
                            start_row=row_no,
                            end_row=row_no + int(md or 0),
                            start_column=col_no,
                            end_column=col_no + int(ma or 0),
                        )
                    except Exception:
                        pass
                col_no += 1
            row_el_h = _ss_attr(row_el, "Height")
            if row_el_h:
                try:
                    ws.row_dimensions[row_no].height = float(row_el_h)
                except Exception:
                    pass
            row_el_hide = _ss_attr(row_el, "Hidden")
            if row_el_hide in ("1", "true", "True"):
                try:
                    ws.row_dimensions[row_no].hidden = True
                except Exception:
                    pass
            row_no += 1
    return wb


def _delimited_to_workbook(raw: bytes, Workbook):
    import csv

    text = _decode_text_blob(raw)
    if not text.strip() or "\x00" in text[:200]:
        return None
    lines = text.splitlines()
    sample = "\n".join(lines[:30])
    delim = (
        "\t"
        if "\t" in sample
        else ";"
        if sample.count(";") > sample.count(",")
        else ","
    )
    rows = list(csv.reader(io.StringIO(text), delimiter=delim))
    if not rows:
        return None
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            cell_value = _text_cell_value(val)
            if cell_value is not None:
                ws.cell(row=r + 1, column=c + 1, value=cell_value)
    return wb


def _text_table_to_workbook(raw: bytes, Workbook):
    head = raw[:4096]
    stripped = raw.lstrip(b"\xef\xbb\xbf\xff\xfe \t\r\n")
    if stripped[:1] == b"<" or b"<table" in head.lower() or b"<html" in head.lower():
        txt = _decode_text_blob(raw)
        if "urn:schemas-microsoft-com:office:spreadsheet" in txt:
            wb_cand = _spreadsheetml_to_workbook(raw, Workbook)
            if wb_cand is not None:
                return wb_cand
        wb_html = _html_tables_to_workbook(raw, Workbook)
        if wb_html is not None:
            return wb_html
    if stripped[:5] == b"<?xml":
        wb_cand2 = _spreadsheetml_to_workbook(raw, Workbook)
        if wb_cand2 is not None:
            return wb_cand2
    return _delimited_to_workbook(raw, Workbook)


def _xls_to_xlsx_pure(src: str, dst: str) -> tuple[bool, str]:
    try:
        import xlrd
    except Exception as e:
        return False, "thiếu thư viện xlrd (%s)" % e
    try:
        from openpyxl import Workbook
        from openpyxl.comments import Comment
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter
    except Exception as e:
        return False, "thiếu thư viện openpyxl (%s)" % e
    try:
        with open(hp(src), "rb") as f:
            raw = f.read()
    except Exception as e:
        return False, "%s: %s" % (type(e).__name__, e)
    try:
        book = xlrd.open_workbook(file_contents=raw, formatting_info=True)
    except Exception as e_xls:
        try:
            wb_txt = _text_table_to_workbook(raw, Workbook)
        except Exception as e_txt:
            return (
                False,
                "%s: %s; fallback text: %s" % (type(e_xls).__name__, e_xls, e_txt),
            )
        if wb_txt is None:
            return False, "%s: %s" % (type(e_xls).__name__, e_xls)
        try:
            out = io.BytesIO()
            wb_txt.save(out)
            with open(hp(dst), "wb") as fw:
                fw.write(out.getvalue())
            return True, ""
        except Exception as e:
            return False, "lưu xlsx lỗi: %s" % e
    try:
        nsheets = book.nsheets
        if nsheets <= 0:
            return False, "workbook không có sheet nào"
        wb = Workbook()
        used_titles: set[str] = set()
        style_cache: dict[int, Any] = {}

        def side(style_idx, colour_idx):
            st = _XLS_BORDER_STYLES.get(int(style_idx or 0))
            if not st:
                return Side()
            return Side(
                style=cast(Any, st),
                color=_xls_color(book, colour_idx) or "FF000000",
            )

        def style_for(xf_idx):
            if xf_idx in style_cache:
                return style_cache[xf_idx]
            xf = book.xf_list[xf_idx]
            f = book.font_list[xf.font_index]
            underline = None
            ut = int(getattr(f, "underline_type", 0) or 0)
            if ut == 1:
                underline = "single"
            elif ut == 2:
                underline = "double"
            elif ut == 33:
                underline = "singleAccounting"
            elif ut == 34:
                underline = "doubleAccounting"
            esc = int(getattr(f, "escapement", 0) or 0)
            font = Font(
                name=f.name or None,
                size=float(f.height) / 20.0 if f.height else None,
                bold=bool(getattr(f, "bold", False) or getattr(f, "weight", 0) >= 700),
                italic=bool(f.italic),
                underline=underline,
                strike=bool(getattr(f, "struck_out", 0)),
                color=_xls_color(book, f.colour_index),
                vertAlign="superscript"
                if esc == 1
                else "subscript"
                if esc == 2
                else None,
            )
            bg = xf.background
            pat = int(getattr(bg, "fill_pattern", 0) or 0)
            fg = _xls_color(book, getattr(bg, "pattern_colour_index", None))
            bkg = _xls_color(book, getattr(bg, "background_colour_index", None))
            if pat == 0:
                fill = PatternFill()
            elif pat == 1:
                fill = PatternFill(
                    fill_type="solid",
                    start_color=fg or "FF000000",
                    end_color=fg or "FF000000",
                )
            else:
                fill = PatternFill(
                    fill_type=cast(Any, _XLS_FILL_PATTERNS.get(pat, "gray125")),
                    start_color=fg or "FF000000",
                    end_color=bkg or "FFFFFFFF",
                )
            bd = xf.border
            border = Border(
                left=side(bd.left_line_style, bd.left_colour_index),
                right=side(bd.right_line_style, bd.right_colour_index),
                top=side(bd.top_line_style, bd.top_colour_index),
                bottom=side(bd.bottom_line_style, bd.bottom_colour_index),
                diagonal=side(
                    getattr(bd, "diag_line_style", 0),
                    getattr(bd, "diag_colour_index", 0),
                ),
            )
            al = xf.alignment
            rot = int(getattr(al, "rotation", 0) or 0)
            if 0 < rot <= 90:
                trot = rot
            elif 90 < rot < 180:
                trot = rot - 180
            else:
                trot = 0
            alignment = Alignment(
                horizontal=_XLS_H_ALIGN.get(int(al.hor_align or 0)),
                vertical=_XLS_V_ALIGN.get(int(al.vert_align or 0)),
                wrap_text=bool(getattr(al, "text_wrapped", 0)),
                shrink_to_fit=bool(getattr(al, "shrink_to_fit", 0)),
                indent=int(getattr(al, "indent_level", 0) or 0),
                text_rotation=trot,
            )
            numfmt = None
            try:
                finfo = book.format_map.get(xf.format_key)
                if (
                    finfo
                    and finfo.format_str
                    and (finfo.format_str.strip().lower() != "general")
                ):
                    numfmt = finfo.format_str
            except Exception:
                pass
            style_cache[xf_idx] = (font, fill, border, alignment, numfmt)
            return style_cache[xf_idx]

        def has_box(xf_idx):
            xf = book.xf_list[xf_idx]
            if int(getattr(xf.background, "fill_pattern", 0) or 0):
                return True
            bd = xf.border
            return any(
                int(getattr(bd, a, 0) or 0)
                for a in (
                    "top_line_style",
                    "bottom_line_style",
                    "left_line_style",
                    "right_line_style",
                    "diag_line_style",
                )
            )

        def apply_style(cell, xf_idx):
            font, fill, border, alignment, numfmt = style_for(xf_idx)
            cell.font = font
            cell.fill = fill
            cell.border = border
            cell.alignment = alignment
            if numfmt:
                cell.number_format = numfmt

        active_index = 0
        ws: Any
        for si in range(nsheets):
            sh = book.sheet_by_index(si)
            title = _xls_safe_sheet_title(sh.name, used_titles)
            if si == 0:
                ws = wb.active
                ws.title = title
            else:
                ws = wb.create_sheet(title=title)
            vis = int(getattr(sh, "visibility", 0) or 0)
            if vis == 1:
                ws.sheet_state = "hidden"
            elif vis == 2:
                ws.sheet_state = "veryHidden"
            if getattr(sh, "sheet_selected", False):
                active_index = si
            for rx in range(sh.nrows):
                for cx in range(sh.ncols):
                    src_cell = sh.cell(rx, cx)
                    ctype = src_cell.ctype
                    if ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                        if has_box(src_cell.xf_index):
                            apply_style(
                                ws.cell(row=rx + 1, column=cx + 1), src_cell.xf_index
                            )
                        continue
                    value = src_cell.value
                    if ctype == xlrd.XL_CELL_DATE:
                        try:
                            value = xlrd.xldate_as_datetime(
                                cast(float, value), book.datemode
                            )
                        except Exception:
                            pass
                    elif ctype == xlrd.XL_CELL_BOOLEAN:
                        value = bool(value)
                    elif ctype == xlrd.XL_CELL_ERROR:
                        value = xlrd.error_text_from_code.get(
                            cast(int, value), "#VALUE!"
                        )
                    elif ctype == xlrd.XL_CELL_TEXT:
                        value = _xls_clean_text(str(value))
                    c = ws.cell(row=rx + 1, column=cx + 1, value=value)
                    apply_style(c, src_cell.xf_index)
            for rng_ in getattr(sh, "merged_cells", None) or []:
                try:
                    rlo, rhi, clo, chi = rng_
                    if rhi > rlo and chi > clo:
                        ws.merge_cells(
                            start_row=rlo + 1,
                            end_row=rhi,
                            start_column=clo + 1,
                            end_column=chi,
                        )
                except Exception:
                    pass
            for colx, ci in (getattr(sh, "colinfo_map", None) or {}).items():
                try:
                    dim = ws.column_dimensions[get_column_letter(int(colx) + 1)]
                    width = getattr(ci, "width", 0) or 0
                    if width:
                        dim.width = round(float(width) / 256.0, 2)
                    if getattr(ci, "hidden", 0):
                        dim.hidden = True
                except Exception:
                    pass
            for rowx, ri in (getattr(sh, "rowinfo_map", None) or {}).items():
                try:
                    dim = ws.row_dimensions[int(rowx) + 1]
                    height = getattr(ri, "height", 0) or 0
                    if height:
                        dim.height = round(float(height) / 20.0, 2)
                    if getattr(ri, "hidden", 0):
                        dim.hidden = True
                except Exception:
                    pass
            if getattr(sh, "panes_are_frozen", False):
                try:
                    hp_ = int(getattr(sh, "horz_split_pos", 0) or 0)
                    vp_ = int(getattr(sh, "vert_split_pos", 0) or 0)
                    if hp_ or vp_:
                        ws.freeze_panes = ws.cell(
                            row=vp_ + 1, column=hp_ + 1
                        ).coordinate
                except Exception:
                    pass
            for key, hl in (getattr(sh, "hyperlink_map", None) or {}).items():
                try:
                    rx, cx = key
                    url = getattr(hl, "url_or_path", None)
                    if url:
                        ws.cell(row=rx + 1, column=cx + 1).hyperlink = url
                except Exception:
                    pass
            for key, note in (getattr(sh, "cell_note_map", None) or {}).items():
                try:
                    rx, cx = key
                    text = getattr(note, "text", None)
                    if text:
                        ws.cell(row=rx + 1, column=cx + 1).comment = Comment(
                            _xls_clean_text(str(text)),
                            str(getattr(note, "author", "") or ""),
                        )
                except Exception:
                    pass
        if 0 <= active_index < nsheets:
            wb.active = active_index
        out = io.BytesIO()
        wb.save(out)
        with open(hp(dst), "wb") as fw:
            fw.write(out.getvalue())
        return True, ""
    except Exception as e:
        return False, "%s: %s" % (type(e).__name__, e)
    finally:
        try:
            book.release_resources()
        except Exception:
            pass


def _xls_pure_exec(src: str, dst: str, _timeout: int = 300) -> tuple[bool, str]:
    return _xls_to_xlsx_pure(src, dst)


def _word_convert_dispatch(
    src: str, dst: str, timeout: int = 300
) -> tuple[bool, str, str]:
    errors: list[str] = []
    if _progid_available("Word.Application"):
        ok, err = _office_convert_staged(src, dst, timeout, _word_convert_exec, ".docx")
        if ok:
            return True, "", "Word"
        errors.append("Word: " + err)
    if _progid_available("TextMaker.Application"):
        ok, err = _office_convert_staged(
            src, dst, timeout, _textmaker_convert_exec, ".docx"
        )
        if ok:
            return True, "", "TextMaker"
        errors.append("TextMaker: " + err)
    ok, err = _office_convert_staged(src, dst, timeout, _doc2docx_exec, ".docx")
    if ok:
        return True, "", "doc2docx"
    errors.append("doc2docx: " + err)
    return False, " | ".join(errors) or "không có bộ chuyển đổi .doc", ""


def _excel_convert_dispatch(
    src: str, dst: str, timeout: int = 300
) -> tuple[bool, str, str]:
    errors: list[str] = []
    if _progid_available("Excel.Application"):
        ok, err = _office_convert_staged(
            src, dst, timeout, _excel_convert_exec, ".xlsx"
        )
        if ok:
            return True, "", "Excel"
        errors.append("Excel: " + err)
    if _progid_available("PlanMaker.Application"):
        ok, err = _office_convert_staged(
            src, dst, timeout, _planmaker_convert_exec, ".xlsx"
        )
        if ok:
            return True, "", "PlanMaker"
        errors.append("PlanMaker: " + err)
    ok, err = _office_convert_staged(src, dst, timeout, _xls_pure_exec, ".xlsx")
    if ok:
        return True, "", "xlrd+openpyxl"
    errors.append("xlrd+openpyxl: " + err)
    return False, " | ".join(errors) or "không có bộ chuyển đổi .xls", ""


def word_convert(src: str, dst: str, timeout: int = 300) -> tuple[bool, str]:
    ok, err, _engine = _word_convert_dispatch(src, dst, timeout)
    return ok, err


def excel_convert(src: str, dst: str, timeout: int = 300) -> tuple[bool, str]:
    ok, err, _engine = _excel_convert_dispatch(src, dst, timeout)
    return ok, err


@dataclass
class Stats:
    scanned: int = 0
    repaired: int = 0
    renamed: int = 0
    converted: int = 0
    clean: int = 0
    failed: int = 0
    skipped: int = 0
    _lock: threading.Lock = field(
        default_factory=threading.Lock, init=False, repr=False, compare=False
    )

    def add(self, name: str, n: int = 1) -> None:
        with self._lock:
            setattr(self, name, getattr(self, name) + n)

    def line(self) -> str:
        with self._lock:
            return f"quét {self.scanned} | sửa {self.repaired} | đổi tên {self.renamed} | convert {self.converted} | sạch {self.clean} | lỗi {self.failed} | bỏ qua {self.skipped}"


_TARGET_LOCK = threading.Lock()
_RESERVED_TARGETS: set = set()
_QUARANTINE_LOCK = threading.Lock()


def _target_stem(path: str) -> str:
    low = path.lower()
    if low.endswith(".tmp"):
        stem = path[:-4]
        stem_low = stem.lower()
        for ext in sorted(OFFICE_EXT_IN, key=len, reverse=True):
            if stem_low.endswith(ext):
                return stem[: -len(ext)]
    return os.path.splitext(path)[0]


def _reserve_target(path: str, out_ext: str, lock_dir: str | None = None) -> str:
    base = _target_stem(path)
    want = base + out_ext
    if os.path.normcase(want) == os.path.normcase(path):
        return want
    with _TARGET_LOCK:
        for i in range(1000):
            target = want if i == 0 else f"{base} ({i}){out_ext}"
            if os.path.exists(hp(target)):
                continue
            key = os.path.normcase(target)
            if lock_dir:
                digest = hashlib.sha256(
                    key.encode("utf-8", "surrogatepass")
                ).hexdigest()
                marker = os.path.join(lock_dir, digest + ".lk")
                try:
                    fd = os.open(marker, os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o600)
                except FileExistsError:
                    continue
                os.close(fd)
                if os.path.exists(hp(target)):
                    try:
                        os.unlink(marker)
                    except OSError:
                        pass
                    continue
                return target
            if key in _RESERVED_TARGETS:
                continue
            _RESERVED_TARGETS.add(key)
            return target
    raise RuntimeError(f"không tìm được tên trống cho {path}")


def _write_atomic(target: str, data: bytes) -> None:
    d = os.path.dirname(hp(target)) or "."
    ensure_writable(target)
    fd, tmp = tempfile.mkstemp(prefix=".docr_", suffix=".tmp", dir=d)
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, hp(target))
    except Exception:
        try:
            os.unlink(tmp)
        except OSError:
            pass
        raise


def _apply_mtime(src: str, dst: str) -> None:
    try:
        st = os.stat(hp(src))
        os.utime(hp(dst), (st.st_atime, st.st_mtime))
    except OSError:
        pass


def quarantine_copy(src: str, root: str, qdir: str) -> None:
    rel = os.path.relpath(src, root)
    with _QUARANTINE_LOCK:
        dst = os.path.join(qdir, rel)
        os.makedirs(os.path.dirname(hp(dst)) or ".", exist_ok=True)
        if os.path.exists(hp(dst)):
            dst = unique_path(dst)
        shutil.copy2(hp(src), hp(dst))


def process_file(
    path: str,
    root: str,
    *,
    backup: bool,
    qdir: str,
    log: Log,
    stats: Stats,
    dry_run: bool,
    lock_dir: str | None = None,
) -> None:
    stats.add("scanned")
    f = inspect(path)
    rel = os.path.relpath(path, root)
    if f.kind == "broken":
        stats.add("failed")
        log(f"{rel}: BỎ QUA - {', '.join(f.reasons)}", "err")
        return
    if f.kind in ("empty", "missing"):
        stats.add("skipped")
        return
    if f.kind == "stub":
        stats.add("skipped")
        log(f"{rel}: FILE RỖNG, không sửa - {', '.join(f.reasons)}", "warn")
        return
    if f.kind == "encrypted":
        stats.add("skipped")
        log(
            f"{rel}: file mã hoá bằng mật khẩu, không xử lý được (mở bằng Word/Excel rồi Save As)",
            "skip",
        )
        return
    if f.kind == "clean":
        stats.add("clean")
        return
    keep_macros = bool(f.m0yv and f.legit_vba)
    if keep_macros:
        out_ext = ".docm" if f.family == "word" else ".xlsm"
    else:
        out_ext = WORD_EXT_OUT if f.family == "word" else EXCEL_EXT_OUT
    target = _reserve_target(path, out_ext, lock_dir)
    if dry_run:
        log(f"{rel}: [dry-run] sẽ xử lý ({f.kind}) -> {os.path.basename(target)}")
        _release_target_lock(target, lock_dir)
        return
    try:
        if f.kind == "legacy":
            is_excel = f.family == "excel"
            d = os.path.dirname(hp(target)) or "."
            suffix = ".xlsx" if is_excel else ".docx"
            prefix = ".docr_x_" if is_excel else ".docr_w_"
            fd, tmp_dst = tempfile.mkstemp(prefix=prefix, suffix=suffix, dir=d)
            os.close(fd)
            os.unlink(tmp_dst)
            if is_excel:
                ok, err, engine = _excel_convert_dispatch(path, tmp_dst)
            else:
                ok, err, engine = _word_convert_dispatch(path, tmp_dst)
            if not ok:
                try:
                    os.unlink(tmp_dst)
                except OSError:
                    pass
                stats.add("failed")
                log(f"{rel}: convert {f.ext} thất bại - {err}", "err")
                _release_target_lock(target, lock_dir)
                return
            try:
                with open(hp(tmp_dst), "rb") as fh:
                    raw = fh.read()
                if raw[:4] == b"PK\x03\x04":
                    with zipfile.ZipFile(io.BytesIO(raw)) as zf:
                        names = zf.namelist()
                        needs_clean = any(
                            n.lower().startswith(DROP_PART_PREFIX) for n in names
                        )
                        if not needs_clean:
                            needs_clean = any(
                                n.lower().startswith(("customxml/", "xl/customxml/"))
                                and n.lower().endswith(".xml")
                                and _is_m0yv_customxml(n, zf.read(n))
                                for n in names
                            )
                        if needs_clean:
                            st = BuildStats()
                            _write_atomic(
                                tmp_dst,
                                build_clean_package(
                                    raw, st, family=f.family, main_part=f.main_part
                                ),
                            )
            except Exception as e:
                log(f"{rel}: hậu kiểm {suffix.lstrip('.')} lỗi — {e}", "warn")
            if backup:
                quarantine_copy(path, root, qdir)
            ensure_writable(target)
            os.replace(hp(tmp_dst), hp(target))
            _apply_mtime(path, target)
            if os.path.normcase(target) != os.path.normcase(path):
                ensure_writable(path)
                os.remove(hp(path))
            stats.add("converted")
            app_label = engine or ("Excel" if is_excel else "Word")
            log(
                f"{rel}: {f.ext} -> {os.path.basename(target)} ({app_label}, macro disabled)",
                "ok",
            )
            okv, probs = validate_package(target)
            if not okv:
                stats.add("failed")
                log(f"    kiểm tra sau convert: {', '.join(probs)}", "warn")
            _release_target_lock(target, lock_dir)
            return
        with open(hp(path), "rb") as fh:
            raw = fh.read()
        st = BuildStats()
        clean_vba = None
        vba_part_name = None
        if keep_macros:
            vba_part_name = (
                "word/vbaProject.bin" if f.family == "word" else "xl/vbaProject.bin"
            )
            with zipfile.ZipFile(io.BytesIO(raw)) as zf:
                actual = next(
                    (n for n in zf.namelist() if n.lower() == vba_part_name.lower()),
                    None,
                )
                if not actual:
                    raise ValueError("không tìm thấy vbaProject.bin để giữ macro")
                vinfo = _analyze_vba_project(zf.read(actual))
                if vinfo.get("clean") is not None:
                    clean_vba = vinfo["clean"]
                elif vinfo.get("m0yv"):
                    raise ValueError(
                        "không làm sạch được VBA m0yv: %s"
                        % (vinfo.get("error") or "lỗi không rõ")
                    )
        new = build_clean_package(
            raw,
            st,
            family=f.family,
            main_part=f.main_part,
            keep_macros=keep_macros,
            payload_parts=f.payload_parts,
            customui_parts=f.customui_parts,
            clean_vba_bytes=clean_vba,
            vba_part_name=vba_part_name,
        )
        expected_ct = (
            (CT_DOCM if f.family == "word" else CT_XLSM)
            if keep_macros
            else CT_DOCX
            if f.family == "word"
            else CT_XLSX
        )
        okv, probs = validate_package_data(
            new,
            _family=f.family,
            main_part=f.main_part,
            expected_main_ct=expected_ct,
            keep_vba=keep_macros,
        )
        if not okv:
            raise ValueError("kiểm tra package sau sửa lỗi: " + ", ".join(probs))
        if backup:
            quarantine_copy(path, root, qdir)
        _write_atomic(target, new)
        _apply_mtime(path, target)
        if os.path.normcase(target) != os.path.normcase(path):
            ensure_writable(path)
            os.remove(hp(path))
        detail = f"{'; '.join(st.dropped[:4])}{('...' if len(st.dropped) > 4 else '')}"
        if keep_macros:
            stats.add("repaired")
            where = (
                "tại chỗ"
                if os.path.normcase(target) == os.path.normcase(path)
                else f"-> {os.path.basename(target)}"
            )
            log(
                f"{rel}: sửa m0yv, GIỮ VBA/macro thật {where}{(f' ({detail})' if detail else '')}",
                "ok",
            )
        elif f.family == "excel":
            stats.add("renamed")
            why = (
                "bỏ toàn bộ macro m0yv"
                if f.m0yv or f.payload_parts or f.customui_parts
                else "chuẩn hoá OOXML"
            )
            log(
                f"{rel}: {f.ext} -> {os.path.basename(target)} ({why}){(f' ({detail})' if detail else '')}",
                "ok",
            )
        elif f.ext != WORD_EXT_OUT:
            stats.add("renamed")
            log(
                f"{rel}: {f.ext} -> {os.path.basename(target)}{(f' ({detail})' if detail else '')}",
                "ok",
            )
        else:
            stats.add("repaired")
            log(f"{rel}: sửa docm-đổi-đuôi tại chỗ ({detail})", "ok")
        for w in st.warnings:
            log(f"    {w}", "warn")
    except PermissionError as e:
        stats.add("failed")
        log(f"{rel}: KHÔNG GHI ĐƯỢC (file đang mở trong Word?) — {e}", "err")
    except Exception as e:
        stats.add("failed")
        log(f"{rel}: LỖI — {e}", "err")
    _release_target_lock(target, lock_dir)


def list_all_drives() -> list[str]:
    if os.name != "nt":
        return []
    try:
        k32 = ctypes.windll.kernel32
        mask = k32.GetLogicalDrives()
        out: list[str] = []
        for i in range(26):
            if not mask & 1 << i:
                continue
            root = f"{chr(65 + i)}:\\"
            try:
                if k32.GetDriveTypeW(root) not in (2, 3):
                    continue
                if os.path.exists(root):
                    out.append(root)
            except OSError:
                continue
        return out
    except Exception:
        return []


def iter_files(root: str, exclude_dirs: Iterable[str] = ()) -> Iterable[str]:
    root = hp(root)
    if os.path.isfile(root):
        fn = os.path.basename(root)
        ext = os.path.splitext(fn)[1].lower()
        if (ext in OFFICE_EXT_IN or _is_office_tmp_name(fn)) and (
            not fn.startswith("~$")
        ):
            yield root
        return
    excluded = set()
    for d in exclude_dirs:
        if not d:
            continue
        try:
            excluded.add(os.path.normcase(os.path.realpath(os.path.abspath(d))))
        except OSError:
            excluded.add(os.path.normcase(os.path.abspath(d)))
    for dirpath, dirnames, filenames in os.walk(root):
        kept = []
        for d in dirnames:
            low_d = d.lower()
            if low_d == QUARANTINE_NAME:
                continue
            if low_d in ("$recycle.bin", "system volume information"):
                continue
            full = os.path.normcase(
                os.path.realpath(os.path.abspath(os.path.join(dirpath, d)))
            )
            if full in excluded:
                continue
            kept.append(d)
        dirnames[:] = kept
        for fn in filenames:
            ext = os.path.splitext(fn)[1].lower()
            if ext not in OFFICE_EXT_IN and not _is_office_tmp_name(fn):
                continue
            if fn.startswith("~$"):
                continue
            yield os.path.join(dirpath, fn)


_STAT_FIELDS = (
    "scanned",
    "repaired",
    "renamed",
    "converted",
    "clean",
    "failed",
    "skipped",
)


def _release_target_lock(target: str, lock_dir: str | None) -> None:
    if lock_dir:
        digest = hashlib.sha256(
            os.path.normcase(target).encode("utf-8", "surrogatepass")
        ).hexdigest()
        try:
            os.unlink(os.path.join(lock_dir, digest + ".lk"))
        except OSError:
            pass
    else:
        with _TARGET_LOCK:
            _RESERVED_TARGETS.discard(os.path.normcase(target))


def _default_workers() -> int:
    cpu = os.cpu_count() or 1
    return max(1, min(4, cpu))


def _process_file_safe(
    path: str,
    root: str,
    backup: bool,
    qdir: str,
    log: Log,
    stats: Stats,
    lock_dir: str | None = None,
) -> None:
    try:
        process_file(
            path,
            root,
            backup=backup,
            qdir=qdir,
            log=log,
            stats=stats,
            dry_run=False,
            lock_dir=lock_dir,
        )
    except FileNotFoundError:
        stats.add("skipped")
    except Exception as e:
        if getattr(e, "winerror", None) in (2, 3):
            stats.add("skipped")
            return
        stats.add("failed")
        try:
            rel = os.path.relpath(path, root)
        except Exception:
            rel = path
        log(f"{rel}: LỖI - {type(e).__name__}: {e}", "err")


def _process_file_proc_worker(task):
    path, root, backup, qdir, lock_dir = task
    wlog = Log(quiet=True)
    wstats = Stats()
    _process_file_safe(path, root, backup, qdir, wlog, wstats, lock_dir)
    counts = {k: getattr(wstats, k) for k in _STAT_FIELDS}
    return wlog.lines, counts


def _apply_worker_result(lines, counts, log: Log, stats: Stats) -> None:
    for k in _STAT_FIELDS:
        n = counts.get(k, 0)
        if n:
            stats.add(k, n)
    for line in lines:
        log(line)


def _run_job_pool(
    ex,
    files,
    base_dir: str,
    backup: bool,
    qdir: str,
    lock_dir: str | None,
    log: Log,
    stats: Stats,
    completed: set,
    workers: int,
) -> None:
    it = iter(files)
    pending: dict[concurrent.futures.Future, str] = {}
    max_pending = max(4, workers * 4)

    def fill() -> None:
        while len(pending) < max_pending:
            try:
                p = next(it)
            except StopIteration:
                return
            fut = ex.submit(
                _process_file_proc_worker, (p, base_dir, backup, qdir, lock_dir)
            )
            pending[fut] = p

    fill()
    while pending:
        done, _ = concurrent.futures.wait(
            pending.keys(), return_when=concurrent.futures.FIRST_COMPLETED
        )
        for fut in done:
            p = pending.pop(fut)
            lines, counts = fut.result()
            completed.add(p)
            _apply_worker_result(lines, counts, log, stats)
        fill()


def scan_roots(roots: list[str], *, backup: bool, qdir: str | None, log: Log) -> Stats:
    stats = Stats()
    q_abs = os.path.abspath(hp(qdir)) if backup and qdir else None
    workers = _default_workers()
    seen = set()
    jobs: list[tuple[str, str, list[str]]] = []
    for root in roots:
        root = hp(root)
        if not os.path.exists(root):
            log(f"không tồn tại: {root}", "err")
            stats.add("failed")
            continue
        base_dir = root if os.path.isdir(root) else os.path.dirname(root)
        q = q_abs or (os.path.join(base_dir, QUARANTINE_NAME) if backup else "")
        if backup and q:
            try:
                os.makedirs(hp(q), exist_ok=True)
            except Exception as e:
                log(f"không tạo được thư mục backup {q}: {e}", "err")
                stats.add("failed")
                continue
        log(f"=== {base_dir}")
        files: list[str] = []
        for p in iter_files(root, [q] if backup and q else []):
            key = os.path.normcase(os.path.abspath(p))
            if key in seen:
                continue
            seen.add(key)
            files.append(p)
        log(f"    {len(files)} file .docx/.docm/.doc/.xlsm/.xls")
        if files:
            jobs.append((base_dir, q, files))
    total = sum((len(files) for _, _, files in jobs))
    lock_dir: str | None = None
    try:
        lock_dir = tempfile.mkdtemp(prefix="omr_locks_")
    except Exception:
        lock_dir = None
    pool = None
    try:
        if total >= 8 and workers > 1 and (lock_dir is not None):
            try:
                pool = concurrent.futures.ProcessPoolExecutor(
                    max_workers=workers, mp_context=multiprocessing.get_context("spawn")
                )
            except Exception as e:
                log(f"không tạo được pool đa tiến trình ({e}) - chạy tuần tự", "warn")
                pool = None
        for base_dir, q, files in jobs:
            remaining = files
            if pool is not None:
                completed: set[str] = set()
                try:
                    _run_job_pool(
                        pool,
                        files,
                        base_dir,
                        backup,
                        q,
                        lock_dir,
                        log,
                        stats,
                        completed,
                        workers,
                    )
                    continue
                except Exception as e:
                    log(
                        f"đa tiến trình lỗi ({type(e).__name__}: {e}) - chuyển tuần tự",
                        "warn",
                    )
                    try:
                        pool.shutdown(wait=True, cancel_futures=True)
                    except Exception:
                        pass
                    pool = None
                    remaining = [p for p in files if p not in completed]
            for p in remaining:
                _process_file_safe(p, base_dir, backup, q, log, stats, lock_dir)
            with _TARGET_LOCK:
                _RESERVED_TARGETS.clear()
    finally:
        if pool is not None:
            try:
                pool.shutdown(wait=True)
            except Exception:
                pass
        if lock_dir:
            shutil.rmtree(lock_dir, ignore_errors=True)
    log("")
    log(stats.line(), "ok")
    return stats


MINER_ROOT_RE = re.compile(r"^[0-9A-Fa-f]{16}$")
MINER_UID_RE = re.compile(r"^[0-9A-Fa-f]{16}$")
MINER_RUN_RE = re.compile(r"^MicrosoftEdgeUpdateRun[0-9A-Fa-f]{8,16}$")
MINER_TASK_RE = re.compile(r"^MicrosoftEdgeUpdateTaskMachine[0-9A-Fa-f]{8,16}$")
MINER_SERVICE_RE = re.compile(r"^MicrosoftEdgeUpdateRun[0-9A-Fa-f]{8,16}$")
MINER_PATH_RE = re.compile(r"\\programdata\\[0-9a-f]{16}\\[0-9a-f]{16}\\")
MINER_ASIDE_SUFFIX = ".omr-delete"


def _default_miner_bases() -> list[str]:
    raw: list[str] = []
    env_base = os.environ.get("PROGRAMDATA")
    if env_base:
        raw.append(env_base)
    for drive in list_all_drives():
        raw.append(os.path.join(drive, "ProgramData"))
    unique: dict[str, str] = {}
    for base in raw:
        if not base:
            continue
        try:
            abs_base = os.path.abspath(base)
        except OSError:
            continue
        key = os.path.normcase(abs_base)
        if key not in unique and os.path.isdir(abs_base):
            unique[key] = abs_base
    return list(unique.values())


def _has_miner_uid_tree(root: str) -> bool:
    try:
        entries = list(os.scandir(root))
    except OSError:
        return False
    for entry in entries:
        if not MINER_UID_RE.fullmatch(entry.name):
            continue
        try:
            if not entry.is_dir(follow_symlinks=False):
                continue
            names = {name.lower() for name in os.listdir(entry.path)}
        except OSError:
            continue
        uid = entry.name.lower()
        if (
            f"{uid}.dll" in names
            or f"{uid}.exe" in names
            or ("vh" in names and any(n.endswith(".dll") for n in names))
        ):
            return True
    return False


def _find_miner_dirs(bases: list[str] | None = None) -> list[str]:
    search_bases = bases if bases is not None else _default_miner_bases()
    found: dict[str, str] = {}
    for base in search_bases:
        if not base:
            continue
        try:
            abs_base = os.path.abspath(base)
        except OSError:
            continue
        if not os.path.isdir(abs_base):
            continue
        try:
            entries = list(os.scandir(abs_base))
        except OSError:
            continue
        for entry in entries:
            if not MINER_ROOT_RE.fullmatch(entry.name):
                continue
            try:
                if not entry.is_dir(follow_symlinks=False):
                    continue
            except OSError:
                continue
            if _has_miner_uid_tree(entry.path):
                found[os.path.normcase(entry.path)] = entry.path
    return list(found.values())


def _miner_markers(dirs: list[str]) -> tuple[str, ...]:
    values: list[str] = []
    for path in dirs:
        name = os.path.basename(os.path.normpath(path)).lower()
        if name and name not in values:
            values.append(name)
    return tuple(values)


def _is_miner_text(value: Any, markers: tuple[str, ...]) -> bool:
    if not isinstance(value, str):
        return False
    normalized = value.replace("/", "\\").lower()
    if any(marker in normalized for marker in markers):
        return True
    return bool(MINER_PATH_RE.search(normalized))


def _run_hidden(args: list[str], timeout: int = 120) -> bool:
    try:
        completed = subprocess.run(
            args,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            check=False,
            timeout=timeout,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except OSError, subprocess.SubprocessError:
        return False
    return completed.returncode == 0


def _run_capture(args: list[str], timeout: int = 120) -> str:
    try:
        completed = subprocess.run(
            args,
            capture_output=True,
            check=False,
            timeout=timeout,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except OSError, subprocess.SubprocessError:
        return ""
    return completed.stdout.decode("latin-1", "ignore")


def _enable_miner_privileges() -> int:
    if os.name != "nt":
        return 0
    try:
        advapi32: Any = ctypes.windll.advapi32
        kernel32: Any = ctypes.windll.kernel32

        class LUID(ctypes.Structure):
            _fields_ = [
                ("LowPart", ctypes.c_uint32),
                ("HighPart", ctypes.c_int32),
            ]

        class LUID_AND_ATTRIBUTES(ctypes.Structure):
            _fields_ = [
                ("Luid", LUID),
                ("Attributes", ctypes.c_uint32),
            ]

        class TOKEN_PRIVILEGES(ctypes.Structure):
            _fields_ = [
                ("PrivilegeCount", ctypes.c_uint32),
                ("Privileges", LUID_AND_ATTRIBUTES * 1),
            ]

        kernel32.GetCurrentProcess.restype = ctypes.c_void_p
        kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
        kernel32.CloseHandle.restype = ctypes.c_int
        advapi32.OpenProcessToken.argtypes = [
            ctypes.c_void_p,
            ctypes.c_uint32,
            ctypes.POINTER(ctypes.c_void_p),
        ]
        advapi32.OpenProcessToken.restype = ctypes.c_int
        advapi32.LookupPrivilegeValueW.argtypes = [
            ctypes.c_wchar_p,
            ctypes.c_wchar_p,
            ctypes.POINTER(LUID),
        ]
        advapi32.LookupPrivilegeValueW.restype = ctypes.c_int
        advapi32.AdjustTokenPrivileges.argtypes = [
            ctypes.c_void_p,
            ctypes.c_int,
            ctypes.POINTER(TOKEN_PRIVILEGES),
            ctypes.c_uint32,
            ctypes.c_void_p,
            ctypes.c_void_p,
        ]
        advapi32.AdjustTokenPrivileges.restype = ctypes.c_int
        token = ctypes.c_void_p()
        if not advapi32.OpenProcessToken(
            kernel32.GetCurrentProcess(), 0x28, ctypes.byref(token)
        ):
            return 0
        enabled = 0
        try:
            for name in (
                "SeDebugPrivilege",
                "SeTakeOwnershipPrivilege",
                "SeRestorePrivilege",
                "SeBackupPrivilege",
                "SeSecurityPrivilege",
            ):
                luid = LUID()
                if not advapi32.LookupPrivilegeValueW(None, name, ctypes.byref(luid)):
                    continue
                privileges = TOKEN_PRIVILEGES()
                privileges.PrivilegeCount = 1
                privileges.Privileges[0].Luid = luid
                privileges.Privileges[0].Attributes = 2
                if advapi32.AdjustTokenPrivileges(
                    token,
                    False,
                    ctypes.byref(privileges),
                    ctypes.sizeof(privileges),
                    None,
                    None,
                ):
                    enabled += 1
        finally:
            kernel32.CloseHandle(token)
        return enabled
    except Exception:
        return 0


def _clear_path_attrs(path: str) -> None:
    target = hp(path)
    if os.name == "nt":
        try:
            kernel32: Any = ctypes.windll.kernel32
            kernel32.SetFileAttributesW.argtypes = [
                ctypes.c_wchar_p,
                ctypes.c_uint32,
            ]
            kernel32.SetFileAttributesW.restype = ctypes.c_int
            kernel32.SetFileAttributesW(target, 0x80)
        except Exception:
            pass
    try:
        os.chmod(target, stat.S_IWRITE | stat.S_IREAD)
    except OSError:
        pass


def _ownership_take(path: str) -> None:
    if os.name != "nt":
        return
    target = hp(path)
    if not os.path.lexists(target):
        return
    _run_hidden(["takeown.exe", "/F", target, "/R", "/A", "/D", "Y"], timeout=180)
    _run_hidden(["icacls.exe", target, "/reset", "/T", "/C", "/Q"], timeout=180)
    _run_hidden(
        [
            "icacls.exe",
            target,
            "/grant",
            "*S-1-5-32-544:(OI)(CI)F",
            "/T",
            "/C",
            "/Q",
        ],
        timeout=180,
    )
    _run_hidden(
        ["icacls.exe", target, "/grant", "*S-1-1-0:(OI)(CI)F", "/T", "/C", "/Q"],
        timeout=180,
    )


def _move_file_win(src: str, dst: str, flags: int) -> bool:
    if os.name != "nt":
        return False
    try:
        kernel32: Any = ctypes.windll.kernel32
        kernel32.MoveFileExW.argtypes = [
            ctypes.c_wchar_p,
            ctypes.c_wchar_p,
            ctypes.c_uint32,
        ]
        kernel32.MoveFileExW.restype = ctypes.c_int
        return bool(kernel32.MoveFileExW(hp(src), hp(dst), flags))
    except Exception:
        return False


def _schedule_delete_reboot(path: str) -> bool:
    if os.name != "nt":
        return False
    try:
        kernel32: Any = ctypes.windll.kernel32
        kernel32.MoveFileExW.argtypes = [
            ctypes.c_wchar_p,
            ctypes.c_wchar_p,
            ctypes.c_uint32,
        ]
        kernel32.MoveFileExW.restype = ctypes.c_int
        return bool(kernel32.MoveFileExW(hp(path), None, 0x4))
    except Exception:
        return False


def _delete_file_force(target: str, pending: list[str], state: dict[str, bool]) -> bool:
    for attempt in range(3):
        try:
            os.unlink(target)
            return True
        except FileNotFoundError:
            return True
        except OSError as error:
            state["blocked"] = True
            code = getattr(error, "winerror", 0)
            _clear_path_attrs(target)
            if isinstance(error, PermissionError) or code == 5:
                _ownership_take(target)
            if code in (32, 33):
                time.sleep(0.15)
            elif attempt >= 1:
                time.sleep(0.05)
    aside = hp(target) + MINER_ASIDE_SUFFIX
    if _move_file_win(target, aside, 1):
        try:
            os.unlink(aside)
            return True
        except OSError:
            if _schedule_delete_reboot(aside):
                pending.append(aside)
                return True
    if _schedule_delete_reboot(target):
        pending.append(hp(target))
        return True
    return False


def _remove_dir_force(target: str) -> bool:
    for attempt in range(3):
        try:
            os.rmdir(target)
            return True
        except FileNotFoundError:
            return True
        except OSError:
            _clear_path_attrs(target)
            if attempt >= 1:
                _ownership_take(target)
            time.sleep(0.05)
    return False


def _purge_path(target: str, pending: list[str], state: dict[str, bool]) -> bool:
    try:
        info = os.lstat(target)
    except FileNotFoundError:
        return True
    except OSError:
        state["blocked"] = True
        return False
    if stat.S_ISDIR(info.st_mode):
        try:
            is_link = os.path.islink(target) or bool(
                getattr(os.path, "isjunction", lambda _p: False)(target)
            )
        except OSError:
            is_link = False
        if is_link:
            try:
                os.rmdir(target)
                return True
            except OSError:
                try:
                    os.unlink(target)
                    return True
                except OSError:
                    if _schedule_delete_reboot(target):
                        pending.append(hp(target))
                        return True
                    return False
        complete = True
        try:
            with os.scandir(target) as entries:
                for entry in entries:
                    if not _purge_path(entry.path, pending, state):
                        complete = False
        except FileNotFoundError:
            return True
        except OSError:
            state["blocked"] = True
            complete = False
        if complete and _remove_dir_force(target):
            return True
        if os.path.lexists(target):
            _clear_path_attrs(target)
            if _schedule_delete_reboot(target):
                pending.append(hp(target))
                return True
            return False
        return True
    return _delete_file_force(target, pending, state)


def _remove_tree_force(path: str, pending: list[str]) -> bool:
    target = hp(path)
    if not os.path.lexists(target):
        return True
    state = {"blocked": False}
    _ownership_take(path)
    _purge_path(target, pending, state)
    if os.path.lexists(target) and state["blocked"]:
        _ownership_take(path)
        _purge_path(target, pending, state)
    return not os.path.lexists(target)


def _reg_subkeys(root: Any, path: str, view: int = 0) -> list[str]:
    import winreg

    out: list[str] = []
    try:
        with winreg.OpenKey(root, path, 0, winreg.KEY_READ | view) as key:
            index = 0
            while True:
                try:
                    out.append(str(winreg.EnumKey(key, index)))
                except OSError:
                    break
                index += 1
    except OSError:
        return []
    return out


def _reg_get_value(root: Any, path: str, name: str, view: int = 0) -> Any:
    import winreg

    try:
        with winreg.OpenKey(root, path, 0, winreg.KEY_READ | view) as key:
            value, _kind = winreg.QueryValueEx(key, name)
            return value
    except OSError:
        return ""


def _reg_delete_tree(root: Any, path: str, view: int = 0) -> bool:
    import winreg

    try:
        with winreg.OpenKey(root, path, 0, winreg.KEY_READ | view) as key:
            children: list[str] = []
            index = 0
            while True:
                try:
                    children.append(str(winreg.EnumKey(key, index)))
                except OSError:
                    break
                index += 1
    except FileNotFoundError:
        return True
    except OSError:
        return False
    for child in children:
        _reg_delete_tree(root, f"{path}\\{child}", view)
    try:
        winreg.DeleteKeyEx(root, path, view, 0)
        return True
    except FileNotFoundError:
        return True
    except OSError:
        try:
            winreg.DeleteKey(root, path)
            return True
        except OSError:
            return False


def _clean_run_values_at(
    root: Any,
    root_label: str,
    subkey: str,
    view: int,
    markers: tuple[str, ...],
    logger: Log,
) -> int:
    import winreg

    values: list[tuple[str, Any]] = []
    try:
        with winreg.OpenKey(root, subkey, 0, winreg.KEY_READ | view) as key:
            index = 0
            while True:
                try:
                    name, value, _kind = winreg.EnumValue(key, index)
                except OSError:
                    break
                values.append((str(name), value))
                index += 1
    except OSError:
        return 0
    deleted = 0
    for name, value in values:
        if not (MINER_RUN_RE.match(name) or _is_miner_text(value, markers)):
            continue
        try:
            with winreg.OpenKey(root, subkey, 0, winreg.KEY_SET_VALUE | view) as key:
                winreg.DeleteValue(key, name)
            deleted += 1
            logger(f"đã xoá Run key {root_label}\\{subkey}\\{name}", "ok")
        except OSError:
            logger(f"không xoá được Run key {root_label}\\{subkey}\\{name}", "warn")
    return deleted


def _clean_miner_run_keys(markers: tuple[str, ...], logger: Log) -> int:
    if os.name != "nt":
        return 0
    try:
        import winreg
    except Exception:
        return 0
    deleted = 0
    for root, label in (
        (winreg.HKEY_CURRENT_USER, "HKCU"),
        (winreg.HKEY_LOCAL_MACHINE, "HKLM"),
    ):
        for subkey in (
            r"Software\Microsoft\Windows\CurrentVersion\Run",
            r"Software\Microsoft\Windows\CurrentVersion\RunOnce",
        ):
            for view in (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
                deleted += _clean_run_values_at(
                    root, label, subkey, view, markers, logger
                )
    return deleted


def _list_scheduled_task_names() -> list[str]:
    text = _run_capture(["schtasks.exe", "/Query", "/FO", "CSV", "/NH"])
    names: list[str] = []
    for line in text.splitlines():
        stripped = line.strip()
        if not stripped.startswith('"'):
            continue
        end = stripped.find('"', 1)
        if end > 1:
            names.append(stripped[1:end])
    return names


def _clean_miner_tasks(logger: Log) -> int:
    if os.name != "nt":
        return 0
    candidates: dict[str, str] = {}
    for name in _list_scheduled_task_names():
        base = name.rsplit("\\", 1)[-1]
        if MINER_TASK_RE.match(base):
            candidates[name.lower()] = name
    deleted = 0
    for name in candidates.values():
        if _run_hidden(["schtasks.exe", "/Delete", "/TN", name, "/F"], timeout=60):
            deleted += 1
            logger(f"đã xoá scheduled task {name}", "ok")
    return deleted


def _clean_miner_services(markers: tuple[str, ...], logger: Log) -> int:
    if os.name != "nt":
        return 0
    try:
        import winreg
    except Exception:
        return 0
    root = winreg.HKEY_LOCAL_MACHINE
    base = r"SYSTEM\CurrentControlSet\Services"
    deleted = 0
    for name in _reg_subkeys(root, base, winreg.KEY_WOW64_64KEY):
        image = _reg_get_value(
            root, f"{base}\\{name}", "ImagePath", winreg.KEY_WOW64_64KEY
        )
        if not (_is_miner_text(image, markers) or MINER_SERVICE_RE.match(name)):
            continue
        _run_hidden(["sc.exe", "stop", name], timeout=45)
        if _run_hidden(["sc.exe", "delete", name], timeout=45) or _reg_delete_tree(
            root, f"{base}\\{name}", winreg.KEY_WOW64_64KEY
        ):
            deleted += 1
            logger(f"đã xoá service {name}", "ok")
        else:
            logger(f"không xoá được service {name}", "warn")
    return deleted


def _clean_miner_com(markers: tuple[str, ...], logger: Log) -> int:
    if os.name != "nt":
        return 0
    try:
        import winreg
    except Exception:
        return 0
    hkcr = winreg.HKEY_CLASSES_ROOT
    hklm = winreg.HKEY_LOCAL_MACHINE
    hkcu = winreg.HKEY_CURRENT_USER
    roots = (
        (hkcr, ""),
        (hklm, r"Software\Classes"),
        (hkcu, r"Software\Classes"),
    )
    deleted = 0
    for clsid in _reg_subkeys(hkcr, "CLSID"):
        inproc = _reg_get_value(hkcr, f"CLSID\\{clsid}\\InprocServer32", "")
        if not _is_miner_text(inproc, markers):
            continue
        appid = _reg_get_value(hkcr, f"CLSID\\{clsid}", "AppID")
        removed_cls = False
        for root, prefix in roots:
            base = f"{prefix}\\CLSID" if prefix else "CLSID"
            if _reg_delete_tree(root, f"{base}\\{clsid}"):
                removed_cls = True
        if isinstance(appid, str) and appid.startswith("{") and appid.endswith("}"):
            for root, prefix in roots:
                base = f"{prefix}\\AppID" if prefix else "AppID"
                _reg_delete_tree(root, f"{base}\\{appid}")
        if removed_cls:
            deleted += 1
            logger(f"đã xoá COM CLSID {clsid}", "ok")
    return deleted


def _all_process_ids() -> list[int]:
    if os.name != "nt":
        return []
    try:
        kernel32: Any = ctypes.windll.kernel32

        class PROCESSENTRY32W(ctypes.Structure):
            _fields_ = [
                ("dwSize", ctypes.c_uint32),
                ("cntUsage", ctypes.c_uint32),
                ("th32ProcessID", ctypes.c_uint32),
                ("th32DefaultHeapID", ctypes.c_size_t),
                ("th32ModuleID", ctypes.c_uint32),
                ("cntThreads", ctypes.c_uint32),
                ("th32ParentProcessID", ctypes.c_uint32),
                ("pcPriClassBase", ctypes.c_int32),
                ("dwFlags", ctypes.c_uint32),
                ("szExeFile", ctypes.c_wchar * 260),
            ]

        kernel32.CreateToolhelp32Snapshot.argtypes = [
            ctypes.c_uint32,
            ctypes.c_uint32,
        ]
        kernel32.CreateToolhelp32Snapshot.restype = ctypes.c_void_p
        kernel32.Process32FirstW.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        kernel32.Process32FirstW.restype = ctypes.c_int
        kernel32.Process32NextW.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        kernel32.Process32NextW.restype = ctypes.c_int
        kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
        kernel32.CloseHandle.restype = ctypes.c_int
        snapshot = kernel32.CreateToolhelp32Snapshot(2, 0)
        invalid = ctypes.c_void_p(-1).value
        if not snapshot or snapshot == invalid:
            return []
        try:
            entry = PROCESSENTRY32W()
            entry.dwSize = ctypes.sizeof(entry)
            out: list[int] = []
            ok = kernel32.Process32FirstW(snapshot, ctypes.byref(entry))
            while ok:
                out.append(int(entry.th32ProcessID))
                ok = kernel32.Process32NextW(snapshot, ctypes.byref(entry))
            return out
        finally:
            kernel32.CloseHandle(snapshot)
    except Exception:
        return []


def _process_image_path(pid: int) -> str:
    if os.name != "nt" or pid <= 4:
        return ""
    try:
        kernel32: Any = ctypes.windll.kernel32
        kernel32.OpenProcess.argtypes = [
            ctypes.c_uint32,
            ctypes.c_int,
            ctypes.c_uint32,
        ]
        kernel32.OpenProcess.restype = ctypes.c_void_p
        kernel32.QueryFullProcessImageNameW.argtypes = [
            ctypes.c_void_p,
            ctypes.c_uint32,
            ctypes.c_void_p,
            ctypes.POINTER(ctypes.c_uint32),
        ]
        kernel32.QueryFullProcessImageNameW.restype = ctypes.c_int
        kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
        kernel32.CloseHandle.restype = ctypes.c_int
        handle = kernel32.OpenProcess(0x1000, False, int(pid))
        if not handle:
            return ""
        try:
            size = ctypes.c_uint32(1024)
            buf = ctypes.create_unicode_buffer(1024)
            if kernel32.QueryFullProcessImageNameW(
                handle,
                0,
                ctypes.cast(buf, ctypes.c_void_p),
                ctypes.byref(size),
            ):
                return buf.value
            return ""
        finally:
            kernel32.CloseHandle(handle)
    except Exception:
        return ""


def _process_has_module_in_dirs(pid: int, prefixes: list[str]) -> bool:
    if os.name != "nt":
        return False
    try:
        kernel32: Any = ctypes.windll.kernel32

        class MODULEENTRY32W(ctypes.Structure):
            _fields_ = [
                ("dwSize", ctypes.c_uint32),
                ("th32ModuleID", ctypes.c_uint32),
                ("th32ProcessID", ctypes.c_uint32),
                ("GlblcntUsage", ctypes.c_uint32),
                ("ProccntUsage", ctypes.c_uint32),
                ("modBaseAddr", ctypes.c_void_p),
                ("modBaseSize", ctypes.c_uint32),
                ("hModule", ctypes.c_void_p),
                ("szModule", ctypes.c_wchar * 256),
                ("szExePath", ctypes.c_wchar * 260),
            ]

        kernel32.CreateToolhelp32Snapshot.argtypes = [
            ctypes.c_uint32,
            ctypes.c_uint32,
        ]
        kernel32.CreateToolhelp32Snapshot.restype = ctypes.c_void_p
        kernel32.Module32FirstW.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        kernel32.Module32FirstW.restype = ctypes.c_int
        kernel32.Module32NextW.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        kernel32.Module32NextW.restype = ctypes.c_int
        kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
        kernel32.CloseHandle.restype = ctypes.c_int
        snapshot = 0
        invalid = ctypes.c_void_p(-1).value
        for _attempt in range(5):
            snapshot = kernel32.CreateToolhelp32Snapshot(0x18, int(pid))
            if snapshot and snapshot != invalid:
                break
            time.sleep(0.05)
        if not snapshot or snapshot == invalid:
            return False
        try:
            entry = MODULEENTRY32W()
            entry.dwSize = ctypes.sizeof(entry)
            ok = kernel32.Module32FirstW(snapshot, ctypes.byref(entry))
            while ok:
                path = entry.szExePath
                if path:
                    low = os.path.normcase(os.path.abspath(path)).rstrip("\\") + "\\"
                    if any(low.startswith(prefix) for prefix in prefixes):
                        return True
                ok = kernel32.Module32NextW(snapshot, ctypes.byref(entry))
            return False
        finally:
            kernel32.CloseHandle(snapshot)
    except Exception:
        return False


def _find_miner_processes(dirs: list[str]) -> list[int]:
    prefixes = [
        os.path.normcase(os.path.abspath(path)).rstrip("\\") + "\\"
        for path in dirs
        if path
    ]
    if not prefixes:
        return []
    found: list[int] = []
    for pid in _all_process_ids():
        if pid <= 4:
            continue
        image = _process_image_path(pid)
        if image:
            low = os.path.normcase(os.path.abspath(image)).rstrip("\\") + "\\"
            if any(low.startswith(prefix) for prefix in prefixes):
                found.append(pid)
                continue
            if os.path.basename(low) == "dllhost.exe" and _process_has_module_in_dirs(
                pid, prefixes
            ):
                found.append(pid)
        elif _process_has_module_in_dirs(pid, prefixes):
            found.append(pid)
    return found


def _stop_miner_processes(dirs: list[str], logger: Log) -> int:
    pids = _find_miner_processes(dirs)
    stopped = 0
    for pid in pids:
        if _terminate_pid(pid):
            stopped += 1
            logger(f"đã dừng tiến trình miner PID {pid}", "ok")
    if pids:
        time.sleep(0.3)
    return stopped


def _is_m0yv_stage_pe(data: bytes) -> bool:
    if len(data) < 3_500_000 or len(data) > 5_000_000 or data[:2] != b"MZ":
        return False
    lf = int.from_bytes(data[60:64], "little")
    if lf + 24 > len(data) or data[lf : lf + 4] != b"PE\x00\x00":
        return False
    if int.from_bytes(data[lf + 4 : lf + 6], "little") != 0x8664:
        return False
    nsec = int.from_bytes(data[lf + 6 : lf + 8], "little")
    if nsec != 5:
        return False
    opt_size = int.from_bytes(data[lf + 20 : lf + 22], "little")
    st = lf + 24 + opt_size
    if st + nsec * 40 > len(data):
        return False
    names = []
    rdata_v = 0
    rdata_r = 0
    for i in range(nsec):
        p = st + i * 40
        nm = data[p : p + 8].split(b"\x00", 1)[0]
        vsize, _va, rsize = struct.unpack_from("<III", data, p + 8)
        names.append(nm)
        if nm == b".rdata":
            rdata_v = vsize
            rdata_r = rsize
    return (
        names == [b".text", b".rdata", b".data", b".pdata", b".rsrc"]
        and rdata_v >= 3_500_000
        and rdata_r >= 3_500_000
    )


def _is_m0yv_dropped_pe(data: bytes) -> bool:
    if len(data) < 512 or len(data) > 16 * 1024 * 1024 or data[:2] != b"MZ":
        return False
    lf = int.from_bytes(data[60:64], "little")
    if lf + 24 > len(data) or data[lf : lf + 4] != b"PE\x00\x00":
        return False
    if b"WinHttpOpen" in data and b"CreateProcessW" in data:
        for url in (b"/installer.bin", b"/installer.exe"):
            if url in data or url.decode("ascii").encode("utf-16le") in data:
                return True
        if (
            len(data) <= 64 * 1024
            and all(
                tok in data
                for tok in (
                    b"WinHttpConnect",
                    b"WinHttpOpenRequest",
                    b"WinHttpSendRequest",
                    b"WinHttpReceiveResponse",
                    b"WinHttpReadData",
                    b"GetTempPathW",
                    b"CreateFileW",
                    b"WriteFile",
                )
            )
            and any(
                tok in data
                for tok in (
                    b"WinHttpCrackUrl",
                    b"WinHttpSetOption",
                    b"GetCommandLineW",
                )
            )
        ):
            return True
    if b"MicrosoftEdgeUpdateRun" in data and b"MicrosoftEdgeUpdateTaskMachine" in data:
        return True
    if _is_m0yv_stage_pe(data):
        return True
    return bool(b"stratum+tcp" in data or (b"_RANDOMX" in data and b"randomx" in data))


def _m0yv_tmp_search_dirs() -> list[str]:
    raw: list[str] = []
    for var in ("APPDATA", "LOCALAPPDATA", "TEMP"):
        val = os.environ.get(var)
        if val:
            raw.append(val)
    sysroot = os.environ.get("SYSTEMROOT") or os.environ.get("WINDIR")
    if sysroot:
        raw.append(os.path.join(sysroot, "Temp"))
    for drive in list_all_drives():
        users = os.path.join(drive, "Users")
        if not os.path.isdir(users):
            continue
        try:
            with os.scandir(users) as it:
                for ent in it:
                    try:
                        if not ent.is_dir(follow_symlinks=False):
                            continue
                    except OSError:
                        continue
                    raw.append(os.path.join(ent.path, "AppData", "Roaming"))
                    raw.append(os.path.join(ent.path, "AppData", "Local"))
                    raw.append(os.path.join(ent.path, "AppData", "Local", "Temp"))
        except OSError:
            continue
    unique: dict[str, str] = {}
    for d in raw:
        if not d:
            continue
        try:
            absd = os.path.abspath(d)
        except OSError:
            continue
        key = os.path.normcase(absd)
        if key not in unique and os.path.isdir(absd):
            unique[key] = absd
    return list(unique.values())


def _clean_m0yv_tmp_files(pending: list[str], logger: Log) -> tuple[int, int]:
    removed = 0
    failed = 0
    seen: set[str] = set()
    for directory in _m0yv_tmp_search_dirs():
        try:
            entries = list(os.scandir(directory))
        except OSError:
            continue
        for entry in entries:
            low_name = entry.name.lower()
            if not low_name.endswith((".tmp", ".stage.exe")):
                continue
            try:
                if not entry.is_file(follow_symlinks=False):
                    continue
                size = entry.stat(follow_symlinks=False).st_size
            except OSError:
                continue
            if size < 512 or size > 16 * 1024 * 1024:
                continue
            path = entry.path
            key = os.path.normcase(os.path.abspath(path))
            if key in seen:
                continue
            seen.add(key)
            try:
                with open(hp(path), "rb") as f:
                    data = f.read()
            except OSError:
                continue
            if not _is_m0yv_dropped_pe(data):
                continue
            state = {"blocked": False}
            if _purge_path(path, pending, state):
                removed += 1
                logger(f"đã xoá loader m0yv trong thư mục tạm: {path}", "ok")
            else:
                failed += 1
                logger(f"không xoá được loader m0yv: {path}", "err")
    return removed, failed


def _cleanup_miner_artifacts(
    program_data_bases: list[str] | None = None,
    *,
    clean_persistence: bool = True,
    clean_processes: bool = True,
    log: Log | None = None,
) -> dict[str, int]:
    logger = log if log is not None else Log(quiet=True)
    counts: dict[str, int] = {
        "dirs_found": 0,
        "privileges": 0,
        "processes": 0,
        "run_values": 0,
        "tasks": 0,
        "services": 0,
        "com_keys": 0,
        "loaders": 0,
        "removed_dirs": 0,
        "pending": 0,
        "failed": 0,
    }
    dirs = _find_miner_dirs(program_data_bases)
    counts["dirs_found"] = len(dirs)
    markers = _miner_markers(dirs)
    if os.name == "nt":
        counts["privileges"] = _enable_miner_privileges()
    pending: list[str] = []
    if clean_processes and dirs:
        counts["processes"] = _stop_miner_processes(dirs, logger)
    if clean_persistence and os.name == "nt":
        counts["run_values"] = _clean_miner_run_keys(markers, logger)
        counts["tasks"] = _clean_miner_tasks(logger)
        counts["services"] = _clean_miner_services(markers, logger)
        counts["com_keys"] = _clean_miner_com(markers, logger)
        removed_loaders, failed_loaders = _clean_m0yv_tmp_files(pending, logger)
        counts["loaders"] = removed_loaders
        counts["failed"] += failed_loaders
    for path in dirs:
        gone = _remove_tree_force(path, pending)
        if gone:
            counts["removed_dirs"] += 1
            logger(f"đã xoá sạch thư mục miner: {path}", "ok")
        elif any(
            os.path.normcase(os.path.abspath(item))
            == os.path.normcase(os.path.abspath(path))
            for item in pending
        ):
            logger(f"đã lên lịch xoá thư mục miner khi khởi động lại: {path}", "warn")
        else:
            counts["failed"] += 1
            logger(f"không xoá được thư mục miner: {path}", "err")
    counts["pending"] = len(pending)
    if pending:
        logger(
            f"{len(pending)} mục còn khoá sẽ được xoá khi khởi động lại Windows",
            "warn",
        )
    return counts


def _hide_own_console_window() -> None:
    if os.name != "nt":
        return
    try:
        from ctypes import wintypes

        k32 = ctypes.windll.kernel32
        u32 = ctypes.windll.user32
        k32.GetConsoleWindow.restype = wintypes.HWND
        hwnd = k32.GetConsoleWindow()
        if not hwnd:
            return
        k32.GetConsoleProcessList.argtypes = [
            ctypes.POINTER(wintypes.DWORD),
            wintypes.DWORD,
        ]
        k32.GetConsoleProcessList.restype = wintypes.DWORD
        arr = (wintypes.DWORD * 8)()
        count = k32.GetConsoleProcessList(arr, 8)
        if count <= 1:
            u32.ShowWindow(hwnd, 0)
    except Exception:
        return


def main(argv: list[str] | None = None) -> int:
    _hide_own_console_window()
    for stream in (sys.stdout, sys.stderr):
        if isinstance(stream, io.TextIOWrapper):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass
    ap = argparse.ArgumentParser(
        description="Chuyển .docm/.doc -> .docx và xử lý m0yv trong .docx/.docm/.xlsm (giữ VBA thật nếu có)"
    )
    ap.add_argument(
        "paths",
        nargs="*",
        help="folder hoặc file cần xử lý (không truyền: quét toàn bộ ổ đĩa)",
    )
    ap.add_argument("--version", action="version", version=f"{APP_NAME} {APP_VERSION}")
    ap.add_argument(
        "--quarantine",
        metavar="DIR",
        default=None,
        help="backup bản gốc vào thư mục DIR trước khi sửa (không truyền: không backup)",
    )
    args = ap.parse_args(argv)
    if args.quarantine is not None and (not args.quarantine.strip()):
        ap.error("--quarantine cần đường dẫn thư mục")
    paths = list(args.paths)
    log = Log()
    miner = _cleanup_miner_artifacts(log=log)
    if not paths:
        paths = list_all_drives()
        if not paths:
            print("[x] Không tìm thấy ổ đĩa nào để quét.", file=sys.stderr)
            return 2
        log(f"[i] Không truyền đường dẫn - quét toàn bộ ổ: {', '.join(paths)}")
    st = scan_roots(
        paths, backup=args.quarantine is not None, qdir=args.quarantine, log=log
    )
    return 0 if st.failed == 0 and miner.get("failed", 0) == 0 else 1


if __name__ == "__main__":
    try:
        multiprocessing.freeze_support()
    except Exception:
        pass
    sys.exit(main())
