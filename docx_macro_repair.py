#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
docx_macro_repair.py — xử lý .docx/.docm/.doc (Word) và .xlsm (Excel), tất cả đều ra file sạch:

  1. .docm nếu chỉ chứa macro m0yv -> dựng lại thành .docx (bỏ hết macro), xoá file .docm gốc.
     .docm có VBA thật kèm m0yv -> chỉ bỏ phần m0yv (payload customXml/customUI + code chèn
     vào module), GIỮ NGUYÊN các module VBA thật và giữ đuôi .docm.
     .docm có VBA thật, không có dấu hiệu m0yv -> giữ nguyên.
  2. .docx bị đổi đuôi từ .docm mà chưa gỡ sạch -> dựng lại package sạch (hoặc giữ .docm
     nếu có VBA thật + m0yv).
  3. .doc
     - nếu thực chất là package OOXML (docm/docx bị đổi đuôi) -> dựng lại, ra .docx.
     - nếu là .doc nhị phân (OLE/CFB) -> convert qua Word COM với macro bị
       disable tuyệt đối (AutomationSecurity = 3).
  4. .xlsm có m0yv + VBA thật -> bỏ phần m0yv, giữ VBA thật và giữ .xlsm.
     .xlsm chỉ có macro m0yv -> bỏ hết macro, ra .xlsx.
     .xlsm không có dấu hiệu m0yv -> giữ nguyên.

Các đuôi khác (.rtf, .dotx, .dotm, .pdf, .xlsx...) KHÔNG đụng tới.

Giữ nguyên word/document.xml (text, bảng, style, ảnh). Bỏ phần thực thi m0yv:
vbaProject.bin (khi không có VBA thật), vbaData, customUI m0yv, customXml payload
(<tag>base64 lớn</tag>), _xmlsignatures, webextensions, w:attachedTemplate và các
relationship tương ứng. Với VBA thật bị chèn code m0yv: gỡ block khai báo/loader/call
trong module (kể cả bị chèn ở cuối file), nén lại MS-OVBA và dựng lại CFB.
word/embeddings + word/activeX được GIỮ (tham chiếu inline, xoá sẽ hỏng file)
và chỉ cảnh báo.

Đường dẫn Unicode/tiếng Việt nhiều khoảng cách, path > 260 ký tự (\\\\?\\ prefix).

CLI:
  python docx_macro_repair.py [PATH ...] [--no-backup] [--dry-run] [--no-recursive]
                             [--no-word] [--quarantine DIR] [--inspect] [--quiet] [--gui]

Không truyền PATH -> mở GUI.
"""

from __future__ import annotations

import argparse
import ctypes
import io
import os
import re
import shutil
import stat
import struct
import subprocess
import sys
import tempfile
import threading
import traceback
import zipfile
from dataclasses import dataclass, field
from typing import Iterable, List, Optional, Tuple
from urllib.parse import unquote
import xml.etree.ElementTree as ET

try:
    import olefile as _olefile
except Exception:
    _olefile = None

# --------------------------------------------------------------------------- #
# định danh ứng dụng (CI đọc 2 hằng số này để build + đặt tag release)
# --------------------------------------------------------------------------- #
APP_NAME = "Docx Macro Repair"
APP_VERSION = "1.3.0"

# --------------------------------------------------------------------------- #
# hằng số định dạng
# --------------------------------------------------------------------------- #
CT_DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
CT_DOCM = "application/vnd.ms-word.document.macroEnabled.main+xml"
CT_DOTX = "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"
CT_DOTM = "application/vnd.ms-word.template.macroEnabledTemplate.main+xml"
CT_XLSM = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
CT_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"

MACRO_MAIN_CT = {CT_DOCM, CT_DOTM, "application/vnd.ms-word.document.macroEnabledTemplate.main+xml"}
TEMPLATE_MAIN_CT = {CT_DOTX, CT_DOTM}

REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

# relationship type bị bỏ khi gỡ toàn bộ macro (strip); chế độ giữ macro chỉ bỏ rel trỏ part đã xoá
DROP_REL_TYPES = (
    "vbaproject", "vbadata", "customui", "ui/extensibility",
    "attachedtemplate",
)

DROP_PART_PREFIX = (
    "word/vbaproject", "word/vbadata", "customui/",
    "_xmlsignatures/", "word/webextensions/",
    "xl/vbaproject", "xl/vbadata",
)

# part nguy hiểm nhưng KHÔNG tự ý bỏ (được tham chiếu inline -> xoá sẽ hỏng file)
WARN_PART_PREFIX = ("word/embeddings/", "word/activex/")

# CHỈ các đuôi này được quét:
#   .docx/.docm/.doc (Word) và .xlsm (Excel — chỉ xử lý khi có dấu hiệu m0yv)
OFFICE_EXT_IN = {".docx", ".docm", ".doc", ".xlsm"}
WORD_EXT_OUT = ".docx"
EXCEL_EXT_OUT = ".xlsx"

QUARANTINE_NAME = "_quarantine_docx"

# base64/blob nhúng trong customXml (mẫu m0yv: <tag>base64 ~1 MB</tag>)
RE_B64_BLOB = re.compile(rb"[A-Za-z0-9+/]{65536,}={0,2}")
RE_M0YV_XML_PAYLOAD = re.compile(
    rb"^\s*<([A-Za-z][A-Za-z0-9_-]{0,15})>\s*([A-Za-z0-9+/=\r\n\t ]{65536,})\s*</\1>\s*$"
)
RE_PCPP = re.compile(rb"<pcpp\b", re.I)
RE_CUSTOMUI_ONLOAD = re.compile(rb"onLoad\s*=\s*(?:\"([^\"]+)\"|'([^']+)')", re.I)

# field nguy hiểm (chỉ cảnh báo, không sửa nội dung)
RE_DDE_FIELD = re.compile(rb'(?:DDEAUTO|DDE|INCLUDETEXT|INCLUDEPICTURE)\s', re.I)
RE_ALTCHUNK = rb"<w:altChunk"


# --------------------------------------------------------------------------- #
# tiện ích đường dẫn Windows (Unicode, khoảng cách, >260 ký tự)
# --------------------------------------------------------------------------- #
def hp(p: os.PathLike | str) -> str:
    """Chuẩn hoá path tuyệt đối; thêm \\\\?\\ trên Windows khi dài, hỗ trợ Unicode."""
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
        if os.path.exists(p) and not os.access(p, os.W_OK):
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


# --------------------------------------------------------------------------- #
# log
# --------------------------------------------------------------------------- #
class Log:
    def __init__(self, quiet: bool = False, sink=None):
        self.quiet = quiet
        self.sink = sink
        self.lines: List[str] = []
        self.lock = threading.Lock()

    def __call__(self, msg: str = "", level: str = "info") -> None:
        prefix = {"info": "", "ok": "[+] ", "warn": "[!] ", "err": "[x] ", "skip": "[-] "}.get(level, "")
        line = f"{prefix}{msg}"
        with self.lock:
            self.lines.append(line)
            if not self.quiet:
                try:
                    print(line, flush=True)
                except Exception:
                    pass
            if self.sink:
                try:
                    self.sink(line)
                except Exception:
                    pass


# --------------------------------------------------------------------------- #
# đọc / sửa package OOXML
# --------------------------------------------------------------------------- #
def _read_part(zf: zipfile.ZipFile, name: str) -> bytes:
    return zf.read(name)


# --------------------------------------------------------------------------- #
# m0yv: nhận dạng payload/customUI, giải nén MS-OVBA, làm sạch VBA project
# --------------------------------------------------------------------------- #
def _local_tag(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _is_m0yv_customxml(name: str, data: bytes) -> bool:
    low = name.replace("\\", "/").lower()
    if not (low.startswith("customxml/") or low.startswith("xl/customxml/")):
        return False
    if not low.endswith(".xml"):
        return False
    body = data
    if body.startswith(b"\xef\xbb\xbf"):
        body = body[3:]
    if RE_M0YV_XML_PAYLOAD.match(body):
        return True
    # biến thể cũ dùng <pcpp> chứa blob
    if RE_PCPP.search(body[:4096]) and len(body) >= 65536:
        return True
    return False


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
    # template m0yv độc lập: customUI rỗng chỉ có onLoad="OnRibbonLoad"
    if cb.lower() == "onribbonload":
        lowtxt = data.lower()
        has_children = any(
            tok in lowtxt
            for tok in (
                b"<tab", b"<ribbon", b"<group", b"<button", b"<menu",
                b"<splitbutton", b"<togglebutton", b"<combo", b"<drop",
            )
        )
        if not has_children and len(data) < 512:
            return True
    return False


def _ovba_decompress(data: bytes) -> bytes:
    """Giải nén CompressedContainer theo MS-OVBA 2.4.1."""
    if not data or data[0] != 1:
        raise ValueError("missing container signature")
    out = bytearray()
    pos = 1
    n = len(data)
    while pos < n:
        if pos + 2 > n:
            raise ValueError("truncated chunk header")
        chunk_start = pos
        hdr = data[pos] | (data[pos + 1] << 8)
        pos += 2
        size = (hdr & 0x0FFF) + 3
        sig = (hdr >> 12) & 7
        flag = (hdr >> 15) & 1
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
                if (fb >> bit) & 1:
                    if pos + 2 > end:
                        raise ValueError("truncated token")
                    tok = data[pos] | (data[pos + 1] << 8)
                    pos += 2
                    diff = len(out) - chunk_out_start
                    bit_count = max((diff - 1).bit_length() if diff > 1 else 0, 4)
                    length_mask = 0xFFFF >> bit_count
                    length = (tok & length_mask) + 3
                    offset = ((tok & (0xFFFF ^ length_mask)) >> (16 - bit_count)) + 1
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


def _ovba_compress_chunk(chunk: bytes) -> Optional[bytes]:
    """Nén một chunk <=4096 byte thành CompressedChunk (header + payload); None nếu >4098."""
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
                max_len = min((0xFFFF >> bit_count) + 3, n - pos)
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
                token = ((best_off - 1) << (16 - bit_count)) | (best_len - 3)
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
    header = 0xB000 | (len(payload) - 1)
    return struct.pack("<H", header) + bytes(payload)


def _ovba_encode(source: bytes) -> bytes:
    """Đóng gói source thành CompressedContainer MS-OVBA (nén LZ, fallback RawChunk)."""
    out = bytearray(b"\x01")
    n = len(source)
    i = 0
    while i < n:
        chunk = source[i : i + 4096]
        enc = _ovba_compress_chunk(chunk)
        if enc is None:
            if len(chunk) != 4096:
                # chia nhỏ phần đuôi không nén được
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
            enc = b"\xff\x3f" + chunk
        out += enc
        i += len(chunk)
    return bytes(out)


def _ovba_encode_raw(source: bytes) -> bytes:
    """Đóng gói source thành CompressedContainer dạng RawChunk (hợp lệ MS-OVBA)."""
    pad = (-len(source)) % 4096
    src = source + b" " * pad
    out = bytearray(b"\x01")
    for i in range(0, len(src), 4096):
        out += b"\xff\x3f" + src[i : i + 4096]
    return bytes(out)


def _dir_module_offsets(dir_bytes: bytes) -> dict:
    """Tìm vị trí field MODULEOFFSET (4 byte) cho từng module trong stream VBA/dir đã giải nén."""
    out = {}
    name_records = []
    start = 0
    while True:
        i = dir_bytes.find(b"\x19\x00", start)
        if i < 0 or i + 6 > len(dir_bytes):
            break
        start = i + 1
        size = struct.unpack_from("<I", dir_bytes, i + 2)[0]
        if not (1 <= size <= 128) or i + 6 + size > len(dir_bytes):
            continue
        raw_name = dir_bytes[i + 6 : i + 6 + size]
        if not all(32 <= b < 127 for b in raw_name):
            continue
        name_records.append((i, i + 6 + size, raw_name.decode("latin-1").lower()))
    pat = b"\x31\x00\x04\x00\x00\x00"
    for idx, (rec_i, data_end, name) in enumerate(name_records):
        limit = name_records[idx + 1][0] if idx + 1 < len(name_records) else len(dir_bytes)
        p = dir_bytes.find(pat, data_end, limit)
        if p < 0:
            continue
        if p + 10 <= len(dir_bytes):
            out[name] = (p + 6, struct.unpack_from("<I", dir_bytes, p + 6)[0])
    return out


def _find_module_source_ex(stream: bytes):
    """Tìm offset + source của module stream VBA; trả (off, source, end_container).

    Ưu tiên container kết thúc đúng cuối stream; nếu có byte lạ nối thêm phía dưới
    container thì vẫn nhận ra source và trả end_container để dựng lại CFB bỏ phần dư.
    """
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
            hdr = stream[pos] | (stream[pos + 1] << 8)
            if ((hdr >> 12) & 7) != 3:
                break
            size = (hdr & 0xFFF) + 3
            if size < 3 or size > 4098 or (((hdr >> 15) & 1) == 0 and size != 4098):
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
            for m in (b"Attribute VB_Name", b"Option ", b"Sub ", b"Function ", b"Private ", b"Public ")
        ):
            return off, dec, end
    return None, None, None


def _find_module_source(stream: bytes):
    off, src, _end = _find_module_source_ex(stream)
    return off, src


PROC_START_RE = re.compile(
    rb"^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+([A-Za-z_][A-Za-z0-9_]*)\b",
    re.I,
)
PROC_END_RE = re.compile(rb"^\s*End\s+(?:Sub|Function|Property)\b", re.I)
M0YV_COMMENT_RE = re.compile(
    rb"(?:hej amiko|detektosignaturon|FuckIndustry|PE-infektilo|makroviruso|DILDO|29A|"
    rb"vi pensas, ke vi devas|car gi degeneris|kie dosierinfektilo|sufoki)",
    re.I,
)
M0YV_API_RE = re.compile(rb"\b(?:VirtualAlloc|VirtualProtect|RtlMoveMemory|CreateThread|WaitForSingleObject)\b")
M0YV_CONST_RE = re.compile(
    rb"^\s*(?:Public\s+|Private\s+)?Const\s+(?:MEM_COMMIT|MEM_RESERVE|PAGE_READWRITE|PAGE_EXECUTE_READ|PAGE_EXECUTE_READWRITE)\b",
    re.I,
)
M0YV_RIBBON_RE = re.compile(rb"^\s*(?:Public|Private|Dim)\s+ribbon\s+As\s+IRibbonUI\b", re.I)


def _clean_vba_module_source(src: bytes, extra_loader_names: Iterable[str] = ()) -> Tuple[bytes, List[str]]:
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
            or b"MSXML2.DOMDocument" in body
            or b"bin.base64" in body
        ):
            loader_ranges.append((a, b))
            loader_names.append(name)

    marked = [False] * len(lines)
    # kể cả module không tìm thấy loader nhưng còn block khai báo/const m0yv
    any_marker = False
    for a, b in loader_ranges:
        for k in range(a, b + 1):
            marked[k] = True
        any_marker = True

    k = 0
    while k < len(lines):
        c = content(lines[k])
        if re.match(rb"^\s*#If\s+Win64\b", c, re.I):
            depth = 1
            j = k + 1
            while j < len(lines):
                cj = content(lines[j])
                if re.match(rb"^\s*#If\b", cj, re.I):
                    depth += 1
                elif re.match(rb"^\s*#End\s+If\b", cj, re.I):
                    depth -= 1
                    if depth == 0:
                        break
                j += 1
            if j < len(lines):
                block = b"".join(lines[k : j + 1])
                if b"Lib \"kernel32\"" in block and M0YV_API_RE.search(block) and b"Declare" in block:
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

    # block comment chứa văn bản đặc trưng m0yv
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

    if not any_marker and not all_names:
        return src, []

    kept = [ln for idx, ln in enumerate(lines) if not marked[idx]] if any_marker else list(lines)

    def is_call_line(c: bytes) -> bool:
        s = c.strip()
        for name in all_names:
            nb = re.escape(name.encode("latin-1"))
            if re.match(rb"^(?:Call\s+)?" + nb + rb"\s*(?:\(\))?$", s, re.I):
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
        if re.match(rb"^Option\s+\w+", s, re.I):
            continue
        if s.startswith(b"'"):
            continue
        if re.match(rb"^Rem\b", s, re.I):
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
    """Dựng lại compound file qua Windows Structured Storage (ole32)."""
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
    stgm = 0x1000 | 0x2 | 0x10  # CREATE | READWRITE | SHARE_EXCLUSIVE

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
            raise OSError("StgCreateDocfile lỗi %#x" % (hr & 0xFFFFFFFF))
        created[()] = root
        for sp in sorted(storages, key=len):
            if not sp:
                continue
            parent = created[sp[:-1]]
            child = ctypes.c_void_p()
            hr = vcall(
                parent, 5, hr_t,
                [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.DWORD, ctypes.POINTER(ctypes.c_void_p)],
                sp[-1], stgm, 0, 0, ctypes.byref(child),
            )
            if hr < 0:
                raise OSError("CreateStorage lỗi %#x" % (hr & 0xFFFFFFFF))
            created[sp] = child
        for path, data in streams.items():
            parent = created[path[:-1]]
            stm = ctypes.c_void_p()
            hr = vcall(
                parent, 3, hr_t,
                [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.DWORD, ctypes.POINTER(ctypes.c_void_p)],
                path[-1], stgm, 0, 0, ctypes.byref(stm),
            )
            if hr < 0:
                raise OSError("CreateStream lỗi %#x" % (hr & 0xFFFFFFFF))
            try:
                if data:
                    buf = ctypes.create_string_buffer(data, len(data))
                    written = wintypes.ULONG(0)
                    hr = vcall(
                        stm, 4, hr_t,
                        [ctypes.c_void_p, wintypes.ULONG, ctypes.POINTER(wintypes.ULONG)],
                        buf, len(data), ctypes.byref(written),
                    )
                    if hr < 0 or written.value != len(data):
                        raise OSError("Write stream lỗi %#x" % (hr & 0xFFFFFFFF))
            finally:
                vcall(stm, 2, wintypes.ULONG, [])
        for sp, ptr in reversed(list(created.items())):
            hr = vcall(ptr, 9, hr_t, [wintypes.DWORD], 0)
            if hr < 0:
                raise OSError("Commit storage lỗi %#x" % (hr & 0xFFFFFFFF))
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
    """Đọc VBA project, tìm code m0yv, làm sạch source và trả về bytes CFB mới nếu sửa."""
    info = {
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
    unparsed_m0yv_modules: List[str] = []
    stream_trailing = []
    loader_union: List[str] = []
    for path in module_paths:
        off, src, end = _find_module_source_ex(streams[path])
        if src is None:
            raw_mod = streams[path]
            if any(
                tok in raw_mod
                for tok in (b"VirtualAlloc", b"RtlMoveMemory", b"CreateThread", b"CustomXMLParts", b"MSXML2")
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
    # pass 2 với toàn bộ loader name (phòng trường hợp call nằm module khác)
    modules = []
    any_m0yv = False
    any_legit = False
    new_streams = {}
    for path, off, src, _cleaned1 in parsed:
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
            trailing = (len(vba_bytes) % (1 << sector_shift)) != 0
    if any_legit and (new_streams or trailing) and not unparsed_m0yv_modules:
        try:
            streams2 = dict(streams)
            if new_streams:
                dir_path = next(
                    (p for p in streams if len(p) == 2 and p[0].lower() == "vba" and p[1].lower() == "dir"),
                    None,
                )
                if dir_path is None:
                    raise RuntimeError("không thấy stream VBA/dir")
                dir_dec = _ovba_decompress(streams[dir_path])
                offs = _dir_module_offsets(dir_dec)
                for path in new_streams:
                    mname = path[1].lower()
                    if mname not in offs:
                        raise RuntimeError(f"không thấy MODULEOFFSET của module {path[1]} trong dir")
                    pos, _old = offs[mname]
                    dir_dec = dir_dec[:pos] + struct.pack("<I", 0) + dir_dec[pos + 4 :]
                streams2.update(new_streams)
                streams2[dir_path] = _ovba_encode(dir_dec)
            info["clean"] = _rebuild_cfb(streams2, storages)
        except Exception as e:
            info["error"] = "không dựng lại được vbaProject.bin: %s" % e
    return info


def _main_part_ct(ct_xml: bytes, part_name: str = "word/document.xml") -> Optional[str]:
    try:
        root = ET.fromstring(ct_xml)
    except ET.ParseError:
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
    if b"EncryptedPackage" in data[:0x2000] + data[-0x2000:]:
        return "encrypted"
    return "ole"


@dataclass
class Finding:
    path: str
    kind: str            # macro | template | clean | broken | stub | encrypted | legacy
    reasons: List[str] = field(default_factory=list)
    ext: str = ""
    family: str = "word"          # word | excel
    main_part: str = "word/document.xml"
    main_ct: Optional[str] = None
    m0yv: bool = False
    legit_vba: bool = False
    payload_parts: List[str] = field(default_factory=list)
    customui_parts: List[str] = field(default_factory=list)
    loader_names: List[str] = field(default_factory=list)


def inspect(path: str) -> Finding:
    ext = os.path.splitext(path)[1].lower()
    try:
        with open(hp(path), "rb") as f:
            head = f.read(8)
    except OSError as e:
        return Finding(path, "broken", [f"không đọc được: {e}"], ext)

    if head.startswith(b"{\\rtf"):
        return Finding(path, "legacy", ["RTF — không thuộc phạm vi (chỉ docx/docm/xlsm)"], ext)

    if _is_ole(head):
        with open(hp(path), "rb") as f:
            data = f.read(0x4000)
        if _ole_kind(data) == "encrypted":
            return Finding(path, "encrypted", ["OLE/CFB mã hoá bằng mật khẩu"], ext)
        return Finding(path, "legacy",
                       [".doc nhị phân (OLE/CFB) -> convert qua Word, macro bị disable"], ext)

    if head[:4] != b"PK\x03\x04":
        return Finding(path, "broken", ["không phải ZIP/OOXML"], ext)

    try:
        with zipfile.ZipFile(hp(path)) as zf:
            names = zf.namelist()
            low_map = {}
            for n in names:
                low_map.setdefault(n.lower(), n)
            if "word/document.xml" in low_map:
                family = "word"
                main_part = "word/document.xml"
            elif "xl/workbook.xml" in low_map:
                family = "excel"
                main_part = "xl/workbook.xml"
            else:
                reasons = ["ZIP nhưng không có word/document.xml"]
                if any(n.lower().startswith("drs/") for n in names):
                    reasons = ["file rỗng: chỉ có part drs/ (Office down-rev drawing stub), "
                               "không có word/document.xml — nội dung không tồn tại trong file"]
                elif any(n.lower() in ("[content_types].xml", "_rels/.rels") for n in names):
                    reasons = ["package không có main document part (file bị cắt/đóng gói sai)"]
                return Finding(path, "stub", reasons, ext)

            ct_name = low_map.get("[content_types].xml")
            ct = zf.read(ct_name) if ct_name else b""
            main_ct = _main_part_ct(ct, main_part)
            reasons: List[str] = []
            kind = "clean"
            m0yv = False
            legit = False
            payload_parts: List[str] = []
            customui_parts: List[str] = []
            loader_names: List[str] = []

            def add_reason(s: str) -> None:
                if s not in reasons:
                    reasons.append(s)

            vba_name = low_map.get("word/vbaproject.bin") or low_map.get("xl/vbaproject.bin")
            has_vba = bool(vba_name)
            if vba_name:
                add_reason(f"có {vba_name}")
                if _olefile is None:
                    return Finding(
                        path, "broken",
                        [f"có {vba_name} nhưng thiếu thư viện olefile (pip install olefile) — không phân tích được VBA"],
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
                if low.startswith(("customxml/", "xl/customxml/")) and low.endswith(".xml"):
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
                    and not m0yv
                    and not payload_parts
                    and not customui_parts
                )
                if genuine_docm:
                    kind = "clean"
                    add_reason("docm có VBA thật, không thấy dấu hiệu m0yv — giữ nguyên")
                else:
                    if main_ct in MACRO_MAIN_CT:
                        add_reason(f"main part = {str(main_ct).rsplit('/', 1)[-1]} (docm)")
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
                    if kind == "clean" and ext != WORD_EXT_OUT:
                        kind = "template"
                        add_reason(f"đuôi {ext} -> cần .docx")
                    if kind != "clean" and not reasons:
                        add_reason("cần chuẩn hoá sang docx")
            else:
                # Excel (.xlsm): file không có dấu hiệu m0yv thì giữ nguyên (không chuyển xlsx)
                if m0yv or payload_parts or customui_parts:
                    kind = "macro"
                elif main_ct == CT_XLSM or has_vba:
                    kind = "clean"
                    add_reason("xlsm không có dấu hiệu m0yv — giữ nguyên")
                else:
                    kind = "clean"
                if kind != "clean" and not reasons:
                    add_reason("cần xử lý m0yv")

            return Finding(
                path, kind, reasons, ext, family, main_part, main_ct,
                m0yv, legit, payload_parts, customui_parts, loader_names,
            )
    except zipfile.BadZipFile as e:
        return Finding(path, "broken", [f"zip hỏng: {e}"], ext)
    except OSError as e:
        return Finding(path, "broken", [f"lỗi đọc: {e}"], ext)


@dataclass
class BuildStats:
    dropped: List[str] = field(default_factory=list)
    patched: List[str] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)


def _fix_content_types(
    ct_xml: bytes,
    dropped_low: set,
    stats: BuildStats,
    existing_low: Optional[set] = None,
    *,
    family: str = "word",
    main_part: str = "word/document.xml",
    keep_vba: bool = False,
    target_main_ct: str = CT_DOCX,
    vba_part: Optional[str] = None,
) -> bytes:
    ET.register_namespace("", CT_NS)
    try:
        root = ET.fromstring(ct_xml)
    except ET.ParseError as e:
        raise ValueError(f"[Content_Types].xml hỏng: {e}")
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
            if keep_vba and vba_low and lowpart == vba_low:
                if ctype == "application/vnd.ms-office.vbaProject":
                    vba_override = True
            # Override trỏ tới part không tồn tại (file bị gỡ dở) -> bỏ
            if existing_low is not None and lowpart and lowpart not in existing_low:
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
    if keep_vba and vba_low and not vba_default and not vba_override:
        ET.SubElement(
            root,
            f"{{{CT_NS}}}Override",
            {"PartName": "/" + vba_part.lstrip("/"), "ContentType": "application/vnd.ms-office.vbaProject"},
        )
        stats.patched.append("thêm Override vbaProject")
    body = ET.tostring(root, encoding="utf-8", xml_declaration=False)
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + body


def _rels_base_dir(rels_name: str) -> str:
    """'word/_rels/document.xml.rels' -> 'word';  '_rels/.rels' -> ''"""
    d = rels_name.replace("\\", "/")
    d = d.rsplit("/", 2)[0] if "/_rels/" in d else ""
    return d.strip("/")


def _fix_rels(rels_xml: bytes, rels_name: str, dropped_targets_low: set, stats: BuildStats,
              existing_low: Optional[set] = None,
              drop_rel_types: Tuple[str, ...] = DROP_REL_TYPES) -> bytes:
    import posixpath

    ET.register_namespace("", REL_NS)
    root = ET.fromstring(rels_xml)
    base = _rels_base_dir(rels_name)
    removed = []
    dangling_dropped = 0
    for rel in list(root):
        rtype = (rel.get("Type") or "").lower()
        target = (rel.get("Target") or "").lstrip("/")
        tlow = target.lower()
        resolved = tlow
        if rel.get("TargetMode") != "External" and tlow:
            resolved = posixpath.normpath(posixpath.join(base, tlow)).lower().lstrip("/")
        bean = any(t in rtype for t in drop_rel_types) if drop_rel_types else False
        gone = resolved in dropped_targets_low or tlow in dropped_targets_low
        dangling = False
        if existing_low is not None and rel.get("TargetMode") != "External" and resolved:
            cands = {resolved, tlow, unquote(resolved), unquote(tlow)}
            cands = {c.lstrip("/") for c in cands if c}
            dangling = not (cands & existing_low)
        if bean or gone or dangling:
            root.remove(rel)
            kind = rel.get("Type", "").rsplit("/", 1)[-1]
            if dangling and not bean and not gone:
                stats.dropped.append(f"rel {rel.get('Id')} ({kind}) -> {target} (part không tồn tại)")
                dangling_dropped += 1
            else:
                removed.append((rel.get("Id"), kind, target))
    if not removed and not dangling_dropped:
        return rels_xml
    for rid, kind, target in removed:
        stats.dropped.append(f"rel {rid} ({kind}) -> {target}")
    body = ET.tostring(root, encoding="utf-8", xml_declaration=False)
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + body


def _strip_attached_template(part: str, data: bytes, stats: BuildStats) -> bytes:
    if part == "word/settings.xml":
        new = re.sub(rb"<w:attachedTemplate\b[^>]*/>", b"", data)
        if new != data:
            stats.dropped.append("settings.xml: w:attachedTemplate")
        return new
    return data


def _clean_document_markup(part: str, data: bytes, stats: BuildStats) -> bytes:
    if part in ("word/document.xml", "word/document2.xml") or re.match(r"word/(header|footer)\d*\.xml$", part):
        if RE_DDE_FIELD.search(data):
            stats.warnings.append(f"{part}: có field DDE/INCLUDETEXT (giữ nguyên nội dung, chỉ cảnh báo)")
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
    clean_vba_bytes: Optional[bytes] = None,
    vba_part_name: Optional[str] = None,
) -> bytes:
    zin = zipfile.ZipFile(io.BytesIO(src_bytes))
    infos = zin.infolist()
    names = [i.filename for i in infos]
    low_map = {}
    for n in names:
        low_map.setdefault(n.lower(), n)

    # part nguy hiểm nhưng giữ lại để không phá tham chiếu inline
    for n in names:
        if n.lower().startswith(WARN_PART_PREFIX):
            stats.warnings.append(f"có part nhúng {n} (giữ nguyên, cần kiểm tra thủ công)")

    drop: set = set()
    replacements: dict = {}

    if keep_macros:
        # chỉ bỏ đúng phần m0yv (payload customXml + customUI m0yv), giữ VBA thật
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
        # gỡ toàn bộ phần thực thi
        for n in names:
            low = n.lower()
            if low.startswith(DROP_PART_PREFIX):
                drop.add(n)
                stats.dropped.append(f"part {n}")
        # customXml blob m0yv (chỉ nhận dạng đúng mẫu payload, không xoá customXml hợp lệ)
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

    # rels tương ứng của part bị bỏ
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
            if low in replacements:
                data = replacements[low]
            else:
                data = zin.read(name)
            if low == "[content_types].xml":
                data = _fix_content_types(
                    data, dropped_low_parts, stats, kept_low,
                    family=family, main_part=main_part,
                    keep_vba=keep_macros, target_main_ct=target_main_ct,
                    vba_part=vba_kept,
                )
            elif low.endswith(".rels"):
                data = _fix_rels(
                    data, name, dropped_low_parts, stats, kept_low,
                    drop_rel_types=() if keep_macros else DROP_REL_TYPES,
                )
            elif low == "word/settings.xml" and not keep_macros:
                data = _strip_attached_template(name, data, stats)
            data = _clean_document_markup(name, data, stats)
            zi = zipfile.ZipInfo(name, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = info.external_attr or 0o600 << 16
            zout.writestr(zi, data)
    return out.getvalue()


def validate_package_data(
    data: bytes,
    *,
    family: str = "word",
    main_part: str = "word/document.xml",
    expected_main_ct: Optional[str] = None,
    keep_vba: bool = False,
) -> Tuple[bool, List[str]]:
    problems: List[str] = []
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
                        ET.fromstring(zf.read(n))
                    except ET.ParseError as e:
                        problems.append(f"XML hỏng {n}: {e}")
            ct_name = next((n for n in names if n.lower() == "[content_types].xml"), None)
            if ct_name is None:
                problems.append("thiếu [Content_Types].xml")
            elif expected_main_ct is not None:
                ct = _main_part_ct(zf.read(ct_name), main_part)
                if ct != expected_main_ct:
                    problems.append(f"main content type = {ct}")
            if keep_vba:
                vba_name = next(
                    (n for n in names if n.lower() in ("word/vbaproject.bin", "xl/vbaproject.bin")),
                    None,
                )
                if not vba_name:
                    problems.append("thiếu vbaProject.bin")
                else:
                    vinfo = _analyze_vba_project(zf.read(vba_name))
                    if not vinfo.get("ok"):
                        problems.append("vbaProject.bin không đọc được: %s" % vinfo.get("error"))
                    elif vinfo.get("m0yv"):
                        problems.append("VBA vẫn còn code m0yv")
            else:
                if any(n.lower().startswith(DROP_PART_PREFIX) for n in names):
                    problems.append("vẫn còn part thực thi")
            for n in names:
                low_n = n.lower()
                if low_n.startswith(("customxml/", "xl/customxml/")) and low_n.endswith(".xml"):
                    if _is_m0yv_customxml(n, zf.read(n)):
                        problems.append(f"vẫn còn payload m0yv: {n}")
    except (zipfile.BadZipFile, OSError) as e:
        problems.append(f"không mở lại được: {e}")
    return (not problems), problems


def validate_package(path: str) -> Tuple[bool, List[str]]:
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
        data, family=family, main_part=main_part, expected_main_ct=expected, keep_vba=False
    )


# --------------------------------------------------------------------------- #
# convert .doc nhị phân qua Word COM (macro bị disable tuyệt đối)
# --------------------------------------------------------------------------- #
WORD_PS = r"""
$ErrorActionPreference = 'Stop'
$src = $env:DOCR_SRC
$dst = $env:DOCR_DST
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$word.AutomationSecurity = 3   # msoAutomationSecurityForceDisable
try {
    $doc = $word.Documents.Open($src, $false, $true)
    $doc.SaveAs2($dst, 16)     # wdFormatXMLDocument -> .docx
    $doc.Close($false)
} finally {
    $word.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
}
"""


def word_convert(src: str, dst: str, timeout: int = 300) -> Tuple[bool, str]:
    if os.name != "nt":
        return False, "Word COM chỉ có trên Windows"
    import base64
    payload = base64.b64encode(WORD_PS.encode("utf-16-le")).decode("ascii")
    env = dict(os.environ)
    env["DOCR_SRC"] = hp(src)
    env["DOCR_DST"] = hp(dst)
    try:
        cp = subprocess.run(
            ["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
             "-EncodedCommand", payload],
            capture_output=True, timeout=timeout, env=env, text=True,
            encoding="utf-8", errors="replace",
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except FileNotFoundError:
        return False, "không tìm thấy powershell"
    except subprocess.TimeoutExpired:
        return False, "Word quá thời gian chờ"
    if cp.returncode != 0 or not os.path.exists(hp(dst)):
        err = (cp.stderr or cp.stdout or "").strip().splitlines()
        return False, err[-1] if err else f"mã lỗi {cp.returncode}"
    return True, ""


# --------------------------------------------------------------------------- #
# xử lý 1 file
# --------------------------------------------------------------------------- #
@dataclass
class Stats:
    scanned: int = 0
    repaired: int = 0        # .docx chứa nội dung docm -> sửa tại chỗ
    renamed: int = 0         # .docm / .doc (package OOXML) -> .docx
    converted: int = 0       # .doc nhị phân -> .docx qua Word
    clean: int = 0
    failed: int = 0
    skipped: int = 0

    def line(self) -> str:
        return (f"quét {self.scanned} | sửa {self.repaired} | đổi tên {self.renamed} | "
                f"convert {self.converted} | sạch {self.clean} | lỗi {self.failed} | bỏ qua {self.skipped}")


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
    dst = os.path.join(qdir, rel)
    os.makedirs(os.path.dirname(hp(dst)) or ".", exist_ok=True)
    if os.path.exists(hp(dst)):
        dst = unique_path(dst)
    shutil.copy2(hp(src), hp(dst))


def process_file(path: str, root: str, *, backup: bool, qdir: str,
                 allow_word: bool, log: Log, stats: Stats, dry_run: bool) -> None:
    stats.scanned += 1
    f = inspect(path)
    rel = os.path.relpath(path, root)

    if f.kind == "broken":
        stats.failed += 1
        log(f"{rel}: BỎ QUA — {', '.join(f.reasons)}", "err")
        return
    if f.kind == "stub":
        stats.skipped += 1
        log(f"{rel}: FILE RỖNG, không sửa — {', '.join(f.reasons)}", "warn")
        return
    if f.kind == "encrypted":
        stats.skipped += 1
        log(f"{rel}: file mã hoá bằng mật khẩu, không xử lý được (mở bằng Word rồi Save As .docx)", "skip")
        return

    if f.kind == "clean":
        if f.family == "excel":
            stats.clean += 1
            log(f"{rel}: đã là xlsm sạch — giữ nguyên", "skip")
            return
        if f.ext == WORD_EXT_OUT:
            stats.clean += 1
            log(f"{rel}: đã là docx sạch", "skip")
            return
        if f.family == "word":
            stats.clean += 1
            log(f"{rel}: {f.ext} sạch — giữ nguyên", "skip")
            return

    keep_macros = bool(f.m0yv and f.legit_vba)
    if keep_macros:
        out_ext = ".docm" if f.family == "word" else ".xlsm"
    else:
        out_ext = WORD_EXT_OUT if f.family == "word" else EXCEL_EXT_OUT
    base = os.path.splitext(path)[0]
    target = base + out_ext
    if os.path.normcase(target) != os.path.normcase(path) and os.path.exists(hp(target)):
        target = unique_path(target)

    if dry_run:
        log(f"{rel}: [dry-run] sẽ xử lý ({f.kind}) -> {os.path.basename(target)}")
        return

    try:
        # .doc nhị phân: convert qua Word (macro disabled), rồi hậu kiểm gỡ macro sót
        if f.kind == "legacy":
            if not allow_word:
                stats.skipped += 1
                log(f"{rel}: cần Word để convert .doc -> .docx (đang tắt --no-word)", "skip")
                return
            # Word ghi ra file tạm cùng thư mục rồi mới thay vào đích
            d = os.path.dirname(hp(target)) or "."
            fd, tmp_dst = tempfile.mkstemp(prefix=".docr_w_", suffix=".docx", dir=d)
            os.close(fd)
            os.unlink(tmp_dst)
            ok, err = word_convert(path, tmp_dst)
            if not ok:
                try:
                    os.unlink(tmp_dst)
                except OSError:
                    pass
                stats.failed += 1
                log(f"{rel}: convert .doc thất bại — {err}", "err")
                return
            # Word có thể để lại macro nếu nguồn là docm-đổi-đuôi
            try:
                with open(hp(tmp_dst), "rb") as fh:
                    raw = fh.read()
                if raw[:4] == b"PK\x03\x04":
                    with zipfile.ZipFile(io.BytesIO(raw)) as zf:
                        if any(n.lower().startswith(DROP_PART_PREFIX) for n in zf.namelist()):
                            st = BuildStats()
                            _write_atomic(tmp_dst, build_clean_package(raw, st))
            except Exception as e:
                log(f"{rel}: hậu kiểm docx lỗi — {e}", "warn")
            if backup:
                quarantine_copy(path, root, qdir)
            ensure_writable(target)
            os.replace(hp(tmp_dst), hp(target))
            _apply_mtime(path, target)
            if os.path.normcase(target) != os.path.normcase(path):
                ensure_writable(path)
                os.remove(hp(path))
            stats.converted += 1
            log(f"{rel}: .doc -> {os.path.basename(target)} (Word, macro disabled)", "ok")
            okv, probs = validate_package(target)
            if not okv:
                stats.failed += 1
                log(f"    kiểm tra sau convert: {', '.join(probs)}", "warn")
            return

        # package OOXML
        with open(hp(path), "rb") as fh:
            raw = fh.read()
        st = BuildStats()
        clean_vba = None
        vba_part_name = None
        if keep_macros:
            vba_part_name = "word/vbaProject.bin" if f.family == "word" else "xl/vbaProject.bin"
            with zipfile.ZipFile(io.BytesIO(raw)) as zf:
                actual = next(
                    (n for n in zf.namelist() if n.lower() == vba_part_name.lower()), None
                )
                if not actual:
                    raise ValueError("không tìm thấy vbaProject.bin để giữ macro")
                vinfo = _analyze_vba_project(zf.read(actual))
                if vinfo.get("clean") is not None:
                    clean_vba = vinfo["clean"]
                elif vinfo.get("m0yv"):
                    raise ValueError(
                        "không làm sạch được VBA m0yv: %s" % (vinfo.get("error") or "lỗi không rõ")
                    )
        new = build_clean_package(
            raw, st,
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
            else (CT_DOCX if f.family == "word" else CT_XLSX)
        )
        okv, probs = validate_package_data(
            new,
            family=f.family,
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

        detail = f"{'; '.join(st.dropped[:4])}{'...' if len(st.dropped) > 4 else ''}"
        if keep_macros:
            stats.repaired += 1
            where = "tại chỗ" if os.path.normcase(target) == os.path.normcase(path) else "-> " + os.path.basename(target)
            log(f"{rel}: sửa m0yv, GIỮ VBA/macro thật {where}"
                f"{f' ({detail})' if detail else ''}", "ok")
        elif f.family == "excel":
            stats.renamed += 1
            log(f"{rel}: {f.ext} -> {os.path.basename(target)} (bỏ toàn bộ macro m0yv)"
                f"{f' ({detail})' if detail else ''}", "ok")
        elif f.ext != WORD_EXT_OUT:
            stats.renamed += 1
            log(f"{rel}: {f.ext} -> {os.path.basename(target)}"
                f"{f' ({detail})' if detail else ''}", "ok")
        else:
            stats.repaired += 1
            log(f"{rel}: sửa docm-đổi-đuôi tại chỗ ({detail})", "ok")
        for w in st.warnings:
            log(f"    {w}", "warn")
    except PermissionError as e:
        stats.failed += 1
        log(f"{rel}: KHÔNG GHI ĐƯỢC (file đang mở trong Word?) — {e}", "err")
    except Exception as e:
        stats.failed += 1
        log(f"{rel}: LỖI — {e}", "err")


# --------------------------------------------------------------------------- #
# quét folder
# --------------------------------------------------------------------------- #
def iter_files(root: str, recursive: bool) -> Iterable[str]:
    root = hp(root)
    if os.path.isfile(root):
        fn = os.path.basename(root)
        ext = os.path.splitext(fn)[1].lower()
        if ext in OFFICE_EXT_IN and not fn.startswith("~$"):
            yield root
        return
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if d.lower() != QUARANTINE_NAME]
        for fn in filenames:
            ext = os.path.splitext(fn)[1].lower()
            if ext not in OFFICE_EXT_IN:
                continue
            if fn.startswith("~$"):
                continue
            yield os.path.join(dirpath, fn)
        if not recursive:
            break


def scan_roots(roots: List[str], *, recursive: bool, backup: bool, qdir: Optional[str],
               allow_word: bool, dry_run: bool, log: Log) -> Stats:
    stats = Stats()
    for root in roots:
        root = hp(root)
        if not os.path.exists(root):
            log(f"không tồn tại: {root}", "err")
            stats.failed += 1
            continue
        base_dir = root if os.path.isdir(root) else os.path.dirname(root)
        q = qdir or os.path.join(base_dir, QUARANTINE_NAME)
        if backup and not dry_run:
            os.makedirs(hp(q), exist_ok=True)
        log(f"=== {base_dir}")
        files = list(iter_files(root, recursive))
        log(f"    {len(files)} file .docx/.docm/.doc")
        for p in files:
            process_file(p, base_dir, backup=backup, qdir=q, allow_word=allow_word,
                         log=log, stats=stats, dry_run=dry_run)
    log("")
    log(stats.line(), "ok")
    return stats


# --------------------------------------------------------------------------- #
# GUI
# --------------------------------------------------------------------------- #
def run_gui() -> int:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title(f"{APP_NAME} v{APP_VERSION} — docm -> docx")
    root.geometry("900x560")
    root.minsize(760, 460)

    try:
        root.iconbitmap(default="")
    except Exception:
        pass

    frm = ttk.Frame(root, padding=8)
    frm.pack(fill="x")

    ttk.Label(frm, text="Folder:").grid(row=0, column=0, sticky="w")
    path_var = tk.StringVar(value=os.getcwd())
    ent = ttk.Entry(frm, textvariable=path_var)
    ent.grid(row=0, column=1, columnspan=3, sticky="ew", padx=6)

    def browse():
        d = filedialog.askdirectory(title="Chọn folder cần quét")
        if d:
            path_var.set(d)

    ttk.Button(frm, text="Chọn...", command=browse).grid(row=0, column=4, sticky="e")
    frm.columnconfigure(1, weight=1)

    opt = ttk.Frame(root, padding=(8, 0, 8, 8))
    opt.pack(fill="x")
    bak_var = tk.BooleanVar(value=False)
    ttk.Checkbutton(opt, text="Sao lưu bản gốc (_quarantine_docx)", variable=bak_var).pack(side="left")

    out = tk.Text(root, height=24, wrap="none", font=("Consolas", 9))
    out.pack(fill="both", expand=True, padx=8, pady=(0, 8))
    sb = ttk.Scrollbar(out, orient="vertical", command=out.yview)
    out.configure(yscrollcommand=sb.set)
    sb.place(relx=1.0, rely=0.0, relheight=1.0, anchor="ne")

    status = tk.StringVar(value="sẵn sàng")
    ttk.Label(root, textvariable=status, padding=(8, 0, 8, 8), anchor="w").pack(fill="x")

    running = {"flag": False}

    def log_sink(line: str) -> None:
        root.after(0, lambda: (out.insert("end", line + "\n"), out.see("end")))

    def worker(path: str, bak: bool) -> None:
        log = Log(quiet=True, sink=log_sink)
        try:
            st = scan_roots([path], recursive=True, backup=bak, qdir=None,
                            allow_word=True, dry_run=False, log=log)
            msg = st.line()
        except Exception:
            log_sink("LỖI: " + traceback.format_exc())
            msg = "lỗi"
        finally:
            running["flag"] = False
            root.after(0, lambda: (status.set(msg), btn.configure(state="normal")))

    def start() -> None:
        if running["flag"]:
            return
        p = path_var.get().strip()
        if not p or not os.path.exists(hp(p)):
            messagebox.showerror("Lỗi", "Folder không tồn tại")
            return
        running["flag"] = True
        btn.configure(state="disabled")
        out.delete("1.0", "end")
        status.set("đang chạy...")
        t = threading.Thread(target=worker, args=(p, bak_var.get()), daemon=True)
        t.start()

    btns = ttk.Frame(root, padding=(8, 0, 8, 8))
    btns.pack(fill="x")
    btn = ttk.Button(btns, text="Chạy", command=start)
    btn.pack(side="right")
    ttk.Button(btns, text="Thoát", command=root.destroy).pack(side="right", padx=6)

    root.mainloop()
    return 0


# --------------------------------------------------------------------------- #
# main
# --------------------------------------------------------------------------- #
def report_file(path: str, log: Log) -> None:
    """--inspect: in cấu trúc package + kết luận, không sửa gì."""
    p = hp(path)
    log(f"=== {os.path.basename(path)}  ({os.path.getsize(p)} B)" if os.path.exists(p)
        else f"=== {path}  (KHÔNG TỒN TẠI)", "info")
    if not os.path.exists(p):
        return
    f = inspect(path)
    log(f"    kết luận: {f.kind.upper()} — {'; '.join(f.reasons) if f.reasons else 'ok'}")
    try:
        with zipfile.ZipFile(p) as zf:
            names = zf.namelist()
            main = None
            if "[Content_Types].xml" in names:
                main = _main_part_ct(zf.read("[Content_Types].xml"))
            log(f"    main content-type: {main}")
            for i in zf.infolist():
                log(f"    {i.file_size:>10}  {i.filename}")
    except (zipfile.BadZipFile, OSError) as e:
        log(f"    không phải ZIP/OOXML: {e}", "warn")


def main(argv: Optional[List[str]] = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

    ap = argparse.ArgumentParser(
        description="Chuyển .docm/.doc -> .docx và xử lý m0yv trong .docx/.docm/.xlsm (giữ VBA thật nếu có)")
    ap.add_argument("paths", nargs="*", help="folder hoặc file (mặc định: mở GUI)")
    ap.add_argument("--version", action="version", version=f"{APP_NAME} {APP_VERSION}")
    ap.add_argument("--no-backup", action="store_true", help="không sao lưu bản gốc (mặc định)")
    ap.add_argument("--backup", action="store_true", help="sao lưu bản gốc vào _quarantine_docx")
    ap.add_argument("--quarantine", default=None, help=f"thư mục sao lưu (mặc định <folder>/{QUARANTINE_NAME})")
    ap.add_argument("--no-recursive", action="store_true", help="chỉ folder hiện tại (mặc định: đệ quy)")
    ap.add_argument("--no-word", action="store_true", help="không convert .doc nhị phân qua Word")
    ap.add_argument("--dry-run", action="store_true", help="chỉ liệt kê, không ghi")
    ap.add_argument("--inspect", action="store_true", help="chỉ in cấu trúc file (chẩn đoán), không sửa")
    ap.add_argument("--quiet", action="store_true")
    ap.add_argument("--gui", action="store_true", help="mở giao diện")
    args = ap.parse_args(argv)

    if args.inspect:
        if not args.paths:
            ap.error("--inspect cần ít nhất 1 đường dẫn file")
        log = Log(quiet=args.quiet)
        for p in args.paths:
            report_file(p, log)
        return 0

    if args.gui or not args.paths:
        return run_gui()

    log = Log(quiet=args.quiet)
    st = scan_roots(args.paths, recursive=not args.no_recursive,
                    backup=args.backup and not args.no_backup,
                    qdir=args.quarantine, allow_word=not args.no_word,
                    dry_run=args.dry_run, log=log)
    return 0 if st.failed == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
