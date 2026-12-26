#!/usr/bin/env python3
"""Generate the frozen 20-file WPS + OFD evaluation corpus and ground-truth oracles.

Uses only Python 3.14 standard library + local Microsoft Office 16.0 COM automation
(via UTF-8-BOM PowerShell 5.1 script) to emit real OLE2 binaries (.et/.ett/.wps/.wpt/
.dps/.dpt/.xlsx) and extract real Word/Excel/PowerPoint 16.0 ground-truth oracles.

Usage:
    C:\\Users\\eric8810\\AppData\\Local\\Programs\\Python\\Python314\\python.exe scripts/fixtures/generate-wps-ofd-corpus.py
"""

from __future__ import annotations

import hashlib
import json
import math
import os
import random
import struct
import subprocess
import tempfile
import uuid
import zipfile
import zlib
from pathlib import Path
from typing import Callable

ROOT = Path(__file__).resolve().parents[2]
CORPUS_DIR = ROOT / "tests" / "wps-ofd-corpus"
FILES_DIR = CORPUS_DIR / "files"
ORACLES_DIR = CORPUS_DIR / "oracles"
MANIFEST_PATH = CORPUS_DIR / "manifest.json"
SEED = 20261226
FIXED_ZIP_TIME = (2026, 12, 26, 0, 0, 0)
MM_TO_PX_96 = 96.0 / 25.4
MM_TO_PT = 72.0 / 25.4


def sha256_hex(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def write_zip_deterministic(path: Path, entries: dict[str, bytes]) -> dict[str, bytes]:
    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(entries.keys()):
            info = zipfile.ZipInfo(filename=name, date_time=FIXED_ZIP_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o644 << 16
            zf.writestr(info, entries[name])
    return entries


def zip_bytes_deterministic(entries: dict[str, bytes]) -> bytes:
    import io

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(entries.keys()):
            info = zipfile.ZipInfo(filename=name, date_time=FIXED_ZIP_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o644 << 16
            zf.writestr(info, entries[name])
    return buf.getvalue()


# ── Pure-stdlib deterministic PNG builder ─────────────────────────────────────

def make_png(width: int, height: int, pixel_fn: Callable[[int, int], tuple[int, int, int, int]]) -> bytes:
    raw = bytearray()
    for y in range(height):
        raw.append(0)  # filter type 0 (None)
        for x in range(width):
            r, g, b, a = pixel_fn(x, y)
            raw.extend((r & 0xFF, g & 0xFF, b & 0xFF, a & 0xFF))

    def chunk(tag: bytes, payload: bytes) -> bytes:
        crc = zlib.crc32(tag + payload) & 0xFFFFFFFF
        return struct.pack(">I", len(payload)) + tag + payload + struct.pack(">I", crc)

    ihdr = struct.pack(">IIBBBBB", width, height, 8, 6, 0, 0, 0)
    idat = zlib.compress(bytes(raw), level=6)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", idat) + chunk(b"IEND", b"")


def make_solid_badge_png(width: int, height: int, bg: tuple[int, int, int], accent: tuple[int, int, int]) -> bytes:
    def px(x: int, y: int) -> tuple[int, int, int, int]:
        border = x < 4 or x >= width - 4 or y < 4 or y >= height - 4
        if border:
            return (*accent, 255)
        diag = abs((x * height) - (y * width)) < max(width, height) * 3
        cx, cy = width / 2.0, height / 2.0
        ring = abs(math.hypot(x - cx, y - cy) - min(width, height) * 0.28) < 4.5
        if ring or diag:
            return (*accent, 255)
        return (*bg, 255)

    return make_png(width, height, px)


def make_red_oval_stamp_png(width: int = 180, height: int = 110) -> bytes:
    cx, cy = width / 2.0, height / 2.0
    rx, ry = width * 0.44, height * 0.41

    def px(x: int, y: int) -> tuple[int, int, int, int]:
        nx = (x - cx) / rx
        ny = (y - cy) / ry
        d = nx * nx + ny * ny
        if 0.84 <= d <= 1.04:
            return (204, 24, 24, 235)
        if 0.72 <= d <= 0.77:
            return (204, 24, 24, 200)
        # Simple horizontal bar representing invoice stamp center line
        if abs(y - cy) <= 2 and abs(x - cx) <= width * 0.28:
            return (204, 24, 24, 210)
        if abs(y - (cy - 14)) <= 1.5 and abs(x - cx) <= width * 0.20:
            return (204, 24, 24, 190)
        return (255, 255, 255, 0)

    return make_png(width, height, px)


def make_sample_photo_png(width: int = 160, height: int = 96) -> bytes:
    def px(x: int, y: int) -> tuple[int, int, int, int]:
        # Gradient sky + geometric mountain silhouette
        if y < height * 0.62:
            t = y / max(1, height * 0.62)
            return (int(42 + 120 * t), int(106 + 110 * t), int(214 + 30 * t), 255)
        ridge = height * (0.62 - 0.16 * abs(math.sin(x * 0.045)))
        if y >= ridge:
            return (38, 128, 92, 255)
        return (220, 235, 248, 255)

    return make_png(width, height, px)


# ── Pure-stdlib ASN.1 DER encoder for GB/T 38540-2020 SESeal ──────────────────

def der_len(n: int) -> bytes:
    if n < 0x80:
        return bytes([n])
    raw = n.to_bytes((n.bit_length() + 7) // 8, "big")
    return bytes([0x80 | len(raw)]) + raw


def der_tlv(tag: int, payload: bytes) -> bytes:
    return bytes([tag]) + der_len(len(payload)) + payload


def der_seq(*items: bytes) -> bytes:
    return der_tlv(0x30, b"".join(items))


def der_int(value: int) -> bytes:
    if value == 0:
        return der_tlv(0x02, b"\x00")
    raw = value.to_bytes((value.bit_length() + 8) // 8, "big", signed=False)
    if raw[0] & 0x80:
        raw = b"\x00" + raw
    return der_tlv(0x02, raw)


def der_ia5(text: str) -> bytes:
    return der_tlv(0x16, text.encode("ascii"))


def der_utf8(text: str) -> bytes:
    return der_tlv(0x0C, text.encode("utf-8"))


def der_octet(data: bytes) -> bytes:
    return der_tlv(0x04, data)


def der_bitstring(data: bytes) -> bytes:
    return der_tlv(0x03, b"\x00" + data)


def der_utctime(ts: str) -> bytes:
    return der_tlv(0x17, ts.encode("ascii"))


def der_oid(arcs: tuple[int, ...]) -> bytes:
    body = bytearray([40 * arcs[0] + arcs[1]])
    for arc in arcs[2:]:
        parts = [arc & 0x7F]
        arc >>= 7
        while arc:
            parts.append((arc & 0x7F) | 0x80)
            arc >>= 7
        body.extend(reversed(parts))
    return der_tlv(0x06, bytes(body))


def build_gbt38540_seseal(
    *,
    seal_id: str,
    seal_name: str,
    picture_type: str,
    picture_bytes: bytes,
    width_mm: int,
    height_mm: int,
) -> bytes:
    """Build a structurally valid GB/T 38540-2020 SESeal ASN.1 DER structure.

    Note: signature bytes are synthetic deterministic placeholders for container/seal
    extraction testing — NOT a trusted CA signature.
    """
    header = der_seq(der_ia5("ES"), der_int(4), der_ia5("SYNTHETIC-AGENTIC-OFFICE"))
    property_node = der_seq(
        der_int(1),  # type: 1 = official/invoice seal
        der_utf8(seal_name),
        der_seq(der_octet(b"SYNTHETIC-CERT-PLACEHOLDER")),  # certList placeholder
        der_utctime("260101000000Z"),
        der_utctime("260101000000Z"),
        der_utctime("301231235959Z"),
    )
    picture_node = der_seq(
        der_ia5(picture_type),  # "png" or "ofd"
        der_octet(picture_bytes),
        der_int(width_mm),
        der_int(height_mm),
    )
    eseal_info = der_seq(
        header,
        der_ia5(seal_id),
        property_node,
        picture_node,
    )
    # SM2-with-SM3 OID placeholder (1.2.156.10197.1.501)
    sign_alg_id = der_oid((1, 2, 156, 10197, 1, 501))
    synthetic_sig = hashlib.sha256(eseal_info).digest() * 2
    return der_seq(
        eseal_info,
        der_octet(b"SYNTHETIC-SIGNER-CERT"),
        sign_alg_id,
        der_bitstring(synthetic_sig),
    )


# ── Pure-stdlib MS-CFB v3 (512-byte sector) binary writer ─────────────────────

def build_cfb_v3(
    streams: list[tuple[str, bytes]],
    *,
    fat_cycle: tuple[int, int] | None = None,
) -> bytes:
    """Build a spec-compliant MS-CFB v3 file (512-byte sectors).

    When `fat_cycle=(s1, s2)` is set, intentionally creates a cyclic FAT chain
    `FAT[s1] = s2`, `FAT[s2] = s1` for security loop-detection tests.
    """
    SECTOR = 512
    FREESECT = 0xFFFFFFFF
    ENDOFCHAIN = 0xFFFFFFFE
    FATSECT = 0xFFFFFFFD

    # Allocate data sectors starting at sector 0; place FAT at sector N, Directory at N+1.
    # For simplicity, pad every stream to full 512B sectors so we avoid MiniFAT ambiguity
    # (note: CFB parsers accept streams >= 4096B directly in regular FAT; we pad streams
    # to >= 4096B when testing normal/encrypted streams or keep exact small sectors for loop test).
    fat_entries: list[int] = []
    dir_records: list[tuple[str, int, int, int, int]] = []  # (name, type, start_sec, size, child_id)
    data_sectors: list[bytes] = []

    for name, payload in streams:
        if fat_cycle is not None:
            # Ensure at least 2 sectors exist for the cycle
            padded_len = max(len(payload), SECTOR * 2)
        else:
            # Pad to >= 4096 bytes so readers definitely follow regular FAT chain
            padded_len = max(len(payload), 4096)
        sec_count = (padded_len + SECTOR - 1) // SECTOR
        start_sec = len(data_sectors)
        padded = payload + b"\x00" * (sec_count * SECTOR - len(payload))
        for i in range(sec_count):
            data_sectors.append(padded[i * SECTOR : (i + 1) * SECTOR])
            if i < sec_count - 1:
                fat_entries.append(start_sec + i + 1)
            else:
                fat_entries.append(ENDOFCHAIN)
        dir_records.append((name, 2, start_sec, len(payload), 0xFFFFFFFF))

    if fat_cycle is not None:
        s1, s2 = fat_cycle
        while len(fat_entries) <= max(s1, s2):
            fat_entries.append(FREESECT)
        fat_entries[s1] = s2
        fat_entries[s2] = s1

    dir_sector_idx = len(data_sectors)
    # Build 1 directory sector (holds up to 4 entries: Root + up to 3 streams)
    assert len(dir_records) <= 3, "This minimal helper supports up to 3 streams per CFB"
    fat_entries.append(ENDOFCHAIN)  # directory sector
    fat_sector_idx = dir_sector_idx + 1
    fat_entries.append(FATSECT)  # FAT sector itself

    def encode_dir_entry(
        name: str,
        entry_type: int,
        left_id: int,
        right_id: int,
        child_id: int,
        start_sec: int,
        size: int,
    ) -> bytes:
        utf16 = (name + "\x00").encode("utf-16le")
        name_buf = utf16 + b"\x00" * (64 - len(utf16))
        color = 1  # black
        clsid = b"\x00" * 16
        state_bits = 0
        ctime = 0
        mtime = 0
        return (
            name_buf
            + struct.pack(
                "<HBBIII",
                len(utf16),
                entry_type,
                color,
                left_id,
                right_id,
                child_id,
            )
            + clsid
            + struct.pack("<IQQIIQ", state_bits, ctime, mtime, start_sec, 0, size)
        )[:128]

    # Simple right-skewed BST for child entries (indices 1..k)
    dir_bytes = bytearray()
    first_child = 1 if dir_records else 0xFFFFFFFF
    dir_bytes.extend(
        encode_dir_entry("Root Entry", 5, 0xFFFFFFFF, 0xFFFFFFFF, first_child, ENDOFCHAIN, 0)
    )
    for idx, (name, etype, start_sec, size, _) in enumerate(dir_records, start=1):
        right_id = idx + 1 if idx < len(dir_records) else 0xFFFFFFFF
        dir_bytes.extend(encode_dir_entry(name, etype, 0xFFFFFFFF, right_id, 0xFFFFFFFF, start_sec, size))
    while len(dir_bytes) < SECTOR:
        dir_bytes.extend(b"\x00" * (SECTOR - len(dir_bytes)))

    fat_bytes = bytearray()
    for val in fat_entries:
        fat_bytes.extend(struct.pack("<I", val))
    while len(fat_bytes) < SECTOR:
        fat_bytes.extend(struct.pack("<I", FREESECT))

    # Header (512 bytes)
    magic = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
    header = bytearray()
    header.extend(magic)
    header.extend(b"\x00" * 16)  # CLSID
    header.extend(struct.pack("<HH", 0x003E, 0x0003))  # MinorVersion, MajorVersion=3
    header.extend(struct.pack("<HH", 0xFFFE, 9))  # ByteOrder, SectorShift=9 (512B)
    header.extend(struct.pack("<H", 6))  # MiniSectorShift=6 (64B)
    header.extend(b"\x00" * 6)  # Reserved
    header.extend(struct.pack("<I", 0))  # Number of Directory Sectors (0 for v3)
    header.extend(struct.pack("<I", 1))  # Number of FAT Sectors
    header.extend(struct.pack("<I", dir_sector_idx))  # First Directory Sector Location
    header.extend(struct.pack("<I", 0))  # Transaction Signature Number
    header.extend(struct.pack("<I", 4096))  # Mini Stream Cutoff Size
    header.extend(struct.pack("<I", ENDOFCHAIN))  # First Mini FAT Sector Location
    header.extend(struct.pack("<I", 0))  # Number of Mini FAT Sectors
    header.extend(struct.pack("<I", ENDOFCHAIN))  # First DIFAT Sector Location
    header.extend(struct.pack("<I", 0))  # Number of DIFAT Sectors
    # DIFAT[109]
    header.extend(struct.pack("<I", fat_sector_idx))
    for _ in range(108):
        header.extend(struct.pack("<I", FREESECT))
    assert len(header) == SECTOR

    out = bytearray(header)
    for sec in data_sectors:
        out.extend(sec)
    out.extend(dir_bytes)
    out.extend(fat_bytes)
    return bytes(out)


# ── Category A: 4 GB/T 33190-2016 + GB/T 38540-2020 OFD files ─────────────────

def build_vector_seal_sub_ofd(label: str) -> bytes:
    """Build a valid 42x42mm vector red official seal sub-OFD archive."""
    # Red circle + simplified 5-point star centered at (21, 21)
    star_pts = []
    for i in range(5):
        a_out = math.radians(-90 + i * 72)
        a_in = math.radians(-90 + i * 72 + 36)
        star_pts.append((21 + 6.5 * math.cos(a_out), 21 + 6.5 * math.sin(a_out)))
        star_pts.append((21 + 2.5 * math.cos(a_in), 21 + 2.5 * math.sin(a_in)))
    star_data = (
        f"M {star_pts[0][0]:.2f} {star_pts[0][1]:.2f} "
        + " ".join(f"L {x:.2f} {y:.2f}" for x, y in star_pts[1:])
        + " C"
    )
    entries = {
        "OFD.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:OFD xmlns:ofd="http://www.ofdspec.org/2016" Version="1.1" DocType="OFD">'
            '<ofd:DocBody>'
            '<ofd:DocInfo><ofd:DocID>seal-vec-001</ofd:DocID><ofd:Title>Official Vector Seal</ofd:Title></ofd:DocInfo>'
            '<ofd:DocRoot>Doc_0/Document.xml</ofd:DocRoot>'
            '</ofd:DocBody>'
            '</ofd:OFD>'
        ).encode("utf-8"),
        "Doc_0/Document.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Document xmlns:ofd="http://www.ofdspec.org/2016">'
            '<ofd:CommonData>'
            '<ofd:MaxUnitID>10</ofd:MaxUnitID>'
            '<ofd:PageArea><ofd:PhysicalBox>0 0 42 42</ofd:PhysicalBox></ofd:PageArea>'
            '<ofd:PublicRes>PublicRes.xml</ofd:PublicRes>'
            '</ofd:CommonData>'
            '<ofd:Pages><ofd:Page ID="1" BaseLoc="Pages/Page_0/Content.xml"/></ofd:Pages>'
            '</ofd:Document>'
        ).encode("utf-8"),
        "Doc_0/PublicRes.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Res xmlns:ofd="http://www.ofdspec.org/2016" BaseLoc="Res">'
            '<ofd:Fonts><ofd:Font ID="2" FontName="SimSun" FamilyName="SimSun"/></ofd:Fonts>'
            '</ofd:Res>'
        ).encode("utf-8"),
        "Doc_0/Pages/Page_0/Content.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Page xmlns:ofd="http://www.ofdspec.org/2016">'
            '<ofd:Content>'
            '<ofd:Layer ID="3">'
            # Outer ring (approximated with 4 cubic beziers)
            '<ofd:PathObject ID="4" Boundary="1 1 40 40" Stroke="true" Fill="false" LineWidth="1.2">'
            '<ofd:StrokeColor Value="204 20 20"/>'
            '<ofd:AbbreviatedData>M 20 0 B 31.05 0 40 8.95 40 20 B 40 31.05 31.05 40 20 40 B 8.95 40 0 31.05 0 20 B 0 8.95 8.95 0 20 0 C</ofd:AbbreviatedData>'
            '</ofd:PathObject>'
            f'<ofd:PathObject ID="5" Boundary="0 0 42 42" Stroke="false" Fill="true">'
            '<ofd:FillColor Value="204 20 20"/>'
            f'<ofd:AbbreviatedData>{star_data}</ofd:AbbreviatedData>'
            '</ofd:PathObject>'
            '<ofd:TextObject ID="6" Boundary="6 29 30 8" Font="2" Size="3.2">'
            '<ofd:FillColor Value="204 20 20"/>'
            f'<ofd:TextCode X="1" Y="5">{label}</ofd:TextCode>'
            '</ofd:TextObject>'
            '</ofd:Layer>'
            '</ofd:Content>'
            '</ofd:Page>'
        ).encode("utf-8"),
    }
    return zip_bytes_deterministic(entries)


def generate_ofd_corpus() -> tuple[list[dict], list[dict]]:
    manifests: list[dict] = []
    oracles: list[dict] = []

    # 1. ofd-einvoice-vat.ofd (210x140mm VAT e-invoice with CustomTags, CGTransform, PNG SESeal)
    stamp_png = make_red_oval_stamp_png(180, 110)
    seseal_png = build_gbt38540_seseal(
        seal_id="SEAL-INV-2026-0001",
        seal_name="星航示例科技有限公司发票专用章",
        picture_type="png",
        picture_bytes=stamp_png,
        width_mm=40,
        height_mm=28,
    )
    inv_entries: dict[str, bytes] = {
        "OFD.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:OFD xmlns:ofd="http://www.ofdspec.org/2016" Version="1.1" DocType="OFD">'
            '<ofd:DocBody>'
            '<ofd:DocInfo>'
            '<ofd:DocID>ofd-einvoice-vat-2026</ofd:DocID>'
            '<ofd:Title>电子发票（增值税专用发票）</ofd:Title>'
            '<ofd:Creator>agentic-office-ui-corpus-generator</ofd:Creator>'
            '</ofd:DocInfo>'
            '<ofd:DocRoot>Doc_0/Document.xml</ofd:DocRoot>'
            '<ofd:Signatures>Doc_0/Signs/Signatures.xml</ofd:Signatures>'
            '</ofd:DocBody>'
            '</ofd:OFD>'
        ).encode("utf-8"),
        "Doc_0/Document.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Document xmlns:ofd="http://www.ofdspec.org/2016">'
            '<ofd:CommonData>'
            '<ofd:MaxUnitID>100</ofd:MaxUnitID>'
            '<ofd:PageArea><ofd:PhysicalBox>0 0 210 140</ofd:PhysicalBox></ofd:PageArea>'
            '<ofd:PublicRes>PublicRes.xml</ofd:PublicRes>'
            '</ofd:CommonData>'
            '<ofd:Pages><ofd:Page ID="1" BaseLoc="Pages/Page_0/Content.xml"/></ofd:Pages>'
            '<ofd:CustomTags>Tags/CustomTags.xml</ofd:CustomTags>'
            '</ofd:Document>'
        ).encode("utf-8"),
        "Doc_0/PublicRes.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Res xmlns:ofd="http://www.ofdspec.org/2016" BaseLoc="Res">'
            '<ofd:Fonts>'
            '<ofd:Font ID="2" FontName="SimSun" FamilyName="SimSun"/>'
            '<ofd:Font ID="3" FontName="KaiTi" FamilyName="KaiTi"/>'
            '</ofd:Fonts>'
            '</ofd:Res>'
        ).encode("utf-8"),
        "Doc_0/Pages/Page_0/Content.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Page xmlns:ofd="http://www.ofdspec.org/2016">'
            '<ofd:Content>'
            '<ofd:Layer ID="10">'
            # Outer invoice frame & horizontal dividers
            '<ofd:PathObject ID="11" Boundary="10 26 190 92" Stroke="true" Fill="false" LineWidth="0.4">'
            '<ofd:StrokeColor Value="156 82 35"/>'
            '<ofd:AbbreviatedData>M 0 0 L 190 0 L 190 92 L 0 92 C M 0 24 L 190 24 M 0 68 L 190 68 M 0 80 L 190 80</ofd:AbbreviatedData>'
            '</ofd:PathObject>'
            # Title text
            '<ofd:TextObject ID="20" Boundary="55 8 100 10" Font="2" Size="6.2">'
            '<ofd:FillColor Value="156 82 35"/>'
            '<ofd:TextCode X="2" Y="7" DeltaX="6.5 6.5 6.5 6.5 6.5 6.5 6.5 6.5 6.5 6.5 6.5">电子发票（增值税专用发票）</ofd:TextCode>'
            '</ofd:TextObject>'
            # Invoice number + date
            '<ofd:TextObject ID="21" Boundary="145 10 56 12" Font="2" Size="3.2">'
            '<ofd:FillColor Value="0 0 0"/>'
            '<ofd:TextCode X="0" Y="4">发票号码：26112000000000123456</ofd:TextCode>'
            '<ofd:TextCode X="0" Y="9">开票日期：2026年12月26日</ofd:TextCode>'
            '</ofd:TextObject>'
            # Buyer / Seller
            '<ofd:TextObject ID="22" Boundary="14 31 180 14" Font="2" Size="3.2">'
            '<ofd:FillColor Value="0 0 0"/>'
            '<ofd:TextCode X="0" Y="4">购买方名称：示例云端软件股份有限公司（合成测试）</ofd:TextCode>'
            '<ofd:TextCode X="0" Y="10">销售方名称：星航示例科技有限公司（合成测试）</ofd:TextCode>'
            '</ofd:TextObject>'
            # Item line with CGTransform demonstrating glyph-index remapping metadata
            '<ofd:TextObject ID="23" Boundary="14 55 170 10" Font="2" Size="3.2">'
            '<ofd:FillColor Value="0 0 0"/>'
            '<ofd:CGTransform CodePosition="0" CodeCount="4" GlyphCount="4">'
            '<ofd:Glyphs>101 102 103 104</ofd:Glyphs>'
            '</ofd:CGTransform>'
            '<ofd:TextCode X="0" Y="5">软件服务 企业版年费 1项 ¥10000.00</ofd:TextCode>'
            '</ofd:TextObject>'
            # Tax total
            '<ofd:TextObject ID="24" Boundary="14 96 180 10" Font="2" Size="3.5">'
            '<ofd:FillColor Value="0 0 0"/>'
            '<ofd:TextCode X="0" Y="6">价税合计（大写）：壹万零陆佰元整    （小写）¥10600.00</ofd:TextCode>'
            '</ofd:TextObject>'
            '</ofd:Layer>'
            '</ofd:Content>'
            '</ofd:Page>'
        ).encode("utf-8"),
        "Doc_0/Tags/CustomTags.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:CustomTags xmlns:ofd="http://www.ofdspec.org/2016">'
            '<ofd:CustomTag NameSpace="http://www.chinatax.gov.cn/e-invoice" TypeID="eInvoice">'
            '<ofd:FileLoc>CustomTag_eInvoice.xml</ofd:FileLoc>'
            '</ofd:CustomTag>'
            '</ofd:CustomTags>'
        ).encode("utf-8"),
        "Doc_0/Tags/CustomTag_eInvoice.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<eInvoice xmlns="http://www.chinatax.gov.cn/e-invoice">'
            '<InvoiceNo>26112000000000123456</InvoiceNo>'
            '<IssueDate>2026-12-26</IssueDate>'
            '<BuyerName>示例云端软件股份有限公司（合成测试）</BuyerName>'
            '<SellerName>星航示例科技有限公司（合成测试）</SellerName>'
            '<TotalExclTax>10000.00</TotalExclTax>'
            '<TaxAmount>600.00</TaxAmount>'
            '<TotalInclTax>10600.00</TotalInclTax>'
            '</eInvoice>'
        ).encode("utf-8"),
        "Doc_0/Signs/Signatures.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Signatures xmlns:ofd="http://www.ofdspec.org/2016">'
            '<ofd:Signature ID="Sign_0" Type="Seal" BaseLoc="Sign_0/Signature.xml"/>'
            '</ofd:Signatures>'
        ).encode("utf-8"),
        "Doc_0/Signs/Sign_0/Signature.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Signature xmlns:ofd="http://www.ofdspec.org/2016">'
            '<ofd:SignedInfo>'
            '<ofd:Provider ProviderName="AgenticOfficeSyntheticCA" Version="1.0" Company="SyntheticTest"/>'
            '<ofd:SignatureMethod>1.2.156.10197.1.501</ofd:SignatureMethod>'
            '<ofd:SignatureDateTime>2026-12-26T10:00:00Z</ofd:SignatureDateTime>'
            '<ofd:References CheckMethod="1.2.156.10197.1.401">'
            '<ofd:Reference FileRef="/Doc_0/Pages/Page_0/Content.xml">'
            '<ofd:CheckValue>SYNTHETIC</ofd:CheckValue>'
            '</ofd:Reference>'
            '</ofd:References>'
            '<ofd:StampAnnot ID="SA_0" PageRef="1" Boundary="85 6 40 28"/>'
            '<ofd:Seal><ofd:BaseLoc>Seal.esl</ofd:BaseLoc></ofd:Seal>'
            '</ofd:SignedInfo>'
            '<ofd:SignedValue>SignedValue.dat</ofd:SignedValue>'
            '</ofd:Signature>'
        ).encode("utf-8"),
        "Doc_0/Signs/Sign_0/Seal.esl": seseal_png,
        "Doc_0/Signs/Sign_0/SignedValue.dat": der_seq(der_ia5("SYNTHETIC-SIG-VAL"), der_octet(hashlib.sha256(seseal_png).digest())),
    }
    inv_path = FILES_DIR / "ofd-einvoice-vat.ofd"
    write_zip_deterministic(inv_path, inv_entries)
    inv_immut = {
        k: sha256_hex(v)
        for k, v in inv_entries.items()
        if k == "OFD.xml" or k.startswith(("Doc_0/Document.xml", "Doc_0/Pages/", "Doc_0/Signs/"))
    }
    manifests.append(
        _manifest_entry(
            "ofd-einvoice-vat",
            inv_path,
            category="ofd",
            kind="positive",
            declared_ext=".ofd",
            actual_container="zip-ofd",
            expected_detection={"family": "ofd", "format": "ofd"},
            target_export="ofd",
            alt_export="pdf",
            features=["ofd:gbt-33190", "ofd:custom-tags", "ofd:cgtransform", "ofd:seseal-png"],
            oracle_source="spec-analytical",
        )
    )
    oracles.append(
        {
            "id": "ofd-einvoice-vat",
            "oracleSource": "spec-analytical",
            "pageCount": 1,
            "pages": [
                {
                    "pageIndex": 0,
                    "widthMm": 210,
                    "heightMm": 140,
                    "texts": [
                        "电子发票（增值税专用发票）",
                        "发票号码：26112000000000123456",
                        "开票日期：2026年12月26日",
                        "购买方名称：示例云端软件股份有限公司（合成测试）",
                        "销售方名称：星航示例科技有限公司（合成测试）",
                        "软件服务 企业版年费 1项 ¥10000.00",
                        "价税合计（大写）：壹万零陆佰元整    （小写）¥10600.00",
                    ],
                    "pathCount": 1,
                    "imageCount": 0,
                    "cgTransformCount": 1,
                }
            ],
            "customTags": {
                "InvoiceNo": "26112000000000123456",
                "IssueDate": "2026-12-26",
                "TotalExclTax": "10000.00",
                "TaxAmount": "600.00",
                "TotalInclTax": "10600.00",
            },
            "seals": [
                {
                    "signId": "Sign_0",
                    "pictureType": "png",
                    "pageIndex": 0,
                    "boundaryMm": {"x": 85, "y": 6, "width": 40, "height": 28},
                    "sealName": "星航示例科技有限公司发票专用章",
                }
            ],
            "immutablePartSha256": inv_immut,
        }
    )

    # 2. ofd-gov-redheader-sealed.ofd (2-page A4 red-header doc with TemplatePage + nested sub-OFD Seal.esl)
    sub_ofd = build_vector_seal_sub_ofd("示例办公室")
    seseal_ofd = build_gbt38540_seseal(
        seal_id="SEAL-GOV-2026-0002",
        seal_name="星航示例办公厅矢量公章",
        picture_type="ofd",
        picture_bytes=sub_ofd,
        width_mm=42,
        height_mm=42,
    )
    gov_entries: dict[str, bytes] = {
        "OFD.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:OFD xmlns:ofd="http://www.ofdspec.org/2016" Version="1.1" DocType="OFD">'
            '<ofd:DocBody>'
            '<ofd:DocInfo><ofd:DocID>ofd-gov-redheader-2026</ofd:DocID><ofd:Title>关于推进纯前端版式办公的通知</ofd:Title></ofd:DocInfo>'
            '<ofd:DocRoot>Doc_0/Document.xml</ofd:DocRoot>'
            '<ofd:Signatures>Doc_0/Signs/Signatures.xml</ofd:Signatures>'
            '</ofd:DocBody>'
            '</ofd:OFD>'
        ).encode("utf-8"),
        "Doc_0/Document.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Document xmlns:ofd="http://www.ofdspec.org/2016">'
            '<ofd:CommonData>'
            '<ofd:MaxUnitID>200</ofd:MaxUnitID>'
            '<ofd:PageArea><ofd:PhysicalBox>0 0 210 297</ofd:PhysicalBox></ofd:PageArea>'
            '<ofd:PublicRes>PublicRes.xml</ofd:PublicRes>'
            '<ofd:TemplatePage ID="50" Name="RedHeader" ZOrder="Background" BaseLoc="Tpls/Tpl_0/Content.xml"/>'
            '</ofd:CommonData>'
            '<ofd:Pages>'
            '<ofd:Page ID="1" BaseLoc="Pages/Page_0/Content.xml"/>'
            '<ofd:Page ID="2" BaseLoc="Pages/Page_1/Content.xml"/>'
            '</ofd:Pages>'
            '<ofd:Outlines>'
            '<ofd:OutlineElem Title="一、总体目标"><ofd:Actions><ofd:Action Event="CLICK"><ofd:Goto><ofd:Dest Type="XYZ" PageID="1" Top="95"/></ofd:Goto></ofd:Action></ofd:Actions></ofd:OutlineElem>'
            '<ofd:OutlineElem Title="二、验收标准"><ofd:Actions><ofd:Action Event="CLICK"><ofd:Goto><ofd:Dest Type="XYZ" PageID="2" Top="35"/></ofd:Goto></ofd:Action></ofd:Actions></ofd:OutlineElem>'
            '</ofd:Outlines>'
            '<ofd:Attachments>Attachs/Attachments.xml</ofd:Attachments>'
            '</ofd:Document>'
        ).encode("utf-8"),
        "Doc_0/PublicRes.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Res xmlns:ofd="http://www.ofdspec.org/2016" BaseLoc="Res">'
            '<ofd:Fonts>'
            '<ofd:Font ID="2" FontName="FZXBSJW--GB1-0" FamilyName="方正小标宋简体"/>'
            '<ofd:Font ID="3" FontName="FangSong_GB2312" FamilyName="仿宋_GB2312"/>'
            '<ofd:Font ID="4" FontName="HeiTi" FamilyName="SimHei"/>'
            '</ofd:Fonts>'
            '</ofd:Res>'
        ).encode("utf-8"),
        "Doc_0/Tpls/Tpl_0/Content.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Page xmlns:ofd="http://www.ofdspec.org/2016">'
            '<ofd:Content>'
            '<ofd:Layer ID="51">'
            '<ofd:TextObject ID="52" Boundary="28 32 154 20" Font="2" Size="12">'
            '<ofd:FillColor Value="204 0 0"/>'
            '<ofd:TextCode X="8" Y="14">星航示例办公厅文件</ofd:TextCode>'
            '</ofd:TextObject>'
            '<ofd:PathObject ID="53" Boundary="28 64 154 2" Stroke="true" Fill="false" LineWidth="0.9">'
            '<ofd:StrokeColor Value="204 0 0"/>'
            '<ofd:AbbreviatedData>M 0 1 L 154 1</ofd:AbbreviatedData>'
            '</ofd:PathObject>'
            '</ofd:Layer>'
            '</ofd:Content>'
            '</ofd:Page>'
        ).encode("utf-8"),
        "Doc_0/Pages/Page_0/Content.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Page xmlns:ofd="http://www.ofdspec.org/2016">'
            '<ofd:Template TemplateID="50" ZOrder="Background"/>'
            '<ofd:Content>'
            '<ofd:Layer ID="60">'
            '<ofd:TextObject ID="61" Boundary="72 56 66 7" Font="3" Size="5.6">'
            '<ofd:FillColor Value="0 0 0"/>'
            '<ofd:TextCode X="4" Y="5">星办发〔2026〕18号</ofd:TextCode>'
            '</ofd:TextObject>'
            '<ofd:TextObject ID="62" Boundary="28 76 154 12" Font="2" Size="7.7">'
            '<ofd:FillColor Value="0 0 0"/>'
            '<ofd:TextCode X="8" Y="8">关于推进纯前端版式办公的通知</ofd:TextCode>'
            '</ofd:TextObject>'
            '<ofd:TextObject ID="63" Boundary="28 96 154 40" Font="3" Size="5.6">'
            '<ofd:FillColor Value="0 0 0"/>'
            '<ofd:TextCode X="0" Y="7">一、总体目标</ofd:TextCode>'
            '<ofd:TextCode X="11" Y="18">各部门应于2026年底前完成WPS及OFD标准文档浏览器端预览与编辑。</ofd:TextCode>'
            '</ofd:TextObject>'
            '</ofd:Layer>'
            '</ofd:Content>'
            '</ofd:Page>'
        ).encode("utf-8"),
        "Doc_0/Pages/Page_1/Content.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Page xmlns:ofd="http://www.ofdspec.org/2016">'
            '<ofd:Content>'
            '<ofd:Layer ID="70">'
            '<ofd:TextObject ID="71" Boundary="28 36 154 30" Font="4" Size="5.6">'
            '<ofd:FillColor Value="0 0 0"/>'
            '<ofd:TextCode X="0" Y="7">二、验收标准</ofd:TextCode>'
            '<ofd:TextCode X="11" Y="18">批注增量保存后，原始公文页面与电子印章字节摘要保持不变。</ofd:TextCode>'
            '</ofd:TextObject>'
            '<ofd:TextObject ID="72" Boundary="118 118 66 20" Font="3" Size="5.6">'
            '<ofd:FillColor Value="0 0 0"/>'
            '<ofd:TextCode X="4" Y="7">星航示例办公厅</ofd:TextCode>'
            '<ofd:TextCode X="6" Y="16">2026年12月26日</ofd:TextCode>'
            '</ofd:TextObject>'
            '</ofd:Layer>'
            '</ofd:Content>'
            '</ofd:Page>'
        ).encode("utf-8"),
        "Doc_0/Attachs/Attachments.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Attachments xmlns:ofd="http://www.ofdspec.org/2016">'
            '<ofd:Attachment ID="A1" Name="appendix-checklist.txt" Format="txt" Size="42">'
            '<ofd:FileLoc>appendix-checklist.txt</ofd:FileLoc>'
            '</ofd:Attachment>'
            '</ofd:Attachments>'
        ).encode("utf-8"),
        "Doc_0/Attachs/appendix-checklist.txt": "WPS/OFD 验收附件清单（合成测试）\n".encode("utf-8"),
        "Doc_0/Signs/Signatures.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Signatures xmlns:ofd="http://www.ofdspec.org/2016">'
            '<ofd:Signature ID="Sign_0" Type="Seal" BaseLoc="Sign_0/Signature.xml"/>'
            '</ofd:Signatures>'
        ).encode("utf-8"),
        "Doc_0/Signs/Sign_0/Signature.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Signature xmlns:ofd="http://www.ofdspec.org/2016">'
            '<ofd:SignedInfo>'
            '<ofd:Provider ProviderName="AgenticOfficeSyntheticCA" Version="1.0" Company="SyntheticTest"/>'
            '<ofd:SignatureMethod>1.2.156.10197.1.501</ofd:SignatureMethod>'
            '<ofd:SignatureDateTime>2026-12-26T11:30:00Z</ofd:SignatureDateTime>'
            '<ofd:StampAnnot ID="SA_1" PageRef="2" Boundary="124 102 42 42"/>'
            '<ofd:Seal><ofd:BaseLoc>Seal.esl</ofd:BaseLoc></ofd:Seal>'
            '</ofd:SignedInfo>'
            '<ofd:SignedValue>SignedValue.dat</ofd:SignedValue>'
            '</ofd:Signature>'
        ).encode("utf-8"),
        "Doc_0/Signs/Sign_0/Seal.esl": seseal_ofd,
        "Doc_0/Signs/Sign_0/SignedValue.dat": der_seq(der_ia5("SYNTHETIC-GOV-SIG"), der_octet(hashlib.sha256(seseal_ofd).digest())),
    }
    gov_path = FILES_DIR / "ofd-gov-redheader-sealed.ofd"
    write_zip_deterministic(gov_path, gov_entries)
    gov_immut = {
        k: sha256_hex(v)
        for k, v in gov_entries.items()
        if k == "OFD.xml" or k.startswith(("Doc_0/Document.xml", "Doc_0/Pages/", "Doc_0/Signs/"))
    }
    manifests.append(
        _manifest_entry(
            "ofd-gov-redheader-sealed",
            gov_path,
            category="ofd",
            kind="positive",
            declared_ext=".ofd",
            actual_container="zip-ofd",
            expected_detection={"family": "ofd", "format": "ofd"},
            target_export="ofd",
            alt_export="pdf",
            features=["ofd:gbt-33190", "ofd:template-page", "ofd:red-header", "ofd:outlines", "ofd:attachments", "ofd:seseal-sub-ofd"],
            oracle_source="spec-analytical",
        )
    )
    oracles.append(
        {
            "id": "ofd-gov-redheader-sealed",
            "oracleSource": "spec-analytical",
            "pageCount": 2,
            "pages": [
                {
                    "pageIndex": 0,
                    "widthMm": 210,
                    "heightMm": 297,
                    "texts": ["星航示例办公厅文件", "星办发〔2026〕18号", "关于推进纯前端版式办公的通知", "一、总体目标"],
                    "pathCount": 1,
                    "imageCount": 0,
                    "usesTemplateId": "50",
                },
                {
                    "pageIndex": 1,
                    "widthMm": 210,
                    "heightMm": 297,
                    "texts": ["二、验收标准", "批注增量保存后，原始公文页面与电子印章字节摘要保持不变。", "星航示例办公厅", "2026年12月26日"],
                    "pathCount": 0,
                    "imageCount": 0,
                },
            ],
            "outlines": ["一、总体目标", "二、验收标准"],
            "seals": [
                {
                    "signId": "Sign_0",
                    "pictureType": "ofd",
                    "pageIndex": 1,
                    "boundaryMm": {"x": 124, "y": 102, "width": 42, "height": 42},
                    "sealName": "星航示例办公厅矢量公章",
                }
            ],
            "immutablePartSha256": gov_immut,
        }
    )

    # 3. ofd-multipage-editable.ofd (3-page unsigned A4 with image, bezier path, existing annotations)
    photo_png = make_sample_photo_png(160, 96)
    edit_entries: dict[str, bytes] = {
        "OFD.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:OFD xmlns:ofd="http://www.ofdspec.org/2016" Version="1.1" DocType="OFD">'
            '<ofd:DocBody>'
            '<ofd:DocInfo><ofd:DocID>ofd-multipage-editable</ofd:DocID><ofd:Title>无签章多页可编辑OFD样本</ofd:Title></ofd:DocInfo>'
            '<ofd:DocRoot>Doc_0/Document.xml</ofd:DocRoot>'
            '</ofd:DocBody>'
            '</ofd:OFD>'
        ).encode("utf-8"),
        "Doc_0/Document.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Document xmlns:ofd="http://www.ofdspec.org/2016">'
            '<ofd:CommonData>'
            '<ofd:MaxUnitID>300</ofd:MaxUnitID>'
            '<ofd:PageArea><ofd:PhysicalBox>0 0 210 297</ofd:PhysicalBox></ofd:PageArea>'
            '<ofd:PublicRes>PublicRes.xml</ofd:PublicRes>'
            '<ofd:DocumentRes>DocumentRes.xml</ofd:DocumentRes>'
            '</ofd:CommonData>'
            '<ofd:Pages>'
            '<ofd:Page ID="1" BaseLoc="Pages/Page_0/Content.xml"/>'
            '<ofd:Page ID="2" BaseLoc="Pages/Page_1/Content.xml"/>'
            '<ofd:Page ID="3" BaseLoc="Pages/Page_2/Content.xml"/>'
            '</ofd:Pages>'
            '<ofd:Annotations>Annotations.xml</ofd:Annotations>'
            '</ofd:Document>'
        ).encode("utf-8"),
        "Doc_0/PublicRes.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Res xmlns:ofd="http://www.ofdspec.org/2016" BaseLoc="Res">'
            '<ofd:Fonts><ofd:Font ID="2" FontName="Microsoft YaHei" FamilyName="Microsoft YaHei"/></ofd:Fonts>'
            '</ofd:Res>'
        ).encode("utf-8"),
        "Doc_0/DocumentRes.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Res xmlns:ofd="http://www.ofdspec.org/2016" BaseLoc="Res">'
            '<ofd:MultiMedias><ofd:MultiMedia ID="15" Type="Image" Format="PNG"><ofd:MediaFile>diagram.png</ofd:MediaFile></ofd:MultiMedia></ofd:MultiMedias>'
            '</ofd:Res>'
        ).encode("utf-8"),
        "Doc_0/Res/diagram.png": photo_png,
        "Doc_0/Pages/Page_0/Content.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Page xmlns:ofd="http://www.ofdspec.org/2016"><ofd:Content><ofd:Layer ID="10">'
            '<ofd:TextObject ID="11" Boundary="20 25 170 12" Font="2" Size="6.5"><ofd:FillColor Value="24 46 84"/><ofd:TextCode X="0" Y="9">第1页：无签章可编辑正文（支持原位改字）</ofd:TextCode></ofd:TextObject>'
            '<ofd:TextObject ID="12" Boundary="20 45 170 10" Font="2" Size="4.2"><ofd:FillColor Value="0 0 0"/><ofd:TextCode X="0" Y="7">原始条款：本项目交付周期为 30 个工作日。</ofd:TextCode></ofd:TextObject>'
            '<ofd:ImageObject ID="16" Boundary="20 65 80 48" ResourceID="15"/>'
            '</ofd:Layer></ofd:Content></ofd:Page>'
        ).encode("utf-8"),
        "Doc_0/Pages/Page_1/Content.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Page xmlns:ofd="http://www.ofdspec.org/2016"><ofd:Content><ofd:Layer ID="20">'
            '<ofd:TextObject ID="21" Boundary="20 25 170 12" Font="2" Size="6.0"><ofd:FillColor Value="0 0 0"/><ofd:TextCode X="0" Y="8">第2页：贝塞尔矢量图形演示</ofd:TextCode></ofd:TextObject>'
            '<ofd:PathObject ID="22" Boundary="20 50 120 40" Stroke="true" Fill="true" LineWidth="0.6">'
            '<ofd:StrokeColor Value="32 96 196"/><ofd:FillColor Value="228 240 255"/>'
            '<ofd:AbbreviatedData>M 0 20 Q 30 0 60 20 Q 90 40 120 20 L 120 40 L 0 40 C</ofd:AbbreviatedData>'
            '</ofd:PathObject>'
            '</ofd:Layer></ofd:Content></ofd:Page>'
        ).encode("utf-8"),
        "Doc_0/Pages/Page_2/Content.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Page xmlns:ofd="http://www.ofdspec.org/2016"><ofd:Content><ofd:Layer ID="30">'
            '<ofd:TextObject ID="31" Boundary="20 25 170 12" Font="2" Size="6.0"><ofd:FillColor Value="0 0 0"/><ofd:TextCode X="0" Y="8">第3页：结论与批注验证页</ofd:TextCode></ofd:TextObject>'
            '</ofd:Layer></ofd:Content></ofd:Page>'
        ).encode("utf-8"),
        "Doc_0/Annotations.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Annotations xmlns:ofd="http://www.ofdspec.org/2016">'
            '<ofd:Page PageID="1"><ofd:FileLoc>Annots/Page_0/Annot.xml</ofd:FileLoc></ofd:Page>'
            '</ofd:Annotations>'
        ).encode("utf-8"),
        "Doc_0/Annots/Page_0/Annot.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:PageAnnot xmlns:ofd="http://www.ofdspec.org/2016">'
            '<ofd:Annot ID="AN_1" Type="Highlight" Creator="Reviewer" LastModDate="2026-12-26">'
            '<ofd:Remark>请核对交付周期条款</ofd:Remark>'
            '<ofd:Appearance Boundary="20 45 92 10"/>'
            '</ofd:Annot>'
            '</ofd:PageAnnot>'
        ).encode("utf-8"),
    }
    edit_path = FILES_DIR / "ofd-multipage-editable.ofd"
    write_zip_deterministic(edit_path, edit_entries)
    manifests.append(
        _manifest_entry(
            "ofd-multipage-editable",
            edit_path,
            category="ofd",
            kind="positive",
            declared_ext=".ofd",
            actual_container="zip-ofd",
            expected_detection={"family": "ofd", "format": "ofd"},
            target_export="ofd",
            alt_export="pdf",
            features=["ofd:unsigned-editable", "ofd:image-png", "ofd:bezier-path", "ofd:annotations"],
            oracle_source="spec-analytical",
        )
    )
    oracles.append(
        {
            "id": "ofd-multipage-editable",
            "oracleSource": "spec-analytical",
            "pageCount": 3,
            "pages": [
                {"pageIndex": 0, "widthMm": 210, "heightMm": 297, "texts": ["第1页：无签章可编辑正文（支持原位改字）", "原始条款：本项目交付周期为 30 个工作日。"], "pathCount": 0, "imageCount": 1},
                {"pageIndex": 1, "widthMm": 210, "heightMm": 297, "texts": ["第2页：贝塞尔矢量图形演示"], "pathCount": 1, "imageCount": 0},
                {"pageIndex": 2, "widthMm": 210, "heightMm": 297, "texts": ["第3页：结论与批注验证页"], "pathCount": 0, "imageCount": 0},
            ],
            "seals": [],
            "expectedAnnotations": [{"id": "AN_1", "type": "Highlight", "pageIndex": 0, "remark": "请核对交付周期条款"}],
            "allowDirectTextEdit": True,
        }
    )

    # 4. ofd-ctm-transform-stress.ofd (CTM scale/translate/rotate + Clips)
    ctm_entries: dict[str, bytes] = {
        "OFD.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:OFD xmlns:ofd="http://www.ofdspec.org/2016" Version="1.1" DocType="OFD">'
            '<ofd:DocBody>'
            '<ofd:DocInfo><ofd:DocID>ofd-ctm-stress</ofd:DocID><ofd:Title>CTM仿射矩阵与裁切回归样本</ofd:Title></ofd:DocInfo>'
            '<ofd:DocRoot>Doc_0/Document.xml</ofd:DocRoot>'
            '</ofd:DocBody>'
            '</ofd:OFD>'
        ).encode("utf-8"),
        "Doc_0/Document.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Document xmlns:ofd="http://www.ofdspec.org/2016">'
            '<ofd:CommonData>'
            '<ofd:MaxUnitID>100</ofd:MaxUnitID>'
            '<ofd:PageArea><ofd:PhysicalBox>0 0 210 297</ofd:PhysicalBox></ofd:PageArea>'
            '<ofd:PublicRes>PublicRes.xml</ofd:PublicRes>'
            '</ofd:CommonData>'
            '<ofd:Pages><ofd:Page ID="1" BaseLoc="Pages/Page_0/Content.xml"/></ofd:Pages>'
            '</ofd:Document>'
        ).encode("utf-8"),
        "Doc_0/PublicRes.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Res xmlns:ofd="http://www.ofdspec.org/2016" BaseLoc="Res">'
            '<ofd:Fonts><ofd:Font ID="2" FontName="Arial" FamilyName="Arial"/></ofd:Fonts>'
            '</ofd:Res>'
        ).encode("utf-8"),
        "Doc_0/Pages/Page_0/Content.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<ofd:Page xmlns:ofd="http://www.ofdspec.org/2016"><ofd:Content><ofd:Layer ID="10">'
            # Identity-anchored box with explicit 2x scale + (20, 30)mm translation CTM
            '<ofd:PathObject ID="11" Boundary="20 30 60 40" CTM="2 0 0 2 0 0" Stroke="true" Fill="true" LineWidth="0.5">'
            '<ofd:StrokeColor Value="20 90 180"/><ofd:FillColor Value="220 238 255"/>'
            '<ofd:Clips><ofd:Clip><ofd:Area><ofd:Path Boundary="0 0 30 20"><ofd:AbbreviatedData>M 0 0 L 30 0 L 30 20 L 0 20 C</ofd:AbbreviatedData></ofd:Path></ofd:Area></ofd:Clip></ofd:Clips>'
            '<ofd:AbbreviatedData>M 0 0 L 30 0 L 30 20 L 0 20 C</ofd:AbbreviatedData>'
            '</ofd:PathObject>'
            # Rotated watermark text (cos 30, sin 30, -sin 30, cos 30)
            '<ofd:TextObject ID="12" Boundary="45 120 120 30" CTM="0.866025 0.5 -0.5 0.866025 10 5" Font="2" Size="8">'
            '<ofd:FillColor Value="180 180 180"/>'
            '<ofd:TextCode X="0" Y="10">CONFIDENTIAL CTM TEST</ofd:TextCode>'
            '</ofd:TextObject>'
            '</ofd:Layer></ofd:Content></ofd:Page>'
        ).encode("utf-8"),
    }
    ctm_path = FILES_DIR / "ofd-ctm-transform-stress.ofd"
    write_zip_deterministic(ctm_path, ctm_entries)
    manifests.append(
        _manifest_entry(
            "ofd-ctm-transform-stress",
            ctm_path,
            category="ofd",
            kind="positive",
            declared_ext=".ofd",
            actual_container="zip-ofd",
            expected_detection={"family": "ofd", "format": "ofd"},
            target_export="ofd",
            alt_export="pdf",
            features=["ofd:ctm-scale-translate", "ofd:ctm-rotation", "ofd:clips"],
            oracle_source="spec-analytical",
        )
    )
    oracles.append(
        {
            "id": "ofd-ctm-transform-stress",
            "oracleSource": "spec-analytical",
            "pageCount": 1,
            "pages": [
                {"pageIndex": 0, "widthMm": 210, "heightMm": 297, "texts": ["CONFIDENTIAL CTM TEST"], "pathCount": 1, "imageCount": 0}
            ],
            "seals": [],
            "ctmChecks": [
                {
                    "objectId": "11",
                    "ctm": [2, 0, 0, 2, 0, 0],
                    "boundaryMm": {"x": 20, "y": 30, "width": 60, "height": 40},
                    "expectedCanvasRectPx96": {
                        "x": round(20 * MM_TO_PX_96, 2),
                        "y": round(30 * MM_TO_PX_96, 2),
                        "width": round(60 * MM_TO_PX_96, 2),
                        "height": round(40 * MM_TO_PX_96, 2),
                    },
                },
                {
                    "objectId": "12",
                    "ctm": [0.866025, 0.5, -0.5, 0.866025, 10, 5],
                    "rotationDeg": 30.0,
                },
            ],
        }
    )
    return manifests, oracles


# ── Category B + Disguised OOXML builders ─────────────────────────────────────

def build_dispimg_xlsx_bytes(*, title: str, catalog_variant: str = "primary") -> tuple[bytes, dict]:
    img1 = make_solid_badge_png(96, 96, (230, 244, 255), (28, 100, 210))
    img2 = make_solid_badge_png(128, 80, (232, 248, 236), (26, 146, 78))
    img3 = make_solid_badge_png(96, 96, (255, 240, 230), (214, 96, 24))
    drawing_badge = make_solid_badge_png(100, 40, (248, 238, 255), (120, 62, 196))

    id1 = "ID_PROD_001" if catalog_variant == "primary" else "ID_DISG_001"
    id2 = "ID_PROD_002" if catalog_variant == "primary" else "ID_DISG_002"
    id3 = "ID_PROD_003" if catalog_variant == "primary" else "ID_DISG_003"

    def cell_image_xml(idx: int, name: str, rid: str) -> str:
        return (
            f'<etc:cellImage>'
            f'<xdr:pic>'
            f'<xdr:nvPicPr><xdr:cNvPr id="{idx}" name="{name}" descr="synthetic thumbnail"/><xdr:cNvPicPr/></xdr:nvPicPr>'
            f'<xdr:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
            f'<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="609600" cy="609600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>'
            f'</xdr:pic>'
            f'</etc:cellImage>'
        )

    cellimages_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<etc:cellImages xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:etc="http://www.wps.cn/officeDocument/2017/etCustomData">'
        + cell_image_xml(2, id1, "rId1")
        + cell_image_xml(3, id2, "rId2")
        + cell_image_xml(4, id3, "rId3")
        + '</etc:cellImages>'
    )

    cellimages_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image2.png"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image3.png"/>'
        '</Relationships>'
    )

    qty1, p1 = (12, 199.5) if catalog_variant == "primary" else (5, 320.0)
    qty2, p2 = (8, 450.0) if catalog_variant == "primary" else (4, 150.0)
    qty3, p3 = (15, 88.0) if catalog_variant == "primary" else (10, 42.5)
    t1, t2, t3 = round(qty1 * p1, 2), round(qty2 * p2, 2), round(qty3 * p3, 2)
    grand = round(t1 + t2 + t3, 2)

    sheet1_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<dimension ref="A1:E6"/>'
        '<cols><col min="1" max="1" width="18" customWidth="1"/><col min="2" max="2" width="18" customWidth="1"/>'
        '<col min="3" max="3" width="12" customWidth="1"/><col min="4" max="4" width="14" customWidth="1"/>'
        '<col min="5" max="5" width="16" customWidth="1"/></cols>'
        '<sheetData>'
        '<row r="1" ht="26" customHeight="1">'
        f'<c r="A1" t="inlineStr"><is><t>{title}</t></is></c>'
        '</row>'
        '<row r="2" ht="22" customHeight="1">'
        '<c r="A2" t="inlineStr"><is><t>商品名称</t></is></c>'
        '<c r="B2" t="inlineStr"><is><t>嵌入缩略图</t></is></c>'
        '<c r="C2" t="inlineStr"><is><t>数量</t></is></c>'
        '<c r="D2" t="inlineStr"><is><t>单价</t></is></c>'
        '<c r="E2" t="inlineStr"><is><t>小计</t></is></c>'
        '</row>'
        f'<row r="3" ht="56" customHeight="1">'
        f'<c r="A3" t="inlineStr"><is><t>智能网关 A1</t></is></c>'
        f'<c r="B3" t="str"><f>DISPIMG(&quot;{id1}&quot;,1)</f><v>=DISPIMG(&quot;{id1}&quot;,1)</v></c>'
        f'<c r="C3"><v>{qty1}</v></c><c r="D3"><v>{p1}</v></c><c r="E3"><f>ROUND(C3*D3,2)</f><v>{t1}</v></c>'
        f'</row>'
        f'<row r="4" ht="56" customHeight="1">'
        f'<c r="A4" t="inlineStr"><is><t>协作终端 B2</t></is></c>'
        f'<c r="B4" t="str"><f>DISPIMG(&quot;{id2}&quot;,0)</f><v>=DISPIMG(&quot;{id2}&quot;,0)</v></c>'
        f'<c r="C4"><v>{qty2}</v></c><c r="D4"><v>{p2}</v></c><c r="E4"><f>ROUND(C4*D4,2)</f><v>{t2}</v></c>'
        f'</row>'
        f'<row r="5" ht="56" customHeight="1">'
        f'<c r="A5" t="inlineStr"><is><t>文档引擎 C3</t></is></c>'
        f'<c r="B5" t="str"><f>DISPIMG(&quot;{id3}&quot;,1)</f><v>=DISPIMG(&quot;{id3}&quot;,1)</v></c>'
        f'<c r="C5"><v>{qty3}</v></c><c r="D5"><v>{p3}</v></c><c r="E5"><f>ROUND(C5*D5,2)</f><v>{t3}</v></c>'
        f'</row>'
        f'<row r="6" ht="24" customHeight="1">'
        f'<c r="A6" t="inlineStr"><is><t>合计</t></is></c>'
        f'<c r="C6"><f>SUM(C3:C5)</f><v>{qty1 + qty2 + qty3}</v></c>'
        f'<c r="E6"><f>SUM(E3:E5)</f><v>{grand}</v></c>'
        f'</row>'
        '</sheetData>'
        '<mergeCells count="1"><mergeCell ref="A1:E1"/></mergeCells>'
        '<drawing r:id="rId1"/>'
        '</worksheet>'
    )

    drawing1_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<xdr:twoCellAnchor>'
        '<xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
        '<xdr:to><xdr:col>6</xdr:col><xdr:colOff>200000</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>100000</xdr:rowOff></xdr:to>'
        '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="9" name="FloatingBadge"/><xdr:cNvPicPr/></xdr:nvPicPr>'
        '<xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
        '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="381000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>'
        '</xdr:pic><xdr:clientData/>'
        '</xdr:twoCellAnchor></xdr:wsDr>'
    )

    entries = {
        "[Content_Types].xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Default Extension="png" ContentType="image/png"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            '<Override PartName="/xl/cellimages.xml" ContentType="application/vnd.wps-officedocument.cellimage+xml"/>'
            '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>'
            '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>'
            '</Types>'
        ).encode("utf-8"),
        "_rels/.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/>'
            '</Relationships>'
        ).encode("utf-8"),
        "docProps/custom.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
            'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
            '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="KSOProductBuildVer">'
            '<vt:lpwstr>2052-12.1.0.19770</vt:lpwstr></property>'
            '</Properties>'
        ).encode("utf-8"),
        "xl/workbook.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<sheets><sheet name="产品目录" sheetId="1" r:id="rId1"/></sheets>'
            '</workbook>'
        ).encode("utf-8"),
        "xl/_rels/workbook.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            '<Relationship Id="rId3" Type="http://www.wps.cn/officeDocument/2017/cellImage" Target="cellimages.xml"/>'
            '</Relationships>'
        ).encode("utf-8"),
        "xl/styles.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<fonts count="1"><font><sz val="11"/><name val="Microsoft YaHei"/></font></fonts>'
            '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
            '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
            '</styleSheet>'
        ).encode("utf-8"),
        "xl/worksheets/sheet1.xml": sheet1_xml.encode("utf-8"),
        "xl/worksheets/_rels/sheet1.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>'
            '</Relationships>'
        ).encode("utf-8"),
        "xl/cellimages.xml": cellimages_xml.encode("utf-8"),
        "xl/_rels/cellimages.xml.rels": cellimages_rels.encode("utf-8"),
        "xl/drawings/drawing1.xml": drawing1_xml.encode("utf-8"),
        "xl/drawings/_rels/drawing1.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/badge.png"/>'
            '</Relationships>'
        ).encode("utf-8"),
        "xl/media/image1.png": img1,
        "xl/media/image2.png": img2,
        "xl/media/image3.png": img3,
        "xl/media/badge.png": drawing_badge,
    }
    oracle_hint = {
        "sheetNames": ["产品目录"],
        "cellImages": [
            {"id": id1, "mediaPath": "xl/media/image1.png", "formulaCells": ["B3"], "mode": 1},
            {"id": id2, "mediaPath": "xl/media/image2.png", "formulaCells": ["B4"], "mode": 0},
            {"id": id3, "mediaPath": "xl/media/image3.png", "formulaCells": ["B5"], "mode": 1},
        ],
        "expectedFormulas": {
            "E3": t1,
            "E4": t2,
            "E5": t3,
            "C6": qty1 + qty2 + qty3,
            "E6": grand,
        },
        "mergedRanges": ["A1:E1"],
        "floatingImageCount": 1,
    }
    return zip_bytes_deterministic(entries), oracle_hint


def build_wps_docx_bytes(
    *,
    title: str,
    body_paragraphs: list[str],
    include_red_header: bool = False,
    include_group_shapes: bool = False,
    include_comment: bool = False,
) -> bytes:
    p_xml: list[str] = []
    if include_red_header:
        p_xml.append(
            '<w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
            '<w:r><w:rPr><w:rFonts w:eastAsia="方正小标宋简体" w:ascii="Times New Roman"/>'
            '<w:color w:val="CC0000"/><w:sz w:val="44"/><w:szCs w:val="44"/></w:rPr>'
            f'<w:t>{title}</w:t></w:r></w:p>'
        )
        # VML red divider line + WPS dual-written AlternateContent textbox
        p_xml.append(
            '<w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
            '<w:r><w:pict><v:line xmlns:v="urn:schemas-microsoft-com:vml" id="redline1" '
            'style="width:440pt;height:0" from="0,0" to="440pt,0" strokecolor="#CC0000" strokeweight="2.25pt"/></w:pict></w:r>'
            '</w:p>'
        )
        p_xml.append(
            '<w:p><w:r>'
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
            '<mc:Choice Requires="wps">'
            '<w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
            '<wp:extent cx="4572000" cy="457200"/><wp:docPr id="2" name="WPS发文字号"/>'
            '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
            '<wps:wsp>'
            '<wps:cNvSpPr txBox="1"/>'
            '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4572000" cy="457200"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>'
            '<wps:txbx><w:txbxContent><w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
            '<w:r><w:rPr><w:rFonts w:eastAsia="仿宋_GB2312"/><w:sz w:val="32"/></w:rPr>'
            '<w:t>星办发〔2026〕18号</w:t></w:r></w:p></w:txbxContent></wps:txbx>'
            '<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>'
            '</mc:Choice>'
            '<mc:Fallback><w:pict><v:shape style="width:360pt;height:36pt">'
            '<v:textbox><w:txbxContent><w:p><w:r><w:t>星办发〔2026〕18号</w:t></w:r></w:p></w:txbxContent></v:textbox>'
            '</v:shape></w:pict></mc:Fallback>'
            '</mc:AlternateContent></w:r></w:p>'
        )
    else:
        p_xml.append(
            '<w:p><w:pPr><w:jc w:val="left"/></w:pPr>'
            '<w:r><w:rPr><w:rFonts w:eastAsia="Microsoft YaHei" w:ascii="Calibri"/>'
            '<w:b/><w:sz w:val="32"/></w:rPr>'
            f'<w:t>{title}</w:t></w:r></w:p>'
        )

    for idx, text in enumerate(body_paragraphs):
        font = "仿宋_GB2312" if include_red_header else "Microsoft YaHei"
        if include_comment and idx == 0:
            p_xml.append(
                '<w:p><w:commentRangeStart w:id="1"/>'
                f'<w:r><w:rPr><w:rFonts w:eastAsia="{font}"/><w:sz w:val="24"/></w:rPr><w:t>{text}</w:t></w:r>'
                '<w:commentRangeEnd w:id="1"/>'
                '<w:r><w:commentReference w:id="1"/></w:r></w:p>'
            )
        else:
            p_xml.append(
                f'<w:p><w:r><w:rPr><w:rFonts w:eastAsia="{font}"/><w:sz w:val="24"/></w:rPr><w:t>{text}</w:t></w:r></w:p>'
            )

    if include_group_shapes:
        p_xml.append(
            '<w:p><w:r><w:drawing>'
            '<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
            '<wp:extent cx="4800000" cy="900000"/><wp:docPr id="10" name="ProcessGroup"/>'
            '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">'
            '<wpg:wgp xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">'
            '<wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4800000" cy="900000"/>'
            '<a:chOff x="0" y="0"/><a:chExt cx="4800000" cy="900000"/></a:xfrm></wpg:grpSpPr>'
            '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
            '<wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="700000"/></a:xfrm>'
            '<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>'
            '<a:solidFill><a:srgbClr val="DCEEFF"/></a:solidFill></wps:spPr>'
            '<wps:txbx><w:txbxContent><w:p><w:r><w:t>步骤一：魔数识别</w:t></w:r></w:p></w:txbxContent></wps:txbx>'
            '<wps:bodyPr/></wps:wsp>'
            '<wps:wsp xmlns:wps="http://schemas.openxmlformats.org/office/word/2010/wordprocessingShape">'
            '<wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="2500000" y="0"/><a:ext cx="2000000" cy="700000"/></a:xfrm>'
            '<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>'
            '<a:solidFill><a:srgbClr val="E3F7E8"/></a:solidFill></wps:spPr>'
            '<wps:txbx><w:txbxContent><w:p><w:r><w:t>步骤二：标准输出</w:t></w:r></w:p></w:txbxContent></wps:txbx>'
            '<wps:bodyPr/></wps:wsp>'
            '</wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
        )
        p_xml.append(
            '<w:tbl>'
            '<w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr>'
            '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>'
            '<w:tr><w:tc><w:p><w:r><w:t>输入格式</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p><w:r><w:t>标准输出</w:t></w:r></w:p></w:tc></w:tr>'
            '<w:tr><w:tc><w:p><w:r><w:t>.wps / .doc</w:t></w:r></w:p></w:tc>'
            '<w:tc><w:p><w:r><w:t>.docx</w:t></w:r></w:p></w:tc></w:tr>'
            '</w:tbl>'
        )

    doc_grid = '<w:docGrid w:type="linesAndChars" w:linePitch="560" w:charSpace="4096"/>' if include_red_header else ""
    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
        'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
        'xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" '
        'xmlns:v="urn:schemas-microsoft-com:vml" '
        'mc:Ignorable="wps wpg">'
        '<w:body>'
        + "".join(p_xml)
        + '<w:sectPr>'
        '<w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="2098" w:right="1474" w:bottom="1984" w:left="1588" w:header="851" w:footer="992" w:gutter="0"/>'
        f'{doc_grid}'
        '</w:sectPr></w:body></w:document>'
    )

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>'
        + (
            '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>'
            if include_comment
            else ""
        )
        + '</Types>'
    )
    doc_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        + (
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>'
            if include_comment
            else ""
        )
        + '</Relationships>'
    )
    entries: dict[str, bytes] = {
        "[Content_Types].xml": content_types.encode("utf-8"),
        "_rels/.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/>'
            '</Relationships>'
        ).encode("utf-8"),
        "docProps/custom.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
            'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
            '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="KSOProductBuildVer">'
            '<vt:lpwstr>2052-12.1.0.19770</vt:lpwstr></property>'
            '</Properties>'
        ).encode("utf-8"),
        "word/_rels/document.xml.rels": doc_rels.encode("utf-8"),
        "word/styles.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
            '</w:styles>'
        ).encode("utf-8"),
        "word/document.xml": document_xml.encode("utf-8"),
    }
    if include_comment:
        entries["word/comments.xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:comment w:id="1" w:author="WPSReviewer" w:date="2026-12-26T10:00:00Z">'
            '<w:p><w:r><w:t>请确认组合图形内部文字在浏览器中完整可见</w:t></w:r></w:p>'
            '</w:comment></w:comments>'
        ).encode("utf-8")
    return zip_bytes_deterministic(entries)


def build_wps_pptx_bytes() -> bytes:
    slide_png = make_sample_photo_png(160, 96)

    def slide_xml(title: str, body: str, *, with_table: bool = False, with_pic: bool = False, with_timing: bool = False) -> str:
        extra = ""
        if with_table:
            extra += (
                '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="5" name="SummaryTable"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
                '<p:xfrm><a:off x="914400" y="3400000"/><a:ext cx="10363200" cy="1800000"/></p:xfrm>'
                '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
                '<a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid><a:gridCol w="5181600"/><a:gridCol w="5181600"/></a:tblGrid>'
                '<a:tr h="900000"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>模块</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>'
                '<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>输出标准</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc></a:tr>'
                '<a:tr h="900000"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>WPS 表格 / 演示 / 文字</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>'
                '<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>.xlsx / .pptx / .docx / .ofd</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc></a:tr>'
                '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>'
            )
        if with_pic:
            extra += (
                '<p:pic><p:nvPicPr><p:cNvPr id="6" name="ArchDiagram"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
                '<p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
                '<p:spPr><a:xfrm><a:off x="6800000" y="2100000"/><a:ext cx="4200000" cy="2520000"/></a:xfrm>'
                '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
            )
        timing = ""
        if with_timing:
            timing = (
                '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">'
                '<p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq">'
                '<p:childTnLst><p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst>'
                '<p:childTnLst><p:set><p:cBhvr><p:cTn id="4" dur="1" fill="hold"/>'
                '<p:tgtEl><p:spTgt spid="2"/></p:tgtEl>'
                '<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
                '<p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par>'
                '</p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>'
            )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:cSld><p:spTree>'
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="914400" y="685800"/><a:ext cx="10363200" cy="900000"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" sz="3200" b="1"/><a:t>{title}</a:t></a:r></a:p></p:txBody></p:sp>'
            '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="914400" y="1900000"/><a:ext cx="5500000" cy="1400000"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" sz="1800"/><a:t>{body}</a:t></a:r></a:p></p:txBody></p:sp>'
            f'{extra}'
            '</p:spTree></p:cSld>'
            '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
            f'{timing}'
            '</p:sld>'
        )

    entries = {
        "[Content_Types].xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Default Extension="png" ContentType="image/png"/>'
            '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
            '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
            '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
            '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
            '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
            '<Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
            '<Override PartName="/ppt/slides/slide3.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
            '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>'
            '</Types>'
        ).encode("utf-8"),
        "_rels/.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/>'
            '</Relationships>'
        ).encode("utf-8"),
        "docProps/custom.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
            'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
            '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="KSOProductBuildVer">'
            '<vt:lpwstr>2052-12.1.0.19770</vt:lpwstr></property>'
            '</Properties>'
        ).encode("utf-8"),
        "ppt/presentation.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
            '<p:sldIdLst>'
            '<p:sldId id="256" r:id="rId2"/>'
            '<p:sldId id="257" r:id="rId3"/>'
            '<p:sldId id="258" r:id="rId4"/>'
            '</p:sldIdLst>'
            '<p:sldSz cx="12192000" cy="6858000"/>'
            '<p:notesSz cx="6858000" cy="9144000"/>'
            '</p:presentation>'
        ).encode("utf-8"),
        "ppt/_rels/presentation.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>'
            '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>'
            '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide3.xml"/>'
            '</Relationships>'
        ).encode("utf-8"),
        "ppt/slideMasters/slideMaster1.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>'
            '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
            '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
            '</p:sldMaster>'
        ).encode("utf-8"),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
            '</Relationships>'
        ).encode("utf-8"),
        "ppt/theme/theme1.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">'
            '<a:themeElements>'
            '<a:clrScheme name="Office">'
            '<a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
            '<a:dk2><a:srgbClr val="1F497D"/></a:dk2><a:lt2><a:srgbClr val="EEECE1"/></a:lt2>'
            '<a:accent1><a:srgbClr val="4F81BD"/></a:accent1><a:accent2><a:srgbClr val="C0504D"/></a:accent2>'
            '<a:accent3><a:srgbClr val="9BBB59"/></a:accent3><a:accent4><a:srgbClr val="8064A2"/></a:accent4>'
            '<a:accent5><a:srgbClr val="4BACC6"/></a:accent5><a:accent6><a:srgbClr val="F79646"/></a:accent6>'
            '<a:hlink><a:srgbClr val="0000FF"/></a:hlink><a:folHlink><a:srgbClr val="800080"/></a:folHlink>'
            '</a:clrScheme>'
            '<a:fontScheme name="Office">'
            '<a:majorFont><a:latin typeface="Calibri"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:majorFont>'
            '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:minorFont>'
            '</a:fontScheme>'
            '<a:fmtScheme name="Office">'
            '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
            '<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
            '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
            '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>'
            '</a:fmtScheme>'
            '</a:themeElements></a:theme>'
        ).encode("utf-8"),
        "ppt/slideLayouts/slideLayout1.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank">'
            '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>'
            '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
            '</p:sldLayout>'
        ).encode("utf-8"),
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
            '</Relationships>'
        ).encode("utf-8"),
        "ppt/slides/slide1.xml": slide_xml("WPS 演示兼容评测（动画保留）", "第 1 页包含入场 p:timing 动画时间树", with_timing=True).encode("utf-8"),
        "ppt/slides/_rels/slide1.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
            '</Relationships>'
        ).encode("utf-8"),
        "ppt/slides/slide2.xml": slide_xml("跨格式标准输出矩阵", "第 2 页包含原生表格", with_table=True).encode("utf-8"),
        "ppt/slides/_rels/slide2.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
            '</Relationships>'
        ).encode("utf-8"),
        "ppt/slides/slide3.xml": slide_xml("架构图示页", "第 3 页包含内嵌 PNG 图片", with_pic=True).encode("utf-8"),
        "ppt/slides/_rels/slide3.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/diagram.png"/>'
            '</Relationships>'
        ).encode("utf-8"),
        "ppt/media/diagram.png": slide_png,
    }
    return zip_bytes_deterministic(entries)


def _manifest_entry(
    case_id: str,
    file_path: Path,
    *,
    category: str,
    kind: str,
    declared_ext: str,
    actual_container: str,
    expected_detection: dict | None,
    target_export: str | None,
    features: list[str],
    oracle_source: str,
    expected_error: str | None = None,
    alt_export: str | None = None,
) -> dict:
    raw = file_path.read_bytes()
    entry: dict = {
        "id": case_id,
        "file": file_path.name,
        "category": category,
        "kind": kind,
        "bytes": len(raw),
        "sha256": sha256_hex(raw),
        "declaredExtension": declared_ext,
        "actualContainer": actual_container,
        "expectedDetection": expected_detection,
        "expectedErrorCode": expected_error,
        "targetStandardExport": target_export,
        "oracleFile": f"{case_id}.json",
        "oracleSource": oracle_source,
        "gates": ["G0", "G5"] if kind == "negative" else ["G0", "G1", "G2", "G3", "G4", "G5"],
        "features": features,
    }
    if alt_export is not None:
        entry["alternateStandardExport"] = alt_export
    return entry


# ── Pure-stdlib minimal valid 2-page PDF builder (for iWork QuickLook/Preview.pdf) ──

def build_minimal_preview_pdf(page_texts: list[str]) -> bytes:
    """Build a valid multi-page %PDF-1.4 file with extractable text objects."""
    objs: list[bytes] = []

    def add_obj(body: bytes) -> int:
        objs.append(body)
        return len(objs)

    catalog_id = add_obj(b"")  # placeholder 1
    pages_id = add_obj(b"")    # placeholder 2
    font_id = add_obj(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>")
    page_ids: list[int] = []

    for text in page_texts:
        safe = text.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
        stream = f"BT /F1 18 Tf 54 740 Td ({safe}) Tj ET\n".encode("ascii")
        content_id = add_obj(
            f"<< /Length {len(stream)} >>\nstream\n".encode("ascii")
            + stream
            + b"endstream"
        )
        pid = add_obj(
            f"<< /Type /Page /Parent {pages_id} 0 R /MediaBox [0 0 612 792] "
            f"/Resources << /Font << /F1 {font_id} 0 R >> >> /Contents {content_id} 0 R >>".encode("ascii")
        )
        page_ids.append(pid)

    kids = " ".join(f"{pid} 0 R" for pid in page_ids)
    objs[catalog_id - 1] = f"<< /Type /Catalog /Pages {pages_id} 0 R >>".encode("ascii")
    objs[pages_id - 1] = f"<< /Type /Pages /Kids [{kids}] /Count {len(page_ids)} >>".encode("ascii")

    out = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    offsets = [0]
    for i, body in enumerate(objs, start=1):
        offsets.append(len(out))
        out.extend(f"{i} 0 obj\n".encode("ascii"))
        out.extend(body)
        out.extend(b"\nendobj\n")

    xref_pos = len(out)
    out.extend(f"xref\n0 {len(objs) + 1}\n".encode("ascii"))
    out.extend(b"0000000000 65535 f \n")
    for off in offsets[1:]:
        out.extend(f"{off:010d} 00000 n \n".encode("ascii"))
    out.extend(
        f"trailer\n<< /Size {len(objs) + 1} /Root {catalog_id} 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("ascii")
    )
    return bytes(out)


def build_iwork_zip(*, with_preview: bool, doc_kind: str) -> bytes:
    """Build a synthetic Apple iWork bundle ZIP (.pages / .numbers)."""
    # Minimal Snappy/IWA-like framing bytes for sniffing
    iwa_stub = b"\x00\x0a\x00\x00\x08\x01\x12\x06" + doc_kind.encode("ascii")
    plist = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">'
        '<plist version="1.0"><dict>'
        f'<key>application</key><string>{doc_kind}</string>'
        '<key>syntheticFixture</key><true/>'
        '</dict></plist>'
    ).encode("utf-8")
    entries: dict[str, bytes] = {
        "Index/Document.iwa": iwa_stub,
        "Metadata/Properties.plist": plist,
    }
    if with_preview:
        entries["QuickLook/Preview.pdf"] = build_minimal_preview_pdf(
            [
                "Page 1: Apple iWork Pages QuickLook Preview",
                "Page 2: Verified Standard PDF Output",
            ]
        )
    return zip_bytes_deterministic(entries)


def build_erp_html_xls_bytes() -> bytes:
    html = (
        '<html xmlns:o="urn:schemas-microsoft-com:office:office" '
        'xmlns:x="urn:schemas-microsoft-com:office:excel" '
        'xmlns="http://www.w3.org/TR/REC-html40">\n'
        '<head><meta charset="utf-8"><title>ERP 财务导出报表</title></head>\n'
        '<body>\n'
        '<table border="1" cellspacing="0" cellpadding="4">\n'
        '  <tr><td colspan="4" style="font-weight:bold;background:#DCEEFF">ERP 月度采购汇总（伪 .xls 实为 HTML Table）</td></tr>\n'
        '  <tr><td>编号</td><td>物料名称</td><td>金额</td><td>备注</td></tr>\n'
        '  <tr><td>P001</td><td>边缘计算网关</td><td x:num>12800</td><td>含税</td></tr>\n'
        '  <tr><td>P002</td><td>安全加密模块</td><td x:num>6400</td><td>含税</td></tr>\n'
        '  <tr><td>P003</td><td>部署实施服务</td><td x:num>4800</td><td>标准包</td></tr>\n'
        '  <tr><td>合计</td><td></td><td x:num x:fmla="=SUM(C3:C5)">24000</td><td>自动公式</td></tr>\n'
        '</table>\n'
        '</body></html>\n'
    )
    return html.encode("utf-8")


def build_tsv_bytes() -> bytes:
    lines = [
        "指标ID\t指标名称\t数值\t说明",
        'M01\t解析成功率\t99.5\t"包含 CJK 与\t制表符引用字段"',
        "M02\t标准输出覆盖\t100.0\t全格式往返",
        "M03\tFAT环路拦截耗时ms\t12.4\t阈值<=50ms",
    ]
    return ("\n".join(lines) + "\n").encode("utf-8")


# ── PowerShell Office 16.0 COM generator & oracle extractor ───────────────────

def run_office_com_script(temp_dir: Path, embedded_png_path: Path) -> dict:
    oracle_out = temp_dir / "com-oracles.json"
    ps_script = temp_dir / "build-com-fixtures.ps1"
    files_dir_str = str(FILES_DIR)
    temp_dir_str = str(temp_dir)
    png_str = str(embedded_png_path)
    oracle_out_str = str(oracle_out)

    ps_body = f'''$ErrorActionPreference = "Stop"
$filesDir = "{files_dir_str}"
$tmpDir = "{temp_dir_str}"
$pngPath = "{png_str}"
$oraclePath = "{oracle_out_str}"
$results = @{{}}

function Release-Com([object]$obj) {{
  if ($null -ne $obj) {{
    try {{ [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj) }} catch {{}}
  }}
}}

# ── 1. EXCEL COM: legacy-wps-finance.et, legacy-wps-template.ett, disguised-ole2-as-xlsx.xlsx ──
$xl = $null
try {{
  $xl = New-Object -ComObject Excel.Application
  $xl.Visible = $false
  $xl.DisplayAlerts = $false

  # 1a. legacy-wps-finance.et (BIFF8, 2 sheets, cross-sheet formulas, merges, number formats)
  $wb = $xl.Workbooks.Add()
  while ($wb.Sheets.Count -lt 2) {{ [void]$wb.Sheets.Add([Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count)) }}
  $ws1 = $wb.Sheets.Item(1); $ws1.Name = "营收明细"
  $ws1.Range("A1:D1").Merge(); $ws1.Cells.Item(1,1).Value2 = "2026 年度营收明细（合成测试）"
  $ws1.Cells.Item(1,1).Font.Bold = $true; $ws1.Cells.Item(1,1).Font.Size = 14
  $ws1.Cells.Item(2,1).Value2 = "部门"; $ws1.Cells.Item(2,2).Value2 = "Q1"; $ws1.Cells.Item(2,3).Value2 = "Q2"; $ws1.Cells.Item(2,4).Value2 = "合计"
  $ws1.Cells.Item(3,1).Value2 = "平台组"; $ws1.Cells.Item(3,2).Value2 = 125000.5; $ws1.Cells.Item(3,3).Value2 = 148000.25; $ws1.Cells.Item(3,4).Formula = "=SUM(B3:C3)"
  $ws1.Cells.Item(4,1).Value2 = "版式组"; $ws1.Cells.Item(4,2).Value2 = 86000; $ws1.Cells.Item(4,3).Value2 = 112500; $ws1.Cells.Item(4,4).Formula = "=SUM(B4:C4)"
  $ws1.Cells.Item(5,1).Value2 = "总计"; $ws1.Cells.Item(5,2).Formula = "=SUM(B3:B4)"; $ws1.Cells.Item(5,3).Formula = "=SUM(C3:C4)"; $ws1.Cells.Item(5,4).Formula = "=SUM(D3:D4)"
  $ws1.Range("B3:D5").NumberFormat = "#,##0.00"

  $ws2 = $wb.Sheets.Item(2); $ws2.Name = "季度汇总"
  $ws2.Cells.Item(1,1).Value2 = "指标"; $ws2.Cells.Item(1,2).Value2 = "数值"
  $ws2.Cells.Item(2,1).Value2 = "半年总营收"; $ws2.Cells.Item(2,2).Formula = "='营收明细'!D5"
  $ws2.Cells.Item(3,1).Value2 = "Q2环比增长"; $ws2.Cells.Item(3,2).Formula = "=('营收明细'!C5-'营收明细'!B5)/'营收明细'!B5"
  $ws2.Cells.Item(3,2).NumberFormat = "0.00%"
  $xl.CalculateFull()

  $finTmp = Join-Path $tmpDir "finance.xls"
  if (Test-Path $finTmp) {{ Remove-Item $finTmp -Force }}
  $wb.SaveAs($finTmp, 56) # xlExcel8
  $results["legacy-wps-finance"] = @{{
    sheetNames = @($ws1.Name, $ws2.Name)
    sheets = @(
      @{{
        name = $ws1.Name
        mergedRanges = @("A1:D1")
        cells = @{{
          "A1" = @{{ value = $ws1.Cells.Item(1,1).Value2; displayText = $ws1.Cells.Item(1,1).Text; formula = $null }}
          "D3" = @{{ value = [double]$ws1.Cells.Item(3,4).Value2; displayText = $ws1.Cells.Item(3,4).Text; formula = $ws1.Cells.Item(3,4).Formula }}
          "D4" = @{{ value = [double]$ws1.Cells.Item(4,4).Value2; displayText = $ws1.Cells.Item(4,4).Text; formula = $ws1.Cells.Item(4,4).Formula }}
          "D5" = @{{ value = [double]$ws1.Cells.Item(5,4).Value2; displayText = $ws1.Cells.Item(5,4).Text; formula = $ws1.Cells.Item(5,4).Formula }}
        }}
      }},
      @{{
        name = $ws2.Name
        mergedRanges = @()
        cells = @{{
          "B2" = @{{ value = [double]$ws2.Cells.Item(2,2).Value2; displayText = $ws2.Cells.Item(2,2).Text; formula = $ws2.Cells.Item(2,2).Formula }}
          "B3" = @{{ value = [Math]::Round([double]$ws2.Cells.Item(3,2).Value2, 8); displayText = $ws2.Cells.Item(3,2).Text; formula = $ws2.Cells.Item(3,2).Formula }}
        }}
      }}
    )
    formulaCount = 7
  }}
  $wb.Close($false); Release-Com $ws2; Release-Com $ws1; Release-Com $wb
  Move-Item $finTmp (Join-Path $filesDir "legacy-wps-finance.et") -Force

  # 1b. legacy-wps-template.ett
  $wb = $xl.Workbooks.Add()
  $ws = $wb.Sheets.Item(1); $ws.Name = "预算模板"
  $ws.Cells.Item(1,1).Value2 = "科目"; $ws.Cells.Item(1,2).Value2 = "预算金额"; $ws.Cells.Item(1,3).Value2 = "已用金额"; $ws.Cells.Item(1,4).Value2 = "剩余"
  $ws.Cells.Item(2,1).Value2 = "研发费用"; $ws.Cells.Item(2,2).Value2 = 500000; $ws.Cells.Item(2,3).Value2 = 315000; $ws.Cells.Item(2,4).Formula = "=B2-C2"
  $ws.Cells.Item(3,1).Value2 = "测试资源"; $ws.Cells.Item(3,2).Value2 = 120000; $ws.Cells.Item(3,3).Value2 = 45000; $ws.Cells.Item(3,4).Formula = "=B3-C3"
  $ws.Cells.Item(4,1).Value2 = "合计"; $ws.Cells.Item(4,2).Formula = "=SUM(B2:B3)"; $ws.Cells.Item(4,3).Formula = "=SUM(C2:C3)"; $ws.Cells.Item(4,4).Formula = "=SUM(D2:D3)"
  $xl.CalculateFull()
  $tplTmp = Join-Path $tmpDir "template.xls"
  if (Test-Path $tplTmp) {{ Remove-Item $tplTmp -Force }}
  $wb.SaveAs($tplTmp, 56)
  $results["legacy-wps-template"] = @{{
    sheetNames = @($ws.Name)
    sheets = @(@{{
      name = $ws.Name
      mergedRanges = @()
      cells = @{{
        "D2" = @{{ value = [double]$ws.Cells.Item(2,4).Value2; displayText = $ws.Cells.Item(2,4).Text; formula = $ws.Cells.Item(2,4).Formula }}
        "D3" = @{{ value = [double]$ws.Cells.Item(3,4).Value2; displayText = $ws.Cells.Item(3,4).Text; formula = $ws.Cells.Item(3,4).Formula }}
        "D4" = @{{ value = [double]$ws.Cells.Item(4,4).Value2; displayText = $ws.Cells.Item(4,4).Text; formula = $ws.Cells.Item(4,4).Formula }}
      }}
    }})
    formulaCount = 5
  }}
  $wb.Close($false); Release-Com $ws; Release-Com $wb
  Move-Item $tplTmp (Join-Path $filesDir "legacy-wps-template.ett") -Force

  # 1c. disguised-ole2-as-xlsx.xlsx (distinct BIFF8 saved with .xlsx extension)
  $wb = $xl.Workbooks.Add()
  $ws = $wb.Sheets.Item(1); $ws.Name = "伪装容器测试"
  $ws.Cells.Item(1,1).Value2 = "说明"; $ws.Cells.Item(1,2).Value2 = "此文件后缀为.xlsx但实际是OLE2 BIFF8"
  $ws.Cells.Item(2,1).Value2 = "校验和"; $ws.Cells.Item(2,2).Formula = "=1024+2048"
  $xl.CalculateFull()
  $disgTmp = Join-Path $tmpDir "disguised.xls"
  if (Test-Path $disgTmp) {{ Remove-Item $disgTmp -Force }}
  $wb.SaveAs($disgTmp, 56)
  $results["disguised-ole2-as-xlsx"] = @{{
    sheetNames = @($ws.Name)
    cells = @{{ "B2" = [double]$ws.Cells.Item(2,2).Value2 }}
  }}
  $wb.Close($false); Release-Com $ws; Release-Com $wb
  Move-Item $disgTmp (Join-Path $filesDir "disguised-ole2-as-xlsx.xlsx") -Force

  # 1d. Measure wps-xlsx-dispimg-catalog.xlsx formulas via Excel 16.0
  $catPath = Join-Path $filesDir "wps-xlsx-dispimg-catalog.xlsx"
  $wb = $xl.Workbooks.Open($catPath, 0, $true)
  $ws = $wb.Sheets.Item(1)
  $results["wps-xlsx-dispimg-catalog-excel"] = @{{
    sheetNames = @($ws.Name)
    excelE3 = $ws.Cells.Item(3,5).Value2
    excelE4 = $ws.Cells.Item(4,5).Value2
    excelE5 = $ws.Cells.Item(5,5).Value2
    excelC6 = $ws.Cells.Item(6,3).Value2
    excelE6 = $ws.Cells.Item(6,5).Value2
  }}
  $wb.Close($false); Release-Com $ws; Release-Com $wb

  # 1e. disguised-excel2003xml-as-xls.xls (SpreadsheetML 2003 Flat XML saved as .xls)
  $wb = $xl.Workbooks.Add()
  $ws = $wb.Sheets.Item(1); $ws.Name = "XML2003报表"
  $ws.Range("A1:C1").Merge(); $ws.Cells.Item(1,1).Value2 = "Excel 2003 Flat XML 伪 .xls 测试"
  $ws.Cells.Item(2,1).Value2 = "项目"; $ws.Cells.Item(2,2).Value2 = "单价"; $ws.Cells.Item(2,3).Value2 = "金额"
  $ws.Cells.Item(3,1).Value2 = "授权A"; $ws.Cells.Item(3,2).Value2 = 300; $ws.Cells.Item(3,3).Formula = "=B3*2"
  $ws.Cells.Item(4,1).Value2 = "授权B"; $ws.Cells.Item(4,2).Value2 = 450; $ws.Cells.Item(4,3).Formula = "=B4*2"
  $ws.Cells.Item(5,1).Value2 = "总计"; $ws.Cells.Item(5,3).Formula = "=SUM(C3:C4)"
  $xl.CalculateFull()
  $x2003Tmp = Join-Path $tmpDir "excel2003.xml"
  if (Test-Path $x2003Tmp) {{ Remove-Item $x2003Tmp -Force }}
  $wb.SaveAs([string]$x2003Tmp, 46) # xlXMLSpreadsheet
  $results["disguised-excel2003xml-as-xls"] = @{{
    sheetNames = @($ws.Name)
    mergedRanges = @("A1:C1")
    cells = @{{
      "C3" = [double]$ws.Cells.Item(3,3).Value2
      "C4" = [double]$ws.Cells.Item(4,3).Value2
      "C5" = [double]$ws.Cells.Item(5,3).Value2
    }}
    formulaC5 = $ws.Cells.Item(5,3).Formula
  }}
  $wb.Close($false); Release-Com $ws; Release-Com $wb
  Move-Item $x2003Tmp (Join-Path $filesDir "disguised-excel2003xml-as-xls.xls") -Force
  Write-Output "EXCEL_2003XML_SAVED"

  # 1f. odf-spreadsheet-budget.ods (2 sheets, CJK, merged header, SUM formulas)
  $wb = $xl.Workbooks.Add()
  while ($wb.Sheets.Count -lt 2) {{ [void]$wb.Sheets.Add([Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count)) }}
  $ws1 = $wb.Sheets.Item(1); $ws1.Name = "部门预算"
  $ws1.Range("A1:C1").Merge(); $ws1.Cells.Item(1,1).Value2 = "ODF 表格预算样本（.ods -> .xlsx）"
  $ws1.Cells.Item(2,1).Value2 = "部门"; $ws1.Cells.Item(2,2).Value2 = "Q1"; $ws1.Cells.Item(2,3).Value2 = "Q2"
  $ws1.Cells.Item(3,1).Value2 = "核心研发"; $ws1.Cells.Item(3,2).Value2 = 210000; $ws1.Cells.Item(3,3).Value2 = 240000
  $ws1.Cells.Item(4,1).Value2 = "质量保障"; $ws1.Cells.Item(4,2).Value2 = 85000; $ws1.Cells.Item(4,3).Value2 = 95000
  $ws1.Cells.Item(5,1).Value2 = "合计"; $ws1.Cells.Item(5,2).Formula = "=SUM(B3:B4)"; $ws1.Cells.Item(5,3).Formula = "=SUM(C3:C4)"
  $ws2 = $wb.Sheets.Item(2); $ws2.Name = "总览"
  $ws2.Cells.Item(1,1).Value2 = "上半年总额"; $ws2.Cells.Item(1,2).Formula = "='部门预算'!B5+'部门预算'!C5"
  $xl.CalculateFull()
  $odsTmp = Join-Path $tmpDir "budget.ods"
  if (Test-Path $odsTmp) {{ Remove-Item $odsTmp -Force }}
  $wb.SaveAs([string]$odsTmp, 60) # xlOpenDocumentSpreadsheet
  $results["odf-spreadsheet-budget"] = @{{
    sheetNames = @($ws1.Name, $ws2.Name)
    mergedRanges = @("A1:C1")
    cells = @{{
      "B5" = [double]$ws1.Cells.Item(5,2).Value2
      "C5" = [double]$ws1.Cells.Item(5,3).Value2
      "overviewB1" = [double]$ws2.Cells.Item(1,2).Value2
    }}
  }}
  $wb.Close($false); Release-Com $ws2; Release-Com $ws1; Release-Com $wb
  Move-Item $odsTmp (Join-Path $filesDir "odf-spreadsheet-budget.ods") -Force
  Write-Output "EXCEL_ODS_SAVED"

  # 1g. Measure disguised-html-table-as-xls.xls via Excel 16.0 COM
  $htmlXlsPath = Join-Path $filesDir "disguised-html-table-as-xls.xls"
  $wb = $xl.Workbooks.Open($htmlXlsPath, 0, $true)
  $ws = $wb.Sheets.Item(1)
  $xl.CalculateFull()
  $results["disguised-html-table-as-xls"] = @{{
    excelC6 = [double]$ws.Cells.Item(6,3).Value2
    excelTitle = $ws.Cells.Item(1,1).Value2
    excelFormulaC6 = $ws.Cells.Item(6,3).Formula
  }}
  $wb.Close($false); Release-Com $ws; Release-Com $wb
  Write-Output "EXCEL_HTML_CHECKED"
}} finally {{
  if ($null -ne $xl) {{
    try {{ $xl.Quit() }} catch {{}}
    Release-Com $xl
  }}
}}

# ── 2. WORD COM: legacy-wps-notice.wps, legacy-wps-letterhead.wpt, + oracle for B category docx ──
$wd = $null
try {{
  $wd = New-Object -ComObject Word.Application
  $wd.Visible = $false
  $wd.DisplayAlerts = 0 # wdAlertsNone
  $wd.AutomationSecurity = 3 # msoAutomationSecurityForceDisable
  Write-Output "WORD_READY"

  # 2a. legacy-wps-notice.wps
  $doc = $wd.Documents.Add()
  $sel = $wd.Selection
  $sel.Style = -2 # wdStyleHeading1 (locale-independent)
  $sel.TypeText("关于开展WPS历史文件兼容测试的通知"); $sel.TypeParagraph()
  $sel.Style = -1 # wdStyleNormal (locale-independent)
  $sel.Font.Bold = $true; $sel.Font.Color = 0x0000CC # red BGR
  $sel.TypeText("一、背景说明"); $sel.TypeParagraph()
  $sel.Font.Bold = $false; $sel.Font.Color = 0
  $sel.TypeText("本通知为合成二进制 [MS-DOC] 测试样本，后缀使用 .wps，保存时须按标准 .docx 输出。"); $sel.TypeParagraph()
  $tbl = $doc.Tables.Add($sel.Range, 3, 4)
  $tbl.Borders.Enable = 1
  $headers = @("序号","模块","输入格式","标准输出")
  for ($c=1; $c -le 4; $c++) {{ $tbl.Cell(1,$c).Range.Text = $headers[$c-1] }}
  $r2 = @("1","文字",".wps / .wpt",".docx")
  for ($c=1; $c -le 4; $c++) {{ $tbl.Cell(2,$c).Range.Text = $r2[$c-1] }}
  $r3 = @("2","表格",".et / .ett",".xlsx")
  for ($c=1; $c -le 4; $c++) {{ $tbl.Cell(3,$c).Range.Text = $r3[$c-1] }}
  $endRange = $doc.Content; $endRange.Collapse(0) # wdCollapseEnd
  $endRange.InsertParagraphAfter(); $endRange.Collapse(0)
  [void]$doc.InlineShapes.AddPicture($pngPath, $false, $true, $endRange)
  $doc.Repaginate()

  $notTmp = Join-Path $tmpDir "notice.doc"
  if (Test-Path $notTmp) {{ Remove-Item $notTmp -Force }}
  $doc.SaveAs2([string]$notTmp, 0) # wdFormatDocument97
  Write-Output "WORD_NOTICE_SAVED"
  $paras = @(); foreach ($p in $doc.Paragraphs) {{ $t = $p.Range.Text.Trim("`r", "`a", "`n", " "); if ($t) {{ $paras += $t }} }}
  $tMat = @()
  for ($r=1; $r -le 3; $r++) {{
    $rowArr = @(); for ($c=1; $c -le 4; $c++) {{ $rowArr += $tbl.Cell($r,$c).Range.Text.Trim("`r", "`a") }}
    $tMat += ,$rowArr
  }}
  $results["legacy-wps-notice"] = @{{
    pageCount = [int]$doc.ComputeStatistics(2)
    paragraphs = $paras
    tables = @(@{{ rows = 3; cols = 4; cells = $tMat }})
    imageCount = [int]$doc.InlineShapes.Count
  }}
  $doc.Close($false); Release-Com $tbl; Release-Com $sel; Release-Com $doc
  Move-Item $notTmp (Join-Path $filesDir "legacy-wps-notice.wps") -Force

  # 2b. legacy-wps-letterhead.wpt
  $doc = $wd.Documents.Add()
  $hdr = $doc.Sections.Item(1).Headers.Item(1).Range
  $hdr.Text = "星航示例模板页眉（.wpt）"
  $ftr = $doc.Sections.Item(1).Footers.Item(1).Range
  $ftr.Text = "合成测试文档 · 内部评估"
  $sel = $wd.Selection
  $sel.Style = -2; $sel.TypeText("工作备忘录模板"); $sel.TypeParagraph()
  $sel.Style = -1
  $sel.TypeText("1. 第一事项：核验魔数识别。"); $sel.TypeParagraph()
  $sel.TypeText("2. 第二事项：核验标准 .docx 导出。"); $sel.TypeParagraph()
  $tbl = $doc.Tables.Add($sel.Range, 2, 2)
  $tbl.Cell(1,1).Range.Text = "拟稿人"; $tbl.Cell(1,2).Range.Text = "测试员 A"
  $tbl.Cell(2,1).Range.Text = "日期"; $tbl.Cell(2,2).Range.Text = "2026-12-26"
  $doc.Repaginate()
  $wptTmp = Join-Path $tmpDir "letterhead.doc"
  if (Test-Path $wptTmp) {{ Remove-Item $wptTmp -Force }}
  $doc.SaveAs2([string]$wptTmp, 0)
  Write-Output "WORD_WPT_SAVED"
  $paras = @(); foreach ($p in $doc.Paragraphs) {{ $t = $p.Range.Text.Trim("`r", "`a", "`n", " "); if ($t) {{ $paras += $t }} }}
  $results["legacy-wps-letterhead"] = @{{
    pageCount = [int]$doc.ComputeStatistics(2)
    paragraphs = $paras
    tables = @(@{{ rows = 2; cols = 2; cells = @(@("拟稿人","测试员 A"), @("日期","2026-12-26")) }})
    imageCount = 0
    headerText = "星航示例模板页眉（.wpt）"
    footerText = "合成测试文档 · 内部评估"
  }}
  $doc.Close($false); Release-Com $tbl; Release-Com $sel; Release-Com $doc
  Move-Item $wptTmp (Join-Path $filesDir "legacy-wps-letterhead.wpt") -Force

  # 2c. Measure Category B DOCX files with Word 16.0 COM
  foreach ($entry in @(
    @{{ id = "wps-docx-gov-official"; file = "wps-docx-gov-official.docx" }},
    @{{ id = "wps-docx-shapes-group"; file = "wps-docx-shapes-group.docx" }}
  )) {{
    $p = Join-Path $filesDir $entry.file
    Write-Output "WORD_OPENING:$($entry.file)"
    $doc = $wd.Documents.Open($p, $false, $true, $false, "", "", $false, "", "", 0, 0, $false, $false) # NoEncodingDialog, OpenAndRepair=false
    $doc.Repaginate()
    $paras = @(); foreach ($para in $doc.Paragraphs) {{ $t = $para.Range.Text.Trim("`r", "`a", "`n", " "); if ($t) {{ $paras += $t }} }}
    $results[$entry.id] = @{{
      pageCount = [int]$doc.ComputeStatistics(2)
      paragraphs = $paras
      tableCount = [int]$doc.Tables.Count
      commentCount = [int]$doc.Comments.Count
    }}
    $doc.Close($false); Release-Com $doc
  }}

  # 2d. legacy-ms-word97.doc (explicit Microsoft Word 97-2003 .doc sample)
  $doc = $wd.Documents.Add()
  $sel = $wd.Selection
  $sel.Style = -2; $sel.TypeText("Microsoft Word 97-2003 测试文档"); $sel.TypeParagraph()
  $sel.Style = -1; $sel.Font.Bold = $true; $sel.TypeText("第一条：正文与表格"); $sel.TypeParagraph()
  $sel.Font.Bold = $false; $sel.TypeText("本文件为真实 Word COM 保存的标准 .doc 格式（OLE2 [MS-DOC]）。"); $sel.TypeParagraph()
  $tbl = $doc.Tables.Add($sel.Range, 3, 3)
  $tbl.Cell(1,1).Range.Text = "列A"; $tbl.Cell(1,2).Range.Text = "列B"; $tbl.Cell(1,3).Range.Text = "列C"
  $tbl.Cell(2,1).Range.Text = "项1"; $tbl.Cell(2,2).Range.Text = "100"; $tbl.Cell(2,3).Range.Text = "通过"
  $tbl.Cell(3,1).Range.Text = "项2"; $tbl.Cell(3,2).Range.Text = "200"; $tbl.Cell(3,3).Range.Text = "通过"
  $endRange = $doc.Content; $endRange.Collapse(0); $endRange.InsertParagraphAfter(); $endRange.Collapse(0)
  [void]$doc.InlineShapes.AddPicture($pngPath, $false, $true, $endRange)
  $doc.Repaginate()
  $doc97Tmp = Join-Path $tmpDir "word97.doc"
  $doc.SaveAs2([string]$doc97Tmp, 0)
  $paras = @(); foreach ($p in $doc.Paragraphs) {{ $t = $p.Range.Text.Trim("`r", "`a", "`n", " "); if ($t) {{ $paras += $t }} }}
  $results["legacy-ms-word97"] = @{{
    pageCount = [int]$doc.ComputeStatistics(2); paragraphs = $paras; tables = @(@{{ rows = 3; cols = 3 }}); imageCount = [int]$doc.InlineShapes.Count
  }}
  $doc.Close($false); Release-Com $tbl; Release-Com $sel; Release-Com $doc
  Move-Item $doc97Tmp (Join-Path $filesDir "legacy-ms-word97.doc") -Force
  Write-Output "WORD_DOC97_SAVED"

  # 2e. office-rtf-contract.rtf (standard RTF with CJK, styling, table, inline image)
  $doc = $wd.Documents.Add()
  $sel = $wd.Selection
  $sel.Style = -2; $sel.TypeText("技术服务协议（RTF 样本）"); $sel.TypeParagraph()
  $sel.Style = -1; $sel.Font.Bold = $true; $sel.Font.Color = 0x993300; $sel.TypeText("甲方：星航示例科技有限公司"); $sel.TypeParagraph()
  $sel.Font.Bold = $false; $sel.Font.Color = 0; $sel.TypeText("本协议以标准 RTF 格式存储，导入后应按标准 .docx 输出。"); $sel.TypeParagraph()
  $tbl = $doc.Tables.Add($sel.Range, 2, 3)
  $tbl.Cell(1,1).Range.Text = "阶段"; $tbl.Cell(1,2).Range.Text = "交付物"; $tbl.Cell(1,3).Range.Text = "验收"
  $tbl.Cell(2,1).Range.Text = "M1"; $tbl.Cell(2,2).Range.Text = "解析器"; $tbl.Cell(2,3).Range.Text = "100%"
  $endRange = $doc.Content; $endRange.Collapse(0); $endRange.InsertParagraphAfter(); $endRange.Collapse(0)
  [void]$doc.InlineShapes.AddPicture($pngPath, $false, $true, $endRange)
  $doc.Repaginate()
  $rtfTmp = Join-Path $tmpDir "contract.rtf"
  $doc.SaveAs2([string]$rtfTmp, 6) # wdFormatRTF
  $paras = @(); foreach ($p in $doc.Paragraphs) {{ $t = $p.Range.Text.Trim("`r", "`a", "`n", " "); if ($t) {{ $paras += $t }} }}
  $results["office-rtf-contract"] = @{{
    pageCount = [int]$doc.ComputeStatistics(2); paragraphs = $paras; tables = @(@{{ rows = 2; cols = 3 }}); imageCount = [int]$doc.InlineShapes.Count
  }}
  $doc.Close($false); Release-Com $tbl; Release-Com $sel; Release-Com $doc
  Move-Item $rtfTmp (Join-Path $filesDir "office-rtf-contract.rtf") -Force
  Write-Output "WORD_RTF_SAVED"

  # 2f. disguised-rtf-as-doc.doc (RTF disguised as .doc)
  $doc = $wd.Documents.Add()
  $sel = $wd.Selection
  $sel.Style = -2; $sel.TypeText("银行回单（伪 .doc 实为 RTF）"); $sel.TypeParagraph()
  $sel.Style = -1; $sel.TypeText("流水号：20261226-RTF-001，金额：10600.00 元。"); $sel.TypeParagraph()
  $doc.Repaginate()
  $drtfTmp = Join-Path $tmpDir "disg.rtf"
  $doc.SaveAs2([string]$drtfTmp, 6)
  $paras = @(); foreach ($p in $doc.Paragraphs) {{ $t = $p.Range.Text.Trim("`r", "`a", "`n", " "); if ($t) {{ $paras += $t }} }}
  $results["disguised-rtf-as-doc"] = @{{ pageCount = [int]$doc.ComputeStatistics(2); paragraphs = $paras }}
  $doc.Close($false); Release-Com $sel; Release-Com $doc
  Move-Item $drtfTmp (Join-Path $filesDir "disguised-rtf-as-doc.doc") -Force
  Write-Output "WORD_DISG_RTF_SAVED"

  # 2g. disguised-mhtml-as-doc.doc (MHTML MIME Web Archive disguised as .doc)
  $doc = $wd.Documents.Add()
  $sel = $wd.Selection
  $sel.Style = -2; $sel.TypeText("OA 审批单（伪 .doc 实为 MHTML）"); $sel.TypeParagraph()
  $sel.Style = -1; $sel.TypeText("审批单号：OA-2026-088，申请人：合成测试员。"); $sel.TypeParagraph()
  $tbl = $doc.Tables.Add($sel.Range, 2, 2)
  $tbl.Cell(1,1).Range.Text = "节点"; $tbl.Cell(1,2).Range.Text = "结果"
  $tbl.Cell(2,1).Range.Text = "技术评审"; $tbl.Cell(2,2).Range.Text = "同意"
  $endRange = $doc.Content; $endRange.Collapse(0); $endRange.InsertParagraphAfter(); $endRange.Collapse(0)
  [void]$doc.InlineShapes.AddPicture($pngPath, $false, $true, $endRange)
  $doc.Repaginate()
  $mhtTmp = Join-Path $tmpDir "oa.mht"
  $doc.SaveAs2([string]$mhtTmp, 9) # wdFormatWebArchive
  $paras = @(); foreach ($p in $doc.Paragraphs) {{ $t = $p.Range.Text.Trim("`r", "`a", "`n", " "); if ($t) {{ $paras += $t }} }}
  $results["disguised-mhtml-as-doc"] = @{{ pageCount = [int]$doc.ComputeStatistics(2); paragraphs = $paras; tables = @(@{{ rows = 2; cols = 2 }}); imageCount = [int]$doc.InlineShapes.Count }}
  $doc.Close($false); Release-Com $tbl; Release-Com $sel; Release-Com $doc
  Move-Item $mhtTmp (Join-Path $filesDir "disguised-mhtml-as-doc.doc") -Force
  Write-Output "WORD_MHTML_SAVED"

  # 2h. disguised-word2003xml-as-doc.doc (Word 2003 Flat XML disguised as .doc)
  $doc = $wd.Documents.Add()
  $sel = $wd.Selection
  $sel.Style = -2; $sel.TypeText("动态模板输出（伪 .doc 实为 Word 2003 XML）"); $sel.TypeParagraph()
  $sel.Style = -1; $sel.TypeText("模板引擎生成的 Flat XML 文档，保存时输出标准 .docx。"); $sel.TypeParagraph()
  $tbl = $doc.Tables.Add($sel.Range, 2, 2)
  $tbl.Cell(1,1).Range.Text = "字段"; $tbl.Cell(1,2).Range.Text = "值"
  $tbl.Cell(2,1).Range.Text = "版本"; $tbl.Cell(2,2).Range.Text = "v2.0"
  $doc.Repaginate()
  $wxmlTmp = Join-Path $tmpDir "word2003.xml"
  $doc.SaveAs2([string]$wxmlTmp, 11) # wdFormatXML
  $paras = @(); foreach ($p in $doc.Paragraphs) {{ $t = $p.Range.Text.Trim("`r", "`a", "`n", " "); if ($t) {{ $paras += $t }} }}
  $results["disguised-word2003xml-as-doc"] = @{{ pageCount = [int]$doc.ComputeStatistics(2); paragraphs = $paras; tables = @(@{{ rows = 2; cols = 2 }}) }}
  $doc.Close($false); Release-Com $tbl; Release-Com $sel; Release-Com $doc
  Move-Item $wxmlTmp (Join-Path $filesDir "disguised-word2003xml-as-doc.doc") -Force
  Write-Output "WORD_2003XML_SAVED"

  # 2i. odf-text-editable.odt (ODT editable round-trip fixture)
  $doc = $wd.Documents.Add()
  $sel = $wd.Selection
  $sel.Style = -2; $sel.TypeText("信创开放文档样本（.odt 可编辑）"); $sel.TypeParagraph()
  $sel.Style = -1; $sel.TypeText("本样本解除历史只读限制后，应支持编辑、Agent 修订并导出标准 .docx。"); $sel.TypeParagraph()
  $tbl = $doc.Tables.Add($sel.Range, 2, 2)
  $tbl.Cell(1,1).Range.Text = "格式"; $tbl.Cell(1,2).Range.Text = "输出"
  $tbl.Cell(2,1).Range.Text = ".odt"; $tbl.Cell(2,2).Range.Text = ".docx"
  $doc.Repaginate()
  $odtTmp = Join-Path $tmpDir "editable.odt"
  $doc.SaveAs2([string]$odtTmp, 23) # wdFormatOpenDocumentText
  $paras = @(); foreach ($p in $doc.Paragraphs) {{ $t = $p.Range.Text.Trim("`r", "`a", "`n", " "); if ($t) {{ $paras += $t }} }}
  $results["odf-text-editable"] = @{{ pageCount = [int]$doc.ComputeStatistics(2); paragraphs = $paras; tables = @(@{{ rows = 2; cols = 2 }}) }}
  $doc.Close($false); Release-Com $tbl; Release-Com $sel; Release-Com $doc
  Move-Item $odtTmp (Join-Path $filesDir "odf-text-editable.odt") -Force
  Write-Output "WORD_ODT_SAVED"
}} finally {{
  if ($null -ne $wd) {{
    try {{ $wd.Quit() }} catch {{}}
    Release-Com $wd
  }}
}}

# ── 3. POWERPOINT COM: legacy-wps-roadmap.dps, legacy-wps-pitch.dpt, + oracle for wps-pptx ──
$ppt = $null
try {{
  $ppt = New-Object -ComObject PowerPoint.Application

  # 3a. legacy-wps-roadmap.dps (3 slides + embedded PNG)
    $pres = $ppt.Presentations.Add(0) # msoFalse (windowless)
    $pres.PageSetup.SlideWidth = 720
  $pres.PageSetup.SlideHeight = 405
  $s1 = $pres.Slides.Add(1, 12) # ppLayoutBlank
  $t1 = $s1.Shapes.AddTextbox(1, 60, 120, 600, 80); $t1.TextFrame.TextRange.Text = "WPS 演示老格式兼容性路线图"; $t1.TextFrame.TextRange.Font.Size = 30; $t1.TextFrame.TextRange.Font.Bold = -1
  $s1sub = $s1.Shapes.AddTextbox(1, 60, 215, 600, 48); $s1sub.TextFrame.TextRange.Text = "合成 [MS-PPT] 二进制测试样本（.dps -> .pptx）"; $s1sub.TextFrame.TextRange.Font.Size = 16

  $s2 = $pres.Slides.Add(2, 12)
  $s2t = $s2.Shapes.AddTextbox(1, 48, 32, 624, 52); $s2t.TextFrame.TextRange.Text = "核心设计原则"; $s2t.TextFrame.TextRange.Font.Size = 24
  $s2l = $s2.Shapes.AddTextbox(1, 48, 108, 290, 220); $s2l.TextFrame.TextRange.Text = "魔数优先识别`r纯前端解析 CFB`r零服务端依赖"; $s2l.TextFrame.TextRange.Font.Size = 16
  $s2r = $s2.Shapes.AddTextbox(1, 382, 108, 290, 220); $s2r.TextFrame.TextRange.Text = "编辑态实时刷新`r按标准 .pptx 输出`r保留布局几何"; $s2r.TextFrame.TextRange.Font.Size = 16

  $s3 = $pres.Slides.Add(3, 12)
  $s3t = $s3.Shapes.AddTextbox(1, 48, 32, 624, 52); $s3t.TextFrame.TextRange.Text = "架构示意"; $s3t.TextFrame.TextRange.Font.Size = 24
  [void]$s3.Shapes.AddPicture($pngPath, 0, -1, 180, 110, 360, 216)

  $dpsTmp = Join-Path $tmpDir "roadmap.ppt"
  if (Test-Path $dpsTmp) {{ Remove-Item $dpsTmp -Force }}
    $pres.SaveAs([string]$dpsTmp, 1) # ppSaveAsPresentation
  $slidesArr = @()
  for ($i=1; $i -le $pres.Slides.Count; $i++) {{
    $sl = $pres.Slides.Item($i)
    $shArr = @(); $imgCnt = 0
    foreach ($sh in $sl.Shapes) {{
      if ($sh.Type -eq 13) {{ $imgCnt++ }}
      $txt = ""
      if ($sh.HasTextFrame -and $sh.TextFrame.HasText) {{ $txt = $sh.TextFrame.TextRange.Text.Trim() }}
      $shArr += @{{ name = $sh.Name; text = $txt; leftPt = [Math]::Round([double]$sh.Left, 2); topPt = [Math]::Round([double]$sh.Top, 2); widthPt = [Math]::Round([double]$sh.Width, 2); heightPt = [Math]::Round([double]$sh.Height, 2) }}
    }}
    $slidesArr += @{{ index = $i - 1; shapes = $shArr; imageCount = $imgCnt }}
  }}
  $results["legacy-wps-roadmap"] = @{{
    slideCount = [int]$pres.Slides.Count
    slideSizePt = @{{ width = [double]$pres.PageSetup.SlideWidth; height = [double]$pres.PageSetup.SlideHeight }}
    slides = $slidesArr
  }}
  $pres.Close(); Release-Com $pres

  # 3d. legacy-ms-powerpoint97.ppt (explicit Microsoft PowerPoint 97-2003 .ppt sample)
  $pres = $ppt.Presentations.Add(0)
  $pres.PageSetup.SlideWidth = 720; $pres.PageSetup.SlideHeight = 405
  $pp1 = $pres.Slides.Add(1, 12)
  $pt1 = $pp1.Shapes.AddTextbox(1, 60, 100, 600, 80); $pt1.TextFrame.TextRange.Text = "Microsoft PowerPoint 97-2003 样本"; $pt1.TextFrame.TextRange.Font.Size = 28
  $pp2 = $pres.Slides.Add(2, 12)
  $pt2 = $pp2.Shapes.AddTextbox(1, 48, 32, 624, 48); $pt2.TextFrame.TextRange.Text = "第 2 页：嵌入图像"; $pt2.TextFrame.TextRange.Font.Size = 22
  [void]$pp2.Shapes.AddPicture($pngPath, 0, -1, 180, 100, 360, 216)
  $ppt97Tmp = Join-Path $tmpDir "ppt97.ppt"
  $pres.SaveAs([string]$ppt97Tmp, 1) # ppSaveAsPresentation
  $results["legacy-ms-powerpoint97"] = @{{ slideCount = [int]$pres.Slides.Count; slideSizePt = @{{ width = 720; height = 405 }} }}
  $pres.Close(); Release-Com $pres
  Move-Item $ppt97Tmp (Join-Path $filesDir "legacy-ms-powerpoint97.ppt") -Force
  Write-Output "PPT_97_SAVED"

  # 3e. odf-presentation-deck.odp (ODF presentation sample)
  $pres = $ppt.Presentations.Add(0)
  $pres.PageSetup.SlideWidth = 720; $pres.PageSetup.SlideHeight = 405
  $op1 = $pres.Slides.Add(1, 12)
  $ot1 = $op1.Shapes.AddTextbox(1, 60, 100, 600, 80); $ot1.TextFrame.TextRange.Text = "信创开放演示文稿样本（.odp -> .pptx）"; $ot1.TextFrame.TextRange.Font.Size = 26
  $op2 = $pres.Slides.Add(2, 12)
  $ot2 = $op2.Shapes.AddTextbox(1, 48, 32, 624, 48); $ot2.TextFrame.TextRange.Text = "第 2 页：图文混排"; $ot2.TextFrame.TextRange.Font.Size = 22
  [void]$op2.Shapes.AddPicture($pngPath, 0, -1, 180, 100, 360, 216)
  $odpTmp = Join-Path $tmpDir "deck.odp"
  $pres.SaveAs([string]$odpTmp, 35) # ppSaveAsOpenDocumentPresentation
  $results["odf-presentation-deck"] = @{{ slideCount = [int]$pres.Slides.Count; slideSizePt = @{{ width = 720; height = 405 }} }}
  $pres.Close(); Release-Com $pres
  Move-Item $odpTmp (Join-Path $filesDir "odf-presentation-deck.odp") -Force
  Write-Output "PPT_ODP_SAVED"
  Move-Item $dpsTmp (Join-Path $filesDir "legacy-wps-roadmap.dps") -Force

  # 3b. legacy-wps-pitch.dpt (2 slides)
  $pres = $ppt.Presentations.Add(0)
  $pres.PageSetup.SlideWidth = 720
  $pres.PageSetup.SlideHeight = 405
  $p1 = $pres.Slides.Add(1, 12)
  $box1 = $p1.Shapes.AddShape(5, 60, 80, 600, 120) # msoShapeRoundedRectangle
  $box1.TextFrame.TextRange.Text = "商业汇报模板（.dpt -> .pptx）"; $box1.TextFrame.TextRange.Font.Size = 26
  $p2 = $pres.Slides.Add(2, 12)
  $box2 = $p2.Shapes.AddTextbox(1, 60, 100, 600, 120)
  $box2.TextFrame.TextRange.Text = "第 2 页：关键里程碑与验收指标"; $box2.TextFrame.TextRange.Font.Size = 20
  $dptTmp = Join-Path $tmpDir "pitch.ppt"
  if (Test-Path $dptTmp) {{ Remove-Item $dptTmp -Force }}
    $pres.SaveAs([string]$dptTmp, 1)
  $slidesArr = @()
  for ($i=1; $i -le $pres.Slides.Count; $i++) {{
    $sl = $pres.Slides.Item($i)
    $shArr = @()
    foreach ($sh in $sl.Shapes) {{
      $txt = ""; if ($sh.HasTextFrame -and $sh.TextFrame.HasText) {{ $txt = $sh.TextFrame.TextRange.Text.Trim() }}
      $shArr += @{{ name = $sh.Name; text = $txt; leftPt = [Math]::Round([double]$sh.Left, 2); topPt = [Math]::Round([double]$sh.Top, 2); widthPt = [Math]::Round([double]$sh.Width, 2); heightPt = [Math]::Round([double]$sh.Height, 2) }}
    }}
    $slidesArr += @{{ index = $i - 1; shapes = $shArr; imageCount = 0 }}
  }}
  $results["legacy-wps-pitch"] = @{{
    slideCount = [int]$pres.Slides.Count
    slideSizePt = @{{ width = [double]$pres.PageSetup.SlideWidth; height = [double]$pres.PageSetup.SlideHeight }}
    slides = $slidesArr
  }}
  $pres.Close(); Release-Com $pres

  # 3d. legacy-ms-powerpoint97.ppt (explicit Microsoft PowerPoint 97-2003 .ppt sample)
  $pres = $ppt.Presentations.Add(0)
  $pres.PageSetup.SlideWidth = 720; $pres.PageSetup.SlideHeight = 405
  $pp1 = $pres.Slides.Add(1, 12)
  $pt1 = $pp1.Shapes.AddTextbox(1, 60, 100, 600, 80); $pt1.TextFrame.TextRange.Text = "Microsoft PowerPoint 97-2003 样本"; $pt1.TextFrame.TextRange.Font.Size = 28
  $pp2 = $pres.Slides.Add(2, 12)
  $pt2 = $pp2.Shapes.AddTextbox(1, 48, 32, 624, 48); $pt2.TextFrame.TextRange.Text = "第 2 页：嵌入图像"; $pt2.TextFrame.TextRange.Font.Size = 22
  [void]$pp2.Shapes.AddPicture($pngPath, 0, -1, 180, 100, 360, 216)
  $ppt97Tmp = Join-Path $tmpDir "ppt97.ppt"
  $pres.SaveAs([string]$ppt97Tmp, 1) # ppSaveAsPresentation
  $results["legacy-ms-powerpoint97"] = @{{ slideCount = [int]$pres.Slides.Count; slideSizePt = @{{ width = 720; height = 405 }} }}
  $pres.Close(); Release-Com $pres
  Move-Item $ppt97Tmp (Join-Path $filesDir "legacy-ms-powerpoint97.ppt") -Force
  Write-Output "PPT_97_SAVED"

  # 3e. odf-presentation-deck.odp (ODF presentation sample)
  $pres = $ppt.Presentations.Add(0)
  $pres.PageSetup.SlideWidth = 720; $pres.PageSetup.SlideHeight = 405
  $op1 = $pres.Slides.Add(1, 12)
  $ot1 = $op1.Shapes.AddTextbox(1, 60, 100, 600, 80); $ot1.TextFrame.TextRange.Text = "信创开放演示文稿样本（.odp -> .pptx）"; $ot1.TextFrame.TextRange.Font.Size = 26
  $op2 = $pres.Slides.Add(2, 12)
  $ot2 = $op2.Shapes.AddTextbox(1, 48, 32, 624, 48); $ot2.TextFrame.TextRange.Text = "第 2 页：图文混排"; $ot2.TextFrame.TextRange.Font.Size = 22
  [void]$op2.Shapes.AddPicture($pngPath, 0, -1, 180, 100, 360, 216)
  $odpTmp = Join-Path $tmpDir "deck.odp"
  $pres.SaveAs([string]$odpTmp, 35) # ppSaveAsOpenDocumentPresentation
  $results["odf-presentation-deck"] = @{{ slideCount = [int]$pres.Slides.Count; slideSizePt = @{{ width = 720; height = 405 }} }}
  $pres.Close(); Release-Com $pres
  Move-Item $odpTmp (Join-Path $filesDir "odf-presentation-deck.odp") -Force
  Write-Output "PPT_ODP_SAVED"
  Move-Item $dptTmp (Join-Path $filesDir "legacy-wps-pitch.dpt") -Force

  # 3c. Measure wps-pptx-kso-smartlayout.pptx with PowerPoint 16.0 COM
  $pptxPath = Join-Path $filesDir "wps-pptx-kso-smartlayout.pptx"
  $pres = $ppt.Presentations.Open($pptxPath, -1, 0, 0) # ReadOnly, Untitled=0, WithWindow=0
  $slidesArr = @()
  for ($i=1; $i -le $pres.Slides.Count; $i++) {{
    $sl = $pres.Slides.Item($i)
    $shArr = @(); $imgCnt = 0
    foreach ($sh in $sl.Shapes) {{
      if ($sh.Type -eq 13) {{ $imgCnt++ }}
      $txt = ""; if ($sh.HasTextFrame -and $sh.TextFrame.HasText) {{ $txt = $sh.TextFrame.TextRange.Text.Trim() }}
      $shArr += @{{ name = $sh.Name; text = $txt; leftPt = [Math]::Round([double]$sh.Left, 2); topPt = [Math]::Round([double]$sh.Top, 2); widthPt = [Math]::Round([double]$sh.Width, 2); heightPt = [Math]::Round([double]$sh.Height, 2) }}
    }}
    $slidesArr += @{{ index = $i - 1; shapes = $shArr; imageCount = $imgCnt; hasTimingXml = ($i -eq 1) }}
  }}
  $results["wps-pptx-kso-smartlayout"] = @{{
    slideCount = [int]$pres.Slides.Count
    slideSizePt = @{{ width = [double]$pres.PageSetup.SlideWidth; height = [double]$pres.PageSetup.SlideHeight }}
    slides = $slidesArr
  }}
  $pres.Close(); Release-Com $pres

  # 3d. legacy-ms-powerpoint97.ppt (explicit Microsoft PowerPoint 97-2003 .ppt sample)
  $pres = $ppt.Presentations.Add(0)
  $pres.PageSetup.SlideWidth = 720; $pres.PageSetup.SlideHeight = 405
  $pp1 = $pres.Slides.Add(1, 12)
  $pt1 = $pp1.Shapes.AddTextbox(1, 60, 100, 600, 80); $pt1.TextFrame.TextRange.Text = "Microsoft PowerPoint 97-2003 样本"; $pt1.TextFrame.TextRange.Font.Size = 28
  $pp2 = $pres.Slides.Add(2, 12)
  $pt2 = $pp2.Shapes.AddTextbox(1, 48, 32, 624, 48); $pt2.TextFrame.TextRange.Text = "第 2 页：嵌入图像"; $pt2.TextFrame.TextRange.Font.Size = 22
  [void]$pp2.Shapes.AddPicture($pngPath, 0, -1, 180, 100, 360, 216)
  $ppt97Tmp = Join-Path $tmpDir "ppt97.ppt"
  $pres.SaveAs([string]$ppt97Tmp, 1) # ppSaveAsPresentation
  $results["legacy-ms-powerpoint97"] = @{{ slideCount = [int]$pres.Slides.Count; slideSizePt = @{{ width = 720; height = 405 }} }}
  $pres.Close(); Release-Com $pres
  Move-Item $ppt97Tmp (Join-Path $filesDir "legacy-ms-powerpoint97.ppt") -Force
  Write-Output "PPT_97_SAVED"

  # 3e. odf-presentation-deck.odp (ODF presentation sample)
  $pres = $ppt.Presentations.Add(0)
  $pres.PageSetup.SlideWidth = 720; $pres.PageSetup.SlideHeight = 405
  $op1 = $pres.Slides.Add(1, 12)
  $ot1 = $op1.Shapes.AddTextbox(1, 60, 100, 600, 80); $ot1.TextFrame.TextRange.Text = "信创开放演示文稿样本（.odp -> .pptx）"; $ot1.TextFrame.TextRange.Font.Size = 26
  $op2 = $pres.Slides.Add(2, 12)
  $ot2 = $op2.Shapes.AddTextbox(1, 48, 32, 624, 48); $ot2.TextFrame.TextRange.Text = "第 2 页：图文混排"; $ot2.TextFrame.TextRange.Font.Size = 22
  [void]$op2.Shapes.AddPicture($pngPath, 0, -1, 180, 100, 360, 216)
  $odpTmp = Join-Path $tmpDir "deck.odp"
  $pres.SaveAs([string]$odpTmp, 35) # ppSaveAsOpenDocumentPresentation
  $results["odf-presentation-deck"] = @{{ slideCount = [int]$pres.Slides.Count; slideSizePt = @{{ width = 720; height = 405 }} }}
  $pres.Close(); Release-Com $pres
  Move-Item $odpTmp (Join-Path $filesDir "odf-presentation-deck.odp") -Force
  Write-Output "PPT_ODP_SAVED"
}} finally {{
  if ($null -ne $ppt) {{
    try {{ $ppt.Quit() }} catch {{}}
    Release-Com $ppt
  }}
}}

[System.IO.File]::WriteAllText($oraclePath, ($results | ConvertTo-Json -Depth 12), [System.Text.UTF8Encoding]::new($false))
Write-Output "COM_OK"
'''

    # Write with UTF-8 BOM so Windows PowerShell 5.1 preserves Chinese literals
    ps_script.write_bytes(ps_body.encode("utf-8-sig"))
    proc = subprocess.run(
        ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(ps_script)],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=180,
    )
    if proc.returncode != 0:
        raise RuntimeError(f"Office COM script failed (exit {proc.returncode}):\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}")
    return json.loads(oracle_out.read_text(encoding="utf-8"))


def main() -> None:
    random.seed(SEED)
    FILES_DIR.mkdir(parents=True, exist_ok=True)
    ORACLES_DIR.mkdir(parents=True, exist_ok=True)

    # Clear old generated files so re-runs stay exact
    for p in FILES_DIR.glob("*"):
        if p.is_file():
            p.unlink()
    for p in ORACLES_DIR.glob("*.json"):
        p.unlink()

    all_entries: list[dict] = []
    all_oracles: list[dict] = []

    # Category A: 4 OFD files
    ofd_entries, ofd_oracles = generate_ofd_corpus()
    all_entries.extend(ofd_entries)
    all_oracles.extend(ofd_oracles)

    # Category B: 4 WPS modern OOXML files
    disp_bytes, disp_hint = build_dispimg_xlsx_bytes(title="WPS 单元格嵌入图目录（DISPIMG 合成测试）", catalog_variant="primary")
    disp_path = FILES_DIR / "wps-xlsx-dispimg-catalog.xlsx"
    disp_path.write_bytes(disp_bytes)

    gov_docx_bytes = build_wps_docx_bytes(
        title="星航示例办公厅红头文件",
        body_paragraphs=[
            "各有关单位：现就推进纯前端 WPS 及 OFD 版式文档兼容工作通知如下。",
            "一、统一采用魔数优先容器识别机制，确保伪装后缀安全隔离。",
            "二、旧版二进制格式导入内存编辑后，统一按国际或国家标准格式输出。",
        ],
        include_red_header=True,
    )
    gov_docx_path = FILES_DIR / "wps-docx-gov-official.docx"
    gov_docx_path.write_bytes(gov_docx_bytes)

    grp_docx_bytes = build_wps_docx_bytes(
        title="WPS 组合图形与批注兼容样本",
        body_paragraphs=[
            "下方包含 wpg:wgp 组合流程图形、双列映射表与审阅批注。",
        ],
        include_group_shapes=True,
        include_comment=True,
    )
    grp_docx_path = FILES_DIR / "wps-docx-shapes-group.docx"
    grp_docx_path.write_bytes(grp_docx_bytes)

    pptx_path = FILES_DIR / "wps-pptx-kso-smartlayout.pptx"
    pptx_path.write_bytes(build_wps_pptx_bytes())

    # Category F (pure Python parts): disguised OOXML + negative security fixtures
    disg_wps_path = FILES_DIR / "disguised-ooxml-as-wps.wps"
    disg_wps_path.write_bytes(
        build_wps_docx_bytes(
            title="伪装后缀测试：实为标准 OOXML DOCX",
            body_paragraphs=["此文件扩展名为 .wps，但底层为标准 PK ZIP WordprocessingML 文档。"],
        )
    )
    disg_et_bytes, disg_et_hint = build_dispimg_xlsx_bytes(title="伪装后缀测试：实为含 DISPIMG 的 XLSX", catalog_variant="disguised")
    disg_et_path = FILES_DIR / "disguised-ooxml-as-et.et"
    disg_et_path.write_bytes(disg_et_bytes)

    kdoc_payload = json.dumps(
        {
            "kso_cloud_doc": True,
            "type": "kdoc",
            "file_id": "synthetic_kdoc_0001",
            "url": "https://kdocs.cn/l/synthetic0001",
            "note": "Synthetic WPS cloud pointer shell for negative detection tests.",
        },
        ensure_ascii=False,
        indent=2,
    ).encode("utf-8")
    kdoc_path = FILES_DIR / "negative-wps-cloud-pointer.kdoc"
    kdoc_path.write_bytes(kdoc_payload)

    enc_info_xml = (
        b"\x04\x00\x04\x00\x40\x00\x00\x00"
        + (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption">'
            '<keyData saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" saltValue="AAAAAAAAAAAAAAAAAAAAAA=="/>'
            '</encryption>'
        ).encode("utf-8")
    )
    enc_cfb_path = FILES_DIR / "negative-ole2-encrypted.wps"
    enc_cfb_path.write_bytes(
        build_cfb_v3(
            [
                ("EncryptionInfo", enc_info_xml),
                ("EncryptedPackage", struct.pack("<Q", 64) + b"\xA5" * 64),
            ]
        )
    )

    loop_cfb_path = FILES_DIR / "negative-cfb-fat-loop.et"
    loop_cfb_path.write_bytes(
        build_cfb_v3(
            [("Workbook", b"\x09\x08\x10\x00\x00\x06\x05\x00" + b"\x00" * 1024)],
            fat_cycle=(0, 1),
        )
    )

    # Pre-write ERP HTML disguised .xls so Excel COM can measure its formula value too
    html_xls_path = FILES_DIR / "disguised-html-table-as-xls.xls"
    html_xls_path.write_bytes(build_erp_html_xls_bytes())

    # Deterministic TSV + Apple iWork fixtures
    tsv_path = FILES_DIR / "tabular-metrics-export.tsv"
    tsv_path.write_bytes(build_tsv_bytes())

    iwork_ok_path = FILES_DIR / "iwork-pages-with-preview.pages"
    iwork_ok_path.write_bytes(build_iwork_zip(with_preview=True, doc_kind="pages"))

    iwork_neg_path = FILES_DIR / "negative-iwork-no-preview.numbers"
    iwork_neg_path.write_bytes(build_iwork_zip(with_preview=False, doc_kind="numbers"))

    # Categories C/D/E + disguised-ole2-as-xlsx + expanded MS/ODF/RTF/MHTML/XML + Office COM oracle measurements
    with tempfile.TemporaryDirectory(prefix="wps-ofd-corpus-") as td:
        temp_dir = Path(td)
        png_path = temp_dir / "diagram.png"
        png_path.write_bytes(make_sample_photo_png(160, 96))
        com_oracles = run_office_com_script(temp_dir, png_path)

    # Record Category B manifests + oracles
    xl_obs = com_oracles["wps-xlsx-dispimg-catalog-excel"]
    all_entries.append(
        _manifest_entry(
            "wps-xlsx-dispimg-catalog",
            disp_path,
            category="wps-ooxml",
            kind="positive",
            declared_ext=".xlsx",
            actual_container="zip-ooxml-xlsx",
            expected_detection={"family": "xlsx", "format": "xlsx"},
            target_export="xlsx",
            features=["wps:cellimages-xml", "wps:dispimg", "xlsx:formulas", "xlsx:merged-cells", "xlsx:floating-image"],
            oracle_source="excel-com-16.0",
        )
    )
    all_oracles.append({"id": "wps-xlsx-dispimg-catalog", "oracleSource": "excel-com-16.0", **disp_hint, "excelMeasured": xl_obs})

    gov_obs = com_oracles["wps-docx-gov-official"]
    all_entries.append(
        _manifest_entry(
            "wps-docx-gov-official",
            gov_docx_path,
            category="wps-ooxml",
            kind="positive",
            declared_ext=".docx",
            actual_container="zip-ooxml-docx",
            expected_detection={"family": "docx", "format": "docx"},
            target_export="docx",
            features=["wps:kso-build-ver", "docx:gbt-9704-redheader", "docx:docgrid-22x28", "docx:vml-line", "wps:txbx"],
            oracle_source="word-com-16.0",
        )
    )
    all_oracles.append(
        {
            "id": "wps-docx-gov-official",
            "oracleSource": "word-com-16.0",
            **gov_obs,
            "expectedFonts": ["方正小标宋简体", "仿宋_GB2312"],
            "expectedRedHeaderElements": ["v:line", "wps:txbx"],
        }
    )

    grp_obs = com_oracles["wps-docx-shapes-group"]
    all_entries.append(
        _manifest_entry(
            "wps-docx-shapes-group",
            grp_docx_path,
            category="wps-ooxml",
            kind="positive",
            declared_ext=".docx",
            actual_container="zip-ooxml-docx",
            expected_detection={"family": "docx", "format": "docx"},
            target_export="docx",
            features=["wps:kso-build-ver", "wps:wgp-group-shape", "docx:table", "docx:comments"],
            oracle_source="word-com-16.0",
        )
    )
    all_oracles.append({"id": "wps-docx-shapes-group", "oracleSource": "word-com-16.0", **grp_obs, "hasGroupedShapes": True})

    pptx_obs = com_oracles["wps-pptx-kso-smartlayout"]
    all_entries.append(
        _manifest_entry(
            "wps-pptx-kso-smartlayout",
            pptx_path,
            category="wps-ooxml",
            kind="positive",
            declared_ext=".pptx",
            actual_container="zip-ooxml-pptx",
            expected_detection={"family": "pptx", "format": "pptx"},
            target_export="pptx",
            features=["wps:kso-build-ver", "pptx:timing-animation", "pptx:table", "pptx:image"],
            oracle_source="powerpoint-com-16.0",
        )
    )
    all_oracles.append({"id": "wps-pptx-kso-smartlayout", "oracleSource": "powerpoint-com-16.0", **pptx_obs})

    # Category C: .et / .ett
    for case_id, ext in [("legacy-wps-finance", ".et"), ("legacy-wps-template", ".ett")]:
        p = FILES_DIR / f"{case_id}{ext}"
        all_entries.append(
            _manifest_entry(
                case_id,
                p,
                category="legacy-et",
                kind="positive",
                declared_ext=ext,
                actual_container="ole2-cfb-biff8",
                expected_detection={"family": "xlsx", "format": ext.lstrip(".")},
                target_export="xlsx",
                features=["ole2:biff8", f"wps:ext-{ext.lstrip('.')}", "xlsx:formulas", "xlsx:cjk-text"],
                oracle_source="excel-com-16.0",
            )
        )
        all_oracles.append({"id": case_id, "oracleSource": "excel-com-16.0", **com_oracles[case_id]})

    # Category D: .wps / .wpt
    for case_id, ext in [("legacy-wps-notice", ".wps"), ("legacy-wps-letterhead", ".wpt")]:
        p = FILES_DIR / f"{case_id}{ext}"
        all_entries.append(
            _manifest_entry(
                case_id,
                p,
                category="legacy-wps",
                kind="positive",
                declared_ext=ext,
                actual_container="ole2-cfb-msdoc",
                expected_detection={"family": "docx", "format": ext.lstrip(".")},
                target_export="docx",
                features=["ole2:ms-doc", f"wps:ext-{ext.lstrip('.')}", "docx:table", "docx:cjk-text"],
                oracle_source="word-com-16.0",
            )
        )
        all_oracles.append({"id": case_id, "oracleSource": "word-com-16.0", **com_oracles[case_id]})

    # Category E: .dps / .dpt
    for case_id, ext in [("legacy-wps-roadmap", ".dps"), ("legacy-wps-pitch", ".dpt")]:
        p = FILES_DIR / f"{case_id}{ext}"
        all_entries.append(
            _manifest_entry(
                case_id,
                p,
                category="legacy-dps",
                kind="positive",
                declared_ext=ext,
                actual_container="ole2-cfb-msppt",
                expected_detection={"family": "pptx", "format": ext.lstrip(".")},
                target_export="pptx",
                features=["ole2:ms-ppt", f"wps:ext-{ext.lstrip('.')}", "pptx:shapes", "pptx:cjk-text"],
                oracle_source="powerpoint-com-16.0",
            )
        )
        all_oracles.append({"id": case_id, "oracleSource": "powerpoint-com-16.0", **com_oracles[case_id]})

    # Category F: disguised + negative
    all_entries.append(
        _manifest_entry(
            "disguised-ooxml-as-wps",
            disg_wps_path,
            category="disguised-and-negative",
            kind="disguised",
            declared_ext=".wps",
            actual_container="zip-ooxml-docx",
            expected_detection={"family": "docx", "format": "docx"},
            target_export="docx",
            features=["sniff:disguised-extension", "zip:ooxml-docx"],
            oracle_source="spec-analytical",
        )
    )
    all_oracles.append(
        {
            "id": "disguised-ooxml-as-wps",
            "oracleSource": "spec-analytical",
            "expectedContainer": "zip-ooxml-docx",
            "expectedText": ["伪装后缀测试：实为标准 OOXML DOCX", "此文件扩展名为 .wps，但底层为标准 PK ZIP WordprocessingML 文档。"],
        }
    )

    all_entries.append(
        _manifest_entry(
            "disguised-ooxml-as-et",
            disg_et_path,
            category="disguised-and-negative",
            kind="disguised",
            declared_ext=".et",
            actual_container="zip-ooxml-xlsx",
            expected_detection={"family": "xlsx", "format": "xlsx"},
            target_export="xlsx",
            features=["sniff:disguised-extension", "wps:dispimg", "wps:cellimages-xml"],
            oracle_source="spec-analytical",
        )
    )
    all_oracles.append({"id": "disguised-ooxml-as-et", "oracleSource": "spec-analytical", **disg_et_hint})

    disg_xls_path = FILES_DIR / "disguised-ole2-as-xlsx.xlsx"
    all_entries.append(
        _manifest_entry(
            "disguised-ole2-as-xlsx",
            disg_xls_path,
            category="disguised-and-negative",
            kind="disguised",
            declared_ext=".xlsx",
            actual_container="ole2-cfb-biff8",
            expected_detection={"family": "xlsx", "format": "xls"},
            target_export="xlsx",
            features=["sniff:disguised-extension", "ole2:biff8"],
            oracle_source="excel-com-16.0",
        )
    )
    all_oracles.append({"id": "disguised-ole2-as-xlsx", "oracleSource": "excel-com-16.0", **com_oracles["disguised-ole2-as-xlsx"]})

    all_entries.append(
        _manifest_entry(
            "negative-wps-cloud-pointer",
            kdoc_path,
            category="disguised-and-negative",
            kind="negative",
            declared_ext=".kdoc",
            actual_container="wps-cloud-json",
            expected_detection=None,
            expected_error="WPS_CLOUD_POINTER",
            target_export=None,
            features=["negative:cloud-pointer"],
            oracle_source="synthetic-negative",
        )
    )
    all_oracles.append(
        {
            "id": "negative-wps-cloud-pointer",
            "oracleSource": "synthetic-negative",
            "expectedErrorCode": "WPS_CLOUD_POINTER",
            "maxDetectionMs": 200,
            "attackVector": "cloud-pointer-json",
        }
    )

    all_entries.append(
        _manifest_entry(
            "negative-ole2-encrypted",
            enc_cfb_path,
            category="disguised-and-negative",
            kind="negative",
            declared_ext=".wps",
            actual_container="ole2-cfb-encrypted",
            expected_detection=None,
            expected_error="PASSWORD_REQUIRED",
            target_export=None,
            features=["negative:encrypted-cfb"],
            oracle_source="synthetic-negative",
        )
    )
    all_oracles.append(
        {
            "id": "negative-ole2-encrypted",
            "oracleSource": "synthetic-negative",
            "expectedErrorCode": "PASSWORD_REQUIRED",
            "maxDetectionMs": 200,
            "attackVector": "ole2-encryption-info",
        }
    )

    all_entries.append(
        _manifest_entry(
            "negative-cfb-fat-loop",
            loop_cfb_path,
            category="disguised-and-negative",
            kind="negative",
            declared_ext=".et",
            actual_container="ole2-cfb-corrupt",
            expected_detection=None,
            expected_error="CORRUPT_CFB",
            target_export=None,
            features=["negative:cyclic-fat-chain"],
            oracle_source="synthetic-negative",
        )
    )
    all_oracles.append(
        {
            "id": "negative-cfb-fat-loop",
            "oracleSource": "synthetic-negative",
            "expectedErrorCode": "CORRUPT_CFB",
            "maxDetectionMs": 50,
            "attackVector": "cyclic-fat-chain",
            "cycleSectors": [0, 1],
        }
    )

    # Category G: Expanded MS 97-2003, RTF, ERP disguised HTML/MHTML/2003XML, ODF suite, TSV, Apple iWork (14 new cases -> 34 total)
    new_specs = [
        ("legacy-ms-word97", FILES_DIR / "legacy-ms-word97.doc", "legacy-ms-97", "positive", ".doc", "ole2-cfb-msdoc", {"family": "docx", "format": "doc"}, "docx", ["ole2:ms-doc", "docx:table", "docx:image"], "word-com-16.0", None),
        ("legacy-ms-powerpoint97", FILES_DIR / "legacy-ms-powerpoint97.ppt", "legacy-ms-97", "positive", ".ppt", "ole2-cfb-msppt", {"family": "pptx", "format": "ppt"}, "pptx", ["ole2:ms-ppt", "pptx:image"], "powerpoint-com-16.0", None),
        ("office-rtf-contract", FILES_DIR / "office-rtf-contract.rtf", "rtf-and-erp", "positive", ".rtf", "text-rtf", {"family": "docx", "format": "rtf"}, "docx", ["rtf:cjk-gbk", "rtf:table", "rtf:pict"], "word-com-16.0", None),
        ("disguised-rtf-as-doc", FILES_DIR / "disguised-rtf-as-doc.doc", "rtf-and-erp", "disguised", ".doc", "text-rtf", {"family": "docx", "format": "rtf"}, "docx", ["sniff:disguised-extension", "rtf:cjk-gbk"], "word-com-16.0", None),
        ("disguised-html-table-as-xls", html_xls_path, "rtf-and-erp", "disguised", ".xls", "text-html-excel", {"family": "xlsx", "format": "html-xls"}, "xlsx", ["sniff:disguised-extension", "erp:html-table", "xlsx:formulas"], "excel-com-16.0", None),
        ("disguised-mhtml-as-doc", FILES_DIR / "disguised-mhtml-as-doc.doc", "rtf-and-erp", "disguised", ".doc", "text-mhtml", {"family": "docx", "format": "mhtml"}, "docx", ["sniff:disguised-extension", "erp:mhtml", "docx:table", "docx:image"], "word-com-16.0", None),
        ("disguised-word2003xml-as-doc", FILES_DIR / "disguised-word2003xml-as-doc.doc", "rtf-and-erp", "disguised", ".doc", "xml-word-2003", {"family": "docx", "format": "word-xml-2003"}, "docx", ["sniff:disguised-extension", "xml:word-2003", "docx:table"], "word-com-16.0", None),
        ("disguised-excel2003xml-as-xls", FILES_DIR / "disguised-excel2003xml-as-xls.xls", "rtf-and-erp", "disguised", ".xls", "xml-excel-2003", {"family": "xlsx", "format": "excel-xml-2003"}, "xlsx", ["sniff:disguised-extension", "xml:excel-2003", "xlsx:r1c1-formula"], "excel-com-16.0", None),
        ("odf-text-editable", FILES_DIR / "odf-text-editable.odt", "odf-suite", "positive", ".odt", "zip-odf-text", {"family": "docx", "format": "odt"}, "docx", ["odf:odt", "docx:editable-upgrade"], "word-com-16.0", None),
        ("odf-spreadsheet-budget", FILES_DIR / "odf-spreadsheet-budget.ods", "odf-suite", "positive", ".ods", "zip-odf-spreadsheet", {"family": "xlsx", "format": "ods"}, "xlsx", ["odf:ods", "odf:openformula", "xlsx:merged-cells"], "excel-com-16.0", None),
        ("odf-presentation-deck", FILES_DIR / "odf-presentation-deck.odp", "odf-suite", "positive", ".odp", "zip-odf-presentation", {"family": "pptx", "format": "odp"}, "pptx", ["odf:odp", "pptx:image"], "powerpoint-com-16.0", None),
        ("tabular-metrics-export", tsv_path, "odf-suite", "positive", ".tsv", "text-tsv", {"family": "xlsx", "format": "tsv"}, "xlsx", ["tabular:tsv", "tabular:quoted-tab"], "spec-analytical", None),
        ("iwork-pages-with-preview", iwork_ok_path, "iwork", "positive", ".pages", "zip-iwork-preview", {"family": "pdf", "format": "pages"}, "pdf", ["iwork:pages", "iwork:quicklook-pdf"], "spec-analytical", None),
        ("negative-iwork-no-preview", iwork_neg_path, "iwork", "negative", ".numbers", "zip-iwork-no-preview", None, None, ["negative:iwork-missing-preview"], "synthetic-negative", "IWORK_PREVIEW_PDF_MISSING"),
    ]
    for cid, fp, cat, kind, dext, acon, edet, texp, feats, osrc, eerr in new_specs:
        all_entries.append(
            _manifest_entry(
                cid, fp,
                category=cat, kind=kind, declared_ext=dext, actual_container=acon,
                expected_detection=edet, target_export=texp, features=feats,
                oracle_source=osrc, expected_error=eerr,
            )
        )
        if cid in com_oracles:
            all_oracles.append({"id": cid, "oracleSource": osrc, **com_oracles[cid]})
        elif cid == "tabular-metrics-export":
            all_oracles.append({"id": cid, "oracleSource": osrc, "rowCount": 4, "columnCount": 4, "headers": ["指标ID", "指标名称", "数值", "说明"]})
        elif cid == "iwork-pages-with-preview":
            all_oracles.append({
                "id": cid,
                "oracleSource": osrc,
                "previewPdfPages": 2,
                "previewPdfTexts": [
                    "Page 1: Apple iWork Pages QuickLook Preview",
                    "Page 2: Verified Standard PDF Output",
                ],
            })
        elif cid == "negative-iwork-no-preview":
            all_oracles.append({
                "id": cid,
                "oracleSource": osrc,
                "expectedErrorCode": "IWORK_PREVIEW_PDF_MISSING",
                "maxDetectionMs": 200,
                "attackVector": "iwork-stripped-preview-pdf",
            })

    # Write oracles & manifest
    for o in all_oracles:
        op = ORACLES_DIR / f"{o['id']}.json"
        op.write_text(json.dumps(o, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    manifest = {
        "version": 1,
        "root": "tests/wps-ofd-corpus/files",
        "oracleRoot": "tests/wps-ofd-corpus/oracles",
        "containsSensitiveData": False,
        "generator": "scripts/fixtures/generate-wps-ofd-corpus.py",
        "seed": SEED,
        "entries": all_entries,
    }
    MANIFEST_PATH.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"Generated {len(all_entries)} corpus files and {len(all_oracles)} oracles under {CORPUS_DIR}")


if __name__ == "__main__":
    main()
