"""
Core Excel Power Query (DataMashup) read/write & metadata inspection engine.

Supports .xlsx, .xlsm, and .xlsb workbooks using Python's standard library only:
- Accurate DataMashup part lookup via customXml/itemProps*.xml schema URI
- UTF-8 BOM preservation for Formulas/Section1.m
- Unsigned envelope length handling & fresh ZipInfo reconstruction on atomic write
- Non-destructive original snapshot (.orig.bak) + rolling backup (.bak)
- .NET BinaryWriter 7-bit LEB128 decoding & nested Query Group path resolution
- BIFF12 (MS-XLSB) record parsing for .xlsb sheet & table names (full Unicode)
- OpenXML (.xlsx/.xlsm) connections, tables, and PivotTable sheet resolution
"""

from __future__ import annotations

import base64
import os
import re
import shutil
import struct
import tempfile
import urllib.parse
import uuid
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path

_SECTION_PART = "Formulas/Section1.m"
_DATAMASHUP_SCHEMA_URI = "http://schemas.microsoft.com/DataMashup"
_SUPPORTED_EXTENSIONS = {".xlsx", ".xlsm", ".xlsb"}

# BIFF12 record IDs (MS-XLSB)
_BRT_BUNDLE_SH = 0x009C    # 156: Worksheet entry in xl/workbook.bin
_BRT_BEGIN_LIST = 0x0157   # 343: Table header in xl/tables/table*.bin

_DATAMASHUP_TAG_RE = re.compile(
    r"(<(?:\w+:)?DataMashup\b[^>]*>)(.*?)(</(?:\w+:)?DataMashup>)",
    re.DOTALL,
)


class PowerQueryError(Exception):
    """Raised for any DataMashup read/parse/write failure."""


@dataclass
class BackupInfo:
    """Describes available backup files for a workbook."""
    orig_bak: Path
    latest_bak: Path

    @property
    def has_orig(self) -> bool:
        return self.orig_bak.exists()

    @property
    def has_latest(self) -> bool:
        return self.latest_bak.exists()


# ============================================================ BINARY HELPERS ============================================================
def _read_7bit_encoded_int(buf: bytes, offset: int) -> tuple[int, int]:
    """Decode a .NET BinaryWriter 7-bit encoded integer (LEB128). Returns (value, next_offset)."""
    value = 0
    shift = 0
    n = len(buf)
    while offset < n:
        byte = buf[offset]
        offset += 1
        value |= (byte & 0x7F) << shift
        if (byte & 0x80) == 0:
            return value, offset
        shift += 7
        if shift > 35:
            raise ValueError("Invalid 7-bit encoded integer")
    raise ValueError("Unexpected EOF while reading 7-bit encoded integer")


def _read_dotnet_string(buf: bytes, offset: int) -> tuple[str, int]:
    """Read a .NET BinaryWriter UTF-8 length-prefixed string."""
    length, offset = _read_7bit_encoded_int(buf, offset)
    if length < 0 or offset + length > len(buf):
        raise ValueError("String length out of bounds")
    text = buf[offset : offset + length].decode("utf-8", errors="replace")
    return text, offset + length


def _iter_biff12_records(data: bytes):
    """
    Yield (record_id, payload_bytes) from an MS-XLSB BIFF12 stream.
    Record ID: 1-2 bytes (bit 7 continuation); Size: 1-4 bytes 7-bit LEB128.
    """
    pos = 0
    n = len(data)
    while pos < n:
        b0 = data[pos]
        pos += 1
        if b0 & 0x80:
            if pos >= n:
                break
            b1 = data[pos]
            pos += 1
            rec_id = (b0 & 0x7F) | ((b1 & 0x7F) << 7)
        else:
            rec_id = b0

        rec_len = 0
        shift = 0
        ok = False
        for _ in range(4):
            if pos >= n:
                break
            b = data[pos]
            pos += 1
            rec_len |= (b & 0x7F) << shift
            if not (b & 0x80):
                ok = True
                break
            shift += 7
        if not ok or pos + rec_len > n:
            break

        payload = data[pos : pos + rec_len]
        pos += rec_len
        yield rec_id, payload


def _read_xl_wide_string(payload: bytes, offset: int, nullable: bool = False) -> tuple[str | None, int]:
    """Read an MS-XLSB XLWideString / XLNullableWideString (4-byte char count + UTF-16LE)."""
    if offset + 4 > len(payload):
        return None, offset
    cch = struct.unpack_from("<I", payload, offset)[0]
    offset += 4
    if nullable and cch == 0xFFFFFFFF:
        return None, offset
    byte_len = cch * 2
    if cch > 65535 or offset + byte_len > len(payload):
        return None, offset
    text = payload[offset : offset + byte_len].decode("utf-16le", errors="replace")
    return text, offset + byte_len


def _parse_xlsb_sheets(raw_wb: bytes) -> dict[str, str]:
    """Extract {rId: sheet_name} from xl/workbook.bin using BrtBundleSh records (full Unicode)."""
    rid_to_name: dict[str, str] = {}
    for rec_id, payload in _iter_biff12_records(raw_wb):
        if rec_id == _BRT_BUNDLE_SH and len(payload) >= 12:
            # hsState (4) + iTabID (4) + strRelID (XLNullableWideString) + strName (XLWideString)
            rid, next_off = _read_xl_wide_string(payload, 8, nullable=True)
            name, _ = _read_xl_wide_string(payload, next_off, nullable=False)
            if rid and name:
                rid_to_name[rid] = name

    # Fallback heuristic if BIFF12 stream had unusual structure
    if not rid_to_name:
        pattern = rb"r\x00I\x00d\x00(?:[0-9]\x00)+"
        for m in re.finditer(pattern, raw_wb):
            rid = m.group(0).decode("utf-16le")
            name, _ = _read_xl_wide_string(raw_wb, m.end(), nullable=False)
            if name:
                rid_to_name[rid] = name

    return rid_to_name


def _parse_xlsb_table_info(raw_tbl: bytes) -> tuple[str | None, str | None]:
    """
    Extract (display_name, connection_id_str_or_None) from xl/tables/table*.bin
    via BrtBeginList (0x0157), supporting Unicode table names without grabbing style names.
    """
    for rec_id, payload in _iter_biff12_records(raw_tbl):
        if rec_id == _BRT_BEGIN_LIST and len(payload) >= 68:
            # Fixed header before strings:
            # rfx(16) + lt(4) + idList(4) + crwHeader(4) + crwTotals(4) + flags(4)
            # + 6*dxf(24) + dwConnID(4) = 64 bytes
            dw_conn_id = struct.unpack_from("<I", payload, 60)[0]
            st_name, off = _read_xl_wide_string(payload, 64, nullable=True)
            st_display, _ = _read_xl_wide_string(payload, off, nullable=True)
            tbl_name = st_display or st_name
            conn_id = str(dw_conn_id) if dw_conn_id > 0 else None
            if tbl_name:
                return tbl_name, conn_id

    # Fallback: look for length-prefixed UTF-16LE strings excluding Excel TableStyle names
    for m in re.finditer(rb"(?:[\x20-\x7e]\x00){2,}", raw_tbl):
        cand = m.group(0).decode("utf-16le", errors="replace").strip()
        if cand and not cand.startswith("TableStyle"):
            return cand, None
    return None, None


def _parse_query_groups_binary(groups_raw: bytes) -> dict[str, str]:
    """
    Parse .NET BinaryWriter serialized QueryGroups payload into {uuid_lower: full_group_path}.

    Supports:
    - 7-bit LEB128 string lengths (long & non-ASCII group names)
    - Nested parent/child query groups (rendered as 'Parent / Child')
    - Graceful fallback to per-UUID scanning if format differs across Excel versions
    """
    if not groups_raw or len(groups_raw) < 8:
        return {}

    # Attempt structured sequential parse first:
    # Header: version(int32) + flags/reserved(int32) OR count
    # Try parsing records sequentially to recover parent-child hierarchy.
    parsed: dict[str, tuple[str, str | None]] = {}
    try:
        # Format observed in Office 365 / Excel 2016-2024:
        # [4B version=1] [4B reserved=0] followed by N records or [4B count]
        # Let's detect structured records starting at offset 8:
        # Each record typically has:
        #   16B guid (bytes_le)
        #   string name (7-bit length + utf-8)
        #   string description (7-bit length + utf-8)
        #   int32 order (4B)
        #   1B hasParent (0 or 1); if 1 -> 16B parentGuid (bytes_le)
        #   1B isCollapsed/flags (optional trailing byte)
        pos = 8
        n = len(groups_raw)
        while pos + 17 <= n:
            gid = str(uuid.UUID(bytes_le=groups_raw[pos : pos + 16])).lower()
            pos += 16
            name, pos = _read_dotnet_string(groups_raw, pos)
            if not name:
                break
            _desc, pos = _read_dotnet_string(groups_raw, pos)
            if pos + 4 > n:
                parsed[gid] = (name, None)
                break
            # 4-byte order
            pos += 4
            parent_gid = None
            if pos < n:
                has_parent = groups_raw[pos]
                pos += 1
                if has_parent == 1 and pos + 16 <= n:
                    parent_gid = str(uuid.UUID(bytes_le=groups_raw[pos : pos + 16])).lower()
                    pos += 16
            # Skip optional trailing 1-byte boolean (e.g. expanded/order flag) if followed by another valid record
            if pos < n and pos + 17 > n:
                pos = n
            parsed[gid] = (name, parent_gid)
    except Exception:
        parsed = {}

    if not parsed:
        return {}

    # Build hierarchical path strings (cycle-safe)
    resolved: dict[str, str] = {}
    for gid in parsed:
        chain: list[str] = []
        seen: set[str] = set()
        curr: str | None = gid
        while curr and curr in parsed and curr not in seen:
            seen.add(curr)
            name, parent = parsed[curr]
            chain.append(name)
            curr = parent
        resolved[gid] = " / ".join(reversed(chain))
    return resolved


def _lookup_group_name_fallback(groups_raw: bytes, gid_str: str) -> str | None:
    """Fallback lookup by searching raw 16-byte little-endian UUID + 7-bit LEB128 string."""
    try:
        g_bytes = uuid.UUID(gid_str).bytes_le
        g_pos = groups_raw.find(g_bytes)
        if g_pos != -1 and g_pos + 17 <= len(groups_raw):
            name, _ = _read_dotnet_string(groups_raw, g_pos + 16)
            return name or None
    except Exception:
        return None
    return None


def _resolve_rel_target(base_dir: str, target: str) -> str:
    """Resolve an OpenXML relationship Target relative to base_dir inside the ZIP archive."""
    if target.startswith("/"):
        return target.lstrip("/")
    parts = [p for p in (base_dir.strip("/") + "/" + target).split("/") if p and p != "."]
    resolved: list[str] = []
    for p in parts:
        if p == "..":
            if resolved:
                resolved.pop()
        else:
            resolved.append(p)
    return "/".join(resolved)


# ============================================================ MAIN ENGINE ============================================================
class ExcelPowerQuery:
    """Read and edit the Power Query M code inside an Excel workbook (.xlsx/.xlsm/.xlsb)."""

    def __init__(self, xlsx_path: str | Path):
        self.path = Path(xlsx_path).resolve()
        if not self.path.exists():
            raise PowerQueryError(f"File not found: {self.path}")
        if self.path.suffix.lower() not in _SUPPORTED_EXTENSIONS:
            raise PowerQueryError(
                f"Unsupported extension: {self.path.suffix} (supported: .xlsx, .xlsm, .xlsb)"
            )
        self._item_name: str | None = None
        self._item_xml: bytes | None = None
        self._item_encoding: str = "utf-8"
        self._envelope: bytes | None = None
        self._has_bom: bool = False
        self.query_groups: dict[str, str] = {}        # query_name -> group path (e.g. "Parent / Child")
        self.query_destinations: dict[str, str] = {}  # query_name -> destination description
        self._load()
        self._inspect_excel_metadata()

    # ---------- backup paths ----------
    @property
    def backups(self) -> BackupInfo:
        return BackupInfo(
            orig_bak=self.path.with_suffix(self.path.suffix + ".orig.bak"),
            latest_bak=self.path.with_suffix(self.path.suffix + ".bak"),
        )

    def backup_exists(self) -> bool:
        b = self.backups
        return b.has_latest or b.has_orig

    # ---------- public API ----------
    def read(self) -> str:
        with zipfile.ZipFile(BytesIO(self._inner_zip_bytes())) as z:
            if _SECTION_PART not in z.namelist():
                raise PowerQueryError(f"{_SECTION_PART} not found in DataMashup package.")
            raw = z.read(_SECTION_PART)
        self._has_bom = raw.startswith(b"\xef\xbb\xbf")
        return raw.decode("utf-8-sig")

    def write(self, new_m: str, out_path: str | Path | None = None) -> Path:
        out = Path(out_path).resolve() if out_path else self.path

        # 1. Safe backup protection before overwriting an existing file:
        #    - Preserve .orig.bak once (never overwritten by subsequent saves)
        #    - Update .bak to the latest pre-save snapshot
        if out.exists():
            orig_bak = out.with_suffix(out.suffix + ".orig.bak")
            latest_bak = out.with_suffix(out.suffix + ".bak")
            try:
                if not orig_bak.exists():
                    shutil.copy2(out, orig_bak)
                shutil.copy2(out, latest_bak)
            except PermissionError:
                raise PermissionError(f"File locked by Excel: {out.name}")
            except OSError:
                pass

        # 2. Encode M code (preserving original UTF-8 BOM presence)
        section_bytes = new_m.encode("utf-8-sig" if self._has_bom else "utf-8")

        # 3. Rebuild mashup binary & XML part
        new_item_xml = self._reencode_item_xml(self._rebuild_envelope(section_bytes))

        # 4. Atomic write via temporary file in target directory
        self._rewrite_workbook_atomic(out, new_item_xml)
        return out

    def restore_backup(self, use_original: bool = False) -> Path:
        b = self.backups
        bak = b.orig_bak if use_original else (b.latest_bak if b.has_latest else b.orig_bak)
        if not bak.exists():
            raise PowerQueryError(f"No backup file found at: {bak}")
        try:
            shutil.copy2(bak, self.path)
        except PermissionError:
            raise PermissionError(f"File locked by Excel: {self.path.name}")
        self.query_groups.clear()
        self.query_destinations.clear()
        self._load()
        self._inspect_excel_metadata()
        return self.path

    # ---------- DataMashup loading ----------
    def _find_datamashup_candidates(self, z: zipfile.ZipFile) -> list[str]:
        """
        Return customXml/*.xml names ordered with itemProps schema-matched parts first,
        then any remaining customXml/item*.xml parts as fallback.
        """
        namelist = set(z.namelist())
        preferred: list[str] = []

        for name in sorted(namelist):
            if name.startswith("customXml/itemProps") and name.endswith(".xml"):
                try:
                    raw = z.read(name)
                    if _DATAMASHUP_SCHEMA_URI.encode("ascii") in raw:
                        # Map customXml/itemPropsN.xml -> customXml/itemN.xml
                        # or inspect customXml/_rels/itemN.xml.rels
                        suffix = name[len("customXml/itemProps") :]
                        item_name = f"customXml/item{suffix}"
                        if item_name in namelist and item_name not in preferred:
                            preferred.append(item_name)
                except Exception:
                    continue

        fallback = [
            n for n in sorted(namelist)
            if n.startswith("customXml/")
            and n.endswith(".xml")
            and not n.startswith("customXml/itemProps")
            and n not in preferred
        ]
        return preferred + fallback

    def _load(self) -> None:
        try:
            zf = zipfile.ZipFile(self.path, "r")
        except zipfile.BadZipFile as exc:
            raise PowerQueryError(
                f"Cannot read '{self.path.name}': not a valid Excel OpenXML/BIFF12 archive "
                "(the file may be encrypted, password-protected, or corrupted)."
            ) from exc

        with zf as z:
            for name in self._find_datamashup_candidates(z):
                raw = z.read(name)
                decoded = self._decode_xml(raw)
                m = _DATAMASHUP_TAG_RE.search(decoded)
                if not m:
                    continue
                self._item_name = name
                self._item_xml = raw
                self._item_encoding = self._xml_encoding(raw)
                try:
                    self._envelope = base64.b64decode(re.sub(r"\s+", "", m.group(2)))
                except Exception as exc:
                    raise PowerQueryError(f"Failed to base64-decode DataMashup in {name}: {exc}") from exc
                self._inspect_mashup_groups()
                return
        raise PowerQueryError("No Power Query (DataMashup) part found in this workbook.")

    def _sections(self) -> tuple[int, bytes, int, int]:
        buf = self._envelope
        if not buf or len(buf) < 8:
            raise PowerQueryError("Corrupt DataMashup: buffer too short.")
        version, pkg_len = struct.unpack_from("<II", buf, 0)
        start, end = 8, 8 + pkg_len
        if pkg_len == 0 or end > len(buf):
            raise PowerQueryError("Corrupt DataMashup: invalid package length.")
        return version, buf[start:end], start, end

    def _inner_zip_bytes(self) -> bytes:
        return self._sections()[1]

    def _extract_local_metadata_root(self) -> ET.Element | None:
        if not self._envelope:
            return None
        idx = self._envelope.find(b"<LocalPackageMetadataFile")
        if idx == -1:
            return None
        end_tag = b"</LocalPackageMetadataFile>"
        end = self._envelope.find(end_tag, idx)
        if end == -1:
            return None
        raw_xml = self._envelope[idx : end + len(end_tag)].decode("utf-8", errors="replace")
        try:
            return ET.fromstring(raw_xml)
        except ET.ParseError:
            return None

    # ---------- metadata inspection ----------
    def _inspect_mashup_groups(self) -> None:
        """Extract Query Groups (folders, including nested folders) from LocalPackageMetadataFile or Metadata/Section1.xml."""
        try:
            root = self._extract_local_metadata_root()
            if root is not None:
                groups_raw: bytes | None = None
                for entry in root.findall(".//Entry"):
                    if entry.attrib.get("Type") == "QueryGroups":
                        val = entry.attrib.get("Value", "")
                        if val.startswith("s"):
                            try:
                                groups_raw = base64.b64decode(val[1:])
                            except Exception:
                                pass

                gid_to_path = _parse_query_groups_binary(groups_raw) if groups_raw else {}

                for item in root.findall(".//Item"):
                    loc = item.find("ItemLocation")
                    if loc is None:
                        continue
                    itype = loc.find("ItemType")
                    ipath = loc.find("ItemPath")
                    if itype is None or itype.text != "Formula" or ipath is None or not ipath.text:
                        continue
                    parts = ipath.text.split("/")
                    if len(parts) != 2 or parts[0] != "Section1":
                        continue
                    qname = urllib.parse.unquote(parts[1])
                    for entry in item.iter("Entry"):
                        if entry.attrib.get("Type") == "QueryGroupID":
                            gid_val = entry.attrib.get("Value", "")
                            if gid_val.startswith("s"):
                                gid_str = gid_val[1:].strip().lower()
                                gname = gid_to_path.get(gid_str)
                                if not gname and groups_raw:
                                    gname = _lookup_group_name_fallback(groups_raw, gid_str)
                                if gname:
                                    self.query_groups[qname] = gname
                if self.query_groups:
                    return
        except Exception:
            pass

        # Fallback: older Metadata/Section1.xml inside inner ZIP
        try:
            with zipfile.ZipFile(BytesIO(self._inner_zip_bytes())) as z:
                meta_file = next((f for f in z.namelist() if f.endswith("Metadata/Section1.xml")), None)
                if not meta_file:
                    return
                root = ET.fromstring(z.read(meta_file))
                groups: dict[str, str] = {}
                for g in root.iter():
                    if g.tag.endswith("QueryGroup"):
                        gid = g.attrib.get("GroupId") or g.attrib.get("id")
                        gname = g.attrib.get("Name") or g.attrib.get("name")
                        if gid and gname:
                            groups[gid] = gname
                for item in root.iter():
                    if item.tag.endswith("Item"):
                        qname = None
                        gid = None
                        for child in item:
                            if child.tag.endswith("Name"):
                                qname = child.text
                            elif child.tag.endswith("QueryGroupID"):
                                gid = child.text
                        if qname and gid and gid in groups:
                            self.query_groups[qname] = groups[gid]
        except Exception:
            pass

    def _inspect_excel_metadata(self) -> None:
        """Inspect workbook tables, sheets, connections, PivotTables, and LocalPackageMetadataFile."""
        table_to_sheet: dict[str, str] = {}
        conn_id_to_query: dict[str, str] = {}
        conn_id_loads: dict[str, list[str]] = {}

        try:
            with zipfile.ZipFile(self.path, "r") as z:
                namelist = set(z.namelist())
                is_bin = "xl/workbook.bin" in namelist

                if is_bin:
                    # --- XLSB (BIFF12) ---
                    rid_to_name = _parse_xlsb_sheets(z.read("xl/workbook.bin"))
                    sheet_target_to_name: dict[str, str] = {}
                    if "xl/_rels/workbook.bin.rels" in namelist:
                        rels_root = ET.fromstring(z.read("xl/_rels/workbook.bin.rels"))
                        for rel in rels_root.iter():
                            if rel.tag.endswith("Relationship"):
                                rid = rel.attrib.get("Id")
                                tgt = rel.attrib.get("Target", "")
                                if rid in rid_to_name and "worksheets/" in tgt:
                                    sheet_file = _resolve_rel_target("xl", tgt)
                                    sheet_target_to_name[sheet_file] = rid_to_name[rid]

                    table_file_to_sheet: dict[str, str] = {}
                    for fname in namelist:
                        if fname.startswith("xl/worksheets/_rels/") and fname.endswith(".bin.rels"):
                            base_name = fname[len("xl/worksheets/_rels/") : -len(".rels")]
                            sheet_file = f"xl/worksheets/{base_name}"
                            sname = sheet_target_to_name.get(sheet_file, "Sheet")
                            try:
                                rels_root = ET.fromstring(z.read(fname))
                                for rel in rels_root.iter():
                                    if rel.tag.endswith("Relationship") and "table" in rel.attrib.get("Type", "").lower():
                                        tfile = _resolve_rel_target("xl/worksheets", rel.attrib.get("Target", ""))
                                        table_file_to_sheet[tfile] = sname
                            except Exception:
                                pass

                    for tfile, sname in table_file_to_sheet.items():
                        if tfile in namelist:
                            tbl_name, _cid = _parse_xlsb_table_info(z.read(tfile))
                            if tbl_name:
                                table_to_sheet[tbl_name] = sname
                else:
                    # --- XLSX / XLSM (OpenXML) ---
                    # 1. Connections: connectionId -> query name
                    if "xl/connections.xml" in namelist:
                        try:
                            c_root = ET.fromstring(z.read("xl/connections.xml"))
                            for conn in c_root.iter():
                                if conn.tag.endswith("connection"):
                                    cid = conn.attrib.get("id")
                                    name = conn.attrib.get("name", "")
                                    q_name = name[8:].strip() if name.startswith("Query - ") else name.strip()
                                    for db_pr in conn.iter():
                                        if db_pr.tag.endswith("dbPr"):
                                            conn_str = db_pr.attrib.get("connection", "")
                                            m_loc = re.search(r"Location=([^;]+)", conn_str)
                                            if m_loc:
                                                q_name = m_loc.group(1).strip()
                                            cmd = db_pr.attrib.get("command", "")
                                            m_cmd = re.search(r"FROM\s+\[(.*?)\]", cmd, re.IGNORECASE)
                                            if m_cmd:
                                                q_name = m_cmd.group(1).strip()
                                    if cid and q_name:
                                        conn_id_to_query[cid] = q_name
                        except Exception:
                            pass

                    # 2. Sheet file -> Sheet display name
                    sheet_target_to_name = {}
                    if "xl/_rels/workbook.xml.rels" in namelist and "xl/workbook.xml" in namelist:
                        rid_to_target: dict[str, str] = {}
                        wb_rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
                        for rel in wb_rels.iter():
                            if rel.tag.endswith("Relationship"):
                                rid = rel.attrib.get("Id")
                                tgt = rel.attrib.get("Target", "")
                                if rid and tgt:
                                    rid_to_target[rid] = _resolve_rel_target("xl", tgt)
                        wb = ET.fromstring(z.read("xl/workbook.xml"))
                        for sheet in wb.iter():
                            if sheet.tag.endswith("sheet"):
                                sname = sheet.attrib.get("name")
                                rid = (
                                    sheet.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
                                    or sheet.attrib.get("r:id")
                                )
                                if sname and rid in rid_to_target:
                                    sheet_target_to_name[rid_to_target[rid]] = sname

                    # 3. Map tables and pivot tables to sheets via worksheet rels
                    table_file_to_sheet = {}
                    pivot_file_to_sheet: dict[str, str] = {}
                    for fname in namelist:
                        if fname.startswith("xl/worksheets/_rels/") and fname.endswith(".xml.rels"):
                            base_name = fname[len("xl/worksheets/_rels/") : -len(".rels")]
                            sheet_file = f"xl/worksheets/{base_name}"
                            sname = sheet_target_to_name.get(sheet_file, "Sheet")
                            try:
                                rels_root = ET.fromstring(z.read(fname))
                                for rel in rels_root.iter():
                                    if not rel.tag.endswith("Relationship"):
                                        continue
                                    rtype = rel.attrib.get("Type", "").lower()
                                    tgt = _resolve_rel_target("xl/worksheets", rel.attrib.get("Target", ""))
                                    if "table" in rtype and "pivottable" not in rtype:
                                        table_file_to_sheet[tgt] = sname
                                    elif "pivottable" in rtype:
                                        pivot_file_to_sheet[tgt] = sname
                            except Exception:
                                pass

                    # 4. Inspect xl/tables/*.xml
                    for tfile, sname in table_file_to_sheet.items():
                        if tfile in namelist:
                            try:
                                t_root = ET.fromstring(z.read(tfile))
                                tbl_name = t_root.attrib.get("displayName") or t_root.attrib.get("name", "Table")
                                table_to_sheet[tbl_name] = sname
                                for elem in t_root.iter():
                                    cid = elem.attrib.get("connectionId")
                                    if cid:
                                        conn_id_loads.setdefault(cid, []).append(f"Table: {sname}!{tbl_name}")
                            except Exception:
                                pass

                    # 5. Inspect PivotTables -> PivotCaches -> connectionId
                    cache_to_pivots: dict[str, list[str]] = {}
                    for pfile, sname in pivot_file_to_sheet.items():
                        if pfile not in namelist:
                            continue
                        try:
                            p_root = ET.fromstring(z.read(pfile))
                            pname = p_root.attrib.get("name", "PivotTable")
                            p_rels_name = f"xl/pivotTables/_rels/{Path(pfile).name}.rels"
                            if p_rels_name in namelist:
                                pr_root = ET.fromstring(z.read(p_rels_name))
                                for rel in pr_root.iter():
                                    if rel.tag.endswith("Relationship") and "pivotcachedefinition" in rel.attrib.get("Type", "").lower():
                                        cfile = _resolve_rel_target("xl/pivotTables", rel.attrib.get("Target", ""))
                                        cache_to_pivots.setdefault(cfile, []).append(f"PivotTable: {sname}!{pname}")
                        except Exception:
                            pass

                    for fname in namelist:
                        if fname.startswith("xl/pivotCache/pivotCacheDefinition") and fname.endswith(".xml"):
                            try:
                                pc_root = ET.fromstring(z.read(fname))
                                for elem in pc_root.iter():
                                    cid = elem.attrib.get("connectionId")
                                    if cid:
                                        targets = cache_to_pivots.get(fname) or ["PivotTable"]
                                        conn_id_loads.setdefault(cid, []).extend(targets)
                            except Exception:
                                pass
        except Exception:
            pass

        # Seed destinations from verified OpenXML connectionId links first
        for cid, qname in conn_id_to_query.items():
            if cid in conn_id_loads:
                # Deduplicate preserving order
                unique_loads = list(dict.fromkeys(conn_id_loads[cid]))
                self.query_destinations[qname] = ", ".join(unique_loads)
            else:
                self.query_destinations.setdefault(qname, "Connection Only")

        # Authoritative metadata from LocalPackageMetadataFile (covers .xlsx, .xlsm, .xlsb)
        try:
            root = self._extract_local_metadata_root()
            if root is not None:
                for item in root.findall(".//Item"):
                    loc = item.find("ItemLocation")
                    if loc is None:
                        continue
                    itype = loc.find("ItemType")
                    ipath = loc.find("ItemPath")
                    if itype is None or itype.text != "Formula" or ipath is None or not ipath.text:
                        continue
                    parts = ipath.text.split("/")
                    if len(parts) != 2 or parts[0] != "Section1":
                        continue
                    qname = urllib.parse.unquote(parts[1])
                    entries = {e.attrib.get("Type"): e.attrib.get("Value") for e in item.iter("Entry")}

                    fill_en = entries.get("FillEnabled") == "l1"
                    fill_obj = entries.get("FillObjectType", "")
                    fill_target = entries.get("FillTarget")
                    target_name = fill_target[1:] if fill_target and fill_target.startswith("s") else None
                    dm_en = (
                        entries.get("FillToDataModelEnabled") == "l1"
                        or entries.get("AddedToDataModel") == "l1"
                    )

                    if fill_en and fill_obj == "sTable":
                        tbl_lookup = target_name or qname
                        if tbl_lookup in table_to_sheet:
                            dest = f"Table: {table_to_sheet[tbl_lookup]}!{tbl_lookup}"
                        elif target_name:
                            dest = f"Table: {target_name}"
                        else:
                            dest = "Table"
                        if dm_en:
                            dest += " + Data Model"
                        self.query_destinations[qname] = dest
                    elif fill_en and fill_obj == "sPivotTable":
                        existing = self.query_destinations.get(qname, "")
                        if existing.startswith("PivotTable:"):
                            dest = f"{existing} + Data Model" if dm_en else existing
                        else:
                            dest = "PivotTable + Data Model" if dm_en else "PivotTable"
                        self.query_destinations[qname] = dest
                    elif dm_en:
                        self.query_destinations[qname] = "Data Model"
                    else:
                        # Respect OpenXML connectionId detection if already resolved to a Table/Pivot
                        if qname not in self.query_destinations:
                            self.query_destinations[qname] = "Connection Only"
                        elif fill_obj == "sConnectionOnly" and not fill_en:
                            self.query_destinations[qname] = "Connection Only"
        except Exception:
            pass

    # ---------- writing & rebuilding ----------
    def _rebuild_envelope(self, new_section: bytes) -> bytes:
        version, pkg, _, end = self._sections()
        tail = self._envelope[end:]
        new_pkg = BytesIO()
        with zipfile.ZipFile(BytesIO(pkg), "r") as zin, zipfile.ZipFile(new_pkg, "w", zipfile.ZIP_DEFLATED) as zout:
            replaced = False
            for info in zin.infolist():
                if info.filename == _SECTION_PART:
                    fresh_info = zipfile.ZipInfo(filename=info.filename, date_time=info.date_time)
                    fresh_info.compress_type = info.compress_type or zipfile.ZIP_DEFLATED
                    zout.writestr(fresh_info, new_section)
                    replaced = True
                else:
                    zout.writestr(info, zin.read(info.filename))
            if not replaced:
                raise PowerQueryError(f"{_SECTION_PART} not present; cannot edit.")
        new_pkg_bytes = new_pkg.getvalue()
        return struct.pack("<II", version, len(new_pkg_bytes)) + new_pkg_bytes + tail

    def _reencode_item_xml(self, envelope: bytes) -> bytes:
        b64 = base64.b64encode(envelope).decode("ascii")
        decoded = self._decode_xml(self._item_xml)
        text, count = _DATAMASHUP_TAG_RE.subn(
            lambda m: m.group(1) + b64 + m.group(3),
            decoded,
            count=1,
        )
        if count != 1:
            raise PowerQueryError("Failed to re-encode <DataMashup> XML node.")
        return text.encode(self._item_encoding)

    def _rewrite_workbook_atomic(self, out: Path, new_item_xml: bytes) -> None:
        """Safely write updated workbook via temporary file, verify ZIP integrity, then os.replace."""
        temp_dir = out.parent
        temp_dir.mkdir(parents=True, exist_ok=True)
        fd, temp_file_str = tempfile.mkstemp(dir=temp_dir, prefix="pq_", suffix=".tmp")
        os.close(fd)
        temp_path = Path(temp_file_str)

        try:
            with zipfile.ZipFile(self.path, "r") as zin, zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as zout:
                for info in zin.infolist():
                    if info.filename == self._item_name:
                        fresh_info = zipfile.ZipInfo(filename=info.filename, date_time=info.date_time)
                        fresh_info.compress_type = info.compress_type or zipfile.ZIP_DEFLATED
                        zout.writestr(fresh_info, new_item_xml)
                    else:
                        zout.writestr(info, zin.read(info.filename))

            # Verify archive integrity before atomic replacement
            with zipfile.ZipFile(temp_path, "r") as test_z:
                if self._item_name not in test_z.namelist():
                    raise PowerQueryError("Verification failed: DataMashup entry missing in output archive.")
            os.replace(temp_path, out)
        except Exception:
            if temp_path.exists():
                try:
                    temp_path.unlink()
                except OSError:
                    pass
            raise

    @staticmethod
    def _xml_encoding(raw: bytes) -> str:
        if raw.startswith(b"\xff\xfe"):
            return "utf-16-le"
        if raw.startswith(b"\xfe\xff"):
            return "utf-16-be"
        if raw.startswith(b"\xef\xbb\xbf"):
            return "utf-8-sig"
        m = re.match(rb"<\?xml[^>]*encoding=['\"]([\w-]+)['\"]", raw)
        return m.group(1).decode("ascii").lower() if m else "utf-8"

    @classmethod
    def _decode_xml(cls, raw: bytes) -> str:
        enc = cls._xml_encoding(raw)
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            return raw.decode(enc, errors="replace")
