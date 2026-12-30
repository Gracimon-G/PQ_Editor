r"""
Automated unit test suite for PQ Editor v2.0 modular engine & M parser.

Run from D:\Coding_Projects\Work\PQ_Editor:
    python -m unittest discover -s tests -v
"""

from __future__ import annotations

import base64
import io
import struct
import tempfile
import unittest
import uuid
import zipfile
from pathlib import Path

from pq_editor.engine import (
    ExcelPowerQuery,
    PowerQueryError,
    _parse_query_groups_binary,
    _parse_xlsb_sheets,
    _parse_xlsb_table_info,
    _read_7bit_encoded_int,
)
from pq_editor.exporter import export_single_query_markdown, export_workbook_markdown
from pq_editor.m_parser import (
    build_dependencies,
    dependencies_to_mermaid,
    filter_subgraph,
    parse_queries,
    replace_query_body,
    tokenize_m,
    validate_m_syntax,
)


def _encode_7bit_int(val: int) -> bytes:
    out = bytearray()
    while val >= 0x80:
        out.append((val & 0x7F) | 0x80)
        val >>= 7
    out.append(val)
    return bytes(out)


def _encode_dotnet_str(s: str) -> bytes:
    raw = s.encode("utf-8")
    return _encode_7bit_int(len(raw)) + raw


def _make_biff12_record(rec_id: int, payload: bytes) -> bytes:
    hdr = bytearray()
    if rec_id < 0x80:
        hdr.append(rec_id)
    else:
        hdr.append((rec_id & 0x7F) | 0x80)
        hdr.append((rec_id >> 7) & 0x7F)
    hdr.extend(_encode_7bit_int(len(payload)))
    return bytes(hdr) + payload


def _xl_wide_str(s: str) -> bytes:
    raw = s.encode("utf-16le")
    return struct.pack("<I", len(s)) + raw


def _build_mock_xlsx(path: Path, m_code: str, *, with_bom: bool = False) -> None:
    """Create a minimal valid .xlsx workbook containing a DataMashup customXml part."""
    inner_buf = io.BytesIO()
    with zipfile.ZipFile(inner_buf, "w", zipfile.ZIP_DEFLATED) as iz:
        payload = m_code.encode("utf-8-sig" if with_bom else "utf-8")
        iz.writestr("Formulas/Section1.m", payload)
        iz.writestr("Config/Package.xml", "<Package />")
    inner_bytes = inner_buf.getvalue()
    envelope = struct.pack("<II", 0, len(inner_bytes)) + inner_bytes
    b64 = base64.b64encode(envelope).decode("ascii")

    item_xml = f'<?xml version="1.0" encoding="utf-8"?><DataMashup xmlns="http://schemas.microsoft.com/DataMashup">{b64}</DataMashup>'
    item_props = (
        '<?xml version="1.0" encoding="utf-8"?>'
        '<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml">'
        '<ds:schemaRefs><ds:schemaRef ds:uri="http://schemas.microsoft.com/DataMashup"/></ds:schemaRefs>'
        "</ds:datastoreItem>"
    )

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("customXml/item1.xml", item_xml.encode("utf-8"))
        z.writestr("customXml/itemProps1.xml", item_props.encode("utf-8"))
        z.writestr("xl/workbook.xml", '<workbook><sheets><sheet name="Data" r:id="rId1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>')


class TestMParserAndValidator(unittest.TestCase):
    def test_single_pass_lexer_url_in_string(self):
        code = 'Source = Web.Contents("https://sharepoint.com/path//file.xlsx") // real comment'
        tokens = [(code[s:e], kind) for s, e, kind in tokenize_m(code)]
        self.assertIn(('"https://sharepoint.com/path//file.xlsx"', "string"), tokens)
        self.assertIn(("// real comment", "comment"), tokens)
        # Ensure '//' inside the URL was NOT misclassified as a comment
        comment_texts = [txt for txt, kind in tokens if kind == "comment"]
        self.assertEqual(comment_texts, ["// real comment"])

    def test_validate_brackets_and_let_in_inside_brackets(self):
        code = """section Section1;
shared Test = let
    Source = [let = 1, in = 2, #"Value in Obj. Crcy" = 3],
    X = Source[let] + Source[Value in Obj. Crcy]
in
    X;
"""
        self.assertEqual(validate_m_syntax(code), [])

    def test_validate_detects_real_unclosed_let_and_bracket(self):
        bad = "shared Broken = let\n    A = (1 + 2\n"
        errs = validate_m_syntax(bad)
        self.assertTrue(any("Unclosed bracket '('" in e for e in errs))
        self.assertTrue(any("Unclosed 'let'" in e for e in errs))

    def test_dependencies_ignore_commented_joins_and_resolve_aliases(self):
        code = """section Section1;
shared PO = let x = 1 in x;
shared IO = let y = 2 in y;
shared Ghost = let z = 3 in z;
shared Report = let
    // MergedGhost = Table.NestedJoin(PO, {"ID"}, Ghost, {"ID"}, "G", JoinKind.Inner),
    Src = PO,
    Joined = Table.NestedJoin(Src, {"Order"}, IO, {"Order"}, "IOData", JoinKind.LeftOuter),
    Col = IO[Order ID]
in
    Joined;
"""
        names, deps, joins, fields = build_dependencies(code)
        self.assertIn("Report", names)
        self.assertEqual(deps["Report"], {"PO", "IO"})
        self.assertNotIn("Ghost", deps["Report"])
        self.assertIn(("IO", "Report"), joins)
        self.assertIn(("PO", "Report"), joins)
        self.assertEqual(fields[("IO", "Report")], {"Order ID"})
        mmd = dependencies_to_mermaid(names, deps, joins, fields)
        self.assertIn("LeftOuter", mmd)

    def test_table_combine_and_subgraph_filter(self):
        code = """section Section1;
shared A = 1;
shared B = 2;
shared C = Table.Combine({A, B});
shared Unrelated = 99;
"""
        names, deps, joins, _ = build_dependencies(code)
        self.assertEqual(deps["C"], {"A", "B"})
        self.assertEqual(joins[("A", "C")][0]["kind"], "Append (Combine)")
        sub_names, _ = filter_subgraph("A", names, deps)
        self.assertEqual(set(sub_names), {"A", "C"})
        self.assertNotIn("Unrelated", sub_names)

    def test_replace_query_body(self):
        code = "section Section1;\nshared Q1 = let a = 1 in a;\nshared Q2 = let b = 2 in b;\n"
        updated = replace_query_body(code, "Q1", "let a = 42 in a")
        self.assertIn("shared Q1 = let a = 42 in a;", updated)
        self.assertIn("shared Q2 = let b = 2 in b;", updated)


class TestBinaryParsersAndBackups(unittest.TestCase):
    def test_leb128_and_nested_query_groups(self):
        long_parent = "父文件夹_" + ("A" * 135)
        child_name = "Helper Query"
        p_uuid = uuid.uuid4()
        c_uuid = uuid.uuid4()

        buf = bytearray(b"\x01\x00\x00\x00\x00\x00\x00\x00")
        # Parent group: guid + name + desc + order(4) + hasParent(0)
        buf += p_uuid.bytes_le + _encode_dotnet_str(long_parent) + _encode_dotnet_str("") + struct.pack("<I", 0) + b"\x00"
        # Child group: guid + name + desc + order(4) + hasParent(1) + parentGuid
        buf += c_uuid.bytes_le + _encode_dotnet_str(child_name) + _encode_dotnet_str("") + struct.pack("<I", 1) + b"\x01" + p_uuid.bytes_le

        val, _ = _read_7bit_encoded_int(_encode_7bit_int(250), 0)
        self.assertEqual(val, 250)

        groups = _parse_query_groups_binary(bytes(buf))
        self.assertEqual(groups[str(p_uuid).lower()], long_parent)
        self.assertEqual(groups[str(c_uuid).lower()], f"{long_parent} / {child_name}")

    def test_biff12_unicode_sheet_and_table_parsing(self):
        # BrtBundleSh (0x009C): hsState(4) + iTabID(4) + rId + Chinese sheet name
        sh_payload = struct.pack("<II", 0, 1) + _xl_wide_str("rId1") + _xl_wide_str("汇总报表")
        wb_bin = _make_biff12_record(0x009C, sh_payload)
        self.assertEqual(_parse_xlsb_sheets(wb_bin), {"rId1": "汇总报表"})

        # BrtBeginList (0x0157): 60B fixed + dwConnID(4) + stName + stDisplayName
        tbl_payload = (b"\x00" * 60) + struct.pack("<I", 7) + _xl_wide_str("TableStyleMedium2") + _xl_wide_str("采购明细表")
        tbl_bin = _make_biff12_record(0x0157, tbl_payload)
        tname, cid = _parse_xlsb_table_info(tbl_bin)
        self.assertEqual(tname, "采购明细表")
        self.assertEqual(cid, "7")

    def test_non_destructive_orig_backup_and_bom_preservation(self):
        with tempfile.TemporaryDirectory() as td:
            fp = Path(td) / "sample.xlsx"
            orig_m = "section Section1;\nshared Q1 = 1;\n"
            _build_mock_xlsx(fp, orig_m, with_bom=True)

            pq = ExcelPowerQuery(fp)
            read_m = pq.read()
            self.assertEqual(read_m, orig_m)
            self.assertFalse(read_m.startswith("\ufeff"))

            # First save
            pq.write("section Section1;\nshared Q1 = 2;\n")
            self.assertTrue(pq.backups.has_orig)
            self.assertTrue(pq.backups.has_latest)

            # Second save should NOT overwrite .orig.bak
            pq2 = ExcelPowerQuery(fp)
            pq2.read()
            pq2.write("section Section1;\nshared Q1 = 3;\n")

            # Latest backup has Q1 = 2; Original snapshot still has Q1 = 1!
            pq3 = ExcelPowerQuery(fp)
            pq3.restore_backup(use_original=False)
            self.assertIn("Q1 = 2", pq3.read())

            pq3.restore_backup(use_original=True)
            self.assertIn("Q1 = 1", pq3.read())

            # Verify BOM was preserved in Section1.m
            with zipfile.ZipFile(io.BytesIO(pq3._inner_zip_bytes())) as iz:
                self.assertTrue(iz.read("Formulas/Section1.m").startswith(b"\xef\xbb\xbf"))

    def test_bad_zip_raises_powerquery_error(self):
        with tempfile.TemporaryDirectory() as td:
            fp = Path(td) / "encrypted.xlsx"
            fp.write_bytes(b"NOT_A_ZIP_ENCRYPTED_HEADER")
            with self.assertRaises(PowerQueryError):
                ExcelPowerQuery(fp)


class TestMarkdownExport(unittest.TestCase):
    def test_export_workbook_markdown_structure(self):
        code = """section Section1;
shared PO = let x = 1 in x;
shared Report = let
    Joined = Table.NestedJoin(PO, {"ID"}, PO, {"ID"}, "Self", JoinKind.LeftOuter)
in
    Joined;
"""
        md = export_workbook_markdown(
            "Sample.xlsb",
            code,
            query_groups={"PO": "Helper Query"},
            query_destinations={"PO": "Connection Only", "Report": "Table: Report!Report"},
        )
        self.assertIn("# Power Query Documentation — Sample.xlsb", md)
        self.assertIn("## 1. Queries Overview", md)
        self.assertIn("| `PO` | Helper Query | Connection Only | — |", md)
        self.assertIn("| `Report` | Other Queries | Table: Report!Report | `PO` |", md)
        self.assertIn("```mermaid", md)
        self.assertIn("### 📁 Helper Query", md)
        self.assertIn("```powerquery", md)

    def test_export_single_query_markdown_and_backtick_fence(self):
        md = export_single_query_markdown(
            "Notes",
            'let msg = "contains ``` triple backticks" in msg',
            group="Helper Query",
            destination="Connection Only",
            upstream={"PO"},
        )
        self.assertIn("# Power Query: Notes", md)
        self.assertIn("**Query Group**: `Helper Query`", md)
        self.assertIn("````powerquery", md)


if __name__ == "__main__":
    unittest.main()
