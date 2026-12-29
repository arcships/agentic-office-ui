#!/usr/bin/env node
/**
 * Deterministic Editing Benchmark Corpus Generator
 *
 * Generates self-contained, zero-dependency, byte-reproducible synthetic Office
 * fixtures (DOCX, XLSX, PPTX, OFD) plus 10 fault-injected validation fixtures
 * under `tests/editing-benchmark-corpus/files/`, and updates
 * `tests/editing-benchmark-corpus/manifest.json`.
 *
 * Uses only Node.js built-ins (`node:fs`, `node:path`, `node:crypto`, `node:zlib`).
 * Re-running this script produces 100% byte-identical ZIP archives and SHA-256s.
 */

import { createHash } from "node:crypto";
import { mkdirSync, readFileSync, rmSync, statSync, writeFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { deflateRawSync } from "node:zlib";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const REPO_ROOT = path.resolve(__dirname, "../..");
const CORPUS_ROOT = path.join(REPO_ROOT, "tests", "editing-benchmark-corpus");
const FILES_DIR = path.join(CORPUS_ROOT, "files");
const FAULT_DIR = path.join(FILES_DIR, "fault-injected");
const MANIFEST_PATH = path.join(CORPUS_ROOT, "manifest.json");

const FIXED_GENERATED_AT = "2026-01-01T00:00:00.000Z";
const FIXED_DOS_TIME = 0x0000; // 00:00:00
const FIXED_DOS_DATE = 0x0021; // 1980-01-01

// ---------------------------------------------------------------------------
// Deterministic CRC-32 & Minimal ZIP Writer (zero dependencies)
// ---------------------------------------------------------------------------

const CRC32_TABLE = new Uint32Array(256);
for (let i = 0; i < 256; i++) {
  let c = i;
  for (let j = 0; j < 8; j++) {
    c = (c & 1) !== 0 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  }
  CRC32_TABLE[i] = c >>> 0;
}

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c = CRC32_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  }
  return (c ^ 0xffffffff) >>> 0;
}

function sha256Hex(buf) {
  return createHash("sha256").update(buf).digest("hex");
}

/**
 * Create a strictly deterministic ZIP archive from an entry map `{ [posixPath]: string | Buffer }`.
 * Entries are sorted lexicographically by POSIX path, compressed with deflate level 9
 * (falling back to store if deflate is not smaller), and stamped with a fixed DOS date.
 */
function buildDeterministicZip(entries) {
  const keys = Object.keys(entries).sort((a, b) => (a < b ? -1 : a > b ? 1 : 0));
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const rawName of keys) {
    const posixName = rawName.replaceAll("\\", "/").replace(/^\/+/, "");
    const nameBuf = Buffer.from(posixName, "utf8");
    const rawVal = entries[rawName];
    const dataBuf = Buffer.isBuffer(rawVal) ? rawVal : Buffer.from(rawVal, "utf8");
    const crc = crc32(dataBuf);
    const deflated = deflateRawSync(dataBuf, { level: 9 });
    const useDeflate = deflated.length < dataBuf.length;
    const method = useDeflate ? 8 : 0;
    const compBuf = useDeflate ? deflated : dataBuf;

    // Local file header (30 bytes + name)
    const localHdr = Buffer.alloc(30);
    localHdr.writeUInt32LE(0x04034b50, 0);
    localHdr.writeUInt16LE(20, 4); // version needed
    localHdr.writeUInt16LE(0x0800, 6); // UTF-8 flag
    localHdr.writeUInt16LE(method, 8);
    localHdr.writeUInt16LE(FIXED_DOS_TIME, 10);
    localHdr.writeUInt16LE(FIXED_DOS_DATE, 12);
    localHdr.writeUInt32LE(crc, 14);
    localHdr.writeUInt32LE(compBuf.length, 18);
    localHdr.writeUInt32LE(dataBuf.length, 22);
    localHdr.writeUInt16LE(nameBuf.length, 26);
    localHdr.writeUInt16LE(0, 28); // extra len

    localParts.push(localHdr, nameBuf, compBuf);

    // Central directory header (46 bytes + name)
    const cdHdr = Buffer.alloc(46);
    cdHdr.writeUInt32LE(0x02014b50, 0);
    cdHdr.writeUInt16LE(20, 4); // version made by
    cdHdr.writeUInt16LE(20, 6); // version needed
    cdHdr.writeUInt16LE(0x0800, 8); // UTF-8 flag
    cdHdr.writeUInt16LE(method, 10);
    cdHdr.writeUInt16LE(FIXED_DOS_TIME, 12);
    cdHdr.writeUInt16LE(FIXED_DOS_DATE, 14);
    cdHdr.writeUInt32LE(crc, 16);
    cdHdr.writeUInt32LE(compBuf.length, 20);
    cdHdr.writeUInt32LE(dataBuf.length, 24);
    cdHdr.writeUInt16LE(nameBuf.length, 28);
    cdHdr.writeUInt16LE(0, 30); // extra len
    cdHdr.writeUInt16LE(0, 32); // comment len
    cdHdr.writeUInt16LE(0, 34); // disk start
    cdHdr.writeUInt16LE(0, 36); // internal attr
    cdHdr.writeUInt32LE(0, 38); // external attr
    cdHdr.writeUInt32LE(offset, 42);

    centralParts.push(cdHdr, nameBuf);
    offset += localHdr.length + nameBuf.length + compBuf.length;
  }

  const centralSize = centralParts.reduce((acc, b) => acc + b.length, 0);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(0, 4); // disk num
  eocd.writeUInt16LE(0, 6); // cd disk
  eocd.writeUInt16LE(keys.length, 8);
  eocd.writeUInt16LE(keys.length, 10);
  eocd.writeUInt32LE(centralSize, 12);
  eocd.writeUInt32LE(offset, 16);
  eocd.writeUInt16LE(0, 20); // comment len

  return Buffer.concat([...localParts, ...centralParts, eocd]);
}

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

function writeFixture(relPath, entries) {
  const fullPath = path.join(REPO_ROOT, relPath);
  mkdirSync(path.dirname(fullPath), { recursive: true });
  const zip = buildDeterministicZip(entries);
  writeFileSync(fullPath, zip);
  return {
    path: relPath.replaceAll("\\", "/"),
    bytes: zip.length,
    sha256: sha256Hex(zip),
  };
}

// ---------------------------------------------------------------------------
// 1. DOCX Fixture: tpl-contract-split-runs.docx
// ---------------------------------------------------------------------------

function createDocxEntries() {
  return {
    "[Content_Types].xml":
      XML_DECL +
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
  <Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
  <Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
  <Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>
</Types>`,

    "_rels/.rels":
      XML_DECL +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/>
</Relationships>`,

    "docProps/core.xml":
      XML_DECL +
      `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>Master Service Agreement Template</dc:title>
  <dc:creator>Benchmark Corpus Generator</dc:creator>
  <dcterms:created xsi:type="dcterms:W3CDTF">${FIXED_GENERATED_AT}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">${FIXED_GENERATED_AT}</dcterms:modified>
</cp:coreProperties>`,

    "docProps/app.xml":
      XML_DECL +
      `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>AgenticOfficeBenchmark</Application>
  <AppVersion>1.0000</AppVersion>
</Properties>`,

    "docProps/custom.xml":
      XML_DECL +
      `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="CorpusUntouchedMarker">
    <vt:lpwstr>DOCX_CUSTOM_XML_BLAST_RADIUS_GUARD_2026</vt:lpwstr>
  </property>
  <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="TemplateVersion">
    <vt:lpwstr>1.0.0</vt:lpwstr>
  </property>
</Properties>`,

    "word/_rels/document.xml.rels":
      XML_DECL +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>
</Relationships>`,

    "word/styles.xml":
      XML_DECL +
      `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft YaHei" w:cs="Calibri"/>
        <w:sz w:val="22"/>
        <w:szCs w:val="22"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/></w:pPr>
    <w:rPr><w:b/><w:color w:val="1F4E79"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="AppendixStyled">
    <w:name w:val="Appendix Styled"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:shd w:val="clear" w:color="auto" w:fill="F2F4F8"/><w:ind w:left="240" w:right="240"/></w:pPr>
    <w:rPr><w:i/><w:color w:val="334155"/><w:sz w:val="20"/></w:rPr>
  </w:style>
  <w:style w:type="table" w:default="1" w:styleId="TableGrid">
    <w:name w:val="Table Grid"/>
    <w:tblPr>
      <w:tblBorders>
        <w:top w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>
        <w:left w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>
        <w:bottom w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>
        <w:right w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>
        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>
        <w:insideV w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>
      </w:tblBorders>
    </w:tblPr>
  </w:style>
</w:styles>`,

    "word/settings.xml":
      XML_DECL +
      `<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:zoom w:percent="100"/>
  <w:defaultTabStop w:val="720"/>
  <w:compat>
    <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>
  </w:compat>
</w:settings>`,

    "word/fontTable.xml":
      XML_DECL +
      `<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:font w:name="Calibri"/>
  <w:font w:name="Microsoft YaHei"/>
</w:fonts>`,

    "word/header1.xml":
      XML_DECL +
      `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr><w:jc w:val="right"/></w:pPr>
    <w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve">Contract Ref: {{contract_id}}</w:t></w:r>
  </w:p>
</w:hdr>`,

    "word/footer1.xml":
      XML_DECL +
      `<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr><w:jc w:val="center"/></w:pPr>
    <w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve">Confidential — Page </w:t></w:r>
    <w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>
  </w:p>
</w:ftr>`,

    "word/comments.xml":
      XML_DECL +
      `<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="0" w:author="Legal Counsel" w:date="${FIXED_GENERATED_AT}" w:initials="LC">
    <w:p>
      <w:r><w:t>Confirm split-run placeholder replacement preserves bold formatting and custom XML.</w:t></w:r>
    </w:p>
  </w:comment>
</w:comments>`,

    "word/document.xml":
      XML_DECL +
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>Master Service Agreement</w:t></w:r>
    </w:p>
    <w:p>
      <w:bookmarkStart w:id="1" w:name="bm_clause_1"/>
      <w:r><w:t xml:space="preserve">This Agreement is entered into by and between </w:t></w:r>
      <w:commentRangeStart w:id="0"/>
      <w:r><w:rPr><w:b/></w:rPr><w:t>{{com</w:t></w:r>
      <w:r><w:rPr><w:b/><w:color w:val="1D4ED8"/></w:rPr><w:t>pany_</w:t></w:r>
      <w:r><w:rPr><w:b/></w:rPr><w:t>name}}</w:t></w:r>
      <w:commentRangeEnd w:id="0"/>
      <w:r><w:commentReference w:id="0"/></w:r>
      <w:r><w:t xml:space="preserve"> and Arcships Labs. Total contract value: </w:t></w:r>
      <w:r><w:rPr><w:b/></w:rPr><w:t>{{tot</w:t></w:r>
      <w:r><w:t>al_am</w:t></w:r>
      <w:r><w:rPr><w:b/></w:rPr><w:t>ount}}</w:t></w:r>
      <w:r><w:t>.</w:t></w:r>
      <w:bookmarkEnd w:id="1"/>
    </w:p>
    <w:p>
      <w:r><w:t>Schedule of Line Items (Template Repeat Block):</w:t></w:r>
    </w:p>
    <w:tbl>
      <w:tblPr>
        <w:tblStyle w:val="TableGrid"/>
        <w:tblW w:w="9000" w:type="dxa"/>
      </w:tblPr>
      <w:tblGrid>
        <w:gridCol w:w="4500"/>
        <w:gridCol w:w="2000"/>
        <w:gridCol w:w="2500"/>
      </w:tblGrid>
      <w:tr>
        <w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Item</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Qty</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2500" w:type="dxa"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Price</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>{{#line_items}}{{item}}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>{{qty}}</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="2500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>{{price}}{{/line_items}}</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p>
      <w:r><w:t>CJK Mixed Verification: 合同金额与条款确认（Unicode UTF-16 offset 🚀 test）。</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:pStyle w:val="AppendixStyled"/></w:pPr>
      <w:r><w:t>Appendix A (Untouched Clause): APPENDIX_UNTOUCHED_MARKER_2026 — Do not alter formatting or bytes during targeted edits.</w:t></w:r>
    </w:p>
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rId4"/>
      <w:footerReference w:type="default" r:id="rId5"/>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`,
  };
}

// ---------------------------------------------------------------------------
// 2. XLSX Fixture: model-financial-v1.xlsx
// ---------------------------------------------------------------------------

function createXlsxEntries() {
  const strings = [
    "Financial Model Assumptions", // 0
    "Parameter", // 1
    "Value", // 2
    "Notes", // 3
    "GrowthRate", // 4
    "Annual baseline growth rate", // 5
    "TaxRate", // 6
    "Effective corporate tax rate", // 7
    "Quarterly Revenue Forecast", // 8
    "Period", // 9
    "Base Revenue", // 10
    "Projected Revenue", // 11
    "Q1", // 12
    "Q2", // 13
    "Q3", // 14
    "Total", // 15
    "Executive Financial Summary", // 16
    "Metric", // 17
    "Amount (USD)", // 18
    "Total Base Revenue", // 19
    "Incremental Growth", // 20
    "Projected Gross Revenue", // 21
    "Projected Net Revenue", // 22
    "Audit Untouched Ledger", // 23
    "Record ID", // 24
    "Checksum", // 25
    "AUD-001", // 26
    "XLSX_AUDIT_UNTOUCHED_MARKER_2026", // 27
  ];

  const sharedStringsXml =
    XML_DECL +
    `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${strings.length}" uniqueCount="${strings.length}">\n` +
    strings.map((s) => `  <si><t>${s}</t></si>`).join("\n") +
    `\n</sst>`;

  return {
    "[Content_Types].xml":
      XML_DECL +
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet4.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>`,

    "_rels/.rels":
      XML_DECL +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>`,

    "docProps/core.xml":
      XML_DECL +
      `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>Financial Forecast Benchmark Model v1</dc:title>
  <dc:creator>Benchmark Corpus Generator</dc:creator>
  <dcterms:created xsi:type="dcterms:W3CDTF">${FIXED_GENERATED_AT}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">${FIXED_GENERATED_AT}</dcterms:modified>
</cp:coreProperties>`,

    "docProps/app.xml":
      XML_DECL +
      `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>AgenticOfficeBenchmark</Application>
</Properties>`,

    "xl/workbook.xml":
      XML_DECL +
      `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <workbookPr/>
  <sheets>
    <sheet name="Assumptions" sheetId="1" r:id="rId1"/>
    <sheet name="Forecast" sheetId="2" r:id="rId2"/>
    <sheet name="Summary" sheetId="3" r:id="rId3"/>
    <sheet name="AuditUntouched" sheetId="4" r:id="rId4"/>
  </sheets>
  <definedNames>
    <definedName name="GrowthRate">Assumptions!$B$2</definedName>
  </definedNames>
  <calcPr calcId="191029" fullCalcOnLoad="1"/>
</workbook>`,

    "xl/_rels/workbook.xml.rels":
      XML_DECL +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet4.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>`,

    "xl/styles.xml":
      XML_DECL +
      `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="2">
    <numFmt numFmtId="164" formatCode="#,##0.00"/>
    <numFmt numFmtId="165" formatCode="0.00%"/>
  </numFmts>
  <fonts count="2">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFCBD5E1"/></left>
      <right style="thin"><color rgb="FFCBD5E1"/></right>
      <top style="thin"><color rgb="FFCBD5E1"/></top>
      <bottom style="thin"><color rgb="FFCBD5E1"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="4">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>`,

    "xl/sharedStrings.xml": sharedStringsXml,

    "xl/worksheets/sheet1.xml":
      XML_DECL +
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:D3"/>
  <cols>
    <col min="1" max="1" width="22" customWidth="1"/>
    <col min="2" max="2" width="16" customWidth="1"/>
    <col min="3" max="4" width="28" customWidth="1"/>
  </cols>
  <sheetData>
    <row r="1">
      <c r="A1" s="1" t="s"><v>0</v></c>
      <c r="B1" s="1"/>
      <c r="C1" s="1"/>
      <c r="D1" s="1"/>
    </row>
    <row r="2">
      <c r="A2" t="s"><v>4</v></c>
      <c r="B2" s="3"><v>0.15</v></c>
      <c r="C2" t="s"><v>5</v></c>
    </row>
    <row r="3">
      <c r="A3" t="s"><v>6</v></c>
      <c r="B3" s="3"><v>0.08</v></c>
      <c r="C3" t="s"><v>7</v></c>
    </row>
  </sheetData>
  <mergeCells count="1">
    <mergeCell ref="A1:D1"/>
  </mergeCells>
</worksheet>`,

    "xl/worksheets/sheet2.xml":
      XML_DECL +
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:D5"/>
  <cols>
    <col min="1" max="1" width="16" customWidth="1"/>
    <col min="2" max="3" width="20" customWidth="1"/>
    <col min="4" max="4" width="16" customWidth="1"/>
  </cols>
  <sheetData>
    <row r="1">
      <c r="A1" s="1" t="s"><v>9</v></c>
      <c r="B1" s="1" t="s"><v>10</v></c>
      <c r="C1" s="1" t="s"><v>11</v></c>
      <c r="D1" s="1" t="s"><v>3</v></c>
    </row>
    <row r="2">
      <c r="A2" t="s"><v>12</v></c>
      <c r="B2" s="2"><v>100</v></c>
      <c r="C2" s="2"><f>B2*(1+GrowthRate)</f><v>115</v></c>
    </row>
    <row r="3">
      <c r="A3" t="s"><v>13</v></c>
      <c r="B3" s="2"><v>120</v></c>
      <c r="C3" s="2"><f>B3*(1+GrowthRate)</f><v>138</v></c>
    </row>
    <row r="4">
      <c r="A4" t="s"><v>14</v></c>
      <c r="B4" s="2"><v>150</v></c>
      <c r="C4" s="2"><f>B4*(1+GrowthRate)</f><v>172.5</v></c>
    </row>
    <row r="5">
      <c r="A5" t="s"><v>15</v></c>
      <c r="B5" s="2"><f>SUM(B2:B4)</f><v>370</v></c>
      <c r="C5" s="2"><f>SUM(C2:C4)</f><v>425.5</v></c>
    </row>
  </sheetData>
</worksheet>`,

    "xl/worksheets/sheet3.xml":
      XML_DECL +
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:D5"/>
  <cols>
    <col min="1" max="1" width="28" customWidth="1"/>
    <col min="2" max="2" width="20" customWidth="1"/>
    <col min="3" max="4" width="16" customWidth="1"/>
  </cols>
  <sheetData>
    <row r="1">
      <c r="A1" s="1" t="s"><v>16</v></c>
      <c r="B1" s="1"/>
      <c r="C1" s="1"/>
      <c r="D1" s="1"/>
    </row>
    <row r="2">
      <c r="A2" t="s"><v>19</v></c>
      <c r="B2" s="2"><f>SUM(Forecast!B2:B4)</f><v>370</v></c>
    </row>
    <row r="3">
      <c r="A3" t="s"><v>20</v></c>
      <c r="B3" s="2"><f>Forecast!B5*Assumptions!B2</f><v>55.5</v></c>
    </row>
    <row r="4">
      <c r="A4" t="s"><v>21</v></c>
      <c r="B4" s="2"><f>B2+B3</f><v>425.5</v></c>
    </row>
    <row r="5">
      <c r="A5" t="s"><v>22</v></c>
      <c r="B5" s="2"><f>B4*(1-Assumptions!B3)</f><v>391.46</v></c>
    </row>
  </sheetData>
  <mergeCells count="1">
    <mergeCell ref="A1:D1"/>
  </mergeCells>
</worksheet>`,

    "xl/worksheets/sheet4.xml":
      XML_DECL +
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:C2"/>
  <cols>
    <col min="1" max="1" width="16" customWidth="1"/>
    <col min="2" max="2" width="38" customWidth="1"/>
    <col min="3" max="3" width="16" customWidth="1"/>
  </cols>
  <sheetData>
    <row r="1">
      <c r="A1" s="1" t="s"><v>24</v></c>
      <c r="B1" s="1" t="s"><v>25</v></c>
      <c r="C1" s="1" t="s"><v>2</v></c>
    </row>
    <row r="2">
      <c r="A2" t="s"><v>26</v></c>
      <c r="B2" t="s"><v>27</v></c>
      <c r="C2" s="2"><v>42</v></c>
    </row>
  </sheetData>
</worksheet>`,
  };
}

// ---------------------------------------------------------------------------
// 3. PPTX Fixture: tpl-qbr-deck.pptx
// ---------------------------------------------------------------------------

function createPptxEntries() {
  const theme1 =
    XML_DECL +
    `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="BenchmarkTheme">
  <a:themeElements>
    <a:clrScheme name="Benchmark">
      <a:dk1><a:srgbClr val="0F172A"/></a:dk1>
      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1E293B"/></a:dk2>
      <a:lt2><a:srgbClr val="F1F5F9"/></a:lt2>
      <a:accent1><a:srgbClr val="2563EB"/></a:accent1>
      <a:accent2><a:srgbClr val="0D9488"/></a:accent2>
      <a:accent3><a:srgbClr val="D97706"/></a:accent3>
      <a:accent4><a:srgbClr val="DC2626"/></a:accent4>
      <a:accent5><a:srgbClr val="7C3AED"/></a:accent5>
      <a:accent6><a:srgbClr val="475569"/></a:accent6>
      <a:hlink><a:srgbClr val="2563EB"/></a:hlink>
      <a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Benchmark">
      <a:majorFont><a:latin typeface="Calibri"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface="Calibri"/></a:majorFont>
      <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface="Calibri"/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Benchmark">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:fillStyleLst>
      <a:lnStyleLst>
        <a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
      </a:lnStyleLst>
      <a:effectStyleLst>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
      </a:effectStyleLst>
      <a:bgFillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>`;

  const slide1 =
    XML_DECL +
    `<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="685800" y="457200"/><a:ext cx="10820400" cy="914400"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" sz="3600" b="1"><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill></a:rPr><a:t>{{quarter}} Quarterly Business Review</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Revenue Card"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="685800" y="1600200"/><a:ext cx="4572000" cy="1371600"/></a:xfrm>
          <a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>
          <a:solidFill><a:srgbClr val="EFF6FF"/></a:solidFill>
          <a:ln w="12700"><a:solidFill><a:srgbClr val="2563EB"/></a:solidFill></a:ln>
        </p:spPr>
        <p:txBody>
          <a:bodyPr lIns="182880" rIns="182880" tIns="137160" bIns="137160"/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" sz="1800" b="1"><a:solidFill><a:srgbClr val="1D4ED8"/></a:solidFill></a:rPr><a:t>Headline Revenue: {{revenue}}</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
      <p:graphicFrame>
        <p:nvGraphicFramePr><p:cNvPr id="4" name="KPI Table"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>
        <p:xfrm><a:off x="685800" y="3429000"/><a:ext cx="9144000" cy="1828800"/></p:xfrm>
        <a:graphic>
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
            <a:tbl>
              <a:tblPr firstRow="1"/>
              <a:tblGrid><a:gridCol w="4572000"/><a:gridCol w="4572000"/></a:tblGrid>
              <a:tr h="914400">
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1600" b="1"/><a:t>Metric</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1600" b="1"/><a:t>Value</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
              </a:tr>
              <a:tr h="914400">
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1600"/><a:t>{{quarter}} Revenue</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1600"/><a:t>{{revenue}}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
              </a:tr>
            </a:tbl>
          </a:graphicData>
        </a:graphic>
      </p:graphicFrame>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`;

  const slide2 =
    XML_DECL +
    `<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Animated Banner"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="914400" y="1828800"/><a:ext cx="10363200" cy="1828800"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:solidFill><a:srgbClr val="F0FDF4"/></a:solidFill>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" sz="2800" b="1"><a:solidFill><a:srgbClr val="166534"/></a:solidFill></a:rPr><a:t>Animation Timing Preservation Slide</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
  <p:timing>
    <p:tnLst>
      <p:par>
        <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
          <p:childTnLst>
            <p:seq concurrent="1" nextAc="seek">
              <p:cTn id="2" dur="indefinite" nodeType="mainSeq">
                <p:childTnLst>
                  <p:par>
                    <p:cTn id="3" fill="hold">
                      <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                      <p:childTnLst>
                        <p:par>
                          <p:cTn id="4" fill="hold" presetID="10" presetClass="entr" presetSubtype="0" grpId="0" nodeType="clickEffect">
                            <p:childTnLst>
                              <p:animEffect transition="in" filter="fade">
                                <p:cBhvr>
                                  <p:cTn id="5" dur="500"/>
                                  <p:tgtEl><p:spTgt spid="2"/></p:tgtEl>
                                </p:cBhvr>
                              </p:animEffect>
                            </p:childTnLst>
                          </p:cTn>
                        </p:par>
                      </p:childTnLst>
                    </p:cTn>
                  </p:par>
                </p:childTnLst>
              </p:cTn>
              <p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>
              <p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>
            </p:seq>
          </p:childTnLst>
        </p:cTn>
      </p:par>
    </p:tnLst>
  </p:timing>
</p:sld>`;

  const slide3 =
    XML_DECL +
    `<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Untouched Appendix"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="914400" y="1828800"/><a:ext cx="10363200" cy="1828800"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" sz="2400"/><a:t>SLIDE3_UNTOUCHED_MARKER_2026 — Blast-Radius Guard</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`;

  return {
    "[Content_Types].xml":
      XML_DECL +
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>
  <Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>
  <Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide3.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/notesSlides/notesSlide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>`,

    "_rels/.rels":
      XML_DECL +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>`,

    "docProps/core.xml":
      XML_DECL +
      `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>QBR Deck Benchmark Template</dc:title>
  <dc:creator>Benchmark Corpus Generator</dc:creator>
  <dcterms:created xsi:type="dcterms:W3CDTF">${FIXED_GENERATED_AT}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">${FIXED_GENERATED_AT}</dcterms:modified>
</cp:coreProperties>`,

    "docProps/app.xml":
      XML_DECL +
      `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>AgenticOfficeBenchmark</Application>
  <Slides>3</Slides>
  <Notes>1</Notes>
</Properties>`,

    "ppt/presentation.xml":
      XML_DECL +
      `<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>
    <p:sldId id="256" r:id="rId2"/>
    <p:sldId id="257" r:id="rId3"/>
    <p:sldId id="258" r:id="rId4"/>
  </p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
  <p:notesSz cx="6858000" cy="9144000"/>
  <p:defaultTextStyle>
    <a:defPPr><a:defRPr lang="en-US"/></a:defPPr>
    <a:lvl1pPr marL="0" algn="l"><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr>
  </p:defaultTextStyle>
</p:presentation>`,

    "ppt/_rels/presentation.xml.rels":
      XML_DECL +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide3.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>
  <Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>
  <Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
  <Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>
</Relationships>`,

    "ppt/presProps.xml":
      XML_DECL +
      `<p:presentationPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`,

    "ppt/viewProps.xml":
      XML_DECL +
      `<p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" lastView="sldThumbnailView"><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:slideViewPr><p:cSldViewPr snapToGrid="0" snapToObjects="1"><p:cViewPr varScale="1"><p:scale><a:sx n="100" d="100"/><a:sy n="100" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr></p:cSldViewPr></p:slideViewPr><p:notesTextViewPr><p:cViewPr><p:scale><a:sx n="100" d="100"/><a:sy n="100" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr></p:notesTextViewPr><p:gridSpacing cx="76200" cy="76200"/></p:viewPr>`,

    "ppt/tableStyles.xml":
      XML_DECL +
      `<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`,

    "ppt/theme/theme1.xml": theme1,

    "ppt/slideMasters/slideMaster1.xml":
      XML_DECL +
      `<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
  <p:txStyles>
    <p:titleStyle><a:lvl1pPr algn="l"><a:defRPr sz="3600" b="1"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/><a:ea typeface="+mj-ea"/></a:defRPr></a:lvl1pPr></p:titleStyle>
    <p:bodyStyle><a:lvl1pPr marL="0" indent="0"><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/></a:defRPr></a:lvl1pPr></p:bodyStyle>
    <p:otherStyle><a:defPPr><a:defRPr lang="en-US"/></a:defPPr></p:otherStyle>
  </p:txStyles>
</p:sldMaster>`,

    "ppt/slideMasters/_rels/slideMaster1.xml.rels":
      XML_DECL +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>`,

    "ppt/slideLayouts/slideLayout1.xml":
      XML_DECL +
      `<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`,

    "ppt/slideLayouts/_rels/slideLayout1.xml.rels":
      XML_DECL +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`,

    "ppt/slides/slide1.xml": slide1,
    "ppt/slides/_rels/slide1.xml.rels":
      XML_DECL +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/>
</Relationships>`,

    "ppt/notesSlides/notesSlide1.xml":
      XML_DECL +
      `<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" sz="1200"/><a:t>Presenter notes for {{quarter}} — highlight {{revenue}} growth vs forecast.</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:notes>`,

    "ppt/notesSlides/_rels/notesSlide1.xml.rels":
      XML_DECL +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide1.xml"/>
</Relationships>`,

    "ppt/slides/slide2.xml": slide2,
    "ppt/slides/_rels/slide2.xml.rels":
      XML_DECL +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`,

    "ppt/slides/slide3.xml": slide3,
    "ppt/slides/_rels/slide3.xml.rels":
      XML_DECL +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`,
  };
}

// ---------------------------------------------------------------------------
// 4. OFD Fixture: tpl-notice-unsigned.ofd (GB/T 33190)
// ---------------------------------------------------------------------------

function createOfdEntries() {
  return {
    "OFD.xml":
      XML_DECL +
      `<ofd:OFD xmlns:ofd="http://www.ofdspec.org/2016" Version="1.1" DocType="OFD">
  <ofd:DocBody>
    <ofd:DocInfo>
      <ofd:DocID>urn:uuid:00000000-0000-4000-8000-000000002026</ofd:DocID>
      <ofd:Title>Unsigned Notice Template</ofd:Title>
      <ofd:Author>Benchmark Corpus Generator</ofd:Author>
      <ofd:CreationDate>2026-01-01</ofd:CreationDate>
    </ofd:DocInfo>
    <ofd:DocRoot>Doc_0/Document.xml</ofd:DocRoot>
  </ofd:DocBody>
</ofd:OFD>`,

    "Doc_0/Document.xml":
      XML_DECL +
      `<ofd:Document xmlns:ofd="http://www.ofdspec.org/2016">
  <ofd:CommonData>
    <ofd:MaxUnitID>20</ofd:MaxUnitID>
    <ofd:PageArea>
      <ofd:PhysicalBox>0 0 210 297</ofd:PhysicalBox>
    </ofd:PageArea>
    <ofd:PublicRes>PublicRes.xml</ofd:PublicRes>
  </ofd:CommonData>
  <ofd:Pages>
    <ofd:Page ID="1" BaseLoc="Pages/Page_0/Content.xml"/>
  </ofd:Pages>
</ofd:Document>`,

    "Doc_0/PublicRes.xml":
      XML_DECL +
      `<ofd:Res xmlns:ofd="http://www.ofdspec.org/2016" BaseLoc="Res">
  <ofd:Fonts>
    <ofd:Font ID="2" FontName="SimSun" FamilyName="SimSun"/>
    <ofd:Font ID="3" FontName="SimHei" FamilyName="SimHei"/>
  </ofd:Fonts>
</ofd:Res>`,

    "Doc_0/Pages/Page_0/Content.xml":
      XML_DECL +
      `<ofd:Page xmlns:ofd="http://www.ofdspec.org/2016">
  <ofd:Area>
    <ofd:PhysicalBox>0 0 210 297</ofd:PhysicalBox>
  </ofd:Area>
  <ofd:Content>
    <ofd:Layer ID="10" Type="Body">
      <ofd:PathObject ID="11" Boundary="20 30 170 0.8" Stroke="true" Fill="false" LineWidth="0.6">
        <ofd:StrokeColor Value="204 0 0"/>
        <ofd:AbbreviatedData>M 0 0 L 170 0</ofd:AbbreviatedData>
      </ofd:PathObject>
      <ofd:TextObject ID="12" Boundary="20 18 170 10" Font="3" Size="6">
        <ofd:FillColor Value="204 0 0"/>
        <ofd:TextCode X="0" Y="7">关于系统化文档编辑基准测试的通知</ofd:TextCode>
      </ofd:TextObject>
      <ofd:TextObject ID="13" Boundary="20 38 170 8" Font="2" Size="4">
        <ofd:FillColor Value="0 0 0"/>
        <ofd:TextCode X="0" Y="5">发文字号：{{doc_no}}</ofd:TextCode>
      </ofd:TextObject>
      <ofd:TextObject ID="14" Boundary="20 52 170 8" Font="2" Size="4">
        <ofd:FillColor Value="0 0 0"/>
        <ofd:TextCode X="0" Y="5">发布机构：{{org_name}}</ofd:TextCode>
      </ofd:TextObject>
      <ofd:TextObject ID="15" Boundary="20 72 170 12" Font="2" Size="3.8">
        <ofd:FillColor Value="51 65 85"/>
        <ofd:TextCode X="0" Y="5">OFD_UNTOUCHED_FOOTER_2026 — Unsigned editable notice fixture.</ofd:TextCode>
      </ofd:TextObject>
    </ofd:Layer>
  </ofd:Content>
</ofd:Page>`,
  };
}

// ---------------------------------------------------------------------------
// 5. 10 Fault-Injected Artifacts (P5 validate recall/precision)
// ---------------------------------------------------------------------------

function generateFaultInjected() {
  const results = [];

  // F01: DOCX broken .rels
  {
    const entries = createDocxEntries();
    entries["word/_rels/document.xml.rels"] = entries["word/_rels/document.xml.rels"].replace(
      'Target="header1.xml"',
      'Target="missing-header-404.xml"',
    );
    const meta = writeFixture("tests/editing-benchmark-corpus/files/fault-injected/fault-01-docx-broken-rels.docx", entries);
    results.push({
      id: "F01",
      format: "docx",
      faultClass: "broken_relationship",
      ...meta,
      expectedRuleCodeHint: "BROKEN_REL",
      description: "word/_rels/document.xml.rels references nonexistent missing-header-404.xml.",
    });
  }

  // F02: DOCX malformed XML
  {
    const entries = createDocxEntries();
    entries["word/document.xml"] = entries["word/document.xml"].replace("</w:body>", "<w:p><w:r><w:t>Unclosed</w:body>");
    const meta = writeFixture("tests/editing-benchmark-corpus/files/fault-injected/fault-02-docx-malformed-xml.docx", entries);
    results.push({
      id: "F02",
      format: "docx",
      faultClass: "malformed_xml",
      ...meta,
      expectedRuleCodeHint: "MALFORMED_XML",
      description: "word/document.xml contains unclosed <w:p>/<w:r>/<w:t> elements.",
    });
  }

  // F03: DOCX missing [Content_Types] override
  {
    const entries = createDocxEntries();
    entries["[Content_Types].xml"] = entries["[Content_Types].xml"].replace(
      /\s*<Override PartName="\/word\/document\.xml"[^>]*\/>/,
      "",
    );
    const meta = writeFixture("tests/editing-benchmark-corpus/files/fault-injected/fault-03-docx-missing-content-type.docx", entries);
    results.push({
      id: "F03",
      format: "docx",
      faultClass: "missing_content_type",
      ...meta,
      expectedRuleCodeHint: "MISSING_CONTENT_TYPE",
      description: "[Content_Types].xml omits Override entry for /word/document.xml.",
    });
  }

  // F04: DOCX empty heading & broken table cell (missing required <w:p>)
  {
    const entries = createDocxEntries();
    entries["word/document.xml"] = entries["word/document.xml"].replace(
      "<w:sectPr>",
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr></w:p>
    <w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/></w:tc></w:tr></w:tbl>
    <w:sectPr>`,
    );
    const meta = writeFixture("tests/editing-benchmark-corpus/files/fault-injected/fault-04-docx-broken-table.docx", entries);
    results.push({
      id: "F04",
      format: "docx",
      faultClass: "broken_table_and_empty_heading",
      ...meta,
      expectedRuleCodeHint: "INVALID_TABLE_STRUCTURE",
      description: "Contains empty Heading1 paragraph and <w:tc> without required child <w:p>.",
    });
  }

  // F05: XLSX #DIV/0! formula error
  {
    const entries = createXlsxEntries();
    entries["xl/worksheets/sheet2.xml"] = entries["xl/worksheets/sheet2.xml"].replace(
      "<f>SUM(B2:B4)</f><v>370</v>",
      '<f>1/0</f><v>#DIV/0!</v>',
    ).replace(
      '<c r="B5" s="2"><f>1/0</f><v>#DIV/0!</v></c>',
      '<c r="B5" s="2" t="e"><f>1/0</f><v>#DIV/0!</v></c>',
    );
    const meta = writeFixture("tests/editing-benchmark-corpus/files/fault-injected/fault-05-xlsx-div0-error.xlsx", entries);
    results.push({
      id: "F05",
      format: "xlsx",
      faultClass: "formula_div0",
      ...meta,
      expectedRuleCodeHint: "FORMULA_ERROR_DIV0",
      description: "Forecast!B5 evaluates =1/0 yielding #DIV/0! error.",
    });
  }

  // F06: XLSX #REF! formula error
  {
    const entries = createXlsxEntries();
    entries["xl/worksheets/sheet3.xml"] = entries["xl/worksheets/sheet3.xml"].replace(
      '<c r="B4" s="2"><f>B2+B3</f><v>425.5</v></c>',
      '<c r="B4" s="2" t="e"><f>#REF!+B3</f><v>#REF!</v></c>',
    );
    const meta = writeFixture("tests/editing-benchmark-corpus/files/fault-injected/fault-06-xlsx-ref-error.xlsx", entries);
    results.push({
      id: "F06",
      format: "xlsx",
      faultClass: "formula_ref",
      ...meta,
      expectedRuleCodeHint: "FORMULA_ERROR_REF",
      description: "Summary!B4 contains broken reference =#REF!+B3 yielding #REF! error.",
    });
  }

  // F07: XLSX #NAME? formula error
  {
    const entries = createXlsxEntries();
    entries["xl/worksheets/sheet3.xml"] = entries["xl/worksheets/sheet3.xml"].replace(
      '<c r="B5" s="2"><f>B4*(1-Assumptions!B3)</f><v>391.46</v></c>',
      '<c r="B5" s="2" t="e"><f>NO_SUCH_FUNC(B4)</f><v>#NAME?</v></c>',
    );
    const meta = writeFixture("tests/editing-benchmark-corpus/files/fault-injected/fault-07-xlsx-name-error.xlsx", entries);
    results.push({
      id: "F07",
      format: "xlsx",
      faultClass: "formula_name",
      ...meta,
      expectedRuleCodeHint: "FORMULA_ERROR_NAME",
      description: "Summary!B5 invokes unknown function NO_SUCH_FUNC yielding #NAME? error.",
    });
  }

  // F08: PPTX overflowing + overlapping shapes
  {
    const entries = createPptxEntries();
    entries["ppt/slides/slide1.xml"] = entries["ppt/slides/slide1.xml"].replace(
      "</p:spTree>",
      `  <p:sp>
        <p:nvSpPr><p:cNvPr id="99" name="Overflow Overlap Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="10500000" y="1600200"/><a:ext cx="4572000" cy="1800000"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        </p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="2400"/><a:t>OVERFLOW_OUT_OF_SLIDE_BOUNDS</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="100" name="Colliding Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="800000" y="1700000"/><a:ext cx="4200000" cy="1200000"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        </p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="2400"/><a:t>OVERLAPS_REVENUE_CARD</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>`,
    );
    const meta = writeFixture("tests/editing-benchmark-corpus/files/fault-injected/fault-08-pptx-overflow-overlap.pptx", entries);
    results.push({
      id: "F08",
      format: "pptx",
      faultClass: "layout_overflow_overlap",
      ...meta,
      expectedRuleCodeHint: "LAYOUT_OVERFLOW_OR_OVERLAP",
      description: "Slide 1 has one shape overflowing beyond 12192000 EMU width and one colliding >50% with Revenue Card.",
    });
  }

  // F09: PPTX missing slide relationship
  {
    const entries = createPptxEntries();
    entries["ppt/presentation.xml"] = entries["ppt/presentation.xml"].replace(
      "</p:sldIdLst>",
      '    <p:sldId id="259" r:id="rId99"/>\n  </p:sldIdLst>',
    );
    const meta = writeFixture("tests/editing-benchmark-corpus/files/fault-injected/fault-09-pptx-missing-slide-rel.pptx", entries);
    results.push({
      id: "F09",
      format: "pptx",
      faultClass: "missing_slide_rel",
      ...meta,
      expectedRuleCodeHint: "BROKEN_REL",
      description: "ppt/presentation.xml references slide rId99 missing from presentation.xml.rels.",
    });
  }

  // F10: OFD broken resource reference
  {
    const entries = createOfdEntries();
    entries["Doc_0/Pages/Page_0/Content.xml"] = entries["Doc_0/Pages/Page_0/Content.xml"].replace(
      "</ofd:Layer>",
      '      <ofd:ImageObject ID="19" Boundary="140 20 40 40" ResourceID="999"/>\n    </ofd:Layer>',
    );
    const meta = writeFixture("tests/editing-benchmark-corpus/files/fault-injected/fault-10-ofd-broken-resource.ofd", entries);
    results.push({
      id: "F10",
      format: "ofd",
      faultClass: "missing_ofd_resource",
      ...meta,
      expectedRuleCodeHint: "MISSING_RESOURCE",
      description: "Page_0/Content.xml references ImageObject ResourceID=999 absent from PublicRes.xml.",
    });
  }

  return results;
}

// ---------------------------------------------------------------------------
// 6. Curated Referenced Existing Fixtures (zero binary duplication)
// ---------------------------------------------------------------------------

const REFERENCED_SPECS = [
  { id: "ref-docx-legal", format: "docx", path: "apps/demo/public/samples/legal-contract.docx", role: "real-complex", tags: ["docx", "contract", "multi-page"] },
  { id: "ref-docx-review", format: "docx", path: "apps/demo/public/samples/review-threads.docx", role: "review-threads", tags: ["docx", "comments", "review"] },
  { id: "ref-docx-cjk", format: "docx", path: "apps/demo/public/samples/chinese-mixed.docx", role: "cjk-utf16", tags: ["docx", "cjk", "offsets"] },
  { id: "ref-docx-wps", format: "docx", path: "tests/wps-ofd-corpus/files/wps-docx-gov-official.docx", role: "wps-compat", tags: ["docx", "wps", "gov"] },
  { id: "ref-docx-corrupted", format: "docx", path: "apps/demo/public/samples/corrupted.docx", role: "negative-corrupted", tags: ["docx", "negative", "security"] },
  { id: "ref-xlsx-fin", format: "xlsx", path: "apps/demo/public/samples/financial-model.xlsx", role: "real-complex", tags: ["xlsx", "formulas"] },
  { id: "ref-xlsx-charts", format: "xlsx", path: "apps/demo/public/samples/charts-images.xlsx", role: "charts-images", tags: ["xlsx", "charts", "images"] },
  { id: "ref-xlsx-large", format: "xlsx", path: "apps/demo/public/samples/xlsx-large-scale.xlsx", role: "scale-perf", tags: ["xlsx", "scale", "memory"] },
  { id: "ref-xlsx-wps", format: "xlsx", path: "tests/wps-ofd-corpus/files/wps-xlsx-dispimg-catalog.xlsx", role: "wps-dispimg", tags: ["xlsx", "wps", "dispimg"] },
  { id: "ref-xlsx-corrupted", format: "xlsx", path: "apps/demo/public/samples/corrupted.xlsx", role: "negative-corrupted", tags: ["xlsx", "negative", "security"] },
  { id: "ref-pptx-structure", format: "pptx", path: "apps/demo/public/samples/deck-structure.pptx", role: "real-complex", tags: ["pptx", "structure", "layout"] },
  { id: "ref-pptx-wps", format: "pptx", path: "tests/wps-ofd-corpus/files/wps-pptx-kso-smartlayout.pptx", role: "wps-kso", tags: ["pptx", "wps", "smartlayout"] },
  { id: "ref-ofd-sealed", format: "ofd", path: "tests/wps-ofd-corpus/files/ofd-gov-redheader-sealed.ofd", role: "seal-tamper-defense", tags: ["ofd", "sealed", "gbt38540", "security"] },
  { id: "ref-ofd-einvoice", format: "ofd", path: "tests/wps-ofd-corpus/files/ofd-einvoice-vat.ofd", role: "real-einvoice", tags: ["ofd", "vat", "tags"] },
  { id: "ref-ofd-multipage", format: "ofd", path: "tests/wps-ofd-corpus/files/ofd-multipage-editable.ofd", role: "multipage-edit", tags: ["ofd", "multipage", "editable"] },
  { id: "ref-ofd-ctm", format: "ofd", path: "tests/wps-ofd-corpus/files/ofd-ctm-transform-stress.ofd", role: "ctm-coords", tags: ["ofd", "ctm", "coords"] },
  { id: "ref-pdf-cjk", format: "pdf", path: "apps/demo/public/samples/cjk-report.pdf", role: "cjk-report", tags: ["pdf", "cjk", "text"] },
  { id: "ref-pdf-acroform", format: "pdf", path: "apps/demo/public/samples/pdf-acroform-annotations.pdf", role: "forms-annotations", tags: ["pdf", "acroform", "annotations"] },
  { id: "ref-pdf-large", format: "pdf", path: "apps/demo/public/samples/large-contract.pdf", role: "redaction-multipage", tags: ["pdf", "redaction", "scale"] },
  { id: "ref-pdf-encrypted", format: "pdf", path: "apps/demo/public/samples/encrypted.pdf", role: "negative-encrypted", tags: ["pdf", "encrypted", "security"] },
  { id: "ref-pdf-corrupted", format: "pdf", path: "apps/demo/public/samples/corrupted.pdf", role: "negative-corrupted", tags: ["pdf", "negative", "security"] },
  { id: "ref-iwork-pages", format: "pages", path: "tests/wps-ofd-corpus/files/iwork-pages-with-preview.pages", role: "iwork-preview", tags: ["iwork", "pages", "lifecycle"] },
];

// ---------------------------------------------------------------------------
// Main
// ---------------------------------------------------------------------------

function main() {
  rmSync(FILES_DIR, { recursive: true, force: true });
  mkdirSync(FAULT_DIR, { recursive: true });

  const docxMeta = writeFixture(
    "tests/editing-benchmark-corpus/files/tpl-contract-split-runs.docx",
    createDocxEntries(),
  );
  const xlsxMeta = writeFixture(
    "tests/editing-benchmark-corpus/files/model-financial-v1.xlsx",
    createXlsxEntries(),
  );
  const pptxMeta = writeFixture(
    "tests/editing-benchmark-corpus/files/tpl-qbr-deck.pptx",
    createPptxEntries(),
  );
  const ofdMeta = writeFixture(
    "tests/editing-benchmark-corpus/files/tpl-notice-unsigned.ofd",
    createOfdEntries(),
  );

  const syntheticFixtures = [
    {
      id: "syn-docx-split-runs",
      format: "docx",
      ...docxMeta,
      role: "template-split-runs-and-blast-radius",
      expectedComOpen: true,
      placeholders: ["{{company_name}}", "{{total_amount}}", "{{contract_id}}", "{{#line_items}}"],
      blastRadiusUntouchedParts: ["docProps/custom.xml", "word/styles.xml", "word/fontTable.xml", "word/footer1.xml"],
    },
    {
      id: "syn-xlsx-financial-v1",
      format: "xlsx",
      ...xlsxMeta,
      role: "cross-sheet-formula-and-regression-sheet",
      expectedComOpen: true,
      excelCells: [
        { sheet: "Assumptions", cell: "B2", expected: 0.15, tolerance: 1e-9 },
        { sheet: "Forecast", cell: "B5", expected: 370, tolerance: 1e-9 },
        { sheet: "Forecast", cell: "C2", expected: 115, tolerance: 1e-9 },
        { sheet: "Forecast", cell: "C5", expected: 425.5, tolerance: 1e-9 },
        { sheet: "Summary", cell: "B2", expected: 370, tolerance: 1e-9 },
        { sheet: "Summary", cell: "B3", expected: 55.5, tolerance: 1e-9 },
        { sheet: "Summary", cell: "B4", expected: 425.5, tolerance: 1e-9 },
        { sheet: "Summary", cell: "B5", expected: 391.46, tolerance: 1e-9 },
        { sheet: "AuditUntouched", cell: "C2", expected: 42, tolerance: 1e-9 },
      ],
      blastRadiusUntouchedParts: ["xl/worksheets/sheet4.xml", "xl/styles.xml"],
    },
    {
      id: "syn-pptx-qbr-deck",
      format: "pptx",
      ...pptxMeta,
      role: "template-notes-timing-and-dirty-slide-blast-radius",
      expectedComOpen: true,
      placeholders: ["{{quarter}}", "{{revenue}}"],
      blastRadiusUntouchedParts: ["ppt/slides/slide2.xml", "ppt/slides/slide3.xml", "ppt/theme/theme1.xml", "ppt/slideMasters/slideMaster1.xml"],
    },
    {
      id: "syn-ofd-notice-unsigned",
      format: "ofd",
      ...ofdMeta,
      role: "unsigned-editable-template",
      expectedComOpen: false,
      placeholders: ["{{doc_no}}", "{{org_name}}"],
      blastRadiusUntouchedParts: ["OFD.xml", "Doc_0/PublicRes.xml"],
    },
  ];

  const faultInjected = generateFaultInjected();

  const referencedFixtures = REFERENCED_SPECS.map((spec) => {
    const absPath = path.join(REPO_ROOT, spec.path);
    const data = readFileSync(absPath);
    return {
      ...spec,
      bytes: statSync(absPath).size,
      sha256: sha256Hex(data),
    };
  });

  const manifest = {
    schemaVersion: "1.0.0",
    generatedAt: FIXED_GENERATED_AT,
    generatorScript: "scripts/fixtures/generate-editing-benchmark-corpus.mjs",
    syntheticFixtures,
    faultInjected,
    referencedFixtures,
  };

  mkdirSync(CORPUS_ROOT, { recursive: true });
  writeFileSync(MANIFEST_PATH, JSON.stringify(manifest, null, 2) + "\n", "utf8");

  console.log(`Generated ${syntheticFixtures.length} synthetic fixtures, ${faultInjected.length} fault-injected artifacts, ${referencedFixtures.length} referenced fixtures.`);
  for (const f of syntheticFixtures) {
    console.log(`  SYN  ${f.id.padEnd(24)} ${String(f.bytes).padStart(7)} B  ${f.sha256.slice(0, 16)}  ${f.path}`);
  }
  console.log(`  MAN  manifest.json            ${String(statSync(MANIFEST_PATH).size).padStart(7)} B  ${sha256Hex(readFileSync(MANIFEST_PATH)).slice(0, 16)}`);
}

main();
