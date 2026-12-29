#!/usr/bin/env node
/**
 * Deterministic Editing Benchmark Corpus v2 Generator
 *
 * Generates self-contained, zero-dependency, byte-reproducible synthetic fixtures
 * under `tests/editing-benchmark-corpus-v2/files/`:
 *   1. `align-docx-mixed-table.docx`  (top-level + 2x3 multi-p table + PNG + field codes)
 *   2. `media-pptx-av-deck.pptx`      (3 slides + real WebM/WAV/PNG + timing + WebVTT)
 *   3. `macro-xlsx-vba-and-pq.xlsm`   (real vbaProject.bin + SUM formula + PNG + Power Query M)
 *   4. `script-pdf-acroform-js.pdf`   (%PDF-1.4 + AcroForm widget /AA /JS + /Names /JavaScript)
 *
 * Reuses verbatim binary assets from:
 *   - `apps/demo/public/samples/xlsx-macros.xlsm` (`xl/vbaProject.bin`, `xl/theme/theme1.xml`)
 *   - `tests/fixtures/pptx/playback/media-audio-video.pptx` (`image1.png`, `media1.webm`, `media2.wav`)
 *
 * Uses ONLY Node.js built-ins (`node:crypto`, `node:fs`, `node:path`, `node:url`, `node:zlib`)
 * with sorted POSIX ZIP keys and fixed timestamp `2026-01-01T00:00:00Z` so running twice
 * produces 100% byte-identical files and `manifest.json` SHA-256.
 */

import { createHash } from "node:crypto";
import { mkdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { deflateRawSync, inflateRawSync } from "node:zlib";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const REPO_ROOT = path.resolve(__dirname, "../..");
const CORPUS_ROOT = path.join(REPO_ROOT, "tests", "editing-benchmark-corpus-v2");
const FILES_DIR = path.join(CORPUS_ROOT, "files");
const MANIFEST_PATH = path.join(CORPUS_ROOT, "manifest.json");

// Fixed timestamp: 2026-01-01T00:00:00Z
const FIXED_GENERATED_AT = "2026-01-01T00:00:00.000Z";
const FIXED_DOS_TIME = 0x0000; // 00:00:00
const FIXED_DOS_DATE = ((2026 - 1980) << 9) | (1 << 5) | 1; // 2026-01-01 (0x5c21)

// Source reference fixtures (NOT duplicated into files/)
const REF_XLSM_REL = "apps/demo/public/samples/xlsx-macros.xlsm";
const REF_PPTX_AV_REL = "tests/fixtures/pptx/playback/media-audio-video.pptx";
const REF_PPTX_TRIGGER_REL = "tests/fixtures/pptx/playback/trigger-shape-click.pptx";

// ---------------------------------------------------------------------------
// Deterministic CRC-32, ZIP reader & writer (zero npm deps)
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

function toPosix(p) {
  return p.replaceAll("\\", "/");
}

function unzipBuffer(buf) {
  const entries = new Map();
  let eocd = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65558); i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) throw new Error("Invalid ZIP archive: EOCD not found");
  const total = buf.readUInt16LE(eocd + 10);
  let cdOff = buf.readUInt32LE(eocd + 16);
  for (let i = 0; i < total; i++) {
    if (buf.readUInt32LE(cdOff) !== 0x02014b50) throw new Error("Invalid ZIP central directory header");
    const method = buf.readUInt16LE(cdOff + 10);
    const compSize = buf.readUInt32LE(cdOff + 20);
    const nameLen = buf.readUInt16LE(cdOff + 28);
    const extraLen = buf.readUInt16LE(cdOff + 30);
    const commentLen = buf.readUInt16LE(cdOff + 32);
    const localOff = buf.readUInt32LE(cdOff + 42);
    const name = buf.subarray(cdOff + 46, cdOff + 46 + nameLen).toString("utf8");
    const lNameLen = buf.readUInt16LE(localOff + 26);
    const lExtraLen = buf.readUInt16LE(localOff + 28);
    const dataStart = localOff + 30 + lNameLen + lExtraLen;
    const comp = buf.subarray(dataStart, dataStart + compSize);
    const data =
      method === 0
        ? Buffer.from(comp)
        : method === 8
          ? inflateRawSync(comp)
          : (() => {
              throw new Error(`Unsupported ZIP compression method ${method} for ${name}`);
            })();
    entries.set(name, Buffer.from(data));
    cdOff += 46 + nameLen + extraLen + commentLen;
  }
  return entries;
}

function buildDeterministicZip(entriesObj) {
  const keys = Object.keys(entriesObj).sort((a, b) => (a < b ? -1 : a > b ? 1 : 0));
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const rawName of keys) {
    const posixName = toPosix(rawName).replace(/^\/+/, "");
    const nameBuf = Buffer.from(posixName, "utf8");
    const rawVal = entriesObj[rawName];
    const dataBuf = Buffer.isBuffer(rawVal)
      ? rawVal
      : rawVal instanceof Uint8Array
        ? Buffer.from(rawVal.buffer, rawVal.byteOffset, rawVal.byteLength)
        : Buffer.from(String(rawVal), "utf8");
    const crc = crc32(dataBuf);
    const deflated = deflateRawSync(dataBuf, { level: 9 });
    const useDeflate = deflated.length < dataBuf.length;
    const method = useDeflate ? 8 : 0;
    const compBuf = useDeflate ? deflated : dataBuf;

    const localHdr = Buffer.alloc(30);
    localHdr.writeUInt32LE(0x04034b50, 0);
    localHdr.writeUInt16LE(20, 4);
    localHdr.writeUInt16LE(0x0800, 6);
    localHdr.writeUInt16LE(method, 8);
    localHdr.writeUInt16LE(FIXED_DOS_TIME, 10);
    localHdr.writeUInt16LE(FIXED_DOS_DATE, 12);
    localHdr.writeUInt32LE(crc, 14);
    localHdr.writeUInt32LE(compBuf.length, 18);
    localHdr.writeUInt32LE(dataBuf.length, 22);
    localHdr.writeUInt16LE(nameBuf.length, 26);
    localHdr.writeUInt16LE(0, 28);
    localParts.push(localHdr, nameBuf, compBuf);

    const cdHdr = Buffer.alloc(46);
    cdHdr.writeUInt32LE(0x02014b50, 0);
    cdHdr.writeUInt16LE(20, 4);
    cdHdr.writeUInt16LE(20, 6);
    cdHdr.writeUInt16LE(0x0800, 8);
    cdHdr.writeUInt16LE(method, 10);
    cdHdr.writeUInt16LE(FIXED_DOS_TIME, 12);
    cdHdr.writeUInt16LE(FIXED_DOS_DATE, 14);
    cdHdr.writeUInt32LE(crc, 16);
    cdHdr.writeUInt32LE(compBuf.length, 20);
    cdHdr.writeUInt32LE(dataBuf.length, 24);
    cdHdr.writeUInt16LE(nameBuf.length, 28);
    cdHdr.writeUInt16LE(0, 30);
    cdHdr.writeUInt16LE(0, 32);
    cdHdr.writeUInt16LE(0, 34);
    cdHdr.writeUInt16LE(0, 36);
    cdHdr.writeUInt32LE(0, 38);
    cdHdr.writeUInt32LE(offset, 42);
    centralParts.push(cdHdr, nameBuf);

    offset += localHdr.length + nameBuf.length + compBuf.length;
  }

  const centralSize = centralParts.reduce((acc, b) => acc + b.length, 0);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(0, 4);
  eocd.writeUInt16LE(0, 6);
  eocd.writeUInt16LE(keys.length, 8);
  eocd.writeUInt16LE(keys.length, 10);
  eocd.writeUInt32LE(centralSize, 12);
  eocd.writeUInt32LE(offset, 16);
  eocd.writeUInt16LE(0, 20);

  return Buffer.concat([...localParts, ...centralParts, eocd]);
}

function xmlDecl(body) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${body}\n`;
}

// ---------------------------------------------------------------------------
// Load verbatim reference assets
// ---------------------------------------------------------------------------

const refXlsmBuf = readFileSync(path.join(REPO_ROOT, REF_XLSM_REL));
const refPptxAvBuf = readFileSync(path.join(REPO_ROOT, REF_PPTX_AV_REL));
const refPptxTriggerBuf = readFileSync(path.join(REPO_ROOT, REF_PPTX_TRIGGER_REL));

const refXlsmEntries = unzipBuffer(refXlsmBuf);
const refPptxAvEntries = unzipBuffer(refPptxAvBuf);

const assetImagePng = refPptxAvEntries.get("ppt/media/image1.png");
const assetVideoWebm = refPptxAvEntries.get("ppt/media/media1.webm");
const assetAudioWav = refPptxAvEntries.get("ppt/media/media2.wav");
const assetVbaBin = refXlsmEntries.get("xl/vbaProject.bin");
const assetXlsxThemeXml = refXlsmEntries.get("xl/theme/theme1.xml");
const assetPptxThemeXml = refPptxAvEntries.get("ppt/theme/theme1.xml");

if (!assetImagePng || !assetVideoWebm || !assetAudioWav || !assetVbaBin || !assetXlsxThemeXml || !assetPptxThemeXml) {
  throw new Error("Missing expected asset(s) from reference fixtures.");
}

// ---------------------------------------------------------------------------
// 1. align-docx-mixed-table.docx
// ---------------------------------------------------------------------------

function buildAlignDocx() {
  const entries = {
    "[Content_Types].xml": xmlDecl(
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
        `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        `<Default Extension="xml" ContentType="application/xml"/>` +
        `<Default Extension="png" ContentType="image/png"/>` +
        `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
        `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>` +
        `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>` +
        `<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>` +
        `<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>` +
      `</Types>`,
    ),
    "_rels/.rels": xmlDecl(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
        `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>` +
        `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>` +
        `<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/>` +
      `</Relationships>`,
    ),
    "docProps/core.xml": xmlDecl(
      `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
        `<dc:title>V2 Alignment Mixed Table Fixture</dc:title>` +
        `<dc:creator>Agentic Office UI Benchmark v2</dc:creator>` +
        `<dcterms:created xsi:type="dcterms:W3CDTF">${FIXED_GENERATED_AT}</dcterms:created>` +
        `<dcterms:modified xsi:type="dcterms:W3CDTF">${FIXED_GENERATED_AT}</dcterms:modified>` +
      `</cp:coreProperties>`,
    ),
    "docProps/app.xml": xmlDecl(
      `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">` +
        `<Application>Agentic Office UI</Application>` +
      `</Properties>`,
    ),
    "docProps/custom.xml": xmlDecl(
      `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">` +
        `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="BenchmarkGuard"><vt:lpwstr>V2_CUSTOM_GUARD_TOKEN</vt:lpwstr></property>` +
      `</Properties>`,
    ),
    "word/_rels/document.xml.rels": xmlDecl(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
        `<Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>` +
      `</Relationships>`,
    ),
    "word/styles.xml": xmlDecl(
      `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
        `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>` +
        `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>` +
        `<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>` +
        `<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:sz w:val="26"/></w:rPr></w:style>` +
      `</w:styles>`,
    ),
    "word/media/image1.png": assetImagePng,
    "word/document.xml": xmlDecl(
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ` +
        `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ` +
        `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ` +
        `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
        `xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
        `<w:body>` +
          // docx:n0 (top-level p0)
          `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>V2 Alignment Mixed Table Spec</w:t></w:r></w:p>` +
          // docx:n1 (top-level p1)
          `<w:p><w:r><w:t>Intro paragraph before table.</w:t></w:r></w:p>` +
          // docx:n2 (table t0: 2x3 with multi-paragraph cells to trigger v1 drift)
          `<w:tbl>` +
            `<w:tblPr><w:tblW w:w="9360" w:type="dxa"/><w:tblBorders>` +
              `<w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>` +
              `<w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>` +
              `<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>` +
              `<w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>` +
              `<w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>` +
              `<w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>` +
            `</w:tblBorders></w:tblPr>` +
            `<w:tblGrid><w:gridCol w:w="3120"/><w:gridCol w:w="3120"/><w:gridCol w:w="3120"/></w:tblGrid>` +
            // Row 0
            `<w:tr>` +
              `<w:tc><w:tcPr><w:tcW w:w="3120" w:type="dxa"/></w:tcPr>` +
                `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Cell 0,0 line A</w:t></w:r></w:p>` +
                `<w:p><w:r><w:t>Cell 0,0 line B</w:t></w:r></w:p>` +
              `</w:tc>` +
              `<w:tc><w:tcPr><w:tcW w:w="3120" w:type="dxa"/></w:tcPr>` +
                `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Metric</w:t></w:r></w:p>` +
              `</w:tc>` +
              `<w:tc><w:tcPr><w:tcW w:w="3120" w:type="dxa"/></w:tcPr>` +
                `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Value</w:t></w:r></w:p>` +
              `</w:tc>` +
            `</w:tr>` +
            // Row 1
            `<w:tr>` +
              `<w:tc><w:tcPr><w:tcW w:w="3120" w:type="dxa"/></w:tcPr>` +
                `<w:p><w:r><w:t>Latency</w:t></w:r></w:p>` +
              `</w:tc>` +
              `<w:tc><w:tcPr><w:tcW w:w="3120" w:type="dxa"/></w:tcPr>` +
                `<w:p><w:r><w:t>P99</w:t></w:r></w:p>` +
              `</w:tc>` +
              `<w:tc><w:tcPr><w:tcW w:w="3120" w:type="dxa"/></w:tcPr>` +
                `<w:p><w:r><w:t>TARGET_CELL_V2_GUARD</w:t></w:r></w:p>` +
                `<w:p><w:r><w:t>Secondary note in cell r1c2</w:t></w:r></w:p>` +
              `</w:tc>` +
            `</w:tr>` +
          `</w:tbl>` +
          // docx:n3 (top-level p2: post-table paragraph where v1 query & mutate drift!)
          `<w:p><w:r><w:t>POST_TABLE_ANCHOR_ALPHA - immediately follows table.</w:t></w:r></w:p>` +
          // docx:n4 (top-level p3: Class A DOCX field codes: MERGEFIELD, DATE, IF)
          `<w:p>` +
            `<w:r><w:t xml:space="preserve">Customer: </w:t></w:r>` +
            `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
            `<w:r><w:instrText xml:space="preserve"> MERGEFIELD CustomerName </w:instrText></w:r>` +
            `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
            `<w:r><w:t>Acme Corp</w:t></w:r>` +
            `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
            `<w:r><w:t xml:space="preserve"> | Date: </w:t></w:r>` +
            `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
            `<w:r><w:instrText xml:space="preserve"> DATE \\@ "yyyy-MM-dd" </w:instrText></w:r>` +
            `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
            `<w:r><w:t>2026-01-01</w:t></w:r>` +
            `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
            `<w:r><w:t xml:space="preserve"> | Status: </w:t></w:r>` +
            `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
            `<w:r><w:instrText xml:space="preserve"> IF 1 = 1 "Approved" "Pending" </w:instrText></w:r>` +
            `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
            `<w:r><w:t>Approved</w:t></w:r>` +
            `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
          `</w:p>` +
          // docx:n5 (top-level p4: embedded PNG image)
          `<w:p><w:r><w:drawing>` +
            `<wp:inline distT="0" distB="0" distL="0" distR="0">` +
              `<wp:extent cx="914400" cy="514350"/>` +
              `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
              `<wp:docPr id="1" name="AlignedPreviewImage"/>` +
              `<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
              `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
                `<pic:pic>` +
                  `<pic:nvPicPr><pic:cNvPr id="1" name="image1.png"/><pic:cNvPicPr/></pic:nvPicPr>` +
                  `<pic:blipFill><a:blip r:embed="rIdImg1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
                  `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="514350"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
                `</pic:pic>` +
              `</a:graphicData></a:graphic>` +
            `</wp:inline>` +
          `</w:drawing></w:r></w:p>` +
          // docx:n6 (top-level p5: trailing guard paragraph)
          `<w:p><w:r><w:t>DOCX_FOOTER_GUARD_TOKEN - untouched trailing paragraph.</w:t></w:r></w:p>` +
          `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>` +
        `</w:body>` +
      `</w:document>`,
    ),
  };

  return buildDeterministicZip(entries);
}

// ---------------------------------------------------------------------------
// 2. media-pptx-av-deck.pptx
// ---------------------------------------------------------------------------

function buildMediaPptx() {
  const slideMasterXml = xmlDecl(
    `<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">` +
      `<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
        `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
      `</p:spTree></p:cSld>` +
      `<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>` +
      `<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>` +
      `<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles>` +
    `</p:sldMaster>`,
  );

  const slideLayoutXml = xmlDecl(
    `<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">` +
      `<p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
        `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
      `</p:spTree></p:cSld>` +
      `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>` +
    `</p:sldLayout>`,
  );

  const slide1Xml = xmlDecl(
    `<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">` +
      `<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="F8FAFC"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>` +
        `<p:spTree>` +
          `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
          `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
          `<p:sp><p:nvSpPr><p:cNvPr id="2" name="title-slide1"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
            `<p:spPr><a:xfrm><a:off x="914400" y="457200"/><a:ext cx="7315200" cy="640080"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
            `<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r><a:rPr sz="2800" b="1"/><a:t>Slide 1 Media Deck</a:t></a:r></a:p></p:txBody>` +
          `</p:sp>` +
          // Embedded video (media1.webm + poster image1.png + trim + bookmark)
          `<p:pic><p:nvPicPr><p:cNvPr id="5" name="media-video"><a:hlinkClick r:id="" action="ppaction://media"/></p:cNvPr>` +
            `<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>` +
            `<p:nvPr><a:videoFile r:link="rIdVideoLink"/><p:extLst><p:ext uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}">` +
              `<p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" r:embed="rIdVideoEmbed">` +
                `<p14:trim st="100" end="1100"/><p14:bmkLst><p14:bmk name="middle" time="500"/></p14:bmkLst>` +
              `</p14:media></p:ext></p:extLst></p:nvPr></p:nvPicPr>` +
            `<p:blipFill><a:blip r:embed="rIdPoster"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
            `<p:spPr><a:xfrm><a:off x="914400" y="1371600"/><a:ext cx="4572000" cy="2571750"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
          `</p:pic>` +
          // Embedded audio (media2.wav + icon poster image1.png)
          `<p:pic><p:nvPicPr><p:cNvPr id="6" name="media-audio"><a:hlinkClick r:id="" action="ppaction://media"/></p:cNvPr>` +
            `<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>` +
            `<p:nvPr><a:audioFile r:link="rIdAudioLink"/><p:extLst><p:ext uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}">` +
              `<p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" r:embed="rIdAudioEmbed"/>` +
            `</p:ext></p:extLst></p:nvPr></p:nvPicPr>` +
            `<p:blipFill><a:blip r:embed="rIdPoster"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
            `<p:spPr><a:xfrm><a:off x="6400800" y="1828800"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
          `</p:pic>` +
        `</p:spTree>` +
      `</p:cSld>` +
      `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>` +
      `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">` +
        `<mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">` +
          `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>` +
            `<p:par><p:cTn id="2" presetClass="mediacall" fill="hold" nodeType="withEffect"><p:childTnLst>` +
              `<p:cmd type="call" cmd="play"><p:cBhvr><p:cTn id="3" dur="1"/><p:tgtEl><p:spTgt spid="5"/></p:tgtEl></p:cBhvr></p:cmd>` +
            `</p:childTnLst></p:cTn></p:par>` +
            `<p:video><p:cMediaNode vol="70000"><p:cTn id="4" dur="indefinite" repeatCount="indefinite"/><p:tgtEl><p:spTgt spid="5"/></p:tgtEl></p:cMediaNode></p:video>` +
            `<p:par><p:cTn id="5" presetClass="mediacall" fill="hold" nodeType="withEffect"><p:childTnLst>` +
              `<p:cmd type="call" cmd="play"><p:cBhvr><p:cTn id="6" dur="1"/><p:tgtEl><p:spTgt spid="6"/></p:tgtEl></p:cBhvr></p:cmd>` +
            `</p:childTnLst></p:cTn></p:par>` +
            `<p:audio><p:cMediaNode vol="40000"><p:cTn id="7" dur="indefinite"/><p:tgtEl><p:spTgt spid="6"/></p:tgtEl></p:cMediaNode></p:audio>` +
          `</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>` +
        `</mc:Choice>` +
        `<mc:Fallback>` +
          `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>` +
            `<p:video><p:cMediaNode vol="70000"><p:cTn id="4" dur="indefinite" repeatCount="indefinite"/><p:tgtEl><p:spTgt spid="5"/></p:tgtEl></p:cMediaNode></p:video>` +
            `<p:audio><p:cMediaNode vol="40000"><p:cTn id="7" dur="indefinite"/><p:tgtEl><p:spTgt spid="6"/></p:tgtEl></p:cMediaNode></p:audio>` +
          `</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>` +
        `</mc:Fallback>` +
      `</mc:AlternateContent>` +
    `</p:sld>`,
  );

  const slide2Xml = xmlDecl(
    `<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">` +
      `<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>` +
        `<p:spTree>` +
          `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
          `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
          `<p:sp><p:nvSpPr><p:cNvPr id="2" name="title-slide2"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
            `<p:spPr><a:xfrm><a:off x="914400" y="457200"/><a:ext cx="7315200" cy="640080"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
            `<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r><a:rPr sz="2800" b="1"/><a:t>Slide 2 Summary</a:t></a:r></a:p></p:txBody>` +
          `</p:sp>` +
          `<p:sp><p:nvSpPr><p:cNvPr id="3" name="body-slide2"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
            `<p:spPr><a:xfrm><a:off x="914400" y="1600200"/><a:ext cx="7315200" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="EFF6FF"/></a:solidFill></p:spPr>` +
            `<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r><a:rPr sz="1800"/><a:t>Edit target on slide 2</a:t></a:r></a:p></p:txBody>` +
          `</p:sp>` +
        `</p:spTree>` +
      `</p:cSld>` +
      `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>` +
      `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>` +
        `<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>` +
          `<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>` +
            `<p:par><p:cTn id="4" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" nodeType="clickEffect"><p:childTnLst>` +
              `<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="5" dur="500"/><p:tgtEl><p:spTgt spid="3"/></p:tgtEl></p:cBhvr></p:animEffect>` +
            `</p:childTnLst></p:cTn></p:par>` +
          `</p:childTnLst></p:cTn></p:par>` +
        `</p:childTnLst></p:cTn>` +
        `<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>` +
        `<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>` +
        `</p:seq>` +
      `</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>` +
    `</p:sld>`,
  );

  const slide3Xml = xmlDecl(
    `<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">` +
      `<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="F1F5F9"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>` +
        `<p:spTree>` +
          `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
          `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
          `<p:sp><p:nvSpPr><p:cNvPr id="2" name="guard-slide3"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
            `<p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="7315200" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
            `<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r><a:rPr sz="2400"/><a:t>SLIDE3_V2_UNTOUCHED_GUARD</a:t></a:r></a:p></p:txBody>` +
          `</p:sp>` +
        `</p:spTree>` +
      `</p:cSld>` +
      `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>` +
    `</p:sld>`,
  );

  const webVtt = `WEBVTT\n\n00:00:00.000 --> 00:00:01.000\nSample V2 caption line\n`;

  const entries = {
    "[Content_Types].xml": xmlDecl(
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
        `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        `<Default Extension="xml" ContentType="application/xml"/>` +
        `<Default Extension="png" ContentType="image/png"/>` +
        `<Default Extension="webm" ContentType="video/webm"/>` +
        `<Default Extension="wav" ContentType="audio/x-wav"/>` +
        `<Default Extension="vtt" ContentType="text/vtt"/>` +
        `<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>` +
        `<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>` +
        `<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>` +
        `<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>` +
        `<Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>` +
        `<Override PartName="/ppt/slides/slide3.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>` +
        `<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>` +
        `<Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>` +
        `<Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>` +
        `<Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>` +
        `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>` +
        `<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>` +
      `</Types>`,
    ),
    "_rels/.rels": xmlDecl(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>` +
        `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>` +
        `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>` +
      `</Relationships>`,
    ),
    "docProps/core.xml": xmlDecl(
      `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
        `<dc:title>V2 Media AV Deck</dc:title>` +
        `<dc:creator>Agentic Office UI Benchmark v2</dc:creator>` +
        `<dcterms:created xsi:type="dcterms:W3CDTF">${FIXED_GENERATED_AT}</dcterms:created>` +
        `<dcterms:modified xsi:type="dcterms:W3CDTF">${FIXED_GENERATED_AT}</dcterms:modified>` +
      `</cp:coreProperties>`,
    ),
    "docProps/app.xml": xmlDecl(
      `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">` +
        `<Application>Agentic Office UI</Application><Slides>3</Slides>` +
      `</Properties>`,
    ),
    "ppt/presentation.xml": xmlDecl(
      `<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">` +
        `<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster1"/></p:sldMasterIdLst>` +
        `<p:sldIdLst>` +
          `<p:sldId id="256" r:id="rIdSlide1"/>` +
          `<p:sldId id="257" r:id="rIdSlide2"/>` +
          `<p:sldId id="258" r:id="rIdSlide3"/>` +
        `</p:sldIdLst>` +
        `<p:sldSz cx="9144000" cy="5143500" type="screen16x9"/>` +
        `<p:notesSz cx="6858000" cy="9144000"/>` +
      `</p:presentation>`,
    ),
    "ppt/_rels/presentation.xml.rels": xmlDecl(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rIdMaster1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>` +
        `<Relationship Id="rIdSlide1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>` +
        `<Relationship Id="rIdSlide2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>` +
        `<Relationship Id="rIdSlide3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide3.xml"/>` +
        `<Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>` +
        `<Relationship Id="rIdPresProps" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>` +
        `<Relationship Id="rIdViewProps" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>` +
        `<Relationship Id="rIdTableStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>` +
      `</Relationships>`,
    ),
    "ppt/slideMasters/slideMaster1.xml": slideMasterXml,
    "ppt/slideMasters/_rels/slideMaster1.xml.rels": xmlDecl(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>` +
        `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>` +
      `</Relationships>`,
    ),
    "ppt/slideLayouts/slideLayout1.xml": slideLayoutXml,
    "ppt/slideLayouts/_rels/slideLayout1.xml.rels": xmlDecl(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>` +
      `</Relationships>`,
    ),
    "ppt/slides/slide1.xml": slide1Xml,
    "ppt/slides/_rels/slide1.xml.rels": xmlDecl(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rIdLayout" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>` +
        `<Relationship Id="rIdVideoLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/video" Target="NULL" TargetMode="External"/>` +
        `<Relationship Id="rIdVideoEmbed" Type="http://schemas.microsoft.com/office/2007/relationships/media" Target="../media/media1.webm"/>` +
        `<Relationship Id="rIdAudioLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio" Target="../media/media2.wav"/>` +
        `<Relationship Id="rIdAudioEmbed" Type="http://schemas.microsoft.com/office/2007/relationships/media" Target="../media/media2.wav"/>` +
        `<Relationship Id="rIdPoster" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>` +
      `</Relationships>`,
    ),
    "ppt/slides/slide2.xml": slide2Xml,
    "ppt/slides/_rels/slide2.xml.rels": xmlDecl(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rIdLayout" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>` +
      `</Relationships>`,
    ),
    "ppt/slides/slide3.xml": slide3Xml,
    "ppt/slides/_rels/slide3.xml.rels": xmlDecl(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rIdLayout" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>` +
      `</Relationships>`,
    ),
    "ppt/theme/theme1.xml": assetPptxThemeXml,
    "ppt/presProps.xml": xmlDecl(`<p:presentationPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`),
    "ppt/viewProps.xml": xmlDecl(`<p:viewPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`),
    "ppt/tableStyles.xml": xmlDecl(`<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`),
    "ppt/media/image1.png": assetImagePng,
    "ppt/media/media1.webm": assetVideoWebm,
    "ppt/media/media2.wav": assetAudioWav,
    "ppt/media/captions1.vtt": webVtt,
  };

  return buildDeterministicZip(entries);
}

// ---------------------------------------------------------------------------
// 3. macro-xlsx-vba-and-pq.xlsm
// ---------------------------------------------------------------------------

function buildMacroXlsm() {
  const powerQueryXml = xmlDecl(
    `<PowerQueryMashup xmlns="urn:agentic-office-ui:powerquery:v1" version="1.0">` +
      `<Section name="Section1">` +
        `<Formula><![CDATA[section Section1;\nshared ModelQuery = let\n    Source = Excel.CurrentWorkbook(){[Name="Model"]}[Content],\n    Typed = Table.TransformColumnTypes(Source, {{"Amount", type number}})\nin\n    Typed;]]></Formula>` +
      `</Section>` +
    `</PowerQueryMashup>`,
  );

  const entries = {
    "[Content_Types].xml": xmlDecl(
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
        `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        `<Default Extension="xml" ContentType="application/xml"/>` +
        `<Default Extension="png" ContentType="image/png"/>` +
        `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/>` +
        `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>` +
        `<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>` +
        `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` +
        `<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>` +
        `<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>` +
        `<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>` +
        `<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>` +
        `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>` +
        `<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>` +
      `</Types>`,
    ),
    "_rels/.rels": xmlDecl(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>` +
        `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>` +
        `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>` +
      `</Relationships>`,
    ),
    "docProps/core.xml": xmlDecl(
      `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
        `<dc:title>V2 Macro and Power Query Fixture</dc:title>` +
        `<dc:creator>Agentic Office UI Benchmark v2</dc:creator>` +
        `<dcterms:created xsi:type="dcterms:W3CDTF">${FIXED_GENERATED_AT}</dcterms:created>` +
        `<dcterms:modified xsi:type="dcterms:W3CDTF">${FIXED_GENERATED_AT}</dcterms:modified>` +
      `</cp:coreProperties>`,
    ),
    "docProps/app.xml": xmlDecl(
      `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">` +
        `<Application>Agentic Office UI</Application>` +
      `</Properties>`,
    ),
    "xl/workbook.xml": xmlDecl(
      `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
        `<fileVersion appName="xl" lowestEdited="4"/>` +
        `<workbookPr codeName="ThisWorkbook"/>` +
        `<sheets>` +
          `<sheet name="Model" sheetId="1" r:id="rId1"/>` +
          `<sheet name="Untouched" sheetId="2" r:id="rId2"/>` +
        `</sheets>` +
        `<calcPr calcId="191029"/>` +
      `</workbook>`,
    ),
    "xl/_rels/workbook.xml.rels": xmlDecl(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>` +
        `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>` +
        `<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
        `<Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>` +
        `<Relationship Id="rIdVbaProject" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>` +
        `<Relationship Id="rIdCustomXml1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/>` +
      `</Relationships>`,
    ),
    "xl/styles.xml": xmlDecl(
      `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
        `<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>` +
        `<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>` +
        `<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>` +
        `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
        `<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>` +
      `</styleSheet>`,
    ),
    "xl/theme/theme1.xml": assetXlsxThemeXml,
    "xl/vbaProject.bin": assetVbaBin,
    "xl/media/image1.png": assetImagePng,
    "xl/drawings/drawing1.xml": xmlDecl(
      `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
        `<xdr:twoCellAnchor editAs="oneCell">` +
          `<xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>` +
          `<xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>` +
          `<xdr:pic>` +
            `<xdr:nvPicPr><xdr:cNvPr id="2" name="ModelChartImage"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>` +
            `<xdr:blipFill><a:blip r:embed="rIdImg1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>` +
            `<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="1071562"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>` +
          `</xdr:pic>` +
          `<xdr:clientData/>` +
        `</xdr:twoCellAnchor>` +
      `</xdr:wsDr>`,
    ),
    "xl/drawings/_rels/drawing1.xml.rels": xmlDecl(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>` +
      `</Relationships>`,
    ),
    "xl/worksheets/sheet1.xml": xmlDecl(
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
        `<sheetData>` +
          `<row r="1">` +
            `<c r="A1" t="inlineStr"><is><t>Item</t></is></c>` +
            `<c r="B1" t="inlineStr"><is><t>Amount</t></is></c>` +
          `</row>` +
          `<row r="2">` +
            `<c r="A2" t="inlineStr"><is><t>Alpha</t></is></c>` +
            `<c r="B2"><v>100</v></c>` +
          `</row>` +
          `<row r="3">` +
            `<c r="A3" t="inlineStr"><is><t>Beta</t></is></c>` +
            `<c r="B3"><v>200</v></c>` +
          `</row>` +
          `<row r="4">` +
            `<c r="A4" t="inlineStr"><is><t>Gamma</t></is></c>` +
            `<c r="B4"><v>300</v></c>` +
          `</row>` +
          `<row r="5">` +
            `<c r="A5" t="inlineStr"><is><t>Total</t></is></c>` +
            `<c r="B5"><f>SUM(B2:B4)</f><v>600</v></c>` +
          `</row>` +
        `</sheetData>` +
        `<drawing r:id="rIdDrawing1"/>` +
      `</worksheet>`,
    ),
    "xl/worksheets/_rels/sheet1.xml.rels": xmlDecl(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rIdDrawing1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>` +
      `</Relationships>`,
    ),
    "xl/worksheets/sheet2.xml": xmlDecl(
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
        `<sheetData>` +
          `<row r="1">` +
            `<c r="A1" t="inlineStr"><is><t>UNTOUCHED_SHEET_GUARD</t></is></c>` +
            `<c r="B1"><v>999</v></c>` +
          `</row>` +
        `</sheetData>` +
      `</worksheet>`,
    ),
    "customXml/item1.xml": powerQueryXml,
    "customXml/itemProps1.xml": xmlDecl(
      `<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml" ds:itemID="{B71D3448-2F3C-44D2-9A2E-8C2418A27B01}">` +
        `<ds:schemaRefs><ds:schemaRef ds:uri="urn:agentic-office-ui:powerquery:v1"/></ds:schemaRefs>` +
      `</ds:datastoreItem>`,
    ),
    "customXml/_rels/item1.xml.rels": xmlDecl(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/>` +
      `</Relationships>`,
    ),
  };

  return buildDeterministicZip(entries);
}

// ---------------------------------------------------------------------------
// 4. script-pdf-acroform-js.pdf (%PDF-1.4 with /Names /JavaScript & /AA /K)
// ---------------------------------------------------------------------------

function buildScriptPdf() {
  const contentStream =
    `BT\n/F1 16 Tf\n72 720 Td\n(PDF AcroForm JavaScript Audit Fixture) Tj\n` +
    `0 -28 Td\n/F1 11 Tf\n(Amount field contains widget /AA /K JavaScript action.) Tj\nET\n`;
  const contentBytes = Buffer.byteLength(contentStream, "ascii");

  const objects = [
    // 1: Catalog
    `1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm 6 0 R /Names << /JavaScript 7 0 R >> >>\nendobj\n`,
    // 2: Pages
    `2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n`,
    // 3: Page 1
    `3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R /Annots [8 0 R] >>\nendobj\n`,
    // 4: Font
    `4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n`,
    // 5: Page content stream
    `5 0 obj\n<< /Length ${contentBytes} >>\nstream\n${contentStream}endstream\nendobj\n`,
    // 6: AcroForm
    `6 0 obj\n<< /Fields [8 0 R] /NeedAppearances true /DA (/F1 12 Tf 0 g) >>\nendobj\n`,
    // 7: Document-level /Names /JavaScript tree
    `7 0 obj\n<< /Names [(DocInitJS) << /S /JavaScript /JS (app.alert("audit-target-doc-js");) >>] >>\nendobj\n`,
    // 8: AcroForm text widget with /AA /K JavaScript action
    `8 0 obj\n<< /Type /Annot /Subtype /Widget /FT /Tx /T (amount) /V (100.00) /Rect [72 640 240 668] /P 3 0 R /F 4 /AA << /K << /S /JavaScript /JS (AFNumber_Keystroke(2,0,0,0,"",true);) >> >> >>\nendobj\n`,
  ];

  const header = `%PDF-1.4\n`;
  let body = header;
  const offsets = [0]; // object 0 free entry
  for (const obj of objects) {
    offsets.push(Buffer.byteLength(body, "ascii"));
    body += obj;
  }
  const xrefOffset = Buffer.byteLength(body, "ascii");
  let xref = `xref\n0 ${objects.length + 1}\n`;
  xref += `0000000000 65535 f \n`;
  for (let i = 1; i <= objects.length; i++) {
    xref += `${String(offsets[i]).padStart(10, "0")} 00000 n \n`;
  }
  const trailer =
    `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefOffset}\n%%EOF\n`;

  return Buffer.from(body + xref + trailer, "ascii");
}

// ---------------------------------------------------------------------------
// Write fixtures and deterministic manifest.json
// ---------------------------------------------------------------------------

function writeFixture(fileName, buffer) {
  const full = path.join(FILES_DIR, fileName);
  writeFileSync(full, buffer);
  return {
    path: toPosix(path.relative(REPO_ROOT, full)),
    bytes: buffer.length,
    sha256: sha256Hex(buffer),
  };
}

function describeRef(id, format, relPath, role, tags, buf) {
  return {
    id,
    format,
    path: relPath,
    role,
    tags,
    bytes: buf.length,
    sha256: sha256Hex(buf),
  };
}

function main() {
  rmSync(FILES_DIR, { recursive: true, force: true });
  mkdirSync(FILES_DIR, { recursive: true });

  const docxMeta = writeFixture("align-docx-mixed-table.docx", buildAlignDocx());
  const pptxMeta = writeFixture("media-pptx-av-deck.pptx", buildMediaPptx());
  const xlsmMeta = writeFixture("macro-xlsx-vba-and-pq.xlsm", buildMacroXlsm());
  const pdfMeta = writeFixture("script-pdf-acroform-js.pdf", buildScriptPdf());

  const manifest = {
    schemaVersion: "2.0.0",
    generatedAt: FIXED_GENERATED_AT,
    generatorScript: "scripts/fixtures/generate-editing-benchmark-corpus-v2.mjs",
    fixedZipTimestamp: FIXED_GENERATED_AT,
    syntheticFixtures: [
      {
        id: "syn-v2-docx-align-mixed",
        format: "docx",
        ...docxMeta,
        role: "canonical-handle-alignment-mixed-table-and-field-codes",
        expectedComOpen: true,
        embeddedAssets: {
          "word/media/image1.png": {
            bytes: assetImagePng.length,
            sha256: sha256Hex(assetImagePng),
          },
        },
        fieldCodes: ["MERGEFIELD CustomerName", "DATE", "IF"],
        blastRadiusUntouchedParts: [
          "docProps/custom.xml",
          "word/styles.xml",
        ],
      },
      {
        id: "syn-v2-pptx-media-av",
        format: "pptx",
        ...pptxMeta,
        role: "video-audio-lifecycle-timing-and-untouched-slide-guard",
        expectedComOpen: true,
        embeddedAssets: {
          "ppt/media/media1.webm": {
            bytes: assetVideoWebm.length,
            sha256: sha256Hex(assetVideoWebm),
          },
          "ppt/media/media2.wav": {
            bytes: assetAudioWav.length,
            sha256: sha256Hex(assetAudioWav),
          },
          "ppt/media/image1.png": {
            bytes: assetImagePng.length,
            sha256: sha256Hex(assetImagePng),
          },
          "ppt/media/captions1.vtt": {
            bytes: Buffer.byteLength("WEBVTT\n\n00:00:00.000 --> 00:00:01.000\nSample V2 caption line\n", "utf8"),
            sha256: sha256Hex(Buffer.from("WEBVTT\n\n00:00:00.000 --> 00:00:01.000\nSample V2 caption line\n", "utf8")),
          },
        },
        blastRadiusUntouchedParts: [
          "ppt/slides/slide3.xml",
          "ppt/theme/theme1.xml",
        ],
      },
      {
        id: "syn-v2-xlsx-macro-pq",
        format: "xlsm",
        comFormat: "xlsx",
        ...xlsmMeta,
        role: "vba-passthrough-cfbf-audit-power-query-and-strip",
        expectedComOpen: true,
        preserveVbaProject: true,
        vbaProjectPart: "xl/vbaProject.bin",
        vbaProjectSha256: sha256Hex(assetVbaBin),
        vbaProjectBytes: assetVbaBin.length,
        vbaStreamEncoding: "plaintext-stub",
        vbaSourceSubstrings: [
          'Attribute VB_Name = "Module1"',
          'Attribute VB_Name = "ThisWorkbook"',
        ],
        powerQueryPart: "customXml/item1.xml",
        excelCells: [
          { sheet: "Model", cell: "B2", expected: 100, tolerance: 1e-9 },
          { sheet: "Model", cell: "B3", expected: 200, tolerance: 1e-9 },
          { sheet: "Model", cell: "B4", expected: 300, tolerance: 1e-9 },
          { sheet: "Model", cell: "B5", expected: 600, tolerance: 1e-9 },
          { sheet: "Untouched", cell: "B1", expected: 999, tolerance: 1e-9 },
        ],
        embeddedAssets: {
          "xl/media/image1.png": {
            bytes: assetImagePng.length,
            sha256: sha256Hex(assetImagePng),
          },
        },
        blastRadiusUntouchedParts: [
          "xl/vbaProject.bin",
          "xl/worksheets/sheet2.xml",
          "xl/styles.xml",
        ],
      },
      {
        id: "syn-v2-pdf-acroform-js",
        format: "pdf",
        ...pdfMeta,
        role: "pdf-acroform-javascript-audit-and-strip",
        expectedComOpen: false,
        scriptMarkers: [
          'app.alert("audit-target-doc-js");',
          'AFNumber_Keystroke(2,0,0,0,"",true);',
        ],
      },
    ],
    referencedFixtures: [
      describeRef(
        "ref-xlsx-macros",
        "xlsm",
        REF_XLSM_REL,
        "macro-preservation-source",
        ["xlsm", "vba", "cfbf", "macro"],
        refXlsmBuf,
      ),
      describeRef(
        "ref-pptx-av",
        "pptx",
        REF_PPTX_AV_REL,
        "playback-media-source",
        ["pptx", "video", "audio", "webm", "wav", "timing"],
        refPptxAvBuf,
      ),
      describeRef(
        "ref-pptx-trigger",
        "pptx",
        REF_PPTX_TRIGGER_REL,
        "interactive-trigger-timing",
        ["pptx", "timing", "trigger"],
        refPptxTriggerBuf,
      ),
    ],
  };

  const manifestJson = JSON.stringify(manifest, null, 2) + "\n";
  writeFileSync(MANIFEST_PATH, manifestJson, "utf8");
  console.log(`Generated v2 corpus at ${toPosix(path.relative(REPO_ROOT, CORPUS_ROOT))}`);
  console.log(`manifest.json sha256: ${sha256Hex(Buffer.from(manifestJson, "utf8"))}`);
  for (const f of manifest.syntheticFixtures) {
    console.log(`  ${f.id}: ${f.bytes} B  sha256=${f.sha256}`);
  }
}

main();
