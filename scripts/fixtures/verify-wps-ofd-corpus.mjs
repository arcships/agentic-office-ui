#!/usr/bin/env node
/**
 * Independent structural verifier for the 20-file WPS + OFD evaluation corpus.
 * Validates manifest integrity, SHA-256 digests, OFD XML & GB/T 38540 SESeal
 * (PNG and nested sub-OFD), WPS DISPIMG wiring, OLE2 CFB headers/stream names,
 * and genuine FAT sector cycle in negative-cfb-fat-loop.et.
 */

import { createHash } from "node:crypto";
import { existsSync, readFileSync, readdirSync } from "node:fs";
import path from "node:path";
import process from "node:process";
import { createRequire } from "node:module";

const root = path.resolve(import.meta.dirname, "../..");
const requireFromDocx = createRequire(path.join(root, "packages", "docx-core", "package.json"));
const { unzipSync, strFromU8 } = requireFromDocx("fflate");
const { DOMParser } = requireFromDocx("@xmldom/xmldom");

const corpusDir = path.join(root, "tests", "wps-ofd-corpus");
const manifestPath = path.join(corpusDir, "manifest.json");
const filesDir = path.join(corpusDir, "files");
const oraclesDir = path.join(corpusDir, "oracles");

const CFB_MAGIC = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
const ZIP_MAGIC = Buffer.from([0x50, 0x4b, 0x03, 0x04]);
const PNG_MAGIC = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);

const failures = [];
const passes = [];

function assert(cond, msg) {
  if (cond) passes.push(msg);
  else failures.push(msg);
}

function sha256(buf) {
  return createHash("sha256").update(buf).digest("hex");
}

function parseXmlStrict(name, text) {
  const errors = [];
  const doc = new DOMParser({
    onError: (level, msg) => {
      if (level === "error" || level === "fatalError") errors.push(`${level}: ${msg}`);
    },
  }).parseFromString(text, "application/xml");
  assert(errors.length === 0 && doc?.documentElement != null, `${name}: valid XML (${errors.join("; ")})`);
  return doc;
}

function readCfbDirectoryNames(bytes) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const sectorShift = view.getUint16(30, true);
  const sectorSize = 1 << sectorShift;
  const firstDirSector = view.getUint32(48, true);
  const dirOffset = (firstDirSector + 1) * sectorSize;
  const names = [];
  for (let off = dirOffset; off + 128 <= Math.min(bytes.byteLength, dirOffset + sectorSize * 4); off += 128) {
    const nameLen = view.getUint16(off + 64, true);
    const entryType = bytes[off + 66];
    if (entryType === 0 || nameLen < 2 || nameLen > 64) continue;
    const raw = Buffer.from(bytes.subarray(off, off + nameLen - 2));
    names.push(raw.toString("utf16le"));
  }
  return names;
}

function detectFatCycle(bytes) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const sectorSize = 1 << view.getUint16(30, true);
  const fatSector = view.getUint32(76, true); // DIFAT[0]
  const fatOffset = (fatSector + 1) * sectorSize;
  const count = sectorSize / 4;
  const fat = [];
  for (let i = 0; i < count; i += 1) fat.push(view.getUint32(fatOffset + i * 4, true));
  const visited = new Set();
  let cur = 0;
  while (cur < count && cur < 0xfffffffa) {
    if (visited.has(cur)) return true;
    visited.add(cur);
    cur = fat[cur];
  }
  return false;
}

assert(existsSync(manifestPath), "manifest.json exists");
const manifest = JSON.parse(readFileSync(manifestPath, "utf8"));
assert(manifest.version === 1, "manifest version === 1");
assert(manifest.containsSensitiveData === false, "containsSensitiveData === false");
assert(Array.isArray(manifest.entries) && manifest.entries.length === 34, `manifest has 34 entries (got ${manifest.entries?.length})`);

const actualFiles = readdirSync(filesDir).sort();
const declaredFiles = manifest.entries.map((e) => e.file).sort();
assert(
  JSON.stringify(actualFiles) === JSON.stringify(declaredFiles),
  `files/ matches manifest exactly (${actualFiles.length} files)`,
);

const seenIds = new Set();
for (const entry of manifest.entries) {
  assert(!seenIds.has(entry.id), `${entry.id}: unique id`);
  seenIds.add(entry.id);

  const fp = path.join(filesDir, entry.file);
  const op = path.join(oraclesDir, entry.oracleFile);
  assert(existsSync(fp), `${entry.id}: binary file exists`);
  assert(existsSync(op), `${entry.id}: oracle JSON exists`);
  const bytes = readFileSync(fp);
  assert(bytes.byteLength === entry.bytes, `${entry.id}: byte length matches (${bytes.byteLength})`);
  assert(sha256(bytes) === entry.sha256, `${entry.id}: sha256 matches`);
  const oracle = JSON.parse(readFileSync(op, "utf8"));
  assert(oracle.id === entry.id, `${entry.id}: oracle id matches`);

  // Container-specific deep checks
  if (entry.actualContainer === "zip-ofd") {
    assert(bytes.subarray(0, 4).equals(ZIP_MAGIC), `${entry.id}: starts with ZIP magic`);
    const zip = unzipSync(new Uint8Array(bytes));
    assert(Boolean(zip["OFD.xml"]), `${entry.id}: contains OFD.xml`);
    for (const [partName, data] of Object.entries(zip)) {
      if (partName.endsWith(".xml")) {
        parseXmlStrict(`${entry.id}!${partName}`, strFromU8(data));
      }
    }
    if (oracle.immutablePartSha256) {
      for (const [partName, expectedHash] of Object.entries(oracle.immutablePartSha256)) {
        assert(Boolean(zip[partName]), `${entry.id}: immutable part exists (${partName})`);
        assert(sha256(zip[partName]) === expectedHash, `${entry.id}: immutable part sha256 matches (${partName})`);
      }
    }
    for (const seal of oracle.seals || []) {
      const esl = zip[`Doc_0/Signs/${seal.signId}/Seal.esl`];
      assert(Boolean(esl && esl[0] === 0x30), `${entry.id}: Seal.esl starts with ASN.1 DER SEQUENCE (0x30)`);
      const buf = Buffer.from(esl);
      if (seal.pictureType === "png") {
        assert(buf.includes(PNG_MAGIC), `${entry.id}: Seal.esl embeds valid PNG magic`);
      } else if (seal.pictureType === "ofd") {
        const subIdx = buf.indexOf(ZIP_MAGIC);
        assert(subIdx > 0, `${entry.id}: Seal.esl embeds nested sub-OFD ZIP magic`);
        const subZip = unzipSync(new Uint8Array(buf.subarray(subIdx)));
        assert(Boolean(subZip["OFD.xml"]), `${entry.id}: nested sub-OFD contains OFD.xml`);
      }
    }
  } else if (entry.actualContainer.startsWith("zip-ooxml-")) {
    assert(bytes.subarray(0, 4).equals(ZIP_MAGIC), `${entry.id}: starts with ZIP magic`);
    const zip = unzipSync(new Uint8Array(bytes));
    assert(Boolean(zip["[Content_Types].xml"]), `${entry.id}: contains [Content_Types].xml`);
    for (const [partName, data] of Object.entries(zip)) {
      if (partName.endsWith(".xml") || partName.endsWith(".rels")) {
        parseXmlStrict(`${entry.id}!${partName}`, strFromU8(data));
      }
    }
    if (entry.features.includes("wps:dispimg")) {
      const ci = strFromU8(zip["xl/cellimages.xml"] || new Uint8Array());
      const ciRels = strFromU8(zip["xl/_rels/cellimages.xml.rels"] || new Uint8Array());
      const sh = strFromU8(zip["xl/worksheets/sheet1.xml"] || new Uint8Array());
      assert(ci.includes("etc:cellImages"), `${entry.id}: xl/cellimages.xml has etc:cellImages`);
      assert(ciRels.includes("media/image1.png"), `${entry.id}: cellimages rels point to media`);
      for (const img of oracle.cellImages || []) {
        assert(Boolean(zip[img.mediaPath]), `${entry.id}: media exists (${img.mediaPath})`);
        assert(ci.includes(`name="${img.id}"`), `${entry.id}: cellimages defines ${img.id}`);
        assert(sh.includes(`DISPIMG(&quot;${img.id}&quot;`), `${entry.id}: sheet invokes DISPIMG(${img.id})`);
      }
    }
  } else if (entry.actualContainer.startsWith("ole2-cfb-")) {
    assert(bytes.subarray(0, 8).equals(CFB_MAGIC), `${entry.id}: starts with OLE2 CFB magic`);
    const names = readCfbDirectoryNames(bytes);
    if (entry.actualContainer === "ole2-cfb-biff8") {
      assert(names.includes("Workbook") || names.includes("Book"), `${entry.id}: CFB has Workbook/Book stream (${names.join(",")})`);
    } else if (entry.actualContainer === "ole2-cfb-msdoc") {
      assert(names.includes("WordDocument"), `${entry.id}: CFB has WordDocument stream (${names.join(",")})`);
    } else if (entry.actualContainer === "ole2-cfb-msppt") {
      assert(names.includes("PowerPoint Document"), `${entry.id}: CFB has PowerPoint Document stream (${names.join(",")})`);
    } else if (entry.actualContainer === "ole2-cfb-encrypted") {
      assert(names.includes("EncryptionInfo") && names.includes("EncryptedPackage"), `${entry.id}: CFB has EncryptionInfo + EncryptedPackage`);
    } else if (entry.actualContainer === "ole2-cfb-corrupt") {
      assert(detectFatCycle(bytes), `${entry.id}: FAT table contains genuine sector cycle`);
    }
  } else if (entry.actualContainer === "wps-cloud-json") {
    const parsed = JSON.parse(bytes.toString("utf8"));
    assert(parsed.kso_cloud_doc === true && parsed.type === "kdoc", `${entry.id}: valid WPS cloud pointer JSON`);
  } else if (entry.actualContainer === "text-rtf") {
    const head = bytes.subarray(0, 64).toString("ascii");
    assert(head.startsWith("{\\rtf1"), `${entry.id}: starts with {\\rtf1 magic`);
  } else if (entry.actualContainer === "text-html-excel") {
    const text = bytes.toString("utf8");
    assert(text.includes("<html") && text.includes("<table") && text.includes("x:fmla"), `${entry.id}: HTML Excel table with x:fmla`);
  } else if (entry.actualContainer === "text-mhtml") {
    const head = bytes.subarray(0, 256).toString("ascii");
    assert(head.includes("MIME-Version: 1.0") && head.toLowerCase().includes("multipart/related"), `${entry.id}: valid MHTML multipart header`);
  } else if (entry.actualContainer === "xml-word-2003") {
    const text = bytes.toString("utf8");
    assert(text.includes("Word.Document") && text.includes("wordDocument"), `${entry.id}: valid Word 2003 Flat XML`);
  } else if (entry.actualContainer === "xml-excel-2003") {
    const text = bytes.toString("utf8");
    assert(text.includes("Excel.Sheet") && text.includes("urn:schemas-microsoft-com:office:spreadsheet"), `${entry.id}: valid Excel 2003 SpreadsheetML`);
  } else if (entry.actualContainer.startsWith("zip-odf-")) {
    assert(bytes.subarray(0, 4).equals(ZIP_MAGIC), `${entry.id}: starts with ZIP magic`);
    const zip = unzipSync(new Uint8Array(bytes));
    assert(Boolean(zip["mimetype"]) && Boolean(zip["content.xml"]), `${entry.id}: ODF has mimetype and content.xml`);
    parseXmlStrict(`${entry.id}!content.xml`, strFromU8(zip["content.xml"]));
  } else if (entry.actualContainer === "text-tsv") {
    const rows = bytes.toString("utf8").trim().split(/\r?\n/);
    assert(rows.length === oracle.rowCount && rows[0].split("\t").length === oracle.columnCount, `${entry.id}: TSV rows/cols match oracle`);
  } else if (entry.actualContainer === "zip-iwork-preview") {
    assert(bytes.subarray(0, 4).equals(ZIP_MAGIC), `${entry.id}: starts with ZIP magic`);
    const zip = unzipSync(new Uint8Array(bytes));
    const pdf = zip["QuickLook/Preview.pdf"];
    assert(Boolean(zip["Index/Document.iwa"]) && Boolean(pdf), `${entry.id}: iWork has Index/Document.iwa and QuickLook/Preview.pdf`);
    const pdfStr = Buffer.from(pdf).toString("ascii");
    assert(pdfStr.startsWith("%PDF-1.4") && pdfStr.includes("%%EOF"), `${entry.id}: Preview.pdf is valid PDF-1.4`);
  } else if (entry.actualContainer === "zip-iwork-no-preview") {
    assert(bytes.subarray(0, 4).equals(ZIP_MAGIC), `${entry.id}: starts with ZIP magic`);
    const zip = unzipSync(new Uint8Array(bytes));
    assert(Boolean(zip["Index/Document.iwa"]) && !zip["QuickLook/Preview.pdf"], `${entry.id}: iWork missing QuickLook/Preview.pdf as expected`);
  }
}

console.log(`WPS+OFD corpus verification: ${passes.length} checks passed, ${failures.length} failed.`);
if (failures.length > 0) {
  for (const f of failures) console.error(`FAIL: ${f}`);
  process.exit(1);
}
