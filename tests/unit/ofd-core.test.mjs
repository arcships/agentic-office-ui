import assert from "node:assert/strict"
import { readFileSync } from "node:fs"
import { dirname, resolve } from "node:path"
import { fileURLToPath } from "node:url"
import test from "node:test"
import { inflateSync } from "node:zlib"
import * as pdfjs from "pdfjs-dist/legacy/build/pdf.mjs"
import {
  exportOfdAsPdf,
  mmToPt,
  parseOfdBytes,
  verifyOfdSeals,
} from "../../packages/ofd-core/dist/index.js"

const __dirname = dirname(fileURLToPath(import.meta.url))
const repoRoot = resolve(__dirname, "../..")
const corpusDir = resolve(repoRoot, "tests/wps-ofd-corpus")

function loadCorpus(id) {
  return new Uint8Array(readFileSync(resolve(corpusDir, "files", `${id}.ofd`)))
}

/**
 * Build a minimal, cross-platform valid TrueType (`sfnt` 0x00010000) font in memory
 * so fontkit embedding tests never depend on OS-specific system font paths.
 */
function buildSyntheticTtf({
  familyName = "SyntheticCJK",
  unitsPerEm = 1000,
  ascent = 850,
  descent = -150,
  capHeight = 700,
  glyphs = [],
} = {}) {
  const sorted = [...glyphs].sort((a, b) => a.codePoint - b.codePoint)
  const numGlyphs = 1 + sorted.length // GID 0 = .notdef

  function pad4(buf) {
    const rem = buf.byteLength % 4
    if (rem === 0) return buf
    const out = new Uint8Array(buf.byteLength + (4 - rem))
    out.set(buf)
    return out
  }

  function calcChecksum(bytes) {
    const padded = pad4(bytes)
    const dv = new DataView(padded.buffer, padded.byteOffset, padded.byteLength)
    let sum = 0
    for (let i = 0; i < padded.byteLength; i += 4) {
      sum = (sum + dv.getUint32(i, false)) >>> 0
    }
    return sum >>> 0
  }

  // head (54 bytes)
  const head = new Uint8Array(54)
  {
    const dv = new DataView(head.buffer)
    dv.setUint32(0, 0x00010000, false) // major/minor
    dv.setUint32(4, 0x00010000, false) // fontRevision
    dv.setUint32(8, 0, false) // checkSumAdjustment placeholder
    dv.setUint32(12, 0x5f0f3cf5, false) // magicNumber
    dv.setUint16(16, 0x000b, false) // flags
    dv.setUint16(18, unitsPerEm, false)
    dv.setInt16(36, 0, false) // xMin
    dv.setInt16(38, descent, false) // yMin
    dv.setInt16(40, unitsPerEm, false) // xMax
    dv.setInt16(42, ascent, false) // yMax
    dv.setUint16(44, 0, false) // macStyle
    dv.setUint16(46, 8, false) // lowestRecPPEM
    dv.setInt16(48, 2, false) // fontDirectionHint
    dv.setInt16(50, 0, false) // indexToLocFormat = short (16-bit offsets / 2)
    dv.setInt16(52, 0, false) // glyphDataFormat
  }

  // hhea (36 bytes)
  const hhea = new Uint8Array(36)
  {
    const dv = new DataView(hhea.buffer)
    dv.setUint32(0, 0x00010000, false)
    dv.setInt16(4, ascent, false)
    dv.setInt16(6, descent, false)
    dv.setInt16(8, 0, false) // lineGap
    const maxAdv = Math.max(unitsPerEm, ...sorted.map((g) => g.advanceWidth ?? unitsPerEm))
    dv.setUint16(10, maxAdv, false)
    dv.setInt16(16, 1, false) // caretSlopeRise
    dv.setUint16(34, numGlyphs, false) // numberOfHMetrics
  }

  // hmtx (numGlyphs * 4 bytes)
  const hmtx = new Uint8Array(numGlyphs * 4)
  {
    const dv = new DataView(hmtx.buffer)
    dv.setUint16(0, Math.round(unitsPerEm / 2), false) // .notdef advance
    dv.setInt16(2, 0, false)
    for (let i = 0; i < sorted.length; i += 1) {
      const adv = sorted[i].advanceWidth ?? unitsPerEm
      dv.setUint16((i + 1) * 4, adv, false)
      dv.setInt16((i + 1) * 4 + 2, 0, false)
    }
  }

  // maxp v1.0 (32 bytes)
  const maxp = new Uint8Array(32)
  {
    const dv = new DataView(maxp.buffer)
    dv.setUint32(0, 0x00010000, false)
    dv.setUint16(4, numGlyphs, false)
    dv.setUint16(6, 4, false) // maxPoints
    dv.setUint16(8, 1, false) // maxContours
  }

  // Minimal empty glyf/loca (short format, 0-length simple glyphs)
  const glyf = new Uint8Array(4)
  const loca = new Uint8Array((numGlyphs + 1) * 2)

  // post v3.0 (32 bytes)
  const post = new Uint8Array(32)
  {
    const dv = new DataView(post.buffer)
    dv.setUint32(0, 0x00030000, false)
    dv.setInt16(8, -100, false)
    dv.setInt16(10, 50, false)
  }

  // OS/2 v2 (96 bytes) so fontkit reports capHeight cleanly
  const os2 = new Uint8Array(96)
  {
    const dv = new DataView(os2.buffer)
    dv.setUint16(0, 2, false) // version 2
    dv.setInt16(2, Math.round(unitsPerEm / 2), false) // xAvgCharWidth
    dv.setUint16(4, 400, false) // usWeightClass
    dv.setUint16(6, 5, false) // usWidthClass
    dv.setInt16(68, ascent, false) // sTypoAscender
    dv.setInt16(70, descent, false) // sTypoDescender
    dv.setUint16(74, ascent, false) // usWinAscent
    dv.setUint16(76, Math.abs(descent), false) // usWinDescent
    dv.setInt16(86, Math.round(capHeight * 0.7), false) // sxHeight
    dv.setInt16(88, capHeight, false) // sCapHeight
  }

  // cmap format 4 (Windows Unicode BMP)
  const endCodes = sorted.map((g) => g.codePoint)
  const startCodes = sorted.map((g) => g.codePoint)
  const idDeltas = sorted.map((g, i) => ((i + 1 - g.codePoint) & 0xffff))
  endCodes.push(0xffff)
  startCodes.push(0xffff)
  idDeltas.push(1)
  const segCount = endCodes.length
  const segCountX2 = segCount * 2
  const searchRange = 2 * Math.pow(2, Math.floor(Math.log2(segCount)))
  const entrySelector = Math.floor(Math.log2(segCount))
  const rangeShift = segCountX2 - searchRange
  const subLen = 16 + segCount * 8
  const cmap = new Uint8Array(12 + subLen)
  {
    const dv = new DataView(cmap.buffer)
    dv.setUint16(0, 0, false) // version
    dv.setUint16(2, 1, false) // numTables
    dv.setUint16(4, 3, false) // platformID = Windows
    dv.setUint16(6, 1, false) // encodingID = Unicode BMP
    dv.setUint32(8, 12, false) // offset
    // format 4 subtable
    let o = 12
    dv.setUint16(o, 4, false)
    dv.setUint16(o + 2, subLen, false)
    dv.setUint16(o + 4, 0, false) // language
    dv.setUint16(o + 6, segCountX2, false)
    dv.setUint16(o + 8, searchRange, false)
    dv.setUint16(o + 10, entrySelector, false)
    dv.setUint16(o + 12, rangeShift, false)
    o += 14
    for (const c of endCodes) { dv.setUint16(o, c, false); o += 2 }
    dv.setUint16(o, 0, false); o += 2 // reservedPad
    for (const c of startCodes) { dv.setUint16(o, c, false); o += 2 }
    for (const d of idDeltas) { dv.setInt16(o, (d << 16) >> 16, false); o += 2 }
    for (let i = 0; i < segCount; i += 1) { dv.setUint16(o, 0, false); o += 2 } // idRangeOffset
  }

  // name table (family, fullName, postscriptName)
  function encodeUtf16Be(str) {
    const out = new Uint8Array(str.length * 2)
    const dv = new DataView(out.buffer)
    for (let i = 0; i < str.length; i += 1) {
      dv.setUint16(i * 2, str.charCodeAt(i), false)
    }
    return out
  }
  const nameRecords = [
    { nameId: 1, bytes: encodeUtf16Be(familyName) },
    { nameId: 4, bytes: encodeUtf16Be(familyName) },
    { nameId: 6, bytes: encodeUtf16Be(familyName) },
  ]
  const storageOffset = 6 + nameRecords.length * 12
  let strLen = 0
  for (const r of nameRecords) strLen += r.bytes.byteLength
  const name = new Uint8Array(storageOffset + strLen)
  {
    const dv = new DataView(name.buffer)
    dv.setUint16(0, 0, false) // format
    dv.setUint16(2, nameRecords.length, false)
    dv.setUint16(4, storageOffset, false)
    let cursor = 0
    for (let i = 0; i < nameRecords.length; i += 1) {
      const r = nameRecords[i]
      const recOff = 6 + i * 12
      dv.setUint16(recOff, 3, false) // platform Windows
      dv.setUint16(recOff + 2, 1, false) // Unicode BMP
      dv.setUint16(recOff + 4, 0x0409, false) // en-US
      dv.setUint16(recOff + 6, r.nameId, false)
      dv.setUint16(recOff + 8, r.bytes.byteLength, false)
      dv.setUint16(recOff + 10, cursor, false)
      name.set(r.bytes, storageOffset + cursor)
      cursor += r.bytes.byteLength
    }
  }

  const tables = [
    ["OS/2", os2],
    ["cmap", cmap],
    ["glyf", glyf],
    ["head", head],
    ["hhea", hhea],
    ["hmtx", hmtx],
    ["loca", loca],
    ["maxp", maxp],
    ["name", name],
    ["post", post],
  ].sort((a, b) => (a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0))

  const numTables = tables.length
  const maxPow2 = Math.pow(2, Math.floor(Math.log2(numTables)))
  const headerSize = 12 + numTables * 16
  let totalSize = headerSize
  for (const [, raw] of tables) totalSize += pad4(raw).byteLength

  const font = new Uint8Array(totalSize)
  const dv = new DataView(font.buffer)
  dv.setUint32(0, 0x00010000, false)
  dv.setUint16(4, numTables, false)
  dv.setUint16(6, maxPow2 * 16, false)
  dv.setUint16(8, Math.floor(Math.log2(numTables)), false)
  dv.setUint16(10, numTables * 16 - maxPow2 * 16, false)

  let offset = headerSize
  let headOffset = 0
  for (let i = 0; i < numTables; i += 1) {
    const [tag, raw] = tables[i]
    const padded = pad4(raw)
    const dirOff = 12 + i * 16
    for (let j = 0; j < 4; j += 1) font[dirOff + j] = tag.charCodeAt(j)
    dv.setUint32(dirOff + 4, calcChecksum(raw), false)
    dv.setUint32(dirOff + 8, offset, false)
    dv.setUint32(dirOff + 12, raw.byteLength, false)
    if (tag === "head") headOffset = offset
    font.set(padded, offset)
    offset += padded.byteLength
  }

  const wholeSum = calcChecksum(font)
  dv.setUint32(headOffset + 8, (0xb1b0afba - wholeSum) >>> 0, false)
  return font
}

function makeMinimalOfdDoc(textCodes, options = {}) {
  return {
    version: "1.1",
    docType: "OFD",
    docRootPath: "Doc_0/Document.xml",
    docInfo: { title: "Unit Test" },
    defaultPageAreaMm: { x: 0, y: 0, width: 210, height: 297 },
    fonts: options.fonts ?? {},
    medias: {},
    templates: {},
    pages: [
      {
        id: "1",
        pageIndex: 0,
        baseLoc: "Doc_0/Pages/Page_0/Content.xml",
        widthMm: 210,
        heightMm: 297,
        templateRefs: [],
        layers: [
          {
            id: "1",
            type: "Body",
            objects: [
              {
                kind: "text",
                id: "10",
                boundaryMm: { x: 10, y: 10, width: 180, height: 20 },
                clips: [],
                sizeMm: options.sizeMm ?? 3.5277778, // exactly 10pt!
                textCodes,
                cgTransforms: [],
                text: textCodes.map((t) => t.text).join(""),
              },
            ],
          },
        ],
        texts: textCodes.map((t) => t.text),
        pathCount: 0,
        imageCount: 0,
        cgTransformCount: 0,
      },
    ],
    outlines: [],
    customTagEntries: [],
    customTags: {},
    attachments: [],
    annotations: [],
    seals: [],
    signs: [],
    verificationLevel: "structural-only",
    immutablePartSha256: {},
    rawEntries: {},
    recursionDepth: 0,
    warnings: [],
  }
}

function extractStreamAfterToken(pdfBytes, headerRegex) {
  const latin1 = Buffer.from(pdfBytes).toString("latin1")
  const match = latin1.match(headerRegex)
  assert.ok(match, `PDF missing stream matching ${headerRegex}`)
  const start = match.index + match[0].length
  const end = latin1.indexOf("\nendstream", start)
  assert.ok(end >= start, "PDF stream missing endstream")
  return pdfBytes.subarray(start, end)
}

test("DEF-W1c: embeds TrueType CJK font with CIDFontType2, FontFile2, CIDToGIDMap, and ToUnicode", async () => {
  const text = "测试中"
  const glyphs = Array.from(text).map((ch, idx) => ({
    codePoint: ch.codePointAt(0),
    advanceWidth: 900 + idx * 50,
  }))
  const ttf = buildSyntheticTtf({ familyName: "TestEmbedCJK", unitsPerEm: 1000, glyphs })
  const doc = makeMinimalOfdDoc([{ x: 0, y: 5, deltaX: [], deltaY: [], text }])

  const pdfBytes = exportOfdAsPdf(doc, { cjkFontBytes: ttf })
  const pdfLatin1 = Buffer.from(pdfBytes).toString("latin1")

  assert.equal(pdfLatin1.includes("/Subtype /CIDFontType2"), true)
  assert.equal(pdfLatin1.includes("/BaseFont /TestEmbedCJK"), true)
  assert.equal(pdfLatin1.includes("/Encoding /Identity-H"), true)
  assert.equal(pdfLatin1.includes("/Ordering (Identity) /Supplement 0"), true)
  assert.equal(pdfLatin1.includes("/FontFile2 "), true)
  assert.equal(pdfLatin1.includes("/CIDToGIDMap "), true)
  assert.equal(pdfLatin1.includes(`/Length1 ${ttf.byteLength}`), true)
  assert.equal(pdfLatin1.includes("/STSong-Light"), false)
  assert.equal(pdfLatin1.includes("/W [1 [900 950 1000]]"), true)
  assert.equal(pdfLatin1.includes("<000100020003> Tj"), true)

  // Verify /FontFile2 inflates back to exact TTF bytes
  const fontStream = extractStreamAfterToken(
    pdfBytes,
    new RegExp(`/Length \\d+ /Length1 ${ttf.byteLength} /Filter /FlateDecode >>\\nstream\\n`),
  )
  assert.deepEqual(new Uint8Array(inflateSync(fontStream)), ttf)

  // Verify /CIDToGIDMap inflates to (N+1)*2 BE bytes mapping CID 1..3 -> GIDs matching fontkit
  const cidToGidStream = extractStreamAfterToken(
    pdfBytes,
    /\/Length \d+ \/Filter \/FlateDecode >>\nstream\n/,
  )
  const cidToGid = new Uint8Array(inflateSync(cidToGidStream))
  assert.equal(cidToGid.byteLength, (glyphs.length + 1) * 2)
  const dv = new DataView(cidToGid.buffer, cidToGid.byteOffset, cidToGid.byteLength)
  assert.equal(dv.getUint16(0, false), 0) // CID 0 -> .notdef GID 0
  // Note: synthetic TTF sorts code points ascending: 中 (0x4E2D)=GID1, 测 (0x6D4B)=GID2, 试 (0x8BD5)=GID3
  const expectedGidByChar = new Map(
    [...glyphs].sort((a, b) => a.codePoint - b.codePoint).map((g, i) => [g.codePoint, i + 1]),
  )
  Array.from(text).forEach((ch, idx) => {
    const cid = idx + 1
    assert.equal(dv.getUint16(cid * 2, false), expectedGidByChar.get(ch.codePointAt(0)))
  })

  // Verify /ToUnicode maps sequential CIDs -> exact Unicode code points
  const c1 = text.charCodeAt(0).toString(16).toUpperCase().padStart(4, "0")
  const c2 = text.charCodeAt(1).toString(16).toUpperCase().padStart(4, "0")
  const c3 = text.charCodeAt(2).toString(16).toUpperCase().padStart(4, "0")
  assert.equal(pdfLatin1.includes(`<0001> <${c1}>`), true)
  assert.equal(pdfLatin1.includes(`<0002> <${c2}>`), true)
  assert.equal(pdfLatin1.includes(`<0003> <${c3}>`), true)

  // Verify pdfjs-dist extracts exact Unicode text via embedded /ToUnicode without external cMapUrl
  const task = pdfjs.getDocument({ data: pdfBytes.slice(), verbosity: 0 })
  const pdfDoc = await task.promise
  try {
    const page = await pdfDoc.getPage(1)
    const tc = await page.getTextContent()
    const extracted = tc.items.map((it) => ("str" in it ? it.str : "")).join("")
    assert.equal(extracted, text)
  } finally {
    await task.destroy()
  }
})

test("DEF-W1c: auto-embeds doc.fonts TrueType when enabled and respects embedDocumentFonts: false", () => {
  const text = "票"
  const ttf = buildSyntheticTtf({
    familyName: "DocEmbeddedFont",
    glyphs: [{ codePoint: text.codePointAt(0), advanceWidth: 1000 }],
  })
  const doc = makeMinimalOfdDoc([{ x: 0, y: 5, deltaX: [], deltaY: [], text }], {
    fonts: {
      "1": { id: "1", fontName: "DocEmbeddedFont", fontFileBytes: ttf },
    },
  })

  const embeddedPdf = Buffer.from(exportOfdAsPdf(doc)).toString("latin1")
  assert.equal(embeddedPdf.includes("/Subtype /CIDFontType2"), true)
  assert.equal(embeddedPdf.includes("/FontFile2 "), true)

  const disabledPdf = Buffer.from(exportOfdAsPdf(doc, { embedDocumentFonts: false })).toString("latin1")
  assert.equal(disabledPdf.includes("/Subtype /CIDFontType2"), false)
  assert.equal(disabledPdf.includes("/STSong-Light"), true)
  assert.equal(disabledPdf.includes("/Encoding /UniGB-UTF16-H"), true)
})

test("DEF-W1c: cleanly falls back to STSong-Light when TTF misses glyphs or fails to parse", () => {
  const text = "甲乙"
  // Font only covers "甲", missing "乙"
  const partialTtf = buildSyntheticTtf({
    familyName: "PartialFont",
    glyphs: [{ codePoint: "甲".codePointAt(0), advanceWidth: 1000 }],
  })
  const doc = makeMinimalOfdDoc([{ x: 0, y: 5, deltaX: [], deltaY: [], text }])

  const partialPdf = Buffer.from(exportOfdAsPdf(doc, { cjkFontBytes: partialTtf })).toString("latin1")
  assert.equal(partialPdf.includes("/Subtype /CIDFontType2"), false)
  assert.equal(partialPdf.includes("/STSong-Light"), true)
  assert.equal(partialPdf.includes("/Encoding /UniGB-UTF16-H"), true)

  const corruptTtf = new Uint8Array([0x00, 0x01, 0x00, 0x00, 0xff, 0xff, 0x00, 0x00])
  const corruptPdf = Buffer.from(exportOfdAsPdf(doc, { cjkFontBytes: corruptTtf })).toString("latin1")
  assert.equal(corruptPdf.includes("/Subtype /CIDFontType2"), false)
  assert.equal(corruptPdf.includes("/STSong-Light"), true)
  assert.equal(corruptPdf.includes("/Encoding /UniGB-UTF16-H"), true)
})

test("DEF-W7: exact Helvetica AFM widths, 0.06em mixed-script gap, embedded font advance, and DeltaX", () => {
  // 10pt font size makes em -> pt trivial (1em = 10pt, 0.06em gap = 0.6pt)
  const docMixed = makeMinimalOfdDoc(
    [{ x: 0, y: 5, deltaX: [], deltaY: [], text: "iW@年2" }],
    { sizeMm: 3.5277778 },
  )
  const mixedPdf = Buffer.from(exportOfdAsPdf(docMixed)).toString("latin1")
  // "i"(222) + "W"(944) + "@"(1015) = 2181/1000 = 2.181em -> 21.81pt + 0.6pt gap = 22.41pt
  assert.equal(
    mixedPdf.includes("22.41 0 Td"),
    true,
    `expected exact AFM advance + 0.06em gap (22.41 0 Td) in:\n${mixedPdf}`,
  )
  // Fallback STSong-Light "年" = 1.0em -> 10pt + 0.6pt gap = 10.6pt
  assert.equal(
    mixedPdf.includes("10.6 0 Td"),
    true,
    `expected F2->F1 advance + 0.06em gap (10.6 0 Td) in:\n${mixedPdf}`,
  )

  // Embedded TTF with custom advanceWidth = 800/1000 em -> 8pt + 0.6pt gap = 8.6pt on F2->F1
  const ttf800 = buildSyntheticTtf({
    familyName: "NarrowCJK",
    unitsPerEm: 1000,
    glyphs: [{ codePoint: "年".codePointAt(0), advanceWidth: 800 }],
  })
  const docEmbedded = makeMinimalOfdDoc(
    [{ x: 0, y: 5, deltaX: [], deltaY: [], text: "年2" }],
    { sizeMm: 3.5277778 },
  )
  const embeddedPdf = Buffer.from(
    exportOfdAsPdf(docEmbedded, { cjkFontBytes: ttf800 }),
  ).toString("latin1")
  assert.equal(
    embeddedPdf.includes("8.6 0 Td"),
    true,
    `expected embedded F2 advance (8pt) + 0.06em gap (0.6pt) = 8.6 0 Td in:\n${embeddedPdf}`,
  )

  // Explicit GB/T 33190 DeltaX must be honored verbatim in mm->pt
  const docDelta = makeMinimalOfdDoc(
    [{ x: 0, y: 5, deltaX: [5, 7.5, 4], deltaY: [], text: "A年B" }],
    { sizeMm: 3.5277778 },
  )
  const deltaPdf = Buffer.from(exportOfdAsPdf(docDelta)).toString("latin1")
  const d1 = Number(mmToPt(5).toFixed(3)).toString()
  const d2 = Number(mmToPt(7.5).toFixed(3)).toString()
  assert.equal(deltaPdf.includes(`(A) Tj\n${d1} 0 Td`), true, `missing DeltaX[0]=${d1}`)
  assert.equal(deltaPdf.includes(`${d2} 0 Td`), true, `missing DeltaX[1]=${d2}`)
})

test("verifyOfdSeals: passes raw entry bytes (case-insensitive), isolates thrown errors, keeps structural-only default", async () => {
  const bytes = loadCorpus("ofd-einvoice-vat")
  const doc = parseOfdBytes(bytes)
  assert.equal(doc.verificationLevel, "structural-only")
  assert.ok(doc.seals.length >= 1)

  const seenInputs = []
  const results = await verifyOfdSeals(doc, async (input) => {
    seenInputs.push(input)
    return {
      status: "verified",
      signerName: "Acme Corp",
      issuerName: "Demo Root CA",
      verifiedAt: "2026-12-26T00:00:00Z",
    }
  })
  const firstSeal = doc.seals[0]
  assert.equal(results[firstSeal.signId].status, "verified")
  assert.equal(results[firstSeal.signId].signerName, "Acme Corp")
  assert.equal(seenInputs[0].doc, doc)
  assert.ok(seenInputs[0].signatureXmlBytes instanceof Uint8Array)
  // Default structural-only metadata remains untouched (ADR-04)
  assert.equal(doc.verificationLevel, "structural-only")
  assert.equal(firstSeal.verificationLevel, "structural-only")

  // Verify thrown errors per seal are isolated to "unknown" without aborting other seals
  const multiSealDoc = {
    ...doc,
    seals: [
      { ...firstSeal, signId: "S1", signaturePath: firstSeal.signaturePath.toUpperCase() },
      { ...firstSeal, signId: "S2" },
    ],
  }
  const mixed = await verifyOfdSeals(multiSealDoc, (input) => {
    if (input.seal.signId === "S1") {
      assert.ok(input.signatureXmlBytes instanceof Uint8Array, "case-insensitive lookup must work")
      throw new Error("OCSP endpoint unreachable")
    }
    return { status: "invalid", reason: "Digest mismatch" }
  })
  assert.equal(mixed.S1.status, "unknown")
  assert.equal(mixed.S1.reason, "OCSP endpoint unreachable")
  assert.equal(mixed.S2.status, "invalid")
  assert.equal(mixed.S2.reason, "Digest mismatch")
})
