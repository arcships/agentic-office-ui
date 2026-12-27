/**
 * Pure TypeScript, browser- and Node-safe read-only CFBF (OLE2) + MS-OVBA
 * source extractor.
 *
 * Zero Node builtins, zero `eval`, zero `new Function`, zero external deps.
 * Supports both MS-OVBA section 2.4.1 compressed module streams (`0x01`
 * signature byte) and uncompressed plaintext stub streams containing
 * `Attribute VB_Name =`.
 */

const CFBF_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1] as const
const DIFAT_HEADER_COUNT = 109
const ENDOFCHAIN = 0xfffffffe
const FREESECT = 0xffffffff
const FATSECT = 0xfffffffd
const DIFSECT = 0xfffffffc

const textDecoderUtf8 = new TextDecoder("utf-8", { fatal: false })

export interface ExtractedVbaSource {
  streamName: string
  moduleName: string
  encoding: "ms-ovba" | "plaintext-stub"
  source: string
  readOnly: true
}

interface CfbfDirEntry {
  index: number
  name: string
  objectType: number
  startSector: number
  streamSize: number
}

export function hasCfbfMagic(bytes: Uint8Array): boolean {
  if (bytes.byteLength < 8) return false
  for (let i = 0; i < CFBF_MAGIC.length; i += 1) {
    if (bytes[i] !== CFBF_MAGIC[i]) return false
  }
  return true
}

function decodeLatin1(bytes: Uint8Array): string {
  let out = ""
  const chunkSize = 0x8000
  for (let i = 0; i < bytes.byteLength; i += chunkSize) {
    const end = Math.min(i + chunkSize, bytes.byteLength)
    const slice = bytes.subarray(i, end)
    let chunk = ""
    for (let j = 0; j < slice.byteLength; j += 1) {
      chunk += String.fromCharCode(slice[j]!)
    }
    out += chunk
  }
  return out
}

function decodeUtf16Le(bytes: Uint8Array): string {
  let out = ""
  for (let i = 0; i + 1 < bytes.byteLength; i += 2) {
    const code = bytes[i]! | (bytes[i + 1]! << 8)
    out += String.fromCharCode(code)
  }
  return out
}

function isValidSectorIndex(sector: number, maxSectors: number): boolean {
  return (
    sector >= 0 &&
    sector < maxSectors &&
    sector !== ENDOFCHAIN &&
    sector !== FREESECT &&
    sector !== FATSECT &&
    sector !== DIFSECT
  )
}

function readSectorChain(
  bytes: Uint8Array,
  sectorSize: number,
  fat: readonly number[],
  startSector: number,
  maxBytes?: number,
): Uint8Array {
  const maxSectors = Math.floor((bytes.byteLength - sectorSize) / sectorSize)
  const visited = new Set<number>()
  const chunks: Uint8Array[] = []
  let total = 0
  let current = startSector

  while (isValidSectorIndex(current, maxSectors)) {
    if (visited.has(current)) break
    visited.add(current)
    const offset = (current + 1) * sectorSize
    if (offset + sectorSize > bytes.byteLength) break
    chunks.push(bytes.subarray(offset, offset + sectorSize))
    total += sectorSize
    if (maxBytes !== undefined && total >= maxBytes) break
    const next = fat[current]
    if (next === undefined) break
    current = next
  }

  const outLen = maxBytes !== undefined ? Math.min(total, maxBytes) : total
  const out = new Uint8Array(outLen)
  let pos = 0
  for (const chunk of chunks) {
    if (pos >= outLen) break
    const copyLen = Math.min(chunk.byteLength, outLen - pos)
    out.set(chunk.subarray(0, copyLen), pos)
    pos += copyLen
  }
  return out
}

function readMiniSectorChain(
  miniStream: Uint8Array,
  miniSectorSize: number,
  miniFat: readonly number[],
  startSector: number,
  streamSize: number,
): Uint8Array {
  const maxMiniSectors = Math.floor(miniStream.byteLength / miniSectorSize)
  const visited = new Set<number>()
  const out = new Uint8Array(streamSize)
  let pos = 0
  let current = startSector

  while (pos < streamSize && isValidSectorIndex(current, maxMiniSectors)) {
    if (visited.has(current)) break
    visited.add(current)
    const offset = current * miniSectorSize
    if (offset + miniSectorSize > miniStream.byteLength) break
    const copyLen = Math.min(miniSectorSize, streamSize - pos)
    out.set(miniStream.subarray(offset, offset + copyLen), pos)
    pos += copyLen
    const next = miniFat[current]
    if (next === undefined) break
    current = next
  }

  return pos < streamSize ? out.subarray(0, pos) : out
}

/**
 * Parses a CFBF / OLE2 container and returns a map of stream name -> raw bytes.
 * Returns an empty map if the input does not have valid CFBF magic or header.
 */
export function parseCfbfStreams(bytes: Uint8Array): Map<string, Uint8Array> {
  const result = new Map<string, Uint8Array>()
  if (bytes.byteLength < 512 || !hasCfbfMagic(bytes)) {
    return result
  }

  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const majorVersion = view.getUint16(26, true)
  const sectorShift = view.getUint16(30, true)
  const miniSectorShift = view.getUint16(32, true)
  if (sectorShift !== 9 && sectorShift !== 12) return result
  const sectorSize = 1 << sectorShift
  const miniSectorSize = 1 << (miniSectorShift >= 4 && miniSectorShift <= 10 ? miniSectorShift : 6)
  if (bytes.byteLength < sectorSize) return result

  const numFatSectors = view.getUint32(44, true)
  const firstDirSector = view.getUint32(48, true)
  const miniCutoff = view.getUint32(56, true) || 4096
  const firstMiniFatSector = view.getUint32(60, true)
  const numMiniFatSectors = view.getUint32(64, true)
  const firstDifatSector = view.getUint32(68, true)
  const numDifatSectors = view.getUint32(72, true)

  const maxSectors = Math.floor((bytes.byteLength - sectorSize) / sectorSize)
  const intsPerSector = sectorSize / 4

  // Collect FAT sector indices from header DIFAT + chained DIFAT sectors.
  const fatSectorIndices: number[] = []
  for (let i = 0; i < DIFAT_HEADER_COUNT && fatSectorIndices.length < numFatSectors; i += 1) {
    const idx = view.getUint32(76 + i * 4, true)
    if (isValidSectorIndex(idx, maxSectors)) {
      fatSectorIndices.push(idx)
    }
  }

  let difatCur = firstDifatSector
  const visitedDifat = new Set<number>()
  for (let d = 0; d < numDifatSectors && fatSectorIndices.length < numFatSectors; d += 1) {
    if (!isValidSectorIndex(difatCur, maxSectors) || visitedDifat.has(difatCur)) break
    visitedDifat.add(difatCur)
    const offset = (difatCur + 1) * sectorSize
    if (offset + sectorSize > bytes.byteLength) break
    for (let i = 0; i < intsPerSector - 1 && fatSectorIndices.length < numFatSectors; i += 1) {
      const idx = view.getUint32(offset + i * 4, true)
      if (isValidSectorIndex(idx, maxSectors)) {
        fatSectorIndices.push(idx)
      }
    }
    difatCur = view.getUint32(offset + (intsPerSector - 1) * 4, true)
  }

  // Assemble full FAT table.
  const fat: number[] = []
  for (const fatSector of fatSectorIndices) {
    const offset = (fatSector + 1) * sectorSize
    if (offset + sectorSize > bytes.byteLength) break
    for (let i = 0; i < intsPerSector; i += 1) {
      fat.push(view.getUint32(offset + i * 4, true))
    }
  }
  if (fat.length === 0) return result

  // Read directory entries.
  const dirBytes = readSectorChain(bytes, sectorSize, fat, firstDirSector)
  const dirView = new DataView(dirBytes.buffer, dirBytes.byteOffset, dirBytes.byteLength)
  const entries: CfbfDirEntry[] = []
  for (let offset = 0, index = 0; offset + 128 <= dirBytes.byteLength; offset += 128, index += 1) {
    const nameLen = dirView.getUint16(offset + 64, true)
    const objectType = dirBytes[offset + 66]!
    if (nameLen < 2 || nameLen > 64 || objectType === 0) continue
    const rawName = dirBytes.subarray(offset, offset + nameLen - 2)
    const name = decodeUtf16Le(rawName).replace(/\0+$/gu, "")
    const startSector = dirView.getUint32(offset + 116, true)
    const lowSize = dirView.getUint32(offset + 120, true)
    const highSize = majorVersion === 4 ? dirView.getUint32(offset + 124, true) : 0
    const streamSize = highSize * 0x100000000 + lowSize
    entries.push({ index, name, objectType, startSector, streamSize })
  }

  // Optionally load mini-stream and miniFAT if present.
  const rootEntry = entries.find((entry) => entry.objectType === 5)
  let miniStream: Uint8Array = new Uint8Array(0)
  const miniFat: number[] = []
  if (
    rootEntry &&
    rootEntry.streamSize > 0 &&
    isValidSectorIndex(rootEntry.startSector, maxSectors) &&
    numMiniFatSectors > 0 &&
    isValidSectorIndex(firstMiniFatSector, maxSectors)
  ) {
    miniStream = readSectorChain(bytes, sectorSize, fat, rootEntry.startSector, rootEntry.streamSize)
    const miniFatBytes = readSectorChain(bytes, sectorSize, fat, firstMiniFatSector)
    const miniFatView = new DataView(miniFatBytes.buffer, miniFatBytes.byteOffset, miniFatBytes.byteLength)
    for (let i = 0; i + 4 <= miniFatBytes.byteLength; i += 4) {
      miniFat.push(miniFatView.getUint32(i, true))
    }
  }

  // Extract all regular stream entries (objectType === 2).
  for (const entry of entries) {
    if (entry.objectType !== 2 || entry.streamSize <= 0 || !entry.name) continue
    let data: Uint8Array
    if (entry.streamSize < miniCutoff && miniStream.byteLength > 0 && miniFat.length > 0) {
      data = readMiniSectorChain(miniStream, miniSectorSize, miniFat, entry.startSector, entry.streamSize)
    } else if (isValidSectorIndex(entry.startSector, maxSectors)) {
      data = readSectorChain(bytes, sectorSize, fat, entry.startSector, entry.streamSize)
    } else {
      continue
    }
    const existing = result.get(entry.name)
    if (!existing || data.byteLength > existing.byteLength) {
      result.set(entry.name, data)
    }
  }

  return result
}

/**
 * Pure MS-OVBA section 2.4.1.1 RLE decompression.
 * Returns `null` if the buffer is not a valid MS-OVBA compressed container.
 */
export function decompressMsOvba(input: Uint8Array): Uint8Array | null {
  if (input.byteLength < 3 || input[0] !== 0x01) {
    return null
  }
  const output: number[] = []
  let pos = 1

  while (pos < input.byteLength) {
    if (pos + 2 > input.byteLength) break
    const header = input[pos]! | (input[pos + 1]! << 8)
    pos += 2
    const chunkSize = (header & 0x0fff) + 3
    const signature = (header >>> 12) & 0x07
    const isCompressed = (header & 0x8000) !== 0

    if (signature !== 0x03) {
      return null
    }

    const chunkEnd = Math.min(pos + chunkSize - 2, input.byteLength)
    if (!isCompressed) {
      const end = Math.min(pos + 4096, chunkEnd)
      for (let i = pos; i < end; i += 1) {
        output.push(input[i]!)
      }
      pos = end
      continue
    }

    const chunkStartOut = output.length
    while (pos < chunkEnd) {
      const flagByte = input[pos++]!
      for (let bit = 0; bit < 8 && pos < chunkEnd; bit += 1) {
        if ((flagByte & (1 << bit)) === 0) {
          output.push(input[pos++]!)
        } else {
          if (pos + 2 > chunkEnd) {
            pos = chunkEnd
            break
          }
          const copyToken = input[pos]! | (input[pos + 1]! << 8)
          pos += 2
          const difference = output.length - chunkStartOut
          let bitCount = 4
          if (difference > 1) {
            bitCount = Math.max(4, Math.ceil(Math.log2(difference)))
          }
          const lengthMask = 0xffff >>> bitCount
          const offsetMask = (~lengthMask) & 0xffff
          const copyLength = (copyToken & lengthMask) + 3
          const copyOffset = ((copyToken & offsetMask) >>> (16 - bitCount)) + 1
          let copySrc = output.length - copyOffset
          if (copySrc < chunkStartOut) {
            return null
          }
          for (let k = 0; k < copyLength; k += 1) {
            output.push(output[copySrc++]!)
          }
        }
      }
    }
  }

  return Uint8Array.from(output)
}

function decodeTextSafe(bytes: Uint8Array): string {
  const utf8 = textDecoderUtf8.decode(bytes)
  if (!utf8.includes("\ufffd")) return utf8
  return decodeLatin1(bytes)
}

function extractModuleName(source: string, fallback: string): string {
  const match = /Attribute\s+VB_Name\s*=\s*"([^"]+)"/iu.exec(source)
  return match?.[1] ?? fallback
}

function cleanSourceText(text: string): string {
  return text.replace(/\0+$/gu, "").trimEnd()
}

function looksLikePlaintextVba(text: string): boolean {
  return /Attribute\s+VB_Name\s*=\s*"[^"]+"/iu.test(text)
}

function isPrintableRatioHigh(text: string): boolean {
  if (text.length === 0) return false
  let printable = 0
  for (let i = 0; i < text.length; i += 1) {
    const c = text.charCodeAt(i)
    if (c === 9 || c === 10 || c === 13 || (c >= 32 && c <= 126) || c >= 0xc0) {
      printable += 1
    }
  }
  return printable / text.length >= 0.85
}

/**
 * Extracts VBA module sources (read-only) from an OOXML `vbaProject.bin` CFBF
 * binary buffer. Never executes or evaluates extracted code.
 */
export function extractVbaSourcesFromProjectBin(bytes: Uint8Array): ExtractedVbaSource[] {
  const streams = parseCfbfStreams(bytes)
  if (streams.size === 0) return []

  const sources: ExtractedVbaSource[] = []
  for (const [streamName, raw] of streams) {
    if (raw.byteLength === 0) continue

    // 1. Check standard MS-OVBA compressed container at byte 0.
    if (raw[0] === 0x01) {
      const decompressed = decompressMsOvba(raw)
      if (decompressed && decompressed.byteLength > 0) {
        const text = cleanSourceText(decodeTextSafe(decompressed))
        if (looksLikePlaintextVba(text) || (streamName.toLowerCase() !== "dir" && isPrintableRatioHigh(text) && text.length > 0)) {
          sources.push({
            streamName,
            moduleName: extractModuleName(text, streamName),
            encoding: "ms-ovba",
            source: text,
            readOnly: true,
          })
          continue
        }
      }
    }

    // 2. Check uncompressed plaintext stub (e.g., inert fixture `dir` / `ThisWorkbook` streams).
    const rawText = cleanSourceText(decodeTextSafe(raw))
    if (looksLikePlaintextVba(rawText)) {
      sources.push({
        streamName,
        moduleName: extractModuleName(rawText, streamName),
        encoding: "plaintext-stub",
        source: rawText,
        readOnly: true,
      })
      continue
    }

    // 3. Scan for an embedded MS-OVBA compressed container inside binary module streams
    //    (skipping PerformanceCache prefix bytes).
    if (streamName.toLowerCase() !== "dir" && streamName.toLowerCase() !== "_vba_project") {
      const maxScan = Math.min(raw.byteLength - 3, 65536)
      for (let offset = 1; offset < maxScan; offset += 1) {
        if (raw[offset] !== 0x01) continue
        const sig = (raw[offset + 2]! >>> 4) & 0x07
        if (sig !== 0x03) continue
        const decompressed = decompressMsOvba(raw.subarray(offset))
        if (!decompressed) continue
        const text = cleanSourceText(decodeTextSafe(decompressed))
        if (looksLikePlaintextVba(text)) {
          sources.push({
            streamName,
            moduleName: extractModuleName(text, streamName),
            encoding: "ms-ovba",
            source: text,
            readOnly: true,
          })
          break
        }
      }
    }
  }

  return sources
}
