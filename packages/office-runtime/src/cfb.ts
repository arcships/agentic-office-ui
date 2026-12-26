import { OfficeLoadError } from "./errors";

const CFB_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1] as const;

const HEADER_BYTES = 512;
const DIR_ENTRY_BYTES = 128;
const MAX_DIFAT_IN_HEADER = 109;
const MINI_SECTOR_SHIFT = 6;
const MINI_SECTOR_SIZE = 1 << MINI_SECTOR_SHIFT; // 64
const DEFAULT_MAX_UNCOMPRESSED_BYTES = 64 * 1024 * 1024;
const MAX_DIRECTORY_ENTRIES = 131_072;

const MAXREGSECT = 0xfffffffa;
const DIFSECT = 0xfffffffc;
const FATSECT = 0xfffffffd;
const ENDOFCHAIN = 0xfffffffe;
const FREESECT = 0xffffffff;
const NOSTREAM = 0xffffffff;

export type CfbEntryType = "unknown" | "storage" | "stream" | "root";

export interface CfbDirectoryEntry {
  readonly id: number;
  readonly name: string;
  readonly path: string;
  readonly type: CfbEntryType;
  readonly size: number;
  readonly startSector: number;
  readonly parentId: number | null;
  readonly depth: number;
}

export interface OpenCfbOptions {
  /** Maximum bytes permitted when extracting any single stream. */
  maxUncompressedBytes?: number;
}

export interface CfbContainer {
  readonly version: 3 | 4;
  readonly sectorSize: 512 | 4096;
  listEntries(): readonly CfbDirectoryEntry[];
  listTopLevelStreamNames(): readonly string[];
  hasStream(name: string): boolean;
  readStream(name: string, maxBytes?: number): Uint8Array;
}

function toBytes(input: ArrayBuffer | Uint8Array): Uint8Array {
  return input instanceof Uint8Array ? input : new Uint8Array(input);
}

function corrupt(message: string, phase = "cfb"): never {
  throw new OfficeLoadError({
    code: "CORRUPT_CFB",
    message,
    phase,
  });
}

function limitExceeded(actual: number, allowed: number): never {
  throw new OfficeLoadError({
    code: "LIMIT_EXCEEDED",
    message: `CFB stream size ${actual} bytes exceeds allowed ${allowed} bytes.`,
    phase: "cfb",
    limit: "maxUncompressedBytes",
    actual,
    allowed,
  });
}

function mapEntryType(raw: number): CfbEntryType {
  switch (raw) {
    case 1:
      return "storage";
    case 2:
      return "stream";
    case 5:
      return "root";
    default:
      return "unknown";
  }
}

function decodeUtf16LeName(bytes: Uint8Array, byteLength: number): string {
  if (byteLength === 0) return "";
  const usable = Math.min(byteLength, 64);
  const codeUnitCount = Math.floor(usable / 2);
  let out = "";
  for (let i = 0; i < codeUnitCount; i += 1) {
    const code = bytes[i * 2]! | (bytes[i * 2 + 1]! << 8);
    if (code === 0 && i === codeUnitCount - 1) break;
    out += String.fromCharCode(code);
  }
  return out;
}

function readUint64Le(view: DataView, offset: number): number {
  const low = view.getUint32(offset, true);
  const high = view.getUint32(offset + 4, true);
  if (high > 0x1fffff) {
    corrupt("CFB stream size exceeds safe integer range.");
  }
  return high * 0x100000000 + low;
}

/** Returns true when `bytes` begins with the 8-byte MS-CFB (OLE2) magic header. */
export function isCfbBytes(bytes: ArrayBuffer | Uint8Array | undefined): boolean {
  if (!bytes) return false;
  const view = toBytes(bytes);
  if (view.byteLength < CFB_MAGIC.length) return false;
  for (let i = 0; i < CFB_MAGIC.length; i += 1) {
    if (view[i] !== CFB_MAGIC[i]) return false;
  }
  return true;
}

/**
 * Iterative 3-color cycle check over a FAT or MiniFAT allocation table.
 * Detects cycles anywhere in the table (including unreachable stream chains)
 * in O(n) time without recursion.
 */
function assertAcyclicTable(table: Uint32Array, label: string): void {
  const len = table.length;
  // 0 = unvisited, 1 = visiting (on active stack), 2 = done
  const state = new Uint8Array(len);
  for (let start = 0; start < len; start += 1) {
    if (state[start] !== 0) continue;
    const firstNext = table[start]!;
    if (firstNext > MAXREGSECT) {
      state[start] = 2;
      continue;
    }
    let current = start;
    const path: number[] = [];
    while (current <= MAXREGSECT && current < len) {
      const s = state[current]!;
      if (s === 1) {
        corrupt(`Detected cyclic ${label} sector chain at sector ${current}.`);
      }
      if (s === 2) break;
      state[current] = 1;
      path.push(current);
      const next = table[current]!;
      if (next === ENDOFCHAIN || next === FREESECT || next === FATSECT || next === DIFSECT) {
        break;
      }
      if (next > MAXREGSECT) {
        corrupt(`Invalid ${label} sector pointer 0x${next.toString(16)} at sector ${current}.`);
      }
      if (next >= len) {
        break;
      }
      current = next;
    }
    for (let i = 0; i < path.length; i += 1) {
      state[path[i]!] = 2;
    }
  }
}

/**
 * Parses an MS-CFB (OLE2) compound binary file with cycle detection across
 * DIFAT, FAT, MiniFAT, and the UTF-16LE directory tree, and enforces a safe
 * byte budget during stream extraction.
 */
export function openCfb(
  input: ArrayBuffer | Uint8Array,
  options: OpenCfbOptions = {},
): CfbContainer {
  const bytes = toBytes(input);
  const maxDefaultBytes = options.maxUncompressedBytes ?? DEFAULT_MAX_UNCOMPRESSED_BYTES;
  if (!Number.isFinite(maxDefaultBytes) || maxDefaultBytes <= 0) {
    throw new OfficeLoadError({
      code: "INVALID_ARGUMENT",
      message: `maxUncompressedBytes must be a positive finite number, received ${String(maxDefaultBytes)}.`,
      phase: "cfb",
      limit: "maxUncompressedBytes",
    });
  }

  if (bytes.byteLength < HEADER_BYTES) {
    corrupt(`CFB input is truncated (${bytes.byteLength} bytes; expected at least ${HEADER_BYTES}).`);
  }
  if (!isCfbBytes(bytes)) {
    corrupt("Input does not start with the MS-CFB magic signature.");
  }

  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const majorVersion = view.getUint16(26, true);
  if (majorVersion !== 3 && majorVersion !== 4) {
    corrupt(`Unsupported CFB major version: ${majorVersion}.`);
  }
  const byteOrder = view.getUint16(28, true);
  if (byteOrder !== 0xfffe) {
    corrupt(`Invalid CFB byte order marker: 0x${byteOrder.toString(16)}.`);
  }
  const sectorShift = view.getUint16(30, true);
  const expectedShift = majorVersion === 3 ? 9 : 12;
  if (sectorShift !== expectedShift) {
    corrupt(`Invalid CFB sector shift ${sectorShift} for v${majorVersion}.`);
  }
  const miniSectorShift = view.getUint16(32, true);
  if (miniSectorShift !== MINI_SECTOR_SHIFT) {
    corrupt(`Unsupported CFB mini sector shift: ${miniSectorShift}.`);
  }

  const sectorSize = (1 << sectorShift) as 512 | 4096;
  const entriesPerSector = sectorSize >>> 2;

  if (bytes.byteLength < sectorSize) {
    corrupt(`CFB v${majorVersion} header is truncated (${bytes.byteLength} < ${sectorSize}).`);
  }

  const numFatSectors = view.getUint32(44, true);
  const firstDirSector = view.getUint32(48, true);
  const miniStreamCutoff = view.getUint32(56, true);
  const firstMiniFatSector = view.getUint32(60, true);
  const numMiniFatSectors = view.getUint32(64, true);
  const firstDifatSector = view.getUint32(68, true);
  const numDifatSectors = view.getUint32(72, true);

  const totalSectors = Math.floor((bytes.byteLength - sectorSize) / sectorSize);

  function sectorOffset(sid: number): number {
    if (sid > MAXREGSECT || sid >= totalSectors) {
      corrupt(`CFB sector index ${sid} is out of bounds (total ${totalSectors}).`);
    }
    return (sid + 1) * sectorSize;
  }

  // 1. Collect FAT sector IDs from header DIFAT + chained DIFAT sectors.
  const fatSectorIds: number[] = [];
  for (let i = 0; i < MAX_DIFAT_IN_HEADER; i += 1) {
    const sid = view.getUint32(76 + i * 4, true);
    if (sid === FREESECT || sid === ENDOFCHAIN) continue;
    if (sid > MAXREGSECT || sid >= totalSectors) {
      corrupt(`Header DIFAT references invalid sector ${sid}.`);
    }
    fatSectorIds.push(sid);
  }

  let difatSid = firstDifatSector;
  const visitedDifat = new Set<number>();
  let difatSteps = 0;
  while (difatSid !== ENDOFCHAIN && difatSid !== FREESECT) {
    if (difatSid > MAXREGSECT || difatSid >= totalSectors) {
      corrupt(`DIFAT chain references invalid sector ${difatSid}.`);
    }
    if (visitedDifat.has(difatSid)) {
      corrupt(`Detected cyclic DIFAT sector chain at sector ${difatSid}.`);
    }
    if (numDifatSectors > 0 && difatSteps >= numDifatSectors) {
      corrupt("DIFAT chain exceeds declared number of DIFAT sectors.");
    }
    visitedDifat.add(difatSid);
    difatSteps += 1;
    const off = sectorOffset(difatSid);
    const limit = entriesPerSector - 1;
    for (let i = 0; i < limit; i += 1) {
      const sid = view.getUint32(off + i * 4, true);
      if (sid === FREESECT || sid === ENDOFCHAIN) continue;
      if (sid > MAXREGSECT || sid >= totalSectors) {
        corrupt(`DIFAT sector ${difatSid} references invalid FAT sector ${sid}.`);
      }
      fatSectorIds.push(sid);
    }
    difatSid = view.getUint32(off + limit * 4, true);
  }

  if (fatSectorIds.length === 0) {
    corrupt("CFB file contains no FAT sectors.");
  }
  if (numFatSectors > 0 && fatSectorIds.length < numFatSectors) {
    corrupt(`CFB FAT sector count mismatch (found ${fatSectorIds.length}, declared ${numFatSectors}).`);
  }

  // 2. Build FAT table and check it for cycles immediately.
  const fatTable = new Uint32Array(fatSectorIds.length * entriesPerSector);
  for (let i = 0; i < fatSectorIds.length; i += 1) {
    const off = sectorOffset(fatSectorIds[i]!);
    const base = i * entriesPerSector;
    for (let j = 0; j < entriesPerSector; j += 1) {
      fatTable[base + j] = view.getUint32(off + j * 4, true);
    }
  }
  assertAcyclicTable(fatTable, "FAT");

  function collectSectorChain(startSid: number, maxSectors: number, label: string): number[] {
    if (startSid === ENDOFCHAIN || startSid === FREESECT) return [];
    const chain: number[] = [];
    const visited = new Set<number>();
    let sid = startSid;
    while (sid !== ENDOFCHAIN) {
      if (sid > MAXREGSECT || sid >= totalSectors || sid >= fatTable.length) {
        corrupt(`${label} chain references out-of-range sector ${sid}.`);
      }
      if (visited.has(sid)) {
        corrupt(`Detected cyclic ${label} sector chain at sector ${sid}.`);
      }
      if (chain.length >= maxSectors) {
        corrupt(`${label} chain exceeds maximum allowed sector count (${maxSectors}).`);
      }
      visited.add(sid);
      chain.push(sid);
      const next = fatTable[sid]!;
      if (next === FREESECT || next === FATSECT || next === DIFSECT) {
        corrupt(`${label} chain encountered unexpected sentinel 0x${next.toString(16)} at sector ${sid}.`);
      }
      sid = next;
    }
    return chain;
  }

  // 3. Read directory stream iteratively using FAT chain.
  if (firstDirSector === ENDOFCHAIN || firstDirSector === FREESECT) {
    corrupt("CFB file is missing its directory sector.");
  }
  const maxDirSectors = Math.min(totalSectors, Math.ceil((MAX_DIRECTORY_ENTRIES * DIR_ENTRY_BYTES) / sectorSize));
  const dirChain = collectSectorChain(firstDirSector, Math.max(1, maxDirSectors), "Directory");
  if (dirChain.length === 0) {
    corrupt("CFB directory sector chain is empty.");
  }

  interface RawDirEntry {
    id: number;
    name: string;
    type: CfbEntryType;
    leftId: number;
    rightId: number;
    childId: number;
    startSector: number;
    size: number;
  }

  const rawEntries: RawDirEntry[] = [];
  const dirEntriesPerSector = sectorSize / DIR_ENTRY_BYTES;
  for (let s = 0; s < dirChain.length; s += 1) {
    const off = sectorOffset(dirChain[s]!);
    for (let j = 0; j < dirEntriesPerSector; j += 1) {
      const entryOff = off + j * DIR_ENTRY_BYTES;
      const nameLen = view.getUint16(entryOff + 64, true);
      const rawType = bytes[entryOff + 66]!;
      const leftId = view.getUint32(entryOff + 68, true);
      const rightId = view.getUint32(entryOff + 72, true);
      const childId = view.getUint32(entryOff + 76, true);
      const startSector = view.getUint32(entryOff + 116, true);
      const size = majorVersion === 3
        ? view.getUint32(entryOff + 120, true)
        : readUint64Le(view, entryOff + 120);
      const nameBytes = bytes.subarray(entryOff, entryOff + Math.min(64, nameLen));
      rawEntries.push({
        id: rawEntries.length,
        name: rawType === 0 ? "" : decodeUtf16LeName(nameBytes, nameLen),
        type: mapEntryType(rawType),
        leftId,
        rightId,
        childId,
        startSector,
        size,
      });
    }
  }

  if (rawEntries.length === 0 || rawEntries[0]!.type !== "root") {
    corrupt("CFB root directory entry is missing or invalid.");
  }

  // 4. Traverse directory red-black tree iteratively with cycle detection.
  const entries: CfbDirectoryEntry[] = [];
  const rootRaw = rawEntries[0]!;
  const rootEntry: CfbDirectoryEntry = Object.freeze({
    id: 0,
    name: rootRaw.name || "Root Entry",
    path: "",
    type: "root",
    size: rootRaw.size,
    startSector: rootRaw.startSector,
    parentId: null,
    depth: 0,
  });
  entries.push(rootEntry);

  const visitedDirIds = new Set<number>([0]);
  interface TraversalNode {
    id: number;
    parentId: number;
    parentPath: string;
    depth: number;
  }
  const stack: TraversalNode[] = [];
  if (rootRaw.childId !== NOSTREAM) {
    stack.push({ id: rootRaw.childId, parentId: 0, parentPath: "", depth: 1 });
  }

  while (stack.length > 0) {
    const node = stack.pop()!;
    if (node.id === NOSTREAM) continue;
    if (node.id >= rawEntries.length) {
      corrupt(`CFB directory entry index ${node.id} is out of bounds.`);
    }
    if (visitedDirIds.has(node.id)) {
      corrupt(`Detected cycle in CFB directory tree at entry ${node.id}.`);
    }
    if (node.depth > 256) {
      corrupt("CFB directory tree depth exceeded safety limit.");
    }
    visitedDirIds.add(node.id);
    const raw = rawEntries[node.id]!;
    if (raw.leftId !== NOSTREAM) {
      stack.push({ id: raw.leftId, parentId: node.parentId, parentPath: node.parentPath, depth: node.depth });
    }
    if (raw.rightId !== NOSTREAM) {
      stack.push({ id: raw.rightId, parentId: node.parentId, parentPath: node.parentPath, depth: node.depth });
    }
    if (raw.type === "unknown") continue;
    const entryPath = node.parentPath ? `${node.parentPath}/${raw.name}` : raw.name;
    entries.push(Object.freeze({
      id: raw.id,
      name: raw.name,
      path: entryPath,
      type: raw.type,
      size: raw.size,
      startSector: raw.startSector,
      parentId: node.parentId,
      depth: node.depth,
    }));
    if (raw.type === "storage" && raw.childId !== NOSTREAM) {
      stack.push({ id: raw.childId, parentId: raw.id, parentPath: entryPath, depth: node.depth + 1 });
    }
  }

  // 5. Build MiniFAT table lazily (still cycle-checked immediately if declared).
  let miniFatTable: Uint32Array | undefined;
  let miniStreamBytes: Uint8Array | undefined;

  if (firstMiniFatSector !== ENDOFCHAIN && firstMiniFatSector !== FREESECT) {
    const maxMiniSectors = numMiniFatSectors > 0 ? Math.min(totalSectors, numMiniFatSectors) : totalSectors;
    const miniFatChain = collectSectorChain(firstMiniFatSector, Math.max(1, maxMiniSectors), "MiniFAT");
    miniFatTable = new Uint32Array(miniFatChain.length * entriesPerSector);
    for (let i = 0; i < miniFatChain.length; i += 1) {
      const off = sectorOffset(miniFatChain[i]!);
      const base = i * entriesPerSector;
      for (let j = 0; j < entriesPerSector; j += 1) {
        miniFatTable[base + j] = view.getUint32(off + j * 4, true);
      }
    }
    assertAcyclicTable(miniFatTable, "MiniFAT");
  }

  function readRegularChain(startSid: number, expectedSize: number, maxBytes: number): Uint8Array {
    if (expectedSize > maxBytes) limitExceeded(expectedSize, maxBytes);
    if (expectedSize === 0) return new Uint8Array(0);
    const neededSectors = Math.ceil(expectedSize / sectorSize);
    const chain = collectSectorChain(startSid, Math.min(totalSectors, neededSectors + 1), "Stream");
    if (chain.length * sectorSize < expectedSize) {
      corrupt(`CFB stream is truncated (chain holds ${chain.length * sectorSize} bytes; declared ${expectedSize}).`);
    }
    const out = new Uint8Array(expectedSize);
    let written = 0;
    for (let i = 0; i < chain.length && written < expectedSize; i += 1) {
      const off = sectorOffset(chain[i]!);
      const chunk = Math.min(sectorSize, expectedSize - written);
      out.set(bytes.subarray(off, off + chunk), written);
      written += chunk;
    }
    return out;
  }

  function ensureMiniStream(maxBytes: number): Uint8Array {
    if (miniStreamBytes) return miniStreamBytes;
    if (rootEntry.size === 0 || rootEntry.startSector === ENDOFCHAIN || rootEntry.startSector === FREESECT) {
      miniStreamBytes = new Uint8Array(0);
      return miniStreamBytes;
    }
    miniStreamBytes = readRegularChain(rootEntry.startSector, rootEntry.size, Math.max(maxBytes, maxDefaultBytes));
    return miniStreamBytes;
  }

  function findStreamEntry(name: string): CfbDirectoryEntry | undefined {
    const normalized = name.replace(/\\/gu, "/").replace(/^\/+/u, "");
    // Prefer exact full path match, then exact top-level name match, then case-insensitive path match.
    const byPath = entries.find((e) => e.type === "stream" && e.path === normalized);
    if (byPath) return byPath;
    const byTop = entries.find((e) => e.type === "stream" && e.parentId === 0 && e.name === normalized);
    if (byTop) return byTop;
    const lower = normalized.toLowerCase();
    return entries.find((e) => e.type === "stream" && e.path.toLowerCase() === lower);
  }

  const frozenEntries = Object.freeze(entries);
  const topLevelStreamNames = Object.freeze(
    entries.filter((e) => e.type === "stream" && e.parentId === 0).map((e) => e.name),
  );

  return {
    version: majorVersion,
    sectorSize,
    listEntries() {
      return frozenEntries;
    },
    listTopLevelStreamNames() {
      return topLevelStreamNames;
    },
    hasStream(name: string) {
      return findStreamEntry(name) !== undefined;
    },
    readStream(name: string, maxBytes = maxDefaultBytes) {
      const entry = findStreamEntry(name);
      if (!entry) {
        throw new OfficeLoadError({
          code: "INVALID_SOURCE",
          message: `CFB stream "${name}" was not found.`,
          phase: "cfb",
        });
      }
      if (!Number.isFinite(maxBytes) || maxBytes <= 0) {
        throw new OfficeLoadError({
          code: "INVALID_ARGUMENT",
          message: `maxBytes must be a positive finite number, received ${String(maxBytes)}.`,
          phase: "cfb",
          limit: "maxUncompressedBytes",
        });
      }
      if (entry.size > maxBytes) {
        limitExceeded(entry.size, maxBytes);
      }
      if (entry.size === 0) return new Uint8Array(0);
      if (entry.size < miniStreamCutoff && entry.startSector !== ENDOFCHAIN) {
        if (!miniFatTable) {
          corrupt(`CFB stream "${name}" requires a MiniFAT table, which is absent.`);
        }
        const container = ensureMiniStream(maxBytes);
        const totalMiniSectors = Math.floor(container.byteLength / MINI_SECTOR_SIZE);
        const out = new Uint8Array(entry.size);
        const visited = new Set<number>();
        let sid = entry.startSector;
        let written = 0;
        while (written < entry.size) {
          if (sid === ENDOFCHAIN || sid === FREESECT || sid > MAXREGSECT) {
            corrupt(`MiniFAT chain for stream "${name}" ended prematurely.`);
          }
          if (sid >= miniFatTable.length || sid >= totalMiniSectors) {
            corrupt(`MiniFAT sector ${sid} for stream "${name}" is out of bounds.`);
          }
          if (visited.has(sid)) {
            corrupt(`Detected cyclic MiniFAT chain for stream "${name}" at sector ${sid}.`);
          }
          visited.add(sid);
          const srcOff = sid * MINI_SECTOR_SIZE;
          const chunk = Math.min(MINI_SECTOR_SIZE, entry.size - written);
          out.set(container.subarray(srcOff, srcOff + chunk), written);
          written += chunk;
          sid = miniFatTable[sid]!;
        }
        return out;
      }
      return readRegularChain(entry.startSector, entry.size, maxBytes);
    },
  };
}
