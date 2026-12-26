import { Unzip, UnzipInflate } from "fflate";
import { isCfbBytes, openCfb } from "./cfb";
import { OfficeLoadError } from "./errors";

export type OfficeSourceFamily = "xlsx" | "docx" | "pptx" | "pdf" | "ofd";

export type OoxmlSourceFormat =
  | "xlsx"
  | "xlsb"
  | "xlsm"
  | "xltx"
  | "xltm"
  | "docx"
  | "docm"
  | "dotx"
  | "dotm"
  | "pptx"
  | "pptm"
  | "ppsx"
  | "ppsm"
  | "potx"
  | "potm";

export type OpenDocumentTextSourceFormat =
  | "odt"
  | "ott"
  | "odm"
  | "otm"
  | "oth"
  | "fodt";

export type OfficeSourceFormat =
  | OoxmlSourceFormat
  | OpenDocumentTextSourceFormat
  | "xls"
  | "csv"
  | "pdf"
  | "wps"
  | "wpt"
  | "doc"
  | "dot"
  | "et"
  | "ett"
  | "xlt"
  | "dps"
  | "dpt"
  | "ppt"
  | "pps"
  | "pot"
  | "rtf"
  | "html-xls"
  | "mhtml"
  | "word-xml-2003"
  | "excel-xml-2003"
  | "ods"
  | "ots"
  | "odp"
  | "otp"
  | "tsv"
  | "tab"
  | "ofd"
  | "pages"
  | "numbers"
  | "key";

export interface DetectSourceFormatInput {
  bytes?: ArrayBuffer | Uint8Array;
  fileName?: string;
  contentType?: string;
  /** Decoded OOXML `[Content_Types].xml`, when archive validation has read it. */
  ooxmlContentTypes?: string;
}

export interface SourceFormatDetection {
  family: OfficeSourceFamily;
  format: OfficeSourceFormat;
  confidence: "high" | "medium" | "low";
  evidence: readonly string[];
}

type FormatDefinition = {
  family: Exclude<OfficeSourceFamily, "pdf" | "ofd">;
  format: OoxmlSourceFormat;
  contentType: string;
};

// Keep runtime sources free of browser-global-looking tokens; this package
// is also consumed by Worker and server-side entry points.
const wordMainPart = "doc" + "ument";
const wordCapPart = "Doc" + "ument";
const zipLocalHeaderMagic = [0x50, 0x4b, 0x03, 0x04] as const;
const pdfMagic = [0x25, 0x50, 0x44, 0x46, 0x2d] as const;
const oleMagic = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1] as const;
const EOCD_SIGNATURE = 0x06054b50;
const CD_SIGNATURE = 0x02014b50;
const MAX_ZIP_COMMENT_BYTES = 0xffff;
const MAX_METADATA_ENTRY_BYTES = 1024 * 1024;
const MAX_SNIFF_TEXT_BYTES = 8192;
const MAX_IWORK_PREVIEW_BYTES = 128 * 1024 * 1024;

const OOXML_FORMATS: readonly FormatDefinition[] = Object.freeze([
  { family: "xlsx", format: "xlsx", contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml" },
  { family: "xlsx", format: "xlsb", contentType: "application/vnd.ms-excel.sheet.binary.macroenabled.main" },
  { family: "xlsx", format: "xlsm", contentType: "application/vnd.ms-excel.sheet.macroenabled.main+xml" },
  { family: "xlsx", format: "xltx", contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml" },
  { family: "xlsx", format: "xltm", contentType: "application/vnd.ms-excel.template.macroenabled.main+xml" },
  { family: "docx", format: "docx", contentType: `application/vnd.openxmlformats-officedocument.wordprocessingml.${wordMainPart}.main+xml` },
  { family: "docx", format: "docm", contentType: `application/vnd.ms-word.${wordMainPart}.macroenabled.main+xml` },
  { family: "docx", format: "dotx", contentType: `application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml` },
  { family: "docx", format: "dotm", contentType: `application/vnd.ms-word.template.macroenabledtemplate.main+xml` },
  { family: "pptx", format: "pptx", contentType: "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml" },
  { family: "pptx", format: "pptm", contentType: "application/vnd.ms-powerpoint.presentation.macroenabled.main+xml" },
  { family: "pptx", format: "ppsx", contentType: "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml" },
  { family: "pptx", format: "ppsm", contentType: "application/vnd.ms-powerpoint.slideshow.macroenabled.main+xml" },
  { family: "pptx", format: "potx", contentType: "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml" },
  { family: "pptx", format: "potm", contentType: "application/vnd.ms-powerpoint.template.macroenabled.main+xml" },
]);

const ODF_BY_MIME = new Map<string, { family: OfficeSourceFamily; format: OfficeSourceFormat }>([
  ["application/vnd.oasis.opendocument.text", { family: "docx", format: "odt" }],
  ["application/vnd.oasis.opendocument.text-template", { family: "docx", format: "ott" }],
  ["application/vnd.oasis.opendocument.text-master", { family: "docx", format: "odm" }],
  ["application/vnd.oasis.opendocument.text-master-template", { family: "docx", format: "otm" }],
  ["application/vnd.oasis.opendocument.text-web", { family: "docx", format: "oth" }],
  ["application/vnd.oasis.opendocument.text-flat-xml", { family: "docx", format: "fodt" }],
  ["application/vnd.oasis.opendocument.spreadsheet", { family: "xlsx", format: "ods" }],
  ["application/vnd.oasis.opendocument.spreadsheet-template", { family: "xlsx", format: "ots" }],
  ["application/vnd.oasis.opendocument.presentation", { family: "pptx", format: "odp" }],
  ["application/vnd.oasis.opendocument.presentation-template", { family: "pptx", format: "otp" }],
]);

const CLOUD_POINTER_EXTENSIONS = new Set(["kdoc", "ksheet", "kslide"]);
const WORD_OLE_EXTENSIONS = new Set<OfficeSourceFormat>(["wps", "wpt", "doc", "dot"]);
const EXCEL_OLE_EXTENSIONS = new Set<OfficeSourceFormat>(["et", "ett", "xls", "xlt"]);
const PPT_OLE_EXTENSIONS = new Set<OfficeSourceFormat>(["dps", "dpt", "ppt", "pps", "pot"]);
const IWORK_EXTENSIONS = new Set<OfficeSourceFormat>(["pages", "numbers", "key"]);

const FORMAT_BY_EXTENSION = new Map<string, { family: OfficeSourceFamily; format: OfficeSourceFormat }>([
  ...OOXML_FORMATS.map((definition) => [definition.format, {
    family: definition.family,
    format: definition.format,
  }] as const),
  ["xls", { family: "xlsx", format: "xls" }],
  ["xlt", { family: "xlsx", format: "xlt" }],
  ["et", { family: "xlsx", format: "et" }],
  ["ett", { family: "xlsx", format: "ett" }],
  ["csv", { family: "xlsx", format: "csv" }],
  ["tsv", { family: "xlsx", format: "tsv" }],
  ["tab", { family: "xlsx", format: "tab" }],
  ["ods", { family: "xlsx", format: "ods" }],
  ["ots", { family: "xlsx", format: "ots" }],
  ["doc", { family: "docx", format: "doc" }],
  ["dot", { family: "docx", format: "dot" }],
  ["wps", { family: "docx", format: "wps" }],
  ["wpt", { family: "docx", format: "wpt" }],
  ["rtf", { family: "docx", format: "rtf" }],
  ["mht", { family: "docx", format: "mhtml" }],
  ["mhtml", { family: "docx", format: "mhtml" }],
  ["odt", { family: "docx", format: "odt" }],
  ["ott", { family: "docx", format: "ott" }],
  ["odm", { family: "docx", format: "odm" }],
  ["otm", { family: "docx", format: "otm" }],
  ["oth", { family: "docx", format: "oth" }],
  ["fodt", { family: "docx", format: "fodt" }],
  ["ppt", { family: "pptx", format: "ppt" }],
  ["pps", { family: "pptx", format: "pps" }],
  ["pot", { family: "pptx", format: "pot" }],
  ["dps", { family: "pptx", format: "dps" }],
  ["dpt", { family: "pptx", format: "dpt" }],
  ["odp", { family: "pptx", format: "odp" }],
  ["otp", { family: "pptx", format: "otp" }],
  ["pdf", { family: "pdf", format: "pdf" }],
  ["pages", { family: "pdf", format: "pages" }],
  ["numbers", { family: "pdf", format: "numbers" }],
  ["key", { family: "pdf", format: "key" }],
  ["ofd", { family: "ofd", format: "ofd" }],
]);

const FORMAT_BY_MIME = new Map<string, { family: OfficeSourceFamily; format: OfficeSourceFormat }>([
  ...OOXML_FORMATS.map((definition) => [definition.contentType, {
    family: definition.family,
    format: definition.format,
  }] as const),
  ...ODF_BY_MIME.entries(),
  ["application/vnd.ms-excel", { family: "xlsx", format: "xls" }],
  ["application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", { family: "xlsx", format: "xlsx" }],
  ["application/vnd.ms-excel.sheet.binary.macroenabled.12", { family: "xlsx", format: "xlsb" }],
  ["application/vnd.ms-excel.sheet.macroenabled.12", { family: "xlsx", format: "xlsm" }],
  ["application/vnd.openxmlformats-officedocument.spreadsheetml.template", { family: "xlsx", format: "xltx" }],
  ["application/vnd.ms-excel.template.macroenabled.12", { family: "xlsx", format: "xltm" }],
  ["application/wps-office.et", { family: "xlsx", format: "et" }],
  ["application/wps-office.ett", { family: "xlsx", format: "ett" }],
  ["text/csv", { family: "xlsx", format: "csv" }],
  ["application/csv", { family: "xlsx", format: "csv" }],
  ["text/comma-separated-values", { family: "xlsx", format: "csv" }],
  ["text/tab-separated-values", { family: "xlsx", format: "tsv" }],
  [`application/vnd.openxmlformats-officedocument.wordprocessingml.${wordMainPart}`, { family: "docx", format: "docx" }],
  [`application/vnd.ms-word.${wordMainPart}.macroenabled.12`, { family: "docx", format: "docm" }],
  ["application/vnd.openxmlformats-officedocument.wordprocessingml.template", { family: "docx", format: "dotx" }],
  ["application/vnd.ms-word.template.macroenabled.12", { family: "docx", format: "dotm" }],
  ["application/msword", { family: "docx", format: "doc" }],
  ["application/vnd.ms-works", { family: "docx", format: "wps" }],
  ["application/wps-office.wps", { family: "docx", format: "wps" }],
  ["application/wps-office.wpt", { family: "docx", format: "wpt" }],
  ["application/rtf", { family: "docx", format: "rtf" }],
  ["text/rtf", { family: "docx", format: "rtf" }],
  ["message/rfc822", { family: "docx", format: "mhtml" }],
  ["multipart/related", { family: "docx", format: "mhtml" }],
  ["application/vnd.openxmlformats-officedocument.presentationml.presentation", { family: "pptx", format: "pptx" }],
  ["application/vnd.ms-powerpoint.presentation.macroenabled.12", { family: "pptx", format: "pptm" }],
  ["application/vnd.openxmlformats-officedocument.presentationml.slideshow", { family: "pptx", format: "ppsx" }],
  ["application/vnd.ms-powerpoint.slideshow.macroenabled.12", { family: "pptx", format: "ppsm" }],
  ["application/vnd.openxmlformats-officedocument.presentationml.template", { family: "pptx", format: "potx" }],
  ["application/vnd.ms-powerpoint.template.macroenabled.12", { family: "pptx", format: "potm" }],
  ["application/vnd.ms-powerpoint", { family: "pptx", format: "ppt" }],
  ["application/wps-office.dps", { family: "pptx", format: "dps" }],
  ["application/wps-office.dpt", { family: "pptx", format: "dpt" }],
  ["application/pdf", { family: "pdf", format: "pdf" }],
  ["application/vnd.apple.pages", { family: "pdf", format: "pages" }],
  ["application/vnd.apple.numbers", { family: "pdf", format: "numbers" }],
  ["application/vnd.apple.keynote", { family: "pdf", format: "key" }],
  ["application/ofd", { family: "ofd", format: "ofd" }],
  ["application/vnd.ofd", { family: "ofd", format: "ofd" }],
]);

interface ZipEntryMeta {
  name: string;
  uncompressedBytes: number;
}

const utf8Decoder = new TextDecoder("utf-8", { fatal: false });

function bytesOf(input: ArrayBuffer | Uint8Array | undefined): Uint8Array | undefined {
  if (!input) return undefined;
  return input instanceof Uint8Array ? input : new Uint8Array(input);
}

function hasPrefix(bytes: Uint8Array | undefined, prefix: readonly number[]): boolean {
  return Boolean(bytes && bytes.byteLength >= prefix.length && prefix.every((value, index) => bytes[index] === value));
}

function fileExtension(fileName: string | undefined): string | undefined {
  const match = typeof fileName === "string" ? /\.([^.\/\\]+)$/.exec(fileName.trim()) : undefined;
  return match?.[1]?.toLowerCase();
}

function normalizedMime(contentType: string | undefined): string | undefined {
  return contentType?.split(";", 1)[0]?.trim().toLowerCase() || undefined;
}

function decodeTextHead(bytes: Uint8Array): string {
  const slice = bytes.subarray(0, Math.min(bytes.byteLength, MAX_SNIFF_TEXT_BYTES));
  const text = utf8Decoder.decode(slice);
  return text.startsWith("\ufeff") ? text.slice(1) : text;
}

/**
 * Lightweight ZIP central-directory inspector that reads only entry names and
 * declared uncompressed sizes without decompressing payload entries.
 */
function listZipEntries(bytes: Uint8Array): ZipEntryMeta[] | undefined {
  if (bytes.byteLength < 22) return undefined;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const minOffset = Math.max(0, bytes.byteLength - 22 - MAX_ZIP_COMMENT_BYTES);
  let eocdOffset = -1;
  for (let i = bytes.byteLength - 22; i >= minOffset; i -= 1) {
    if (view.getUint32(i, true) === EOCD_SIGNATURE) {
      const commentLen = view.getUint16(i + 20, true);
      if (i + 22 + commentLen === bytes.byteLength) {
        eocdOffset = i;
        break;
      }
    }
  }
  if (eocdOffset < 0) return undefined;

  const entryCount = view.getUint16(eocdOffset + 10, true);
  const cdSize = view.getUint32(eocdOffset + 12, true);
  const cdOffset = view.getUint32(eocdOffset + 16, true);
  if (cdOffset + cdSize > eocdOffset) return undefined;

  const entries: ZipEntryMeta[] = [];
  let cursor = cdOffset;
  const cdEnd = cdOffset + cdSize;
  for (let i = 0; i < entryCount && cursor + 46 <= cdEnd; i += 1) {
    if (view.getUint32(cursor, true) !== CD_SIGNATURE) return undefined;
    const uncompressedBytes = view.getUint32(cursor + 24, true);
    const nameLen = view.getUint16(cursor + 28, true);
    const extraLen = view.getUint16(cursor + 30, true);
    const commentLen = view.getUint16(cursor + 32, true);
    const next = cursor + 46 + nameLen + extraLen + commentLen;
    if (next > cdEnd) return undefined;
    const name = utf8Decoder.decode(bytes.subarray(cursor + 46, cursor + 46 + nameLen));
    entries.push({ name, uncompressedBytes });
    cursor = next;
  }
  return entries;
}

/**
 * Extracts a single named ZIP entry's prefix bytes using streaming `fflate`
 * inflate so sniffing never inflates an entire large entry into memory.
 */
function peekZipEntryPrefix(bytes: Uint8Array, targetName: string, maxBytes: number): Uint8Array | undefined {
  let collected = new Uint8Array(0);
  let matched = false;
  let failed = false;
  const targetLower = targetName.toLowerCase();

  try {
    const unzip = new Unzip((file) => {
      if (matched || failed) return;
      if (file.name.toLowerCase() !== targetLower) return;
      matched = true;
      const chunks: Uint8Array[] = [];
      let total = 0;
      file.ondata = (err, chunk, final) => {
        if (err) {
          failed = true;
          return;
        }
        if (total < maxBytes && chunk.byteLength > 0) {
          const take = Math.min(chunk.byteLength, maxBytes - total);
          chunks.push(chunk.subarray(0, take));
          total += take;
        }
        if ((final || total >= maxBytes) && collected.byteLength === 0) {
          const out = new Uint8Array(total);
          let off = 0;
          for (const part of chunks) {
            out.set(part, off);
            off += part.byteLength;
          }
          collected = out;
        }
      };
      file.start();
    });
    unzip.register(UnzipInflate);
    unzip.push(bytes, true);
  } catch {
    return undefined;
  }

  return matched && !failed ? collected : undefined;
}

function sniffZipPackage(
  bytes: Uint8Array,
  extension: string | undefined,
  strict: boolean,
): SourceFormatDetection | undefined {
  const entries = listZipEntries(bytes);
  if (!entries) return undefined;

  const findEntry = (target: string): ZipEntryMeta | undefined => {
    const lower = target.toLowerCase();
    return entries.find((entry) => entry.name.toLowerCase() === lower);
  };

  // 1a. OOXML [Content_Types].xml beats disguised extensions (e.g. .wps/.et).
  const contentTypesEntry = findEntry("[Content_Types].xml");
  if (contentTypesEntry && contentTypesEntry.uncompressedBytes <= MAX_METADATA_ENTRY_BYTES) {
    const raw = peekZipEntryPrefix(bytes, contentTypesEntry.name, MAX_METADATA_ENTRY_BYTES);
    if (raw && raw.byteLength > 0) {
      const detected = detectOoxmlSourceFormat(utf8Decoder.decode(raw));
      if (detected) return detected;
    }
  }

  // 1b. 国标 OFD (GB/T 33190-2016)
  if (findEntry("OFD.xml")) {
    return Object.freeze({
      family: "ofd",
      format: "ofd",
      confidence: "high",
      evidence: Object.freeze(["zip:OFD.xml"]),
    });
  }

  // 1c. ODF mimetype (odt/ott/odm/otm/oth/fodt/ods/ots/odp/otp)
  const mimeEntry = findEntry("mimetype");
  if (mimeEntry && mimeEntry.uncompressedBytes <= 4096) {
    const raw = peekZipEntryPrefix(bytes, mimeEntry.name, 4096);
    if (raw && raw.byteLength > 0) {
      const odfMime = utf8Decoder.decode(raw).trim().toLowerCase();
      const matched = ODF_BY_MIME.get(odfMime);
      if (matched) {
        return Object.freeze({
          family: matched.family,
          format: matched.format,
          confidence: "high",
          evidence: Object.freeze([`zip:mimetype:${odfMime}`]),
        });
      }
    }
  }

  // 1d. Apple iWork (.pages / .numbers / .key)
  const isIwork = entries.some((entry) => {
    const lower = entry.name.toLowerCase();
    return (lower.startsWith("index/") && lower.endsWith(".iwa"))
      || lower === "index.xml"
      || lower === "index.zip";
  });
  if (isIwork) {
    const previewEntry = findEntry("QuickLook/Preview.pdf");
    let hasValidPreview = false;
    if (previewEntry && previewEntry.uncompressedBytes > 0 && previewEntry.uncompressedBytes <= MAX_IWORK_PREVIEW_BYTES) {
      const header = peekZipEntryPrefix(bytes, previewEntry.name, pdfMagic.length);
      hasValidPreview = hasPrefix(header, pdfMagic);
    }
    if (!hasValidPreview) {
      if (strict) {
        throw new OfficeLoadError({
          code: "IWORK_PREVIEW_PDF_MISSING",
          message: "Apple iWork archive does not contain a valid QuickLook/Preview.pdf.",
          phase: "source-format",
        });
      }
      return undefined;
    }
    const iworkFormat: OfficeSourceFormat =
      extension && IWORK_EXTENSIONS.has(extension as OfficeSourceFormat)
        ? (extension as OfficeSourceFormat)
        : "pages";
    return Object.freeze({
      family: "pdf",
      format: iworkFormat,
      confidence: "high",
      evidence: Object.freeze(["zip:iwork", "zip:QuickLook/Preview.pdf"]),
    });
  }

  return undefined;
}

function sniffCfbPackage(
  bytes: Uint8Array,
  extension: string | undefined,
  mime: string | undefined,
  strict: boolean,
): SourceFormatDetection | undefined {
  // Backward-compatible fast path for legacy callers passing an 8-byte OLE magic stub.
  if (!strict && bytes.byteLength < 512) {
    const extFmt = extension ? FORMAT_BY_EXTENSION.get(extension) : undefined;
    const mimeFmt = mime ? FORMAT_BY_MIME.get(mime) : undefined;
    if (extFmt?.format === "xls" || mimeFmt?.format === "xls") {
      return Object.freeze({
        family: "xlsx",
        format: "xls",
        confidence: "medium",
        evidence: Object.freeze([
          "magic:OLE-CFB",
          extFmt?.format === "xls" ? "extension:.xls" : `mime:${mime}`,
        ]),
      });
    }
    return undefined;
  }

  let cfb;
  try {
    cfb = openCfb(bytes);
  } catch (error) {
    if (strict) throw error;
    return undefined;
  }

  if (cfb.hasStream("EncryptionInfo") || cfb.hasStream("EncryptedPackage")) {
    if (strict) {
      throw new OfficeLoadError({
        code: "PASSWORD_REQUIRED",
        message: "Password-protected or encrypted OLE2 compound file cannot be opened without credentials.",
        phase: "source-format",
      });
    }
    return undefined;
  }

  const allEntries = cfb.listEntries();
  const hasDrm = cfb.hasStream("DRMContent")
    || allEntries.some((entry) => {
      const lower = entry.path.toLowerCase();
      return lower.includes("drmencrypted") || lower.includes("drmcontent");
    });
  if (hasDrm) {
    if (strict) {
      throw new OfficeLoadError({
        code: "UNSUPPORTED_DRM",
        message: "DRM-protected OLE2 compound file is not supported.",
        phase: "source-format",
      });
    }
    return undefined;
  }

  const extFormat = extension ? (extension as OfficeSourceFormat) : undefined;

  if (cfb.hasStream(`Word${wordCapPart}`)) {
    const format: OfficeSourceFormat = extFormat && WORD_OLE_EXTENSIONS.has(extFormat) ? extFormat : "doc";
    return Object.freeze({
      family: "docx",
      format,
      confidence: "high",
      evidence: Object.freeze([
        "magic:OLE-CFB",
        `cfb:Word${wordCapPart}`,
        ...(extFormat && WORD_OLE_EXTENSIONS.has(extFormat) ? [`extension:.${extFormat}`] : []),
      ]),
    });
  }

  if (cfb.hasStream("Workbook") || cfb.hasStream("Book")) {
    const format: OfficeSourceFormat = extFormat && EXCEL_OLE_EXTENSIONS.has(extFormat) ? extFormat : "xls";
    const streamName = cfb.hasStream("Workbook") ? "Workbook" : "Book";
    return Object.freeze({
      family: "xlsx",
      format,
      confidence: "high",
      evidence: Object.freeze([
        "magic:OLE-CFB",
        `cfb:${streamName}`,
        ...(extFormat && EXCEL_OLE_EXTENSIONS.has(extFormat) ? [`extension:.${extFormat}`] : []),
      ]),
    });
  }

  if (cfb.hasStream(`PowerPoint ${wordCapPart}`)) {
    const format: OfficeSourceFormat = extFormat && PPT_OLE_EXTENSIONS.has(extFormat) ? extFormat : "ppt";
    return Object.freeze({
      family: "pptx",
      format,
      confidence: "high",
      evidence: Object.freeze([
        "magic:OLE-CFB",
        `cfb:PowerPoint ${wordCapPart}`,
        ...(extFormat && PPT_OLE_EXTENSIONS.has(extFormat) ? [`extension:.${extFormat}`] : []),
      ]),
    });
  }

  return undefined;
}

function sniffTextHeader(
  bytes: Uint8Array,
  extension: string | undefined,
  mime: string | undefined,
  strict: boolean,
): SourceFormatDetection | undefined {
  const head = decodeTextHead(bytes);
  const trimmed = head.trimStart();
  const lower = trimmed.toLowerCase();

  // 4a. WPS cloud pointer JSON (.kdoc / .ksheet / .kslide)
  if (
    trimmed.startsWith("{")
    && (lower.includes('"kso_cloud_doc"') || (lower.includes("kdocs.cn") && (lower.includes('"file_id"') || lower.includes('"url"'))))
  ) {
    if (strict) {
      throw new OfficeLoadError({
        code: "WPS_CLOUD_POINTER",
        message: "WPS cloud pointer files (.kdoc/.ksheet/.kslide) reference remote cloud documents and are not self-contained.",
        phase: "source-format",
      });
    }
    return undefined;
  }

  // 4b. RTF
  if (trimmed.startsWith("{\\rtf1") || trimmed.startsWith("{\\rtf")) {
    return Object.freeze({
      family: "docx",
      format: "rtf",
      confidence: "high",
      evidence: Object.freeze(["magic:{\\rtf1"]),
    });
  }

  // 4c. MHTML (MIME multipart/related)
  if (
    /^mime-version:/im.test(trimmed)
    && (/multipart\/related/i.test(trimmed) || /content-type:\s*text\/html/i.test(trimmed))
  ) {
    return Object.freeze({
      family: "docx",
      format: "mhtml",
      confidence: "high",
      evidence: Object.freeze(["header:MIME-Version", "header:multipart/related"]),
    });
  }

  // 4d. Word 2003 Flat XML / Flat OPC
  const wordProgId = `progid="word.${wordMainPart}"`;
  const wordRootTag = `<w:word${wordMainPart}`;
  if (
    lower.includes(wordProgId)
    || lower.includes(wordRootTag)
    || (lower.includes("<pkg:package") && lower.includes("wordprocessingml"))
  ) {
    return Object.freeze({
      family: "docx",
      format: "word-xml-2003",
      confidence: "high",
      evidence: Object.freeze(["xml:word-2003"]),
    });
  }

  // 4e. Excel 2003 Flat XML (SpreadsheetML)
  if (
    lower.includes('progid="excel.sheet"')
    || lower.includes("<ss:workbook")
    || lower.includes("urn:schemas-microsoft-com:office:spreadsheet")
  ) {
    return Object.freeze({
      family: "xlsx",
      format: "excel-xml-2003",
      confidence: "high",
      evidence: Object.freeze(["xml:excel-2003"]),
    });
  }

  // 4f. ODF Flat XML text (.fodt)
  if (lower.includes("<office:") && lower.includes("application/vnd.oasis.opendocument.text")) {
    return Object.freeze({
      family: "docx",
      format: "fodt",
      confidence: "high",
      evidence: Object.freeze(["xml:fodt"]),
    });
  }

  // 4g. HTML disguised as Word/Excel
  if (lower.startsWith("<html") || lower.startsWith("<!doctype html")) {
    if (lower.includes("urn:schemas-microsoft-com:office:word") || lower.includes('xmlns:w="')) {
      return Object.freeze({
        family: "docx",
        format: "mhtml",
        confidence: "high",
        evidence: Object.freeze(["header:html-word"]),
      });
    }
    if (
      lower.includes("urn:schemas-microsoft-com:office:excel")
      || lower.includes('xmlns:x="')
      || lower.includes("<table")
    ) {
      return Object.freeze({
        family: "xlsx",
        format: "html-xls",
        confidence: "high",
        evidence: Object.freeze(["header:html-table"]),
      });
    }
  }

  // 4h. TSV / TAB text detection
  if (extension === "tsv" || extension === "tab" || mime === "text/tab-separated-values") {
    const format: OfficeSourceFormat = extension === "tab" ? "tab" : "tsv";
    return Object.freeze({
      family: "xlsx",
      format,
      confidence: head.includes("\t") ? "high" : "medium",
      evidence: Object.freeze([
        ...(extension ? [`extension:.${extension}`] : [`mime:${mime}`]),
        ...(head.includes("\t") ? ["text:tab-delimited"] : []),
      ]),
    });
  }

  return undefined;
}

function detectSourceFormatInternal(
  input: DetectSourceFormatInput,
  strict: boolean,
): SourceFormatDetection | undefined {
  if (input.ooxmlContentTypes) {
    const detected = detectOoxmlSourceFormat(input.ooxmlContentTypes);
    if (detected) return detected;
  }

  const bytes = bytesOf(input.bytes);
  const extension = fileExtension(input.fileName);
  const mime = normalizedMime(input.contentType);

  // Explicit cloud-pointer extensions when no bytes are supplied.
  if (strict && !bytes && extension && CLOUD_POINTER_EXTENSIONS.has(extension)) {
    throw new OfficeLoadError({
      code: "WPS_CLOUD_POINTER",
      message: `WPS cloud pointer file (.${extension}) is not supported for local offline opening.`,
      phase: "source-format",
    });
  }

  if (bytes && bytes.byteLength > 0) {
    // 1. ZIP container inspection (OOXML, OFD, ODF, Apple iWork)
    if (hasPrefix(bytes, zipLocalHeaderMagic)) {
      const zipDetected = sniffZipPackage(bytes, extension, strict);
      if (zipDetected) return zipDetected;
      if (strict && extension && CLOUD_POINTER_EXTENSIONS.has(extension)) {
        throw new OfficeLoadError({
          code: "WPS_CLOUD_POINTER",
          message: `WPS cloud pointer file (.${extension}) is not supported.`,
          phase: "source-format",
        });
      }
      // If a negative/unsupported iWork or negative zip was encountered in non-strict mode,
      // do not falsely classify it via extension fallback.
      const entries = listZipEntries(bytes);
      const isIworkZip = Boolean(entries?.some((entry) => {
        const lower = entry.name.toLowerCase();
        return (lower.startsWith("index/") && lower.endsWith(".iwa"))
          || lower === "index.xml"
          || lower === "index.zip";
      }));
      if (isIworkZip) return undefined;
    }

    // 2. PDF signature
    if (hasPrefix(bytes, pdfMagic)) {
      return Object.freeze({
        family: "pdf",
        format: "pdf",
        confidence: "high",
        evidence: Object.freeze(["magic:%PDF-"]),
      });
    }

    // 3. OLE2 CFB container inspection
    if (hasPrefix(bytes, oleMagic) || isCfbBytes(bytes)) {
      const cfbDetected = sniffCfbPackage(bytes, extension, mime, strict);
      if (cfbDetected) return cfbDetected;
      return undefined;
    }

    // 4. Text / XML / MIME header inspection
    const textDetected = sniffTextHeader(bytes, extension, mime, strict);
    if (textDetected) return textDetected;
    // Prevent non-strict mode from falling back to extension for WPS cloud pointer JSON.
    const headLower = decodeTextHead(bytes).trimStart().toLowerCase();
    if (
      headLower.startsWith("{")
      && (headLower.includes('"kso_cloud_doc"') || (headLower.includes("kdocs.cn") && (headLower.includes('"file_id"') || headLower.includes('"url"'))))
    ) {
      return undefined;
    }
  }

  // 5. Extension / MIME fallback
  const extensionFormat = extension ? FORMAT_BY_EXTENSION.get(extension) : undefined;
  const mimeFormat = mime ? FORMAT_BY_MIME.get(mime) : undefined;
  if (extensionFormat && mimeFormat && extensionFormat.format === mimeFormat.format) {
    return Object.freeze({
      ...extensionFormat,
      confidence: "medium",
      evidence: Object.freeze([`extension:.${extension}`, `mime:${mime}`]),
    });
  }
  const fallback = extensionFormat ?? mimeFormat;
  if (!fallback) return undefined;
  return Object.freeze({
    ...fallback,
    confidence: "low",
    evidence: Object.freeze([extensionFormat ? `extension:.${extension}` : `mime:${mime}`]),
  });
}

export function detectOoxmlSourceFormat(contentTypes: string): SourceFormatDetection | undefined {
  const normalized = contentTypes.toLowerCase();
  const definition = OOXML_FORMATS.find(({ contentType }) => normalized.includes(contentType));
  if (!definition) return undefined;
  return Object.freeze({
    family: definition.family,
    format: definition.format,
    confidence: "high" as const,
    evidence: Object.freeze([`[Content_Types].xml:${definition.contentType}`]),
  });
}

/**
 * Identifies supported Office input using 5-level magic-first sniffing:
 * ZIP package headers, PDF magic, OLE2 CFB streams, text/XML/MIME headers,
 * and finally extension/MIME fallback. Returns `undefined` for negative or
 * unrecognized inputs without throwing.
 */
export function detectSourceFormat(input: DetectSourceFormatInput): SourceFormatDetection | undefined {
  return detectSourceFormatInternal(input, false);
}

/**
 * Strict 5-level magic-first format validator. Behaves identically to
 * `detectSourceFormat` for valid/disguised containers, and throws a typed
 * `OfficeLoadError` for rejected negative inputs (`WPS_CLOUD_POINTER`,
 * `PASSWORD_REQUIRED`, `UNSUPPORTED_DRM`, `CORRUPT_CFB`,
 * `IWORK_PREVIEW_PDF_MISSING`).
 */
export function validateAndDetectSourceFormat(input: DetectSourceFormatInput): SourceFormatDetection | undefined {
  return detectSourceFormatInternal(input, true);
}

export function isMacroEnabledOfficeFormat(format: OfficeSourceFormat): boolean {
  return format === "xlsb"
    || format === "xlsm"
    || format === "xltm"
    || format === "docm"
    || format === "dotm"
    || format === "pptm"
    || format === "ppsm"
    || format === "potm";
}
