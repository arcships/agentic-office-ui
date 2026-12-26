// format-dispatch.ts — Magic-first dynamic `import()` dispatch for non-OOXML
// document formats (`.wps/.wpt/.doc/.dot`, `.rtf`, `.mht/.mhtml`/Word HTML,
// Word 2003 XML / Flat OPC, and OpenDocument `.odt/.ott/.fodt`).
//
// Zero heavy static imports: each parser is lazily imported on demand so the
// initial DOCX bundle stays unchanged (+0 KB).

import { isCfbBytes } from "@arcships/office-runtime";
import type { OoxmlPackage } from "../engine/ooxml-core";
import type { DocModel } from "../engine/types";
import type { DocxRuntimeLimits } from "../resource-limits";
import { isOpenDocumentBytes } from "./open-document";

export interface DispatchedDocumentImport {
  package: OoxmlPackage;
  model: DocModel;
  sourceFormat: string;
  defaultExportFormat: "docx";
  isConvertedFromLegacy: boolean;
  warnings: string[];
}

export type NonOoxmlDocumentKind =
  | "odt"
  | "legacy-doc"
  | "rtf"
  | "mhtml"
  | "word-xml-2003";

export interface DetectNonOoxmlOptions {
  fileName?: string;
}

function sniffHeadText(bytes: Uint8Array, maxBytes = 8192): string {
  return new TextDecoder("utf-8", { fatal: false })
    .decode(bytes.subarray(0, Math.min(maxBytes, bytes.byteLength)))
    .replace(/^\ufeff/, "")
    .trimStart();
}

/**
 * Lightweight magic-byte classifier for non-OOXML document formats handled by
 * Track 4. Returns `undefined` for standard OOXML `.docx` ZIP archives.
 */
export function detectNonOoxmlDocumentKind(
  input: ArrayBuffer | Uint8Array,
): NonOoxmlDocumentKind | undefined {
  const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
  if (bytes.byteLength === 0) return undefined;

  // 1. OpenDocument text (ZIP with ODF mimetype or flat .fodt XML)
  if (isOpenDocumentBytes(bytes)) {
    return "odt";
  }

  // 2. OLE2 Compound Binary (MS-DOC / WPS / WPT / DOT)
  if (isCfbBytes(bytes)) {
    return "legacy-doc";
  }

  // 3. Text-based signatures
  const head = sniffHeadText(bytes);
  const lower = head.toLowerCase();

  if (head.startsWith("{\\rtf1") || head.startsWith("{\\rtf")) {
    return "rtf";
  }

  if (
    /^mime-version:/im.test(head) &&
    (/multipart\/related/i.test(head) || /content-type:\s*text\/html/i.test(head))
  ) {
    return "mhtml";
  }

  if (
    lower.includes('progid="word.document"') ||
    lower.includes("<w:worddocument") ||
    (lower.includes("<pkg:package") && lower.includes("wordprocessingml"))
  ) {
    return "word-xml-2003";
  }

  if (
    (lower.startsWith("<html") || lower.startsWith("<!doctype html")) &&
    (lower.includes("urn:schemas-microsoft-com:office:word") || lower.includes('xmlns:w="'))
  ) {
    return "mhtml";
  }

  return undefined;
}

function inferLegacyExtensionFormat(fileName: string | undefined): string {
  const match = fileName ? /\.([^./\\]+)$/.exec(fileName.trim()) : undefined;
  const ext = match?.[1]?.toLowerCase();
  if (ext === "wps" || ext === "wpt" || ext === "doc" || ext === "dot") {
    return ext;
  }
  return "doc";
}

/**
 * If `buffer` is a recognized non-OOXML document format, dynamically imports
 * the matching converter and returns an editable starter OOXML `.docx` result.
 * Returns `undefined` for standard OOXML `.docx` buffers so they stay on the
 * WASM path.
 */
export async function tryImportNonOoxmlDocument(
  buffer: ArrayBuffer | Uint8Array,
  limits: Readonly<DocxRuntimeLimits>,
  options?: {
    signal?: AbortSignal;
    fileName?: string;
    convertOpenDocumentToStarterOoxml?: boolean;
  },
): Promise<DispatchedDocumentImport | undefined> {
  const kind = detectNonOoxmlDocumentKind(buffer);
  if (!kind) return undefined;

  switch (kind) {
    case "odt": {
      const { importOpenDocumentBuffer } = await import("./open-document");
      const convert = options?.convertOpenDocumentToStarterOoxml !== false;
      const result = await importOpenDocumentBuffer(buffer, limits, options?.signal, {
        convertToStarterOoxml: convert,
      });
      return {
        package: result.package,
        model: result.model,
        sourceFormat: "odt",
        defaultExportFormat: "docx",
        isConvertedFromLegacy: convert,
        warnings: result.warnings,
      };
    }
    case "legacy-doc": {
      const { importLegacyDocBuffer } = await import("./legacy-doc");
      return importLegacyDocBuffer(buffer, limits, {
        sourceFormat: inferLegacyExtensionFormat(options?.fileName),
        signal: options?.signal,
      });
    }
    case "rtf": {
      const { importRtfDocumentBuffer } = await import("./rtf-document");
      return importRtfDocumentBuffer(buffer, limits, {
        signal: options?.signal,
      });
    }
    case "mhtml": {
      const { importMhtmlDocumentBuffer } = await import("./mhtml-document");
      return importMhtmlDocumentBuffer(buffer, limits, {
        signal: options?.signal,
      });
    }
    case "word-xml-2003": {
      const { importWordXml2003Buffer } = await import("./word-xml2003");
      return importWordXml2003Buffer(buffer, limits, {
        signal: options?.signal,
      });
    }
  }
}
