import { strFromU8, strToU8, unzipSync } from "fflate";
import { ensureCompressedDocxZip, zipDocxArchive } from "./zip-compress";
import type { InitInput, InitOutput } from "./generated/docx_wasm.js";
import wasmInit, {
  build_doc_model_from_bytes,
  build_doc_model_from_package,
  model_to_document_xml_from_json_wasm,
  package_to_array_buffer_wasm,
  parse_docx_wasm,
  serialize_docx_from_json_wasm,
  serialize_docx_wasm
} from "./generated/docx_wasm.js";
import { bundledDocxWasmUrl } from "./wasm-asset";
import { parseDocumentBackground } from "./page-background";

export type WasmSource = InitInput;

interface FsPromisesLike {
  readFile(path: URL): Promise<Uint8Array>;
}

// Resolve node:fs/promises without a static or dynamic `import("node:...")`
// in the module graph — browser bundlers must never see the specifier or
// they fail the consumer's build.
async function nodeFsPromises(): Promise<FsPromisesLike> {
  const proc = (globalThis as { process?: { getBuiltinModule?: (id: string) => unknown } }).process;
  if (typeof proc?.getBuiltinModule === "function") {
    return proc.getBuiltinModule("node:fs/promises") as FsPromisesLike;
  }
  // Node < 22.3 fallback; never executed in browsers.
  const dynamicImport = new Function("specifier", "return import(specifier)") as (
    specifier: string
  ) => Promise<FsPromisesLike>;
  return dynamicImport("node:fs/promises");
}

async function defaultWasmSource(): Promise<WasmSource> {
  const wasmUrl = new URL(bundledDocxWasmUrl, import.meta.url);
  if (wasmUrl.protocol === "file:") {
    const fs = await nodeFsPromises();
    return fs.readFile(wasmUrl);
  }
  const response = await fetch(wasmUrl);
  if (!response.ok) {
    throw new Error(
      `@arcships/docx-core: failed to load the bundled WebAssembly binary from ${wasmUrl.href} ` +
        `(${response.status} ${response.statusText}). If your bundler did not emit this asset, ` +
        "import @arcships/docx-core/docx_wasm_bg.wasm?url and pass it to setWasmSource() before importing a document."
    );
  }
  return response;
}

function createLegacyDefaultWasmRuntime() {
  let initPromise: Promise<InitOutput> | undefined;
  let overrideSource: WasmSource | undefined;
  return Object.freeze({
    setSource(source: WasmSource): void {
      if (initPromise) {
        throw new Error(
          "@arcships/docx-core: setWasmSource must be called before the first parse/serialize call initializes WASM"
        );
      }
      overrideSource = source;
    },
    async init(source?: WasmSource): Promise<InitOutput> {
      if (!initPromise) {
        const chosen = source ?? overrideSource;
        initPromise = (chosen !== undefined ? Promise.resolve(chosen) : defaultWasmSource())
          .then((module_or_path) => wasmInit({ module_or_path }))
          .catch((error: unknown) => {
            if (error instanceof WebAssembly.CompileError) {
              throw new Error(
                "@arcships/docx-core: the bundled WebAssembly binary failed to compile. It requires " +
                  "WebAssembly SIMD support (Chrome 91+, Firefox 89+, Safari 16.4+, Node 16.4+). " +
                  `Original error: ${error.message}`,
                { cause: error }
              );
            }
            throw error;
          });
      }
      return initPromise;
    },
  });
}

// Compatibility-only default instance. Explicit DOCX Runtime configuration is
// passed to its dedicated Worker and never mutates this object.
const legacyDefaultWasmRuntime = createLegacyDefaultWasmRuntime();

export function setWasmSource(source: WasmSource): void {
  legacyDefaultWasmRuntime.setSource(source);
}

export function initWasm(source?: WasmSource): Promise<InitOutput> {
  return legacyDefaultWasmRuntime.init(source);
}

export interface WasmOoxmlPart {
  name: string;
  content: string;
}

export interface WasmOoxmlPackage {
  parts: Record<string, WasmOoxmlPart>;
  binaryAssets: Record<string, Uint8Array>;
}

/** Package shape produced by pre-Uint8Array versions of this library. */
export interface LegacyWasmOoxmlPackage {
  parts: Record<string, WasmOoxmlPart>;
  binaryAssets: Record<string, number[]>;
}

function toUint8Array(value: number[] | Uint8Array): Uint8Array {
  return value instanceof Uint8Array ? value : Uint8Array.from(value);
}

export function docModelToWasmJson(model: unknown): string {
  return JSON.stringify(model, (key, value) => {
    if (value instanceof Uint8Array) {
      return Array.from(value);
    }
    // The engine model has no slot for the drawing objects this library
    // carries (shapes, charts, embedded objects, equations). They are preserved
    // in `sourceXml` and written back by the post-serialization patch, so they
    // must not cross the WASM boundary. `children` is only used by paragraphs.
    if (key === "children" && Array.isArray(value)) {
      return value.filter((child: { type?: unknown } | undefined) =>
        child?.type !== "drawing" && child?.type !== "math",
      );
    }
    return value;
  });
}

export function wasmPackageToMaps(raw: WasmOoxmlPackage | LegacyWasmOoxmlPackage): {
  parts: Map<string, WasmOoxmlPart>;
  binaryAssets: Map<string, Uint8Array>;
} {
  const parts = new Map<string, WasmOoxmlPart>();
  for (const [name, part] of Object.entries(raw.parts ?? {})) {
    parts.set(name, {
      name: part.name ?? name,
      content: part.content
    });
  }

  const binaryAssets = new Map<string, Uint8Array>();
  for (const [name, asset] of Object.entries(raw.binaryAssets ?? {})) {
    binaryAssets.set(name, toUint8Array(asset));
  }

  return { parts, binaryAssets };
}

export function mapsToWasmPackage(input: {
  parts: Map<string, WasmOoxmlPart>;
  binaryAssets: Map<string, Uint8Array>;
}): WasmOoxmlPackage {
  const parts: Record<string, WasmOoxmlPart> = {};
  for (const [name, part] of input.parts.entries()) {
    parts[name] = {
      name: part.name,
      content: part.content
    };
  }

  // Buffers are shared, not copied; the wasm boundary copies on read and JS
  // callers already treat package asset buffers as immutable.
  const binaryAssets: Record<string, Uint8Array> = {};
  for (const [name, asset] of input.binaryAssets.entries()) {
    binaryAssets[name] = asset;
  }

  return { parts, binaryAssets };
}

/**
 * The WASM builder only sees `w:background/@w:color`. Pattern fills live in
 * the raw document XML, so mirror that metadata onto models returned by the
 * low-level WASM helpers too (high-level buildDocModel also enriches).
 */
function attachWasmDocumentBackground<T>(model: T, pkg: WasmOoxmlPackage): T {
  const background = parseDocumentBackground(pkg.parts?.["word/document.xml"]?.content);
  if (!background) return model;
  const candidate = model as {
    metadata?: {
      documentBackgroundColor?: string;
      documentBackgroundPattern?: { preset: string };
    };
  };
  if (!candidate?.metadata) return model;
  if (background.color && !candidate.metadata.documentBackgroundColor) {
    candidate.metadata.documentBackgroundColor = background.color;
  }
  if (background.pattern) {
    candidate.metadata.documentBackgroundPattern = background.pattern;
  }
  return model;
}

/**
 * Rewrite `encoding="us-ascii"` / `encoding="ascii"` XML declarations to
 * `encoding="UTF-8"`. US-ASCII is a strict 7-bit subset of UTF-8, and the
 * WASM XML parser otherwise rejects valid Office/OpenXML packages produced by
 * legacy generators.
 */
export function normalizeUsAsciiXmlDeclarations(bytes: Uint8Array): Uint8Array | undefined {
  let archive: Record<string, Uint8Array>;
  try {
    archive = unzipSync(bytes);
  } catch {
    return undefined;
  }
  const xmlDeclRe = /^(\uFEFF?<\?xml\b[^>]*\bencoding\s*=\s*["'])(?:us-)?ascii(["'])/i;
  let changed = false;
  for (const [name, data] of Object.entries(archive)) {
    if (!/\.(?:xml|rels)$/i.test(name) || data.byteLength === 0) continue;
    const head = strFromU8(data.subarray(0, Math.min(256, data.byteLength)));
    if (!xmlDeclRe.test(head)) continue;
    const full = strFromU8(data);
    const updated = full.replace(xmlDeclRe, "$1UTF-8$2");
    if (updated !== full) {
      archive[name] = strToU8(updated);
      changed = true;
    }
  }
  if (!changed) return undefined;
  return zipDocxArchive(archive);
}

export function isUsAsciiEncodingError(error: unknown): boolean {
  const message = error instanceof Error ? error.message : String(error ?? "");
  return /(?:us-)?ascii/i.test(message);
}

export async function wasmParseDocx(bytes: ArrayBuffer | Uint8Array): Promise<WasmOoxmlPackage> {
  await initWasm();
  const payload = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  try {
    return parse_docx_wasm(payload) as WasmOoxmlPackage;
  } catch (error) {
    if (!isUsAsciiEncodingError(error)) throw error;
    const normalized = normalizeUsAsciiXmlDeclarations(payload);
    if (!normalized) throw error;
    return parse_docx_wasm(normalized) as WasmOoxmlPackage;
  }
}

export async function wasmBuildDocModelFromPackage(pkg: WasmOoxmlPackage): Promise<unknown> {
  await initWasm();
  const json = build_doc_model_from_package(pkg);
  return attachWasmDocumentBackground(JSON.parse(json) as unknown, pkg);
}

export async function wasmBuildDocModelFromBytes(bytes: ArrayBuffer | Uint8Array): Promise<{
  package: WasmOoxmlPackage;
  model: unknown;
}> {
  await initWasm();
  const payload = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  let result: { package: WasmOoxmlPackage; model: unknown };
  try {
    result = build_doc_model_from_bytes(payload) as {
      package: WasmOoxmlPackage;
      model: unknown;
    };
  } catch (error) {
    if (!isUsAsciiEncodingError(error)) throw error;
    const normalized = normalizeUsAsciiXmlDeclarations(payload);
    if (!normalized) throw error;
    result = build_doc_model_from_bytes(normalized) as {
      package: WasmOoxmlPackage;
      model: unknown;
    };
  }
  attachWasmDocumentBackground(result.model, result.package);
  return result;
}

export async function wasmSerializeDocx(
  model: unknown,
  basePackage?: WasmOoxmlPackage
): Promise<ArrayBuffer> {
  await initWasm();
  const modelJson = docModelToWasmJson(model);
  const bytes = serialize_docx_from_json_wasm(modelJson, basePackage ?? null);
  const raw = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
  return ensureCompressedDocxZip(raw);
}

export async function wasmModelToDocumentXml(
  model: unknown,
  basePackage?: WasmOoxmlPackage
): Promise<string> {
  await initWasm();
  return model_to_document_xml_from_json_wasm(docModelToWasmJson(model), basePackage ?? null);
}

export async function wasmPackageToArrayBuffer(pkg: WasmOoxmlPackage): Promise<ArrayBuffer> {
  await initWasm();
  const bytes = package_to_array_buffer_wasm(pkg);
  return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
}

export {
  build_doc_model_from_bytes,
  build_doc_model_from_package,
  model_to_document_xml_from_json_wasm,
  package_to_array_buffer_wasm,
  parse_docx_wasm,
  serialize_docx_from_json_wasm,
  serialize_docx_wasm
};
