#!/usr/bin/env node
/**
 * Deterministic schema exporter for `@arcships/office-agent` and all 5 format tool registries.
 *
 * Imports directly from live compiled `dist/` outputs with zero external dependencies,
 * invokes `createMcpHandler(bridge, { includeBuiltInTools: true }).listTools()`, and emits
 * sorted-safe pretty-printed JSON (2-space indent + trailing LF, no volatile timestamps)
 * to `benchmarks/schemas/office-agent-tools.schema.json`.
 *
 * Flags:
 *   --check   Compare generated output byte-for-byte against the committed schema file.
 *             Exits 0 on exact match, 1 on missing file or drift.
 *   --help    Print usage and exit 0.
 */

import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import process from "node:process";
import { fileURLToPath } from "node:url";

import { DOCX_AGENT_TOOLS } from "../../packages/docx-core/dist/agent/index.js";
import { XLSX_AGENT_TOOLS } from "../../packages/xlsx-core/dist/agent.js";
import { PPTX_AGENT_TOOLS } from "../../packages/pptx-core/dist/editor.js";
import { OFD_AGENT_TOOLS } from "../../packages/ofd-core/dist/agent.js";
import { PDF_AGENT_TOOLS } from "../../packages/vue-pdf/dist/headless.js";
import {
  JSON_RPC_ERROR_CODES,
  MAX_INLINE_TEXT_BASE64_CHARS,
  OFFICE_AGENT_RPC_ERROR_CODES,
  OFFICE_AGENT_RPC_METHODS,
} from "../../packages/office-agent/dist/protocol.js";
import {
  createMcpHandler,
  createOfficeAgentBridge,
  createOfficeAgentRuntime,
} from "../../packages/office-agent/dist/index.js";

const SCRIPT_DIR = dirname(fileURLToPath(import.meta.url));
const OUTPUT_PATH = resolve(SCRIPT_DIR, "../schemas/office-agent-tools.schema.json");

const RPC_METADATA = Object.freeze({
  "office/listSessions": { category: "session", summary: "List active and disposed Office Agent sessions." },
  "office/openSession": { category: "session", summary: "Open a document session with magic-byte format detection." },
  "office/closeSession": { category: "session", summary: "Close and dispose an Office Agent session." },
  "office/getState": { category: "session", summary: "Return current session metadata, revision, dirty flag, and undo/redo state." },
  "office/listTools": { category: "tool", summary: "List format-specific agent tools available for a session." },
  "office/callTool": { category: "tool", summary: "Invoke a single format-specific agent tool on a session." },
  "office/applyTransaction": { category: "transaction", summary: "Apply one or more tool calls as an atomic review or immediate transaction." },
  "office/acceptProposal": { category: "proposal", summary: "Accept a single pending review proposal." },
  "office/rejectProposal": { category: "proposal", summary: "Reject and roll back a single pending review proposal." },
  "office/acceptAllProposals": { category: "proposal", summary: "Accept all pending review proposals in a session." },
  "office/rejectAllProposals": { category: "proposal", summary: "Reject and roll back all pending review proposals in a session." },
  "office/undo": { category: "history", summary: "Undo the most recent operation in the session history stack." },
  "office/redo": { category: "history", summary: "Redo the most recently undone operation in the session history stack." },
  "office/exportBytes": { category: "export", summary: "Export the session document bytes in its target standard format." },
  "office/exportOfdAsPdf": { category: "export", summary: "Convert and export an OFD session to standard PDF bytes." },
  "office/createDocument": { category: "lifecycle", summary: "Create a new DOCX, XLSX, or PPTX document from structured spec or Markdown." },
  "office/mergeTemplate": { category: "lifecycle", summary: "Merge template placeholders and repeat blocks with split-run safety." },
  "office/extractContent": { category: "lifecycle", summary: "Extract structured document content as Markdown, JSON, or plain text." },
  "office/query": { category: "canonical-editing", summary: "Query document elements using canonical handles, paths, or locators." },
  "office/get": { category: "canonical-editing", summary: "Read a single element, range, or object by canonical handle with dual coordinates." },
  "office/mutate": { category: "canonical-editing", summary: "Mutate a single document target addressed by canonical handle." },
  "office/batch": { category: "canonical-editing", summary: "Apply a batched list of canonical-handle mutations atomically." },
  "office/rawGet": { category: "raw-xml", summary: "Read a raw ZIP/XML package part inside the session container." },
  "office/rawSet": { category: "raw-xml", summary: "Write a raw ZIP/XML package part with validation and blast-radius checks." },
  "office/rawListParts": { category: "raw-xml", summary: "List all package part paths in the session container." },
  "office/validate": { category: "introspection", summary: "Validate container integrity, relationships, formulas, layout, and OFD seals." },
  "office/capturePreview": { category: "introspection", summary: "Render a page/slide preview PNG with Set-of-Marks and dual coordinates." },
  "office/describe": { category: "introspection", summary: "Return a structured summary describing the active document and its parts." },
  "office/getCapabilities": { category: "introspection", summary: "Return explicit format capabilities and preservation manifest for a session." },
  "office/listMedia": { category: "media", summary: "List embedded image, video, and audio media assets in the session." },
  "office/inspectMedia": { category: "media", summary: "Inspect metadata, dimensions, MIME type, and references for a media asset." },
  "office/extractMedia": { category: "media", summary: "Extract raw embedded media bytes or base64 out-of-band." },
  "office/replaceMedia": { category: "media", summary: "Replace an embedded media asset losslessly while preserving untouched parts." },
  "office/updateMediaPlayback": { category: "media", summary: "Update non-destructive media playback attributes (loop, volume, trim, autoplay)." },
  "office/sampleMedia": { category: "media", summary: "Sample keyframes or audio metadata from embedded video/audio media." },
  "office/readMedia": { category: "media", summary: "Read embedded media as native MCP image/audio content blocks." },
  "office/listScripts": { category: "scripts", summary: "List embedded scripts, VBA macros, Power Query, and PDF AcroForm JS." },
  "office/readScript": { category: "scripts", summary: "Read extracted script/macro source code (including MS-OVBA decompression)." },
  "office/stripScripts": { category: "scripts", summary: "Safely strip embedded scripts/macros while preserving clean Office validity." },
  "office/inspectTimeline": { category: "timeline", summary: "Inspect PPTX animation timing tree, triggers, and transitions." },
  "office/updateTimeline": { category: "timeline", summary: "Update PPTX animation timing nodes or transitions non-destructively." },
  "office/runBatchScript": { category: "batch-dsl", summary: "Execute a declarative zero-eval batch DSL script with atomic rollback." },
});

function sortKeysDeep(value) {
  if (Array.isArray(value)) return value.map(sortKeysDeep);
  if (value !== null && typeof value === "object") {
    const out = {};
    for (const key of Object.keys(value).sort()) {
      if (value[key] !== undefined) out[key] = sortKeysDeep(value[key]);
    }
    return out;
  }
  return value;
}

function normalizeTool(tool) {
  return sortKeysDeep({
    name: tool.name,
    format: tool.format,
    description: tool.description,
    readOnly: Boolean(tool.readOnly),
    parameters: tool.parameters,
  });
}

function printHelp() {
  console.log(
    [
      "Usage: node benchmarks/scripts/export-agent-tool-schema.mjs [--check] [--help]",
      "",
      "Options:",
      "  --check   Verify benchmarks/schemas/office-agent-tools.schema.json matches live dists byte-for-byte.",
      "  --help    Show this help text and exit 0.",
    ].join("\n"),
  );
}

async function buildSchema() {
  const runtime = createOfficeAgentRuntime();
  let mcpTools;
  try {
    const bridge = createOfficeAgentBridge(runtime);
    const mcp = createMcpHandler(bridge, { includeBuiltInTools: true });
    mcpTools = await mcp.listTools();
  } finally {
    await runtime.dispose();
  }

  const rpcToMcpTool = new Map();
  for (const tool of mcpTools) {
    const rpcMethod = tool?.annotations?.rpcMethod;
    if (typeof rpcMethod === "string") rpcToMcpTool.set(rpcMethod, tool.name);
  }

  const rpcMethods = OFFICE_AGENT_RPC_METHODS.map((method) => {
    const meta = RPC_METADATA[method] ?? { category: "other", summary: `Office Agent RPC method ${method}.` };
    return {
      method,
      category: meta.category,
      mcpBuiltInTool: rpcToMcpTool.get(method) ?? null,
      summary: meta.summary,
    };
  });

  const formatTools = {
    docx: DOCX_AGENT_TOOLS.map(normalizeTool),
    xlsx: XLSX_AGENT_TOOLS.map(normalizeTool),
    pptx: PPTX_AGENT_TOOLS.map(normalizeTool),
    ofd: OFD_AGENT_TOOLS.map(normalizeTool),
    pdf: PDF_AGENT_TOOLS.map(normalizeTool),
  };

  const byFormat = {
    docx: formatTools.docx.length,
    xlsx: formatTools.xlsx.length,
    pptx: formatTools.pptx.length,
    ofd: formatTools.ofd.length,
    pdf: formatTools.pdf.length,
  };
  const formatToolCount = Object.values(byFormat).reduce((sum, n) => sum + n, 0);

  const jsonRpcErrors = sortKeysDeep(JSON_RPC_ERROR_CODES);
  const officeAgentErrors = sortKeysDeep(OFFICE_AGENT_RPC_ERROR_CODES);
  const allErrorValues = [
    ...Object.values(jsonRpcErrors),
    ...Object.values(officeAgentErrors),
  ];

  const schema = {
    schemaVersion: "2.0.0",
    packageName: "@arcships/office-agent",
    releaseLine: "1.0.0-rc.1",
    mcpProtocolVersion: "2025-03-26",
    license: "Apache-2.0",
    summary: {
      rpcMethodCount: rpcMethods.length,
      builtInMcpToolCount: mcpTools.length,
      formatToolCount,
      byFormat,
      errorCodeCount: allErrorValues.length,
      distinctErrorCodeCount: new Set(allErrorValues).size,
    },
    canonicalHandleGrammar: {
      docx: [
        {
          kind: "node",
          pattern: "^docx:n(\\d+)$",
          template: "docx:n{nodeIndex}",
          example: "docx:n3",
        },
        {
          kind: "tableCellParagraph",
          pattern: "^docx:t(\\d+):r(\\d+):c(\\d+):p(\\d+)$",
          template: "docx:t{tableIndex}:r{rowIndex}:c{colIndex}:p{paragraphIndex}",
          example: "docx:t0:r1:c2:p0",
        },
      ],
      xlsx: [
        {
          kind: "sheetRange",
          pattern: "^(xlsx|xlsm):(?:'((?:[^']|'')+)'|([^'!]+))!([A-Za-z0-9:$]+)$",
          template: "{xlsx|xlsm}:{sheet}!{a1Range}",
          example: "xlsx:Summary!B2:B5",
        },
      ],
      pptx: [
        {
          kind: "slideElement",
          pattern: "^pptx:s(\\d+):el([A-Za-z0-9_-]+)$",
          template: "pptx:s{slideIndex}:el{elementId}",
          example: "pptx:s0:el3",
        },
        {
          kind: "slideMedia",
          pattern: "^pptx:s(\\d+):media:([A-Za-z0-9_.-]+)$",
          template: "pptx:s{slideIndex}:media:{mediaId}",
          example: "pptx:s0:media:m1",
        },
      ],
      ofd: [
        {
          kind: "pageObject",
          pattern: "^ofd:p(\\d+):obj([A-Za-z0-9_-]+)$",
          template: "ofd:p{pageIndex}:obj{objectId}",
          example: "ofd:p0:obj3",
        },
      ],
      pdf: [
        {
          kind: "pageAnnotation",
          pattern: "^pdf:p(\\d+):annot(\\d+)$",
          template: "pdf:p{pageIndex}:annot{annotIndex}",
          example: "pdf:p0:annot2",
        },
      ],
    },
    dualCoordinatesSchema: {
      $schema: "https://json-schema.org/draft/2020-12/schema",
      title: "DualCoordinates",
      type: "object",
      additionalProperties: false,
      required: ["pxBox", "normBox", "nativeBox"],
      properties: {
        pxBox: {
          description: "Rendered canvas pixel coordinates matching the returned PNG width/height.",
          $ref: "#/$defs/boxRect",
        },
        normBox: {
          description: "Normalized coordinates strictly within [0, 1].",
          type: "object",
          additionalProperties: false,
          required: ["x", "y", "width", "height"],
          properties: {
            x: { type: "number", minimum: 0, maximum: 1 },
            y: { type: "number", minimum: 0, maximum: 1 },
            width: { type: "number", minimum: 0, maximum: 1 },
            height: { type: "number", minimum: 0, maximum: 1 },
          },
        },
        nativeBox: {
          description: "Document format native coordinates (PPTX=emu, OFD=mm, PDF=pt, DOCX=twips/pt).",
          type: "object",
          additionalProperties: false,
          required: ["x", "y", "width", "height", "unit"],
          properties: {
            x: { type: "number" },
            y: { type: "number" },
            width: { type: "number", minimum: 0 },
            height: { type: "number", minimum: 0 },
            unit: { type: "string", enum: ["emu", "mm", "pt", "twips"] },
          },
        },
      },
      $defs: {
        boxRect: {
          type: "object",
          additionalProperties: false,
          required: ["x", "y", "width", "height"],
          properties: {
            x: { type: "number" },
            y: { type: "number" },
            width: { type: "number", minimum: 0 },
            height: { type: "number", minimum: 0 },
          },
        },
      },
    },
    multimodalContract: {
      maxInlineTextBase64Chars: MAX_INLINE_TEXT_BASE64_CHARS,
      nativeBlocks: ["image", "audio"],
      adapters: ["openai", "anthropic", "gemini"],
      transports: [
        "mcp",
        "webmcp",
        "websocket",
        "postMessage/MessagePort",
        "broadcastChannel",
        "globalHandle",
      ],
      sessionResources: [
        "office://sessions/{id}/summary",
        "office://sessions/{id}/state",
        "office://sessions/{id}/tools",
      ],
    },
    rpcMethods,
    builtInMcpTools: mcpTools.map(sortKeysDeep),
    errorCodes: {
      jsonRpc: jsonRpcErrors,
      officeAgent: officeAgentErrors,
    },
    formatTools,
  };

  return `${JSON.stringify(schema, null, 2)}\n`;
}

async function main() {
  const args = process.argv.slice(2);
  if (args.includes("--help") || args.includes("-h")) {
    printHelp();
    return;
  }
  const checkOnly = args.includes("--check");
  const unknown = args.filter((a) => a !== "--check");
  if (unknown.length > 0) {
    console.error(`Unknown option(s): ${unknown.join(", ")}`);
    process.exit(2);
  }

  const output = await buildSchema();

  if (checkOnly) {
    if (!existsSync(OUTPUT_PATH)) {
      console.error(`[schema-check] FAIL: missing ${OUTPUT_PATH}`);
      process.exit(1);
    }
    const existing = readFileSync(OUTPUT_PATH, "utf8");
    if (existing !== output) {
      console.error(
        `[schema-check] FAIL: drift detected in ${OUTPUT_PATH}. Run: node benchmarks/scripts/export-agent-tool-schema.mjs`,
      );
      process.exit(1);
    }
    console.log(`[schema-check] PASS: ${OUTPUT_PATH} matches live dists byte-for-byte.`);
    return;
  }

  mkdirSync(dirname(OUTPUT_PATH), { recursive: true });
  writeFileSync(OUTPUT_PATH, output, "utf8");
  const parsed = JSON.parse(output);
  console.log(
    `[schema-export] Wrote ${OUTPUT_PATH} (rpcs=${parsed.summary.rpcMethodCount}, mcpTools=${parsed.summary.builtInMcpToolCount}, formatTools=${parsed.summary.formatToolCount}, errorCodes=${parsed.summary.errorCodeCount}/${parsed.summary.distinctErrorCodeCount} distinct)`,
  );
}

main().catch((err) => {
  console.error("[schema-export] Fatal error:", err);
  process.exit(2);
});
