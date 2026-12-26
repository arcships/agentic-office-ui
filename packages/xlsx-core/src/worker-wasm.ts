import * as dukeSheetsWasm from "@arcships/duke-sheets-wasm";
import { bundledXlsxWasmUrl } from "./wasm-asset";
import type { WorkerWasmSource, XlsxWasmSource } from "./wasm";

let modulePromise: Promise<typeof dukeSheetsWasm> | undefined;
let source: XlsxWasmSource | undefined;

export function setWasmSource(nextSource: XlsxWasmSource): void {
  if (modulePromise) {
    throw new Error(
      "@arcships/xlsx-core: setWasmSource must be called before the worker WASM module initializes",
    );
  }
  source = nextSource;
}

export function getSheetsWasmModule(): Promise<typeof dukeSheetsWasm> {
  if (!modulePromise) {
    modulePromise = (async () => {
      await dukeSheetsWasm.default({ module_or_path: source ?? bundledXlsxWasmUrl });
      return dukeSheetsWasm;
    })();
  }
  return modulePromise;
}

export type { WorkerWasmSource };
