import { defineConfig } from "tsup"
import { copyFileSync } from "node:fs"
import { fileURLToPath } from "node:url"

export default defineConfig([
  {
    entry: [
      "src/index.ts",
      "src/core.ts",
      "src/runtime.ts",
      "src/wasm-url.ts",
      "src/xlsx-worker.ts",
    ],
    format: ["esm"],
    dts: { resolve: ["@arcships/duke-sheets-wasm"] },
    clean: true,
    noExternal: ["@arcships/office-runtime", "@xmldom/xmldom", "@arcships/duke-sheets-wasm"],
    skipNodeModulesBundle: true,
    onSuccess: () => {
      const wasmPath = fileURLToPath(
        new URL("../duke-sheets-wasm/dist/duke_sheets_wasm_bg.wasm", import.meta.url),
      )
      copyFileSync(wasmPath, new URL("dist/duke_sheets_wasm_bg.wasm", import.meta.url))
      console.log("Copied duke_sheets_wasm_bg.wasm to dist/")
    },
  },
])
