import { defineConfig } from "tsup"
import { copyFileSync } from "node:fs"
import { fileURLToPath } from "node:url"

export default defineConfig([
  {
    entry: {
      index: "src/index.ts",
      core: "src/core.ts",
      agent: "src/agent/index.ts",
      runtime: "src/runtime.ts",
      "wasm-url": "src/wasm-url.ts",
      "xlsx-worker": "src/xlsx-worker.ts",
    },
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
