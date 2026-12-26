import { defineConfig } from "tsup"
import { copyFileSync, readFileSync } from "node:fs"
import { fileURLToPath } from "node:url"

/**
 * Rewrites `@arcships/duke-sheets-wasm`'s internal fallback
 * `new URL('duke_sheets_wasm_bg.wasm', import.meta.url)` to match our
 * `postbuild` asset location (`./assets/duke_sheets_wasm_bg.wasm`) so Vite 6
 * does not emit a missing-file URL warning when bundling consumers.
 */
const rewriteWasmFallbackUrlPlugin = {
  name: "rewrite-duke-sheets-wasm-url",
  setup(build: { onLoad: (opts: { filter: RegExp }, cb: (args: { path: string }) => { contents: string; loader: "js" } | null) => void }) {
    build.onLoad({ filter: /duke_sheets_wasm\.js$/ }, (args) => {
      const source = readFileSync(args.path, "utf8")
      const rewritten = source.replace(
        /new URL\(\s*(['"])duke_sheets_wasm_bg\.wasm\1\s*,\s*import\.meta\.url\s*\)/g,
        "new URL('./assets/duke_sheets_wasm_bg.wasm', import.meta.url)",
      )
      return rewritten === source ? null : { contents: rewritten, loader: "js" }
    })
  },
}

export default defineConfig([
  {
    entry: {
      index: "src/index.ts",
      core: "src/core.ts",
      agent: "src/agent/index.ts",
      runtime: "src/runtime.ts",
      "wasm-url": "src/wasm-url.ts",
    },
    format: ["esm"],
    dts: { resolve: ["@arcships/duke-sheets-wasm"] },
    clean: true,
    noExternal: ["@arcships/office-runtime", "@xmldom/xmldom", "@arcships/duke-sheets-wasm"],
    skipNodeModulesBundle: true,
    esbuildPlugins: [rewriteWasmFallbackUrlPlugin],
    onSuccess: () => {
      const wasmPath = fileURLToPath(
        new URL("../duke-sheets-wasm/dist/duke_sheets_wasm_bg.wasm", import.meta.url),
      )
      copyFileSync(wasmPath, new URL("dist/duke_sheets_wasm_bg.wasm", import.meta.url))
      console.log("Copied duke_sheets_wasm_bg.wasm to dist/")
    },
  },
  {
    // Emit the Worker as a single self-contained file with no code-splitting
    // chunks or dynamic imports so stock Vite 6 consumers (default
    // `worker.format: "iife"`) build cleanly without extra configuration.
    entry: {
      "xlsx-worker": "src/xlsx-worker.ts",
    },
    format: ["esm"],
    platform: "browser",
    splitting: false,
    dts: false,
    clean: false,
    noExternal: [
      "@arcships/office-runtime",
      "@xmldom/xmldom",
      "@arcships/duke-sheets-wasm",
      "fflate",
    ],
    esbuildPlugins: [rewriteWasmFallbackUrlPlugin],
  },
])
