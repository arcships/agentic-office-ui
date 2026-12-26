import { defineConfig } from "tsup"

export default defineConfig({
  entry: {
    index: "src/index.ts",
    protocol: "src/protocol.ts",
    transports: "src/transports/index.ts",
  },
  format: ["esm"],
  platform: "browser",
  dts: true,
  clean: true,
  noExternal: [/^@arcships\/office-runtime/u, /^fflate$/u],
  external: [
    "@arcships/office-interaction",
    "@arcships/docx-core",
    "@arcships/docx-core/agent",
    "@arcships/xlsx-core",
    "@arcships/xlsx-core/agent",
    "@arcships/pptx-core",
    "@arcships/pptx-core/editor",
    "@arcships/ofd-core",
    "@arcships/ofd-core/agent",
    "@arcships/vue-pdf",
    "@arcships/vue-pdf/headless",
  ],
  skipNodeModulesBundle: true,
})
