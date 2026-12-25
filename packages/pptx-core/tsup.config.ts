import { defineConfig } from "tsup"

export default defineConfig({
  entry: {
    index: "src/index.ts",
    browser: "src/browser.ts",
    editor: "src/editor/index.ts",
  },
  format: ["esm"],
  dts: true,
  clean: true,
  noExternal: [
    /^@arcships\/office-runtime/u,
    /^@aiden0z\/pptx-renderer$/u,
  ],
  skipNodeModulesBundle: true,
})
