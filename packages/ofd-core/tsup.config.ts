import { defineConfig } from "tsup"

export default defineConfig({
  entry: {
    index: "src/index.ts",
    core: "src/core.ts",
    agent: "src/agent/index.ts",
  },
  format: ["esm"],
  dts: true,
  clean: true,
  skipNodeModulesBundle: true,
})
