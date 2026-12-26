import { defineConfig } from "vite"
import vue from "@vitejs/plugin-vue"
import vueJsx from "@vitejs/plugin-vue-jsx"

export default defineConfig({
  plugins: [vue(), vueJsx()],
  build: {
    lib: {
      entry: {
        index: "src/index.ts",
        chart: "src/optional/chart.ts",
        map: "src/optional/map.ts",
        webgl: "src/optional/webgl.ts",
      },
      formats: ["es"],
      fileName: (_format, entryName) => `${entryName}.js`,
      cssFileName: "style",
    },
    rollupOptions: {
      external: [
        "vue",
        "@arcships/xlsx-core",
        "@arcships/office-interaction",
        "@arcships/vue-ui",
        "d3-geo",
        "d3-hierarchy",
        "d3-scale",
        "d3-shape",
        "regl",
        "topojson-client",
        "us-atlas",
        "world-atlas",
      ],
      output: {
        manualChunks(id) {
          const normalized = id.replace(/\\/g, "/")
          if (normalized.includes("/src/render/chart-shared.ts")) {
            return "chart-shared"
          }
          if (normalized.includes("/src/render/conditional-format.ts")) {
            return "conditional-format"
          }
          if (normalized.includes("/src/render/chart-types.ts")) {
            return undefined
          }
          if (normalized.includes("/src/render/")) {
            return "optional-renderers"
          }
          return undefined
        },
      },
    },
  },
})
