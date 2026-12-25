import { defineConfig } from "vite"
import vue from "@vitejs/plugin-vue"

export default defineConfig({
  plugins: [vue()],
  build: {
    lib: {
      entry: "src/index.ts",
      formats: ["es"],
      fileName: () => "index.js",
      cssFileName: "style",
    },
    rollupOptions: {
      external: [
        "vue",
        "@arcships/pptx-core",
        "@arcships/pptx-core/browser",
        "@arcships/pptx-core/editor",
        "@arcships/office-interaction",
        "@arcships/vue-ui",
      ],
    },
  },
})
