<template>
  <div class="page" data-testid="pdf-editor-page">
    <header class="demo-bar">
      <div class="demo-bar__title">
        <h1>PDF Editor</h1>
        <span class="demo-pill" data-testid="pdf-editor-sample">{{ selectedSample }}</span>
        <span class="demo-pill" data-testid="pdf-editor-state" :data-state="pageState">{{ pageState }}</span>
        <span class="demo-pill">{{ numPages || "…" }} · #{{ activePage }}</span>
      </div>
    </header>

    <div
      class="viewer-container product-surface"
      data-route-region="editor"
      data-testid="pdf-editor-region"
    >
      <PdfEditor
        v-if="source"
        ref="editor"
        :key="selectedSample"
        :src="source"
        :file-name="selectedSample"
        default-zoom="fit-width"
        default-mode="annotate"
        annotation-author="Extend"
        :locale="viewerLocale"
        :is-dark="isDark"
        class="pdf-editor-region"
        @document-load-success="onLoadSuccess"
        @document-load-error="onLoadError"
        @active-page-change="activePage = $event"
      />
    </div>
  </div>
</template>

<script setup lang="ts">
import { computed, ref, watch } from "vue"
import { useRoute } from "vue-router"
import { PdfEditor } from "@arcships/vue-pdf"
import "@fontsource-variable/geist"
import { readDemoTheme } from "../lib/demo-visual-settings"
import { readRouteCapture } from "../lib/route-capture"

const route = useRoute()
const routeCapture = ref(readRouteCapture())
const selectedSample = computed(() => routeCapture.value.sample ?? "sample.pdf")
const viewerLocale = computed(() => routeCapture.value.locale ?? "zh-CN")
const source = computed(() => `/samples/${selectedSample.value}`)
const isDark = ref(readDemoTheme() === "dark")
const pageState = ref<"loading" | "ready" | "error">("loading")
const numPages = ref(0)
const activePage = ref(1)
const editor = ref<InstanceType<typeof PdfEditor> | null>(null)

watch(() => route.fullPath, () => {
  routeCapture.value = readRouteCapture()
  isDark.value = readDemoTheme() === "dark"
  pageState.value = "loading"
  numPages.value = 0
  activePage.value = 1
})

function onLoadSuccess(info: { numPages: number }): void {
  numPages.value = info.numPages
  pageState.value = "ready"
}

function onLoadError(): void {
  pageState.value = "error"
}
</script>

<style scoped>
.page { display: flex; flex: 1; flex-direction: column; gap: 4px; padding: 4px 12px 10px; width: 100%; min-width: 0; }
.demo-bar { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 4px 10px; min-height: 32px; padding: 2px 10px; border: 0; border-bottom: 0.5px solid var(--border); border-radius: 0; background: transparent; }
.demo-bar__title { display: flex; flex-wrap: wrap; align-items: center; gap: 6px; }
h1 { margin: 0; font-size: 12px; font-weight: 600; letter-spacing: -0.01em; color: var(--muted-foreground); }
.demo-pill { padding: 1px 7px; border-radius: 999px; background: var(--surface-subtle); border: 0.5px solid var(--border); color: var(--muted-foreground); font-size: 11px; }
.viewer-container { border: 0.5px solid var(--border); border-radius: var(--radius-lg); box-shadow: var(--shadow-sm); overflow: hidden; flex: 0 0 auto; }
[data-testid="pdf-editor-page"] .viewer-container {
  font-family: "Geist Variable", ui-sans-serif, system-ui, -apple-system, "Segoe UI", sans-serif;
  border-color: light-dark(
    color-mix(in oklab, black 8%, transparent),
    color-mix(in oklab, white 10%, transparent)
  );
}
.viewer-container :deep(.pdf-editor-region) { height: 720px; }
</style>
