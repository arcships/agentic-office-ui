<template>
  <OfficeThemeProvider :theme="isDark ? 'dark' : 'light'">
  <div class="page" data-testid="ofd-viewer-page">
    <header class="demo-bar" aria-label="OFD source controls">
      <div class="demo-bar__title">
        <h1>OFD Viewer</h1>
        <span class="demo-pill" data-testid="ofd-viewer-file">{{ fileName }}</span>
        <span class="demo-pill" data-testid="ofd-viewer-status" :data-state="pageState">{{ statusText }}</span>
        <span class="demo-pill"><span data-testid="ofd-viewer-pages">{{ pageCount }}</span> 页</span>
      </div>
      <div class="controls__row">
        <button type="button" data-testid="ofd-viewer-load-demo" @click="loadDemo">加载内置示例</button>
        <label class="file-label">
          <span>选择本地 OFD</span>
          <input data-testid="ofd-viewer-file-input" type="file" accept=".ofd,application/ofd,application/vnd.ofd" @change="onFileChange" />
        </label>
        <button type="button" data-testid="ofd-viewer-export-pdf" :disabled="!source" @click="handleExportPdf">导出为 PDF</button>
      </div>
    </header>

    <div v-if="errorMessage" class="error" role="alert" data-testid="ofd-viewer-error">
      {{ errorMessage }}
    </div>

    <section class="viewer-container product-surface" aria-label="OFD viewer canvas">
      <div class="viewer-frame">
        <OfdViewer
          ref="viewerRef"
          :source="source"
          :file-name="fileName"
          :locale="locale"
          @loaded="onLoaded"
          @error="onError"
        />
      </div>
    </section>
  </div>
  </OfficeThemeProvider>
</template>

<script setup lang="ts">
import { defineAsyncComponent, ref, shallowRef, watch } from "vue"
import { useRoute } from "vue-router"
import { OfficeThemeProvider } from "@arcships/vue-ui"
import { createDemoOfdSampleBytes } from "../lib/demo-ofd-sample"
import { readDemoTheme } from "../lib/demo-visual-settings"
import { readRouteCapture } from "../lib/route-capture"

const OfdViewer = defineAsyncComponent(() =>
  import("@arcships/vue-ofd").then((mod) => mod.OfdViewer),
)

const route = useRoute()
const isDark = ref(readDemoTheme() === "dark")
watch(() => route.fullPath, () => {
  isDark.value = readDemoTheme() === "dark"
})

const routeCapture = readRouteCapture()
const locale = routeCapture.locale ?? "zh-CN"
const source = shallowRef<Uint8Array | null>(createDemoOfdSampleBytes())
const fileName = ref("demo-sample.ofd")
const pageState = ref<"idle" | "ready" | "error">("idle")
const statusText = ref("准备就绪")
const pageCount = ref(0)
const errorMessage = ref("")
const viewerRef = ref<{ exportOfdAsPdf?: () => Uint8Array } | null>(null)

function loadDemo(): void {
  errorMessage.value = ""
  fileName.value = "demo-sample.ofd"
  source.value = createDemoOfdSampleBytes()
  statusText.value = "已加载内置示例"
}

async function onFileChange(event: Event): Promise<void> {
  const file = (event.target as HTMLInputElement).files?.[0]
  if (!file) return
  try {
    errorMessage.value = ""
    const bytes = new Uint8Array(await file.arrayBuffer())
    fileName.value = file.name
    source.value = bytes
    statusText.value = `已加载 ${file.name}（${bytes.byteLength} 字节）`
  } catch (err) {
    errorMessage.value = err instanceof Error ? err.message : String(err)
    pageState.value = "error"
  }
}

function onLoaded(doc: { pages: readonly unknown[] }): void {
  pageCount.value = doc.pages.length
  pageState.value = "ready"
  errorMessage.value = ""
  statusText.value = `已就绪（${doc.pages.length} 页）`
}

function onError(err: Error): void {
  errorMessage.value = err.message
  pageState.value = "error"
  statusText.value = "加载失败"
}

function handleExportPdf(): void {
  const bytes = viewerRef.value?.exportOfdAsPdf?.()
  if (!bytes || bytes.byteLength === 0) return
  const copy = new Uint8Array(bytes.byteLength)
  copy.set(bytes)
  const blob = new Blob([copy.buffer], { type: "application/pdf" })
  const url = URL.createObjectURL(blob)
  const a = document.createElement("a")
  a.href = url
  a.download = fileName.value.replace(/\.ofd$/iu, "") + ".pdf"
  a.click()
  URL.revokeObjectURL(url)
  statusText.value = `已导出 PDF（${bytes.byteLength} 字节）`
}
</script>

<style scoped>
.page { display: flex; flex: 1; flex-direction: column; gap: 8px; padding: 10px 14px 12px; width: 100%; min-width: 0; min-height: 0; color: var(--foreground); }
.demo-bar { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 8px 12px; padding: 6px 10px; border: 1px solid var(--border); border-radius: var(--radius); background: var(--muted); }
.demo-bar__title { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; min-width: 0; }
h1 { margin: 0; font-size: 14px; font-weight: 650; }
.demo-pill { padding: 2px 8px; border-radius: 999px; background: var(--background); border: 1px solid var(--border); color: var(--muted-foreground); font-size: 12px; white-space: nowrap; }
.controls__row { display: flex; flex-wrap: wrap; gap: 6px; align-items: center; }
.controls__row button, .file-label {
  display: inline-flex; align-items: center; min-height: 30px; padding: 4px 10px;
  border: 1px solid var(--border); border-radius: var(--radius);
  background: var(--background); color: var(--foreground); font-size: 12px; cursor: pointer;
}
.controls__row button:disabled { opacity: 0.55; cursor: not-allowed; }
.file-label input { display: none; }
.error {
  padding: 8px 12px; border: 1px solid #dc2626;
  border-radius: var(--radius); background: #fef2f2; color: #991b1b; font-size: 13px;
}
:global(:root[data-theme="dark"]) .error { background: #450a0a; color: #fecaca; border-color: #f87171; }
.viewer-container { flex: 1; display: flex; flex-direction: column; min-height: 0; border: 1px solid var(--border); border-radius: var(--radius); overflow: hidden; background: var(--background); }
.viewer-frame { flex: 1; height: calc(100vh - 128px); min-height: 620px; overflow: hidden; }
</style>
