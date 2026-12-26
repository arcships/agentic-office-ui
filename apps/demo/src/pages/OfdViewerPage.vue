<template>
  <OfficeThemeProvider :theme="isDark ? 'dark' : 'light'">
  <div class="page" data-testid="ofd-viewer-page">
    <h1>OFD Viewer</h1>
    <p class="desc">GB/T 33190-2016 OFD 版式文档阅读器：支持分页渲染、签章结构检查、自定义标引与导出 PDF。</p>

    <section class="controls control-panel" aria-label="OFD source controls">
      <h2>打开文档</h2>
      <div class="controls__row">
        <button type="button" data-testid="ofd-viewer-load-demo" @click="loadDemo">加载内置示例</button>
        <label class="file-label">
          <span>选择本地 OFD</span>
          <input data-testid="ofd-viewer-file-input" type="file" accept=".ofd,application/ofd,application/vnd.ofd" @change="onFileChange" />
        </label>
        <button type="button" data-testid="ofd-viewer-export-pdf" :disabled="!source" @click="handleExportPdf">导出为 PDF</button>
      </div>
    </section>

    <div class="status-grid info-grid">
      <div><strong>文件：</strong><span data-testid="ofd-viewer-file">{{ fileName }}</span></div>
      <div><strong>状态：</strong><span data-testid="ofd-viewer-status" :data-state="pageState">{{ statusText }}</span></div>
      <div><strong>页数：</strong><span data-testid="ofd-viewer-pages">{{ pageCount }}</span></div>
    </div>

    <div v-if="errorMessage" class="error" role="alert" data-testid="ofd-viewer-error">
      {{ errorMessage }}
    </div>

    <section class="viewer-container product-surface" aria-label="OFD viewer canvas">
      <h2>页面预览</h2>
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
.page { padding: 24px; max-width: 1200px; margin: 0 auto; width: 100%; min-width: 0; color: var(--foreground); }
h1 { margin: 0 0 6px; font-size: 24px; font-weight: 650; }
h2 { margin: 0 0 8px; font-size: 14px; font-weight: 600; color: var(--foreground); }
.desc { color: var(--muted-foreground); margin: 0 0 16px; font-size: 14px; }
.controls { padding: 12px; border: 1px solid var(--border); border-radius: var(--radius); background: var(--muted); margin-bottom: 12px; }
.controls__row { display: flex; flex-wrap: wrap; gap: 10px; align-items: center; }
.controls button, .file-label {
  display: inline-flex; align-items: center; min-height: 36px; padding: 6px 12px;
  border: 1px solid var(--border); border-radius: var(--radius);
  background: var(--background); color: var(--foreground); font-size: 13px; cursor: pointer;
}
.controls button:disabled { opacity: 0.55; cursor: not-allowed; }
.file-label input { display: none; }
.status-grid {
  display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 8px;
  padding: 12px; margin-bottom: 14px; border: 1px solid var(--border);
  border-radius: var(--radius); background: var(--muted); font-size: 13px; color: var(--foreground);
}
.error {
  margin-bottom: 12px; padding: 10px 12px; border: 1px solid #dc2626;
  border-radius: var(--radius); background: #fef2f2; color: #991b1b; font-size: 13px;
}
:global(:root[data-theme="dark"]) .error { background: #450a0a; color: #fecaca; border-color: #f87171; }
.viewer-container { border: 1px solid var(--border); border-radius: var(--radius); padding: 12px; background: var(--background); }
.viewer-frame { height: 680px; border: 1px solid var(--border); border-radius: var(--radius); overflow: hidden; }
</style>
