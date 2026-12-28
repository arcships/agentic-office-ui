<template>
  <OfficeThemeProvider :theme="isDark ? 'dark' : 'light'">
  <div class="page" data-testid="ofd-editor-page">
    <header class="demo-bar" aria-label="OFD editor controls">
      <div class="demo-bar__title">
        <h1>OFD Editor</h1>
        <span class="demo-pill" data-testid="ofd-editor-file">{{ fileName }}</span>
        <span class="demo-pill" data-testid="ofd-editor-status" :data-state="pageState">{{ statusText }}</span>
        <span class="demo-pill"><span data-testid="ofd-editor-pages">{{ pageCount }}</span> 页</span>
      </div>
      <div class="controls__row">
        <button type="button" data-testid="ofd-editor-load-demo" @click="loadDemo">加载内置示例</button>
        <label class="file-label">
          <span>选择本地 OFD</span>
          <input data-testid="ofd-editor-file-input" type="file" accept=".ofd,application/ofd,application/vnd.ofd" @change="onFileChange" />
        </label>
        <button type="button" data-testid="ofd-editor-export-pdf" :disabled="!source" @click="handleExportPdf">导出为 PDF</button>
      </div>
    </header>

    <div v-if="errorMessage" class="error" role="alert" data-testid="ofd-editor-error">
      {{ errorMessage }}
    </div>

    <section class="viewer-container product-surface" aria-label="OFD editor canvas">
      <div class="viewer-frame">
        <OfdEditor
          ref="editorRef"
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

const OfdEditor = defineAsyncComponent(() =>
  import("@arcships/vue-ofd").then((mod) => mod.OfdEditor),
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
const editorRef = ref<{ exportOfdAsPdf?: () => Uint8Array } | null>(null)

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
  const bytes = editorRef.value?.exportOfdAsPdf?.()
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
.page { display: flex; flex: 1; flex-direction: column; gap: 4px; padding: 4px 12px 10px; width: 100%; min-width: 0; min-height: 0; color: var(--foreground); }
.demo-bar { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 4px 10px; min-height: 32px; padding: 2px 10px; border: 0; border-bottom: 0.5px solid var(--border); border-radius: 0; background: transparent; }
.demo-bar__title { display: flex; flex-wrap: wrap; align-items: center; gap: 6px; min-width: 0; }
h1 { margin: 0; font-size: 12px; font-weight: 600; letter-spacing: -0.01em; color: var(--muted-foreground); }
.demo-pill { padding: 1px 7px; border-radius: 999px; background: var(--surface-subtle); border: 0.5px solid var(--border); color: var(--muted-foreground); font-size: 11px; white-space: nowrap; }
.controls__row { display: flex; flex-wrap: wrap; gap: 6px; align-items: center; }
.controls__row button, .file-label {
  display: inline-flex; align-items: center; min-height: 24px; padding: 2px 8px;
  border: 0.5px solid var(--border); border-radius: var(--radius-md);
  background: var(--background); color: var(--foreground); font-size: 11.5px; font-weight: 500; cursor: pointer;
  box-shadow: var(--shadow-sm);
}
.controls__row button:hover:not(:disabled), .file-label:hover { background: var(--accent); }
.controls__row button:disabled { opacity: 0.5; cursor: not-allowed; }
.file-label input { display: none; }
.error {
  padding: 6px 10px; border: 0.5px solid var(--destructive);
  border-radius: var(--radius-md); background: color-mix(in oklch, var(--destructive) 8%, var(--background)); color: color-mix(in oklch, var(--destructive) 78%, var(--foreground)); font-size: 12px;
}
.viewer-container { flex: 0 0 auto; display: flex; flex-direction: column; height: calc(100dvh - 88px); min-height: 640px; border: 0.5px solid var(--border); border-radius: var(--radius-lg); overflow: hidden; background: var(--background); box-shadow: var(--shadow-sm); }
.viewer-frame { flex: 1 1 auto; height: 100%; min-height: 0; overflow: hidden; }
.viewer-frame :deep(> *) { height: 100%; min-height: 0; }
</style>
