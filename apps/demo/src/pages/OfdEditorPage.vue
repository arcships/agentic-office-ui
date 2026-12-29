<template>
  <OfficeThemeProvider :theme="isDark ? 'dark' : 'light'">
    <DemoStageShell
      title="OFD Editor"
      icon="stamp"
      accent="ofd"
      :file-name="fileName"
      file-name-test-id="ofd-editor-file"
      page-test-id="ofd-editor-page"
      stage-class="product-surface"
      bar-label="OFD editor controls"
    >
      <template #meta>
        <span class="ds-sr-only" data-testid="ofd-editor-status" :data-state="pageState">{{ statusText }}</span>
        <span class="ds-sr-only" data-testid="ofd-editor-pages">{{ pageCount }}</span>
      </template>

      <template #actions>
        <button type="button" class="ds-btn" data-testid="ofd-editor-load-demo" @click="loadDemo">
          <OfficeIcon name="stamp" :size="13" />
          <span>示例</span>
        </button>
        <label class="ds-upload">
          <OfficeIcon name="upload" :size="13" />
          <span>本地文件</span>
          <input data-testid="ofd-editor-file-input" type="file" accept=".ofd,application/ofd,application/vnd.ofd" @change="onFileChange" />
        </label>
        <button type="button" class="ds-btn" data-testid="ofd-editor-export-pdf" :disabled="!source" @click="handleExportPdf">
          <OfficeIcon name="download" :size="13" />
          <span>导出 PDF</span>
        </button>
      </template>

      <template #alert>
        <div v-if="errorMessage" class="ds-error" role="alert" data-testid="ofd-editor-error">
          {{ errorMessage }}
        </div>
      </template>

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
    </DemoStageShell>
  </OfficeThemeProvider>
</template>

<script setup lang="ts">
import { defineAsyncComponent, ref, shallowRef, watch } from "vue"
import { useRoute } from "vue-router"
import { OfficeIcon, OfficeThemeProvider } from "@arcships/vue-ui"
import DemoStageShell from "../site/components/DemoStageShell.vue"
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
.viewer-frame { flex: 1 1 auto; height: 100%; min-height: 0; overflow: hidden; }
.viewer-frame :deep(> *) { height: 100%; min-height: 0; }
</style>
