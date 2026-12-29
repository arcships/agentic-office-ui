<template>
  <DemoStageShell
    title="PDF Editor"
    icon="file-pdf"
    accent="pdf"
    :file-name="displayFileName"
    file-name-test-id="pdf-editor-sample"
    page-test-id="pdf-editor-page"
    :full-viewport="false"
    stage-class="product-surface"
    bar-label="PDF editor controls"
  >
    <template #meta>
      <span class="ds-sr-only" data-testid="pdf-editor-state" :data-state="pageState">{{ pageState }}</span>
    </template>

    <template #actions>
      <span class="ds-select-wrap">
        <select
          v-model="selectedSample"
          class="ds-select pdf-sample-select"
          aria-label="选择 PDF 示例"
          @change="onSampleChange"
        >
          <option v-for="sample in sampleOptions" :key="sample.file" :value="sample.file">{{ sample.label }}</option>
        </select>
      </span>
      <label class="ds-upload">
        <OfficeIcon name="upload" :size="13" />
        <span>本地文件</span>
        <input
          type="file"
          accept=".pdf,application/pdf"
          @change="onFileChange"
        />
      </label>
    </template>

    <div
      data-route-region="editor"
      data-testid="pdf-editor-region"
      class="pdf-editor-region-wrap"
    >
      <PdfEditor
        v-if="source"
        ref="editor"
        :key="editorKey"
        :src="source"
        :file-name="displayFileName"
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
  </DemoStageShell>
</template>

<script setup lang="ts">
import { computed, onBeforeUnmount, ref, watch } from "vue"
import { useRoute } from "vue-router"
import { PdfEditor } from "@arcships/vue-pdf"
import { OfficeIcon } from "@arcships/vue-ui"
import "@fontsource-variable/geist"
import DemoStageShell from "../site/components/DemoStageShell.vue"
import { readDemoTheme } from "../lib/demo-visual-settings"
import { readRouteCapture } from "../lib/route-capture"

const DEFAULT_SAMPLES = [
  { file: "sample.pdf", label: "sample.pdf" },
  { file: "cjk-report.pdf", label: "cjk-report.pdf" },
  { file: "pdf-acroform-annotations.pdf", label: "pdf-acroform-annotations.pdf" },
  { file: "rotated-pages.pdf", label: "rotated-pages.pdf" },
]

const route = useRoute()
const routeCapture = ref(readRouteCapture())
const selectedSample = ref(routeCapture.value.sample ?? "sample.pdf")
const localObjectUrl = ref<string | null>(null)
const localFileName = ref<string | null>(null)

const sampleOptions = computed(() => {
  const current = selectedSample.value
  if (DEFAULT_SAMPLES.some((item) => item.file === current)) return DEFAULT_SAMPLES
  return [{ file: current, label: current }, ...DEFAULT_SAMPLES]
})

const viewerLocale = computed(() => routeCapture.value.locale ?? "zh-CN")
const displayFileName = computed(() => localFileName.value ?? selectedSample.value)
const source = computed(() => localObjectUrl.value ?? `/samples/${selectedSample.value}`)
const editorKey = computed(() => localObjectUrl.value ?? selectedSample.value)
const isDark = ref(readDemoTheme() === "dark")
const pageState = ref<"loading" | "ready" | "error">("loading")
const numPages = ref(0)
const activePage = ref(1)
const editor = ref<InstanceType<typeof PdfEditor> | null>(null)

function revokeLocalObjectUrl(): void {
  if (localObjectUrl.value) {
    URL.revokeObjectURL(localObjectUrl.value)
    localObjectUrl.value = null
  }
  localFileName.value = null
}

function resetLoadState(): void {
  pageState.value = "loading"
  numPages.value = 0
  activePage.value = 1
}

function onSampleChange(): void {
  revokeLocalObjectUrl()
  resetLoadState()
}

function onFileChange(event: Event): void {
  const input = event.target as HTMLInputElement
  const file = input.files?.[0]
  if (!file) return
  revokeLocalObjectUrl()
  localObjectUrl.value = URL.createObjectURL(file)
  localFileName.value = file.name
  resetLoadState()
  input.value = ""
}

watch(() => route.fullPath, () => {
  routeCapture.value = readRouteCapture()
  revokeLocalObjectUrl()
  selectedSample.value = routeCapture.value.sample ?? "sample.pdf"
  isDark.value = readDemoTheme() === "dark"
  resetLoadState()
})

onBeforeUnmount(() => {
  revokeLocalObjectUrl()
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
.pdf-sample-select { max-width: 190px; }
.pdf-editor-region-wrap { height: 720px; min-height: 0; }
.pdf-editor-region {
  font-family: "Geist Variable", ui-sans-serif, system-ui, -apple-system, "Segoe UI", sans-serif;
  height: 720px;
  min-height: 0;
}
</style>
