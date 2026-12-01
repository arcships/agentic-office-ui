<script setup lang="ts">
import { defineComponent, h, onBeforeUnmount, ref, watch } from "vue"
import { PdfViewer } from "@arcships/vue-pdf"
import { DocxViewer } from "@arcships/vue-docx"
import { PptxViewer } from "@arcships/vue-pptx"
import { useXlsxViewerController, XlsxViewer, type XlsxUrlPolicy } from "@arcships/vue-xlsx"
import type { XlsxViewerController } from "@arcships/xlsx-core"
import type { FileSystemItem } from "@arcships/vue-ui"

const props = defineProps<{
  item: FileSystemItem
  url: string | null
}>()

const buffer = ref<ArrayBuffer | null>(null)
const error = ref<string | null>(null)
const extension = props.item.name.split(".").pop()?.toLowerCase() ?? ""

const urlPolicy: XlsxUrlPolicy = {
  allowedProtocols: ["http:", "https:", "blob:", "data:"],
  allowedOrigins: [],
  baseUrl: typeof window === "undefined" ? undefined : window.location.href,
  allowHttpOnLocalhost: true,
}

const XlsxPreview = defineComponent({
  props: {
    src: { type: String, required: true },
    fileName: { type: String, required: true },
  },
  setup(xlsxProps) {
    const controller: XlsxViewerController = useXlsxViewerController({
      src: xlsxProps.src,
      fileName: xlsxProps.fileName,
      readOnly: true,
      useWorker: false,
      urlPolicy,
    })
    return () => h(XlsxViewer, {
      controller,
      readOnly: true,
      rounded: false,
      chromeVariant: "viewer",
      showDefaultToolbar: false,
      showRibbon: false,
      showFormulaBar: false,
      showStatusBar: false,
      showUpload: false,
      showDownload: false,
    })
  },
})

async function loadBuffer(url: string): Promise<void> {
  buffer.value = null
  error.value = null
  try {
    const response = await fetch(url)
    if (!response.ok) throw new Error(`HTTP ${response.status}`)
    buffer.value = await response.arrayBuffer()
  } catch (cause) {
    error.value = cause instanceof Error ? cause.message : String(cause)
  }
}

watch(
  () => props.url,
  (url) => {
    if (url && (extension === "docx" || extension === "pptx")) void loadBuffer(url)
  },
  { immediate: true },
)

onBeforeUnmount(() => { buffer.value = null })
</script>

<template>
  <div class="fs-preview-host" data-testid="file-system-preview">
    <PdfViewer
      v-if="extension === 'pdf' && props.url"
      :src="props.url"
      :file-name="props.item.name"
      :show-toolbar="false"
      :show-download="false"
      :show-rotate-controls="false"
      :show-print="false"
    />
    <DocxViewer
      v-else-if="extension === 'docx' && buffer"
      :file="buffer"
      :file-name="props.item.name"
      :show-toolbar="false"
      :show-upload="false"
      :show-download="false"
    />
    <PptxViewer
      v-else-if="extension === 'pptx' && buffer"
      :source="buffer"
      :file-name="props.item.name"
      :show-toolbar="false"
      :show-upload="false"
      :show-download="false"
      :show-sidebar="false"
      :default-thumbnail-sidebar-open="false"
    />
    <XlsxPreview
      v-else-if="extension === 'xlsx' && props.url"
      :src="props.url"
      :file-name="props.item.name"
    />
    <img v-else-if="props.url && props.item.mime?.startsWith('image/')" :src="props.url" :alt="props.item.name">
    <p v-else-if="error" class="fs-preview-host__state">{{ error }}</p>
    <p v-else class="fs-preview-host__state">{{ props.item.name }}</p>
  </div>
</template>

<style scoped>
.fs-preview-host {
  inline-size: 100%;
  block-size: 100%;
  min-block-size: 0;
  overflow: hidden;
}
.fs-preview-host > :deep(*) {
  block-size: 100%;
}
.fs-preview-host img {
  max-inline-size: 100%;
  max-block-size: 100%;
  object-fit: contain;
}
.fs-preview-host__state {
  margin: 0;
  color: var(--office-muted-foreground);
  font-size: 13px;
}
</style>
