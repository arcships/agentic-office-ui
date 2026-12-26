<script setup lang="ts">
import { computed, defineComponent, h, onBeforeUnmount, ref, watch } from "vue"
import { PdfViewer, type PdfSource, type PdfUrlPolicy } from "@arcships/vue-pdf"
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
const extension = computed(() => props.item.name.split(".").pop()?.toLowerCase() ?? "")

const isBrowser = typeof window !== "undefined"
const sameOrigin = isBrowser ? window.location.origin : undefined
const allowedProtocols = isBrowser
  ? [window.location.protocol, "https:", "blob:", "data:"]
  : ["https:", "blob:", "data:"]

const xlsxUrlPolicy: XlsxUrlPolicy = {
  allowedProtocols,
  allowedOrigins: sameOrigin ? [sameOrigin] : [],
  baseUrl: isBrowser ? window.location.href : undefined,
  allowRelativeUrl: true,
  allowHttpOnLocalhost: true,
}

const pdfUrlPolicy: PdfUrlPolicy = {
  allowedProtocols,
  allowedOrigins: sameOrigin ? [sameOrigin] : [],
  baseUrl: isBrowser ? window.location.href : undefined,
  allowRelativeUrl: true,
  allowHttpOnLocalhost: true,
}

const pdfSource = computed<PdfSource | undefined>(() =>
  props.url ? { kind: "url", url: props.url } : undefined,
)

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
      urlPolicy: xlsxUrlPolicy,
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
  [() => props.url, extension],
  ([url, ext]) => {
    if (url && (ext === "docx" || ext === "pptx")) {
      void loadBuffer(url)
    } else {
      buffer.value = null
      error.value = null
    }
  },
  { immediate: true },
)

onBeforeUnmount(() => { buffer.value = null })
</script>

<template>
  <div class="fs-preview-host product-surface" data-testid="file-system-preview">
    <PdfViewer
      v-if="extension === 'pdf' && pdfSource"
      :source="pdfSource"
      :url-policy="pdfUrlPolicy"
      :file-name="props.item.name"
      :show-toolbar="false"
      :show-download="false"
      :show-rotate-controls="false"
      :show-print="false"
      default-zoom="fit-width"
    />
    <DocxViewer
      v-else-if="extension === 'docx' && buffer"
      :file="buffer"
      :file-name="props.item.name"
      :show-toolbar="false"
      :show-upload="false"
      :show-download="false"
      default-fit-mode="width"
    />
    <PptxViewer
      v-else-if="extension === 'pptx' && buffer"
      class="fs-preview-host__pptx"
      :source="buffer"
      :file-name="props.item.name"
      height="100%"
      :show-toolbar="false"
      :show-upload="false"
      :show-download="false"
      :show-sidebar="false"
      :default-thumbnail-sidebar-open="false"
      :default-sidebar-open="false"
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
  min-inline-size: 0;
  overflow: hidden;
  display: flex;
  flex-direction: column;
}
.fs-preview-host > :deep(*) {
  block-size: 100%;
  inline-size: 100%;
  min-block-size: 0;
  min-inline-size: 0;
}
.fs-preview-host__pptx :deep(.pptx-viewer__stage-wrap) {
  container-type: size;
  display: grid;
  overflow: hidden;
  padding: 16px;
  place-items: center;
}
.fs-preview-host__pptx :deep(.pptx-viewer__stage) {
  inline-size: min(100%, calc(100cqh * var(--pptx-slide-ratio, 1.7778)));
  max-block-size: 100%;
  max-inline-size: 100%;
  margin-inline: 0;
  height: auto;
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
