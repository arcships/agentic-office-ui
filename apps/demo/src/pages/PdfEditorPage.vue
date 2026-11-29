<template>
  <div class="page" data-testid="pdf-editor-page">
    <h2>📝 PDF Editor — 真实渲染页</h2>
    <p class="desc">与上游 <code>/docs/components/pdf-editor</code> 对齐的默认编辑外壳：工具栏、标注工具条、按宽度自适应的页面画布。</p>

    <div class="status-grid info-grid">
      <div><strong>示例：</strong><span data-testid="pdf-editor-sample">{{ selectedSample }}</span></div>
      <div><strong>状态：</strong><span data-testid="pdf-editor-state" :data-state="pageState">{{ pageState }}</span></div>
      <div><strong>页面：</strong>{{ numPages || "等待加载" }}；当前 {{ activePage }}</div>
    </div>

    <div
      class="viewer-container product-surface"
      data-route-region="editor"
      data-testid="pdf-editor-region"
    >
      <PdfEditor
        v-if="source"
        ref="editor"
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
import { ref } from "vue"
import { PdfEditor } from "@arcships/vue-pdf"
import "@fontsource-variable/geist"
import { readDemoTheme } from "../lib/demo-visual-settings"
import { readRouteCapture } from "../lib/route-capture"

const routeCapture = readRouteCapture()
const selectedSample = routeCapture.sample ?? "sample.pdf"
const viewerLocale = routeCapture.locale ?? "en"
const source = `/samples/${selectedSample}`
const isDark = readDemoTheme() === "dark"
const pageState = ref<"loading" | "ready" | "error">("loading")
const numPages = ref(0)
const activePage = ref(1)
const editor = ref<InstanceType<typeof PdfEditor> | null>(null)

function onLoadSuccess(info: { numPages: number }): void {
  numPages.value = info.numPages
  pageState.value = "ready"
}

function onLoadError(): void {
  pageState.value = "error"
}
</script>

<style scoped>
.page { padding: 24px; max-width: 1200px; margin: 0 auto; width: 100%; min-width: 0; }
h2 { margin-bottom: 4px; }
.desc { color: var(--muted-foreground); margin-bottom: 16px; font-size: 14px; }
.status-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 8px; padding: 12px; margin-bottom: 16px; border: 1px solid var(--border); border-radius: var(--radius); background: var(--muted); font-size: 13px; }
.viewer-container { border: 1px solid var(--border); border-radius: var(--radius); overflow: hidden; margin-bottom: 24px; }
[data-testid="pdf-editor-page"] .viewer-container {
  font-family: "Geist Variable", ui-sans-serif, system-ui, -apple-system, "Segoe UI", sans-serif;
  /* Match the reference docs preview card's border token (8% black / 6%
     white); the demo's oklch(0.922) border is one step darker. */
  border-color: light-dark(
    color-mix(in oklab, black 8%, transparent),
    color-mix(in oklab, white 6%, transparent)
  );
}
.viewer-container :deep(.pdf-editor-region) { height: 720px; }
</style>
