<template>
  <div class="home">
    <h1>Agentic Office UI</h1>
    <p class="subtitle">在 Vue 3 中预览 Office 文件，把人的选择变成 Agent 可定位的引用。</p>

    <div class="grid">
      <div class="card" v-for="item in navItems" :key="item.path">
        <router-link :to="item.path" class="card-link">
          <h2>{{ item.title }}</h2>
          <p>{{ item.desc }}</p>
          <span class="card-status" :class="item.statusClass">{{ item.status }}</span>
        </router-link>
      </div>
    </div>

    <details class="api-map" @toggle="onApiMapToggle">
      <summary>开发状态与接口对照</summary>
      <table v-if="showApiMap">
        <thead>
          <tr><th>React API</th><th>Vue API</th><th>Status</th></tr>
        </thead>
        <tbody>
          <tr v-for="row in apiMap" :key="row.react">
            <td><code>{{ row.react }}</code></td>
            <td><code>{{ row.vue }}</code></td>
            <td :class="row.status"><span class="api-badge" :class="row.status">{{ row.status }}</span></td>
          </tr>
        </tbody>
      </table>
    </details>
  </div>
</template>

<script setup lang="ts">
import { ref } from "vue"

const showApiMap = ref(false)

function onApiMapToggle(event: Event) {
  showApiMap.value = (event.currentTarget as HTMLDetailsElement).open
}

const navItems = [
  { path: "/agent-workspace", title: "Agent Workspace", desc: "Unified DOCX/XLSX/PPTX/PDF/OFD studio with 50+ formats, live L1 Agent tools, proposal diffs, and byte-preserving round-trips", status: "Ready", statusClass: "ready" },
  { path: "/docx-surface", title: "DOCX Surface", desc: "最小分页文档面：宿主持有工具栏、选择模式与确认后的引用。", status: "Ready", statusClass: "ready" },
  { path: "/docx-viewer", title: "DOCX Viewer", desc: "View Word and OpenDocument text files with pagination and thumbnails", status: "Ready", statusClass: "ready" },
  { path: "/docx-editor", title: "DOCX Editor", desc: "Edit DOCX text, formatting, tables and positioned images with undo and redo", status: "Ready", statusClass: "ready" },
  { path: "/docx-parity", title: "DOCX Parity", desc: "Compare DocxViewer and read-only DocxEditor side by side using the same DocModel", status: "Ready", statusClass: "ready" },
  { path: "/xlsx-surface", title: "XLSX Surface", desc: "最小工作表网格：选择单元格、范围、行列、图表或区域。", status: "Ready", statusClass: "ready" },
  { path: "/xlsx-viewer", title: "XLSX Viewer", desc: "View and edit workbooks with formulas, formatting, search, charts, tables and sheet tabs", status: "Ready", statusClass: "ready" },
  { path: "/xlsx-editor", title: "XLSX Editor", desc: "Full spreadsheet editor with formulas, ribbon actions, charts, tables and round-trip export", status: "Ready", statusClass: "ready" },
  { path: "/csv-viewer", title: "CSV Viewer", desc: "Parse CSV/TSV with BOM and UTF-16 support, search cells, zoom, upload and download", status: "Ready", statusClass: "ready" },
  { path: "/pptx-surface", title: "PPTX Surface", desc: "纵向或单页舞台：选择幻灯片文字、可见对象、组合或区域。", status: "Ready", statusClass: "ready" },
  { path: "/pptx-viewer", title: "PPTX Viewer", desc: "View PPTX with browse/present modes, playback and search", status: "Ready", statusClass: "ready" },
  { path: "/pptx-editor", title: "PPTX Editor", desc: "Edit slides, shapes, tables, layout scripts and switch seamlessly to Present mode", status: "Ready", statusClass: "ready" },
  { path: "/pptx-headless", title: "PPTX 最小组合", desc: "组合文档、播放和舞台三个公开接口", status: "Ready", statusClass: "ready" },
  { path: "/pdf-surface", title: "PDF Surface", desc: "连续 PDF 页面：用字符几何选择文字，或引用页面与区域。", status: "Ready", statusClass: "ready" },
  { path: "/pdf-viewer", title: "PDF Viewer", desc: "View PDF with zoom, search, and thumbnails", status: "Ready", statusClass: "ready" },
  { path: "/pdf-editor", title: "PDF Editor", desc: "Annotate, highlight, add free text, redact and save PDF documents", status: "Ready", statusClass: "ready" },
  { path: "/ofd-viewer", title: "OFD Viewer", desc: "View GB/T 33190-2016 OFD documents, inspect seals and custom tags, and export to PDF", status: "Ready", statusClass: "ready" },
  { path: "/ofd-editor", title: "OFD Editor", desc: "Annotate, redact, edit unsigned OFD text, save incrementally, and export to PDF", status: "Ready", statusClass: "ready" },
  { path: "/components", title: "Components", desc: "Signature, FileUpload, BoundingBox, LayoutBlocks, DocumentSplits", status: "Ready", statusClass: "ready" },
  { path: "/file-components", title: "File components", desc: "Extend-aligned FileUpload and FileThumbnail story with light/dark, drag, loading, error and file-list states", status: "Ready", statusClass: "ready" },
  { path: "/file-system", title: "File system", desc: "Finder-style four-view browser with nested folders, preview host, search and sort", status: "Ready", statusClass: "ready" },
  { path: "/schema-builder", title: "Schema builder", desc: "Interactive JSON Schema extraction editor with live validation and dark mode", status: "Ready", statusClass: "ready" },
  { path: "/primitives", title: "Primitives", desc: "Reka-based Office UI primitives: menus, dialogs, sheets, popovers, tabs and toasts", status: "Ready", statusClass: "ready" },
  { path: "/chrome", title: "Chrome", desc: "Shared viewer toolbars, sidebars, find bars, status bars and spreadsheet chrome", status: "Ready", statusClass: "ready" },
  { path: "/runtime-limits", title: "Runtime Limits", desc: "Configure public DOCX/XLSX resource limits and inspect structured errors", status: "Ready", statusClass: "ready" },
  { path: "/runtime-worker", title: "Worker Lifecycle", desc: "Verify public XLSX Worker timeout, cancellation, termination, and recovery", status: "Ready", statusClass: "ready" },
  { path: "/runtime-isolation", title: "Runtime Isolation", desc: "Verify two independent DOCX Runtime instances with separate WASM URLs and limits", status: "Ready", statusClass: "ready" },
]

const apiMap = [
  { react: "useDocxEditor(options)", vue: "useDocxEditor(options)", status: "scoped" },
  { react: "useDocxComments(editor)", vue: "useDocxComments(editor)", status: "implemented" },
  { react: "useDocxTrackChanges(editor)", vue: "useDocxTrackChanges(editor)", status: "implemented" },
  { react: "useDocxDocumentTheme(editor)", vue: "useDocxDocumentTheme(editor)", status: "implemented" },
  { react: "useDocxPageLayout(editor)", vue: "useDocxPageLayout(editor)", status: "implemented" },
  { react: "useDocxPagination(editor)", vue: "useDocxPagination(editor)", status: "implemented" },
  { react: "useDocxParagraphStyles(editor)", vue: "useDocxParagraphStyles(editor)", status: "implemented" },
  { react: "useDocxLineSpacing(editor)", vue: "useDocxLineSpacing(editor)", status: "implemented" },
  { react: "useDocxBorders(editor)", vue: "useDocxBorders(editor)", status: "implemented" },
  { react: "useDocxViewerThumbnails(editor)", vue: "useDocxViewerThumbnails(editor)", status: "implemented" },
  { react: "useDocxModel(file)", vue: "useDocxModel(file)", status: "implemented" },
  { react: "DocxEditorViewer", vue: "DocxEditorViewer", status: "compatible" },
  { react: "ReactDocxViewer", vue: "DocxViewer", status: "implemented" },
  { react: "XlsxViewer", vue: "XlsxViewer", status: "implemented" },
  { react: "XlsxViewerProvider", vue: "XlsxViewerProvider", status: "implemented" },
  { react: "useXlsxViewer()", vue: "useXlsxViewer()", status: "implemented" },
  { react: "useXlsxViewerController()", vue: "useXlsxViewerController()", status: "implemented" },
]
</script>

<style scoped>
.home { padding: 28px 24px 40px; max-width: 1240px; margin: 0 auto; width: 100%; min-width: 0; }
h1 { font-size: 24px; font-weight: 650; letter-spacing: -0.02em; margin-bottom: 6px; }
.subtitle { color: var(--muted-foreground); font-size: 14px; margin-bottom: 24px; line-height: 1.5; }
.grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(268px, 1fr)); gap: 12px; margin-bottom: 32px; }
.card {
  border: 0.5px solid var(--border); border-radius: var(--radius-lg);
  background: var(--card); box-shadow: var(--shadow-sm);
  overflow: hidden; transition: box-shadow 150ms ease, border-color 150ms ease, background-color 150ms ease;
}
.card:hover { box-shadow: var(--shadow-md); background: var(--surface-subtle); }
.card-link { display: flex; flex-direction: column; height: 100%; padding: 14px 16px; text-decoration: none; color: inherit; }
.card h2 { margin: 0 0 4px; font-size: 14px; font-weight: 650; letter-spacing: -0.01em; }
.card p { flex: 1; font-size: 12px; line-height: 1.45; color: var(--muted-foreground); }
.card-status, .api-badge {
  display: inline-flex; align-items: center; align-self: flex-start;
  margin-top: 10px; font-size: 11px; font-weight: 600;
  padding: 2px 8px; border-radius: 999px;
  border: 0.5px solid var(--border); background: var(--muted); color: var(--muted-foreground);
}
.api-badge { margin-top: 0; }
.card-status.ready, .api-badge.implemented, .api-badge.compatible { background: #dcfce7; color: #166534; border-color: #bbf7d0; }
.card-status.scoped, .api-badge.scoped { background: #fef3c7; color: #92400e; border-color: #fde68a; }
:global(:root[data-theme="dark"] .home .card-status.ready),
:global(:root[data-theme="dark"] .home .api-badge.implemented),
:global(:root[data-theme="dark"] .home .api-badge.compatible) { background: #14532d; color: #bbf7d0; border-color: #166534; }
:global(:root[data-theme="dark"] .home .card-status.scoped),
:global(:root[data-theme="dark"] .home .api-badge.scoped) { background: #78350f; color: #fde68a; border-color: #92400e; }
.api-map { margin-top: 16px; border: 0.5px solid var(--border); border-radius: var(--radius-lg); padding: 10px 14px; background: var(--surface-subtle); }
.api-map summary { cursor: pointer; font-size: 13px; font-weight: 600; color: var(--foreground); }
.api-map table { margin-top: 10px; width: 100%; border-collapse: collapse; font-size: 12px; }
th, td { padding: 7px 12px; text-align: left; border-bottom: 0.5px solid var(--border); }
th { background: var(--muted); font-weight: 600; color: var(--muted-foreground); }
code { background: var(--muted); padding: 1px 5px; border-radius: var(--radius-sm); font-size: 11px; }
</style>
