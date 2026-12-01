<script setup lang="ts">
import { onMounted, ref } from "vue";
import { FileSystem, type FileSystemItem, type FileSystemView } from "@arcships/vue-ui";

const state = new URLSearchParams(window.location.search).get("state") ?? "default";
const requested = state.replace(/^view-/, "") as FileSystemView;
const view: FileSystemView = ["icons", "list", "columns", "gallery"].includes(requested) ? requested : "icons";
const items: FileSystemItem[] = [
  { id: "contracts", name: "contracts", kind: "folder", children: [
    { id: "master-services", name: "master-services-agreement.pdf", kind: "file", mime: "application/pdf", size: 248_000 },
    { id: "vendor-terms", name: "vendor-terms.docx", kind: "file", mime: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", size: 38_000 },
  ] },
  { id: "invoices", name: "invoices", kind: "folder", children: [
    { id: "invoice-1", name: "2026-01.pdf", kind: "file", mime: "application/pdf", size: 88_000 },
    { id: "invoice-2", name: "2026-02.pdf", kind: "file", mime: "application/pdf", size: 91_000 },
    { id: "invoice-3", name: "2026-03.pdf", kind: "file", mime: "application/pdf", size: 93_000 },
  ] },
  { id: "brand-assets", name: "brand-assets.pdf", kind: "file", mime: "application/pdf", size: 1_240_000 },
  { id: "notes", name: "notes.txt", kind: "file", mime: "text/plain", size: 1_200 },
];
const schemaItems = ref<FileSystemItem[]>(state === "empty" ? [] : items);
onMounted(() => { document.documentElement.dataset.studyReady = "true"; });
</script>

<template>
  <main class="fs-study-surface" :data-study-state="state">
    <div class="fs-study-panel" data-study-stage>
      <FileSystem :items="schemaItems" title="Files" :default-view="state === 'empty' ? 'icons' : view" />
    </div>
  </main>
</template>
