<script setup lang="ts">
import { onMounted, onUnmounted, ref } from "vue";
import DocxEditor from "../../../../packages/vue-docx/src/components/DocxEditor.vue";

const params = new URLSearchParams(window.location.search);
const state = params.get("state") ?? "default";
const theme = params.get("theme") === "dark" ? "dark" : "light";
const doc = params.get("doc") === "review" ? "review-threads.docx" : "docx-viewer.docx";
const readOnly = state === "read-only";
const editorRef = ref<InstanceType<typeof DocxEditor> | null>(null);
const file = ref<ArrayBuffer | null>(null);
let poll: ReturnType<typeof setInterval> | null = null;

function ready(): boolean {
  const label = document.querySelector('[data-testid="docx-editor-page-current"]')?.textContent ?? "";
  return !label.includes(" of -") && !label.includes("Page 1 of -");
}

function applyState() {
  if (state === "find-open") editorRef.value?.toggleFind();
}

onMounted(async () => {
  const response = await fetch(`/fixtures/${doc}`);
  file.value = await response.arrayBuffer();
  poll = setInterval(() => {
    if (!ready()) return;
    if (poll) clearInterval(poll);
    poll = null;
    applyState();
    document.documentElement.dataset.studyReady = "true";
  }, 100);
});

onUnmounted(() => { if (poll) clearInterval(poll); });
</script>

<template>
  <main class="docx-study-surface" :data-study-state="state">
    <section class="docx-study-stage" data-study-stage>
      <div class="docx-study-editor">
        <DocxEditor
          v-if="file"
          ref="editorRef"
          :file="file"
          :editable="!readOnly"
          :can-toggle-read-only="true"
          :show-toolbar="true"
          :is-dark="theme === 'dark'"
          :show-find="state === 'find-open'"
          :show-page-setup="state === 'page-setup-dialog'"
          :show-style-preview="state === 'style-open' || state === 'style-preview'"
          @update:editable="() => {}"
        />
      </div>
    </section>
  </main>
</template>
