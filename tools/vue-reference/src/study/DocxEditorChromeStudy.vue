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

async function applyState() {
  if (state === "find-open") editorRef.value?.toggleFind();
  if (state === "page-setup-dialog") {
    document.querySelector<HTMLElement>('[data-testid="editor-page-setup"]')?.click();
  }
  if (state === "style-preview") {
    document.querySelector<HTMLElement>(".docx-toolbar-style-picker")
      ?.dispatchEvent(new PointerEvent("pointerenter", { bubbles: true }));
  }
  if (state === "comments" || state === "tracked") {
    const testId = state === "comments" ? "editor-toggle-comments" : "editor-toggle-tracked-changes";
    document.querySelector<HTMLElement>(`[data-testid="${testId}"]`)?.click();
  }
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
          @update:editable="() => {}"
        />
      </div>
    </section>
  </main>
</template>
