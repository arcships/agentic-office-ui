<script setup lang="ts">
import { onMounted, onUnmounted, ref } from "vue";
import PdfEditor from "../../../../packages/vue-pdf/src/components/PdfEditor.vue";

const params = new URLSearchParams(window.location.search);
const state = params.get("state") ?? "default";
const theme = params.get("theme") === "dark" ? "dark" : "light";
const ready = ref(false);
let poll: ReturnType<typeof setInterval> | null = null;

onMounted(() => {
  poll = setInterval(() => {
    const editor = document.querySelector('[data-testid="pdf-editor"]');
    if (!editor || editor.getAttribute("data-state") !== "ready") return;
    if (poll) clearInterval(poll);
    poll = null;
    ready.value = true;
    document.documentElement.dataset.studyReady = "true";
  }, 100);
});
onUnmounted(() => { if (poll) clearInterval(poll); });
</script>

<template>
  <main class="pdf-study-surface" :data-study-state="state">
    <section class="pdf-study-stage" data-study-stage>
      <div class="pdf-study-editor">
        <PdfEditor
          src="/samples/sample.pdf"
          file-name="sample.pdf"
          default-zoom="fit-width"
          default-mode="annotate"
          annotation-author="Extend"
          :is-dark="theme === 'dark'"
          class="pdf-editor-region"
        />
      </div>
    </section>
  </main>
</template>
