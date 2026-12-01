<script setup lang="ts">
import { onMounted, onUnmounted, ref } from "vue";
import PptxViewer from "../../../../packages/vue-pptx/src/PptxViewer.vue";

const params = new URLSearchParams(window.location.search);
const state = params.get("state") ?? "default";
const theme = params.get("theme") === "dark" ? "dark" : "light";
const doc = params.get("doc") ?? "pptx-viewer.pptx";
const source = ref<File | null>(null);
let poll: ReturnType<typeof setInterval> | null = null;

onMounted(async () => {
  const response = await fetch(`/fixtures/${doc}`);
  const buffer = await response.arrayBuffer();
  source.value = new File([buffer], doc, {
    type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  });
  poll = setInterval(() => {
    const viewer = document.querySelector('[data-testid="pptx-viewer"]');
    if (!viewer || viewer.getAttribute("data-state") !== "ready") return;
    if (poll) clearInterval(poll);
    poll = null;
    document.documentElement.dataset.studyReady = "true";
  }, 100);
});

onUnmounted(() => { if (poll) clearInterval(poll); });
</script>

<template>
  <main class="pptx-study-surface" :data-study-state="state">
    <section class="pptx-study-stage" data-study-stage>
      <div class="pptx-study-viewer">
        <PptxViewer
          v-if="source"
          :source="source"
          :is-dark="theme === 'dark'"
          :autoplay="false"
          :default-sidebar-open="false"
          :show-download="true"
          :show-upload="true"
          :show-fullscreen-control="false"
          :show-notes-toggle="state === 'notes'"
          :show-present-toggle="state === 'present'"
          :show-search="false"
          :show-view-mode="state === 'sorter'"
          height="708px"
        />
      </div>
    </section>
  </main>
</template>
