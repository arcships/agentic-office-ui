<script setup lang="ts">
import { onMounted, onUnmounted, ref } from "vue";
import PptxViewer from "../../../../packages/vue-pptx/src/PptxViewer.vue";

const params = new URLSearchParams(window.location.search);
const state = params.get("state") ?? "default";
const theme = params.get("theme") === "dark" ? "dark" : "light";
const source = ref<File | null>(null);
let poll: ReturnType<typeof setInterval> | null = null;

onMounted(async () => {
  const response = await fetch("/fixtures/pptx-viewer.pptx");
  const buffer = await response.arrayBuffer();
  source.value = new File([buffer], "pptx-viewer.pptx", {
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
          :show-fullscreen-control="true"
          :show-notes-toggle="true"
          :show-present-toggle="true"
          :show-search="true"
          :show-view-mode="true"
          height="708px"
        />
      </div>
    </section>
  </main>
</template>
