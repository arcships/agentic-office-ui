<script setup lang="ts">
import { onMounted, shallowRef } from "vue";
import XlsxSheetTabs from "../../../../packages/vue-xlsx/src/components/XlsxSheetTabs.vue";
import { useXlsxViewerController } from "../../../../packages/vue-xlsx/src/composables/useXlsxViewerController";
import { createTabsStudyController } from "./tabs-controller";

const params = new URLSearchParams(window.location.search);
const state = params.get("state") ?? "default";
const overflow = state === "overflow" || state === "scrolled" || state === "active-end" || state === "drag";
const hidden = state === "hidden";
const singleSheet = state === "single-sheet";
const readOnly = state === "read-only";
const showActions = state === "actions";
const management = ["drag", "hidden", "context-menu"].includes(state);
const realPreview = state === "preview";
const activeIndex = state === "active" ? 1 : 0;
const controller = realPreview
  ? useXlsxViewerController({
      fileName: "xlsx-tabs-preview.xlsx",
    })
  : createTabsStudyController({
      count: singleSheet ? 1 : overflow ? 15 : 3,
      activeIndex,
      hidden,
      readOnly,
    });
const previewReady = shallowRef(!realPreview);
const isDark = params.get("theme") === "dark";

onMounted(() => {
  if (!realPreview) {
    document.documentElement.dataset.studyReady = "true";
    return;
  }
  void fetch("/fixtures/xlsx-tabs-preview.xlsx")
    .then((response) => response.arrayBuffer())
    .then((buffer) => controller.loadFile(buffer, "xlsx-tabs-preview.xlsx"))
    .catch((error) => console.error(error));
  let stop: number | null = null;
  const settle = () => {
    if (controller.sourceState === "ready") {
      previewReady.value = true;
      document.documentElement.dataset.studyReady = "true";
    } else if (controller.error) {
      console.error(controller.error);
      document.documentElement.dataset.studyReady = "true";
    } else {
      return;
    }
    if (stop !== null) window.clearInterval(stop);
    stop = null;
  };
  stop = window.setInterval(settle, 50);
  settle();
  window.setTimeout(() => {
    if (stop !== null) {
      window.clearInterval(stop);
      stop = null;
    }
  }, 20_000);
});
</script>

<template>
  <main class="xlsx-study-surface" :data-study-state="state">
    <section class="xlsx-study-stage xlsx-tabs-study-stage" :class="{ 'xlsx-tabs-study-stage--preview': realPreview }" data-study-stage>
      <div class="xlsx-tabs-study-chrome" data-tabs-chrome>
        <XlsxSheetTabs
          v-if="previewReady"
          :controller="controller"
          :is-dark="isDark"
          :read-only="readOnly"
          panel-id="xlsx-grid-panel"
          :show-sheet-actions="showActions"
          :enable-sheet-management="management"
        />
      </div>
    </section>
  </main>
</template>
