<script setup lang="ts">
import { onMounted } from "vue";
import XlsxSheetTabs from "../../../../packages/vue-xlsx/src/components/XlsxSheetTabs.vue";
import { createTabsStudyController } from "./tabs-controller";

const params = new URLSearchParams(window.location.search);
const state = params.get("state") ?? "default";
const overflow = state === "overflow" || state === "scrolled" || state === "active-end" || state === "drag";
const hidden = state === "hidden";
const singleSheet = state === "single-sheet";
const readOnly = state === "read-only";
const showActions = state === "actions";
const activeIndex = state === "active" ? 1 : 0;
const controller = createTabsStudyController({
  count: singleSheet ? 1 : overflow ? 15 : 3,
  activeIndex,
  hidden,
  readOnly,
});
const isDark = params.get("theme") === "dark";

onMounted(() => {
  document.documentElement.dataset.studyReady = "true";
});
</script>

<template>
  <main class="xlsx-study-surface" :data-study-state="state">
    <section class="xlsx-study-stage xlsx-tabs-study-stage" data-study-stage>
      <div class="xlsx-tabs-study-chrome" data-tabs-chrome>
        <XlsxSheetTabs
          :controller="controller"
          :is-dark="isDark"
          :read-only="readOnly"
          panel-id="xlsx-grid-panel"
          :show-sheet-actions="showActions"
        />
      </div>
    </section>
  </main>
</template>
