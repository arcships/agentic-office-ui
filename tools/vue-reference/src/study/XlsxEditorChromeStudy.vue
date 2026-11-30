<script setup lang="ts">
/*
 * XLSX editor chrome study (issue #269, first slice): the production app bar,
 * format row and formula row, with the grid/tabs intentionally absent.
 */
import { onMounted } from "vue";
import XlsxFormulaBar from "../../../../packages/vue-xlsx/src/components/XlsxFormulaBar.vue";
import XlsxToolbar from "../../../../packages/vue-xlsx/src/components/XlsxToolbar.vue";
import XlsxEditorRibbon from "../../../../packages/vue-xlsx/src/components/XlsxEditorRibbon.vue";

import { createXlsxStudyController } from "./xlsx-controller";

const state = new URLSearchParams(window.location.search).get("state") ?? "default";
const controller = createXlsxStudyController({
  noSelection: state === "no-selection",
  emptyCell: state === "empty-cell",
  customNumberFormat: state === "number-format-custom-open",
  mergePressed: state === "merge-pressed",
  readOnly: state === "read-only",
});

const isDark = new URLSearchParams(window.location.search).get("theme") === "dark";

onMounted(() => {
  document.documentElement.dataset.studyReady = "true";
});
</script>

<template>
  <main class="xlsx-study-surface" :data-study-state="state">
    <section class="xlsx-study-stage" data-study-stage>
      <div class="xlsx-study-chrome" data-study-chrome>
        <XlsxToolbar
          :controller="controller"
          :is-dark="isDark"
          show-upload
          variant="editor"
        />
        <XlsxEditorRibbon :controller="controller" :is-dark="isDark" :read-only="state === 'read-only'" />
        <XlsxFormulaBar :controller="controller" :is-dark="isDark" :read-only="state === 'read-only'" variant="editor" />
      </div>
    </section>
  </main>
</template>
