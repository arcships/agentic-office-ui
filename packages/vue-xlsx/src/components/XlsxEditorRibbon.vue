<template>
  <XlsxRibbon
    :controller="controller"
    :is-dark="isDark"
    :read-only="readOnly"
    variant="editor"
    chrome-variant="editor"
    :show-read-only-toggle="false"
    @pivot="emit('pivot', $event)"
    @authoring="(kind, options) => emit('authoring', kind, options)"
    @start-formula-edit="(cell, initialValue) => emit('startFormulaEdit', cell, initialValue)"
    @toggle-theme="emit('toggleTheme')"
    @upload="emit('upload')"
  />
</template>

<script setup lang="ts">
import type { XlsxCellAddress, XlsxViewerController } from "@arcships/xlsx-core";
import type { XlsxAuthoringDialogKind, XlsxAuthoringDialogOptions } from "./authoring-dialog";
import XlsxRibbon from "./XlsxRibbon.vue";

withDefaults(defineProps<{
  controller: XlsxViewerController;
  isDark?: boolean;
  readOnly?: boolean;
}>(), {
  isDark: false,
  readOnly: undefined,
});

const emit = defineEmits<{
  pivot: [action: "insert" | "fields"];
  authoring: [kind: XlsxAuthoringDialogKind, options?: XlsxAuthoringDialogOptions];
  startFormulaEdit: [cell: XlsxCellAddress, initialValue: string];
  toggleTheme: [];
  upload: [];
}>();
</script>
