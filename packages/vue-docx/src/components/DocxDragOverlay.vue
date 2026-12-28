<template>
  <Teleport to="body">
    <div
      v-if="visible"
      class="docx-drag-overlay"
      :data-office-theme="controller.documentTheme === 'dark' ? 'dark' : 'light'"
      data-office-app="docx"
      data-office-density="comfortable"
      :style="overlayStyle"
    >
      <!-- Import file overlay -->
      <div v-if="importMode" class="docx-drag-overlay-import">
        <div class="docx-drag-overlay-import-icon">
          <OfficeIcon name="folder-open" :size="36" />
        </div>
        <div class="docx-drag-overlay-import-text">
          {{ m.docx.dragOverlay.drop }}
        </div>
      </div>
    </div>
  </Teleport>
</template>

<script setup lang="ts">
import { computed } from "vue"
import type { DocxEditorController } from "@arcships/docx-core"
import { OfficeIcon } from "@arcships/vue-ui"
import { useDocxMessages } from "../i18n"

// ── Props ──────────────────────────────────────────────────────────
defineProps<{
  controller: DocxEditorController
}>()
const m = useDocxMessages()

// ── State (managed externally via provide/inject or parent) ─────────
const visible = computed(() => false)
const importMode = computed(() => false)

// ── Styles ─────────────────────────────────────────────────────────
const overlayStyle = computed(() => ({
  position: "fixed" as const,
  inset: "0",
  zIndex: "9998",
  pointerEvents: "none" as const,
}))
</script>

<style scoped>
.docx-drag-overlay {
  position: fixed;
  inset: 0;
  z-index: 9998;
  pointer-events: none;
}
.docx-drag-overlay-import {
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  width: 100%;
  height: 100%;
  background: var(--office-app-accent-soft);
  border: 3px dashed var(--office-app-accent);
  border-radius: var(--office-radius-xl);
}
.docx-drag-overlay-import-icon {
  display: flex;
  align-items: center;
  justify-content: center;
  color: var(--office-app-accent);
  margin-bottom: 12px;
}
.docx-drag-overlay-import-text {
  font-size: var(--office-text-base);
  font-weight: 600;
  color: var(--office-app-accent);
}
</style>
