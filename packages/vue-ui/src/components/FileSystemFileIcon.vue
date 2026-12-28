<script setup lang="ts">
import { computed } from "vue"
import { fileSystemExtension } from "../file-system"
import OfficeIcon from "./OfficeIcon.vue"

const props = defineProps<{ name: string; compact?: boolean }>()
const extension = computed(() => fileSystemExtension(props.name).toUpperCase())
</script>

<template>
  <span class="fs-file-icon" aria-hidden="true">
    <OfficeIcon name="file" :size="18" />
    <span v-if="extension && !props.compact" class="fs-file-icon__ext">{{ extension }}</span>
  </span>
</template>

<style scoped>
.fs-file-icon {
  display: inline-flex;
  inline-size: 46px;
  block-size: 59px;
  flex: none;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  gap: 4px;
  overflow: hidden;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-xs);
  background: var(--office-panel-surface);
  color: var(--office-muted-foreground);
  box-shadow: var(--office-shadow-card);
}
.fs-file-icon svg {
  inline-size: 16px;
  block-size: 20px;
  flex: none;
}
.fs-file-icon__ext {
  color: var(--office-muted-foreground);
  font-size: var(--office-text-micro);
  font-weight: 600;
  letter-spacing: 0.04em;
  line-height: 1;
  text-transform: uppercase;
}
</style>
