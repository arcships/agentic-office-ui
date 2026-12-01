<script setup lang="ts">
import { computed } from "vue"
import { fileSystemExtension } from "../file-system"

const props = defineProps<{ name: string; compact?: boolean }>()
const extension = computed(() => fileSystemExtension(props.name).toUpperCase())
</script>

<template>
  <span class="fs-file-icon" aria-hidden="true">
    <svg viewBox="0 0 64 80" focusable="false">
      <path d="M8 2h32l16 16v60H8z" fill="#d4d4d4" />
      <path d="M40 2v16h16" fill="#a8a8a8" />
    </svg>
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
  border: 1px solid rgb(0 0 0 / 0.06);
  border-radius: 4px;
  background: #fff;
  color: #a3a3a3;
  box-shadow: var(--office-shadow-xs);
}
.fs-file-icon svg {
  inline-size: 16px;
  block-size: 20px;
  flex: none;
}
.fs-file-icon__ext {
  color: #737373;
  font-size: 9px;
  font-weight: 600;
  letter-spacing: 0.04em;
  line-height: 1;
  text-transform: uppercase;
}
</style>
