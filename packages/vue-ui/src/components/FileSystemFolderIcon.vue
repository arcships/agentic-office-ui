<script setup lang="ts">
import OfficeIcon from "./OfficeIcon.vue"
</script>

<template>
  <span class="fs-folder-badge" aria-hidden="true">
    <OfficeIcon name="folder" icon-style="duotone" :size="48" class="fs-folder-icon" />
  </span>
</template>

<style scoped>
.fs-folder-badge {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  color: var(--office-app-accent);
}
.fs-folder-icon {
  inline-size: 100%;
  block-size: 100%;
  color: var(--office-app-accent);
}
</style>
