<script setup lang="ts">
import { computed } from "vue"
import OfficeIcon from "./OfficeIcon.vue"

const props = defineProps<{
  type: string
  label: string
}>()

const icon = computed<string>(() => {
  const type = props.type.replace(/^array-/, "")
  if (type === "number" || type === "integer") return "hash"
  if (type === "boolean") return "spell-check"
  if (type === "null") return "circle-x"
  if (type === "enum") return "list"
  if (type === "object") return "square-code"
  if (type === "array") return "braces"
  return "text-cursor-input"
})
</script>

<template>
  <span class="sb-type-badge" :data-type="props.type">
    <OfficeIcon :name="icon" :size="14" />
    <span class="sb-type-badge__label">{{ props.label }}</span>
  </span>
</template>
