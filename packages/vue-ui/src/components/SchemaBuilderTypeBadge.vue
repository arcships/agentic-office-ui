<script setup lang="ts">
import { computed } from "vue"
import {
  CancelCircleIcon,
  InputNumericIcon,
  InputTextIcon,
  LeftToRightListBulletIcon,
  SecondBracketIcon,
  SourceCodeSquareIcon,
  TextCheckIcon,
} from "@hugeicons/core-free-icons"
import { HugeIcon } from "./HugeIcon"

const props = defineProps<{
  type: string
  label: string
}>()

const icon = computed(() => {
  const type = props.type.replace(/^array-/, "")
  if (type === "number" || type === "integer") return InputNumericIcon
  if (type === "boolean") return TextCheckIcon
  if (type === "null") return CancelCircleIcon
  if (type === "enum") return LeftToRightListBulletIcon
  if (type === "object") return SourceCodeSquareIcon
  if (type === "array") return SecondBracketIcon
  return InputTextIcon
})
</script>

<template>
  <span class="sb-type-badge" :data-type="props.type">
    <HugeIcon :icon="icon" :size="14" />
    <span class="sb-type-badge__label">{{ props.label }}</span>
  </span>
</template>
