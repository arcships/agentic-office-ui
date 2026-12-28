<script setup lang="ts">
import { computed, inject } from "vue"
import { OfficeIcon } from "@arcships/vue-ui"

const props = withDefaults(defineProps<{
  name: string
  iconStyle?: "line" | "duotone" | "layered"
  variant?: "color" | "soft" | "outline" | "line-duo" | "fill" | "solid-tint"
  size?: number | string
  strokeWidth?: number | string
  trigger?: "hover" | "parent" | "auto" | "click" | "none"
  color?: string
  active?: boolean
  title?: string
}>(), {
  iconStyle: "line",
  size: 16,
  trigger: "auto",
  active: undefined,
})

const reduceMotionRef = inject<{ value: boolean }>("refineReduceMotion", { value: false })
const globalStrokeRef = inject<{ value: number }>("refineIconStroke", { value: 1.65 })
const globalVariantRef = inject<{ value: "outline" | "line-duo" | "fill" | "solid-tint" }>("refineIconVariant", { value: "outline" })

const effectiveTrigger = computed<"auto" | "hover" | "click" | "none">(() => {
  if (reduceMotionRef.value || props.trigger === "none") return "none"
  if (props.trigger === "parent") return "hover"
  return props.trigger
})
const effectiveStroke = computed(() => props.strokeWidth ?? globalStrokeRef.value)
const effectiveVariant = computed(() => props.variant ?? (props.iconStyle === "line" ? globalVariantRef.value : undefined))
</script>

<template>
  <OfficeIcon
    :name="name"
    :icon-style="iconStyle"
    :variant="effectiveVariant"
    :size="size"
    :stroke-width="effectiveStroke"
    :trigger="effectiveTrigger"
    :color="color"
    :active="active"
    :title="title"
    class="rf-kubai-icon"
  />
</template>

<style scoped>
.rf-kubai-icon {
  display: inline-block;
  flex: 0 0 auto;
  vertical-align: middle;
}
</style>
