<script setup lang="ts">
import { computed } from "vue"
import { Add01Icon, DragDropVerticalIcon } from "@hugeicons/core-free-icons"
import { formatOfficeMessage } from "@arcships/office-interaction"
import { useOfficeUiMessages } from "../i18n"
import { HugeIcon } from "./HugeIcon"
import type { SchemaBuilderEnumValue } from "../types"

const props = defineProps<{
  values: SchemaBuilderEnumValue[]
  readOnly?: boolean
  item?: boolean
}>()

const emit = defineEmits<{
  change: [values: SchemaBuilderEnumValue[]]
}>()

const m = useOfficeUiMessages()
const copy = computed(() => m.value.vueUi.schemaBuilder)

function update(id: string, patch: Partial<SchemaBuilderEnumValue>): void {
  emit(
    "change",
    props.values.map((value) => (value.id === id ? { ...value, ...patch } : value)),
  )
}

function addValue(): void {
  if (props.readOnly) return
  emit("change", [
    ...props.values,
    { id: `enum-${Date.now()}-${props.values.length}`, value: "", description: "" },
  ])
}

function moveValue(id: string, delta: -1 | 1): void {
  if (props.readOnly) return
  const index = props.values.findIndex((value) => value.id === id)
  const target = index + delta
  if (index < 0 || target < 0 || target >= props.values.length) return
  const next = [...props.values]
  const [moved] = next.splice(index, 1)
  if (!moved) return
  next.splice(target, 0, moved)
  emit("change", next)
}

function valueDragLabel(value: SchemaBuilderEnumValue): string {
  return formatOfficeMessage(copy.value.dragField, {
    name: value.value || copy.value.value,
  })
}
</script>

<template>
  <div class="sb-enum-editor">
    <div class="sb-enum-row sb-enum-row--header">
      <span>{{ copy.value }}</span>
      <span>{{ copy.description }}</span>
    </div>
    <div v-for="(value, index) in props.values" :key="value.id" class="sb-enum-row">
      <div class="sb-enum-cell">
        <button
          v-if="!props.readOnly"
          type="button"
          class="sb-enum-drag"
          :aria-label="valueDragLabel(value)"
          @keydown.up.prevent="moveValue(value.id, -1)"
          @keydown.down.prevent="moveValue(value.id, 1)"
        >
          <HugeIcon :icon="DragDropVerticalIcon" :size="14" />
        </button>
        <input
          class="sb-inline-input sb-inline-input--value"
          :value="value.value"
          :readonly="props.readOnly"
          :placeholder="formatOfficeMessage(copy.enumValuePlaceholder, { index: index + 1 })"
          @input="update(value.id, { value: ($event.target as HTMLInputElement).value })"
        >
      </div>
      <div class="sb-enum-cell sb-enum-cell--description">
        <input
          class="sb-inline-input"
          :value="value.description"
          :readonly="props.readOnly"
          :placeholder="copy.fieldDescriptionPlaceholder"
          @input="update(value.id, { description: ($event.target as HTMLInputElement).value })"
        >
      </div>
    </div>
    <button v-if="!props.readOnly" type="button" class="sb-add-row" @click="addValue">
      <HugeIcon :icon="Add01Icon" :size="16" />
      {{ copy.addEnumValue }}
    </button>
  </div>
</template>
