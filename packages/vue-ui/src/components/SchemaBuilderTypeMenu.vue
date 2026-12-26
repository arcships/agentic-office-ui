<script setup lang="ts">
import { computed, ref } from "vue"
import { ChevronRightIcon } from "@hugeicons/core-free-icons"
import {
  SCHEMA_BUILDER_ARRAY_ITEM_TYPES,
  SCHEMA_BUILDER_FIELD_TYPES,
} from "../schema-builder"
import { useOfficeUiMessages } from "../i18n"
import { HugeIcon } from "./HugeIcon"
import OfficePopover from "./ui/OfficePopover.vue"
import SchemaBuilderTypeBadge from "./SchemaBuilderTypeBadge.vue"
import type {
  SchemaBuilderArrayItemType,
  SchemaBuilderField,
  SchemaBuilderFieldType,
} from "../types"

const props = defineProps<{
  field: SchemaBuilderField
  readOnly?: boolean
  item?: boolean
}>()

const emit = defineEmits<{
  change: [patch: Partial<SchemaBuilderField>]
}>()

const m = useOfficeUiMessages()
const copy = computed(() => m.value.vueUi.schemaBuilder)
const open = ref(false)
const nestedItemTypes: SchemaBuilderArrayItemType[] = ["object", "enum"]
const scalarItemTypes = SCHEMA_BUILDER_ARRAY_ITEM_TYPES.filter(
  (value) => value !== "object" && value !== "enum",
)

const fieldType = computed<SchemaBuilderFieldType>(() => props.field.type)
const itemType = computed<SchemaBuilderArrayItemType>(
  () => props.field.itemType ?? "string",
)
const badgeType = computed(() =>
  props.item || props.field.type === "array"
    ? `array-${itemType.value}`
    : props.field.type,
)
const badgeLabel = computed(() => {
  if (props.item || props.field.type === "array") {
    return `Array<${copy.value.types[itemType.value].toLowerCase()}>`
  }
  return copy.value.types[props.field.type]
})

function selectType(type: SchemaBuilderFieldType): void {
  open.value = false
  if (type === "array") {
    emit("change", {
      type,
      itemType: props.field.itemType ?? "string",
      properties: props.field.properties ?? [],
    })
    return
  }
  if (type === "enum") {
    emit("change", {
      type,
      enumValues: props.field.enumValues?.length
        ? props.field.enumValues
        : [{ id: `enum-${Date.now()}`, value: "", description: "" }],
    })
    return
  }
  if (type === "object") {
    emit("change", {
      type,
      properties: props.field.properties?.length
        ? props.field.properties
        : [],
    })
    return
  }
  emit("change", { type })
}

function selectItemType(type: SchemaBuilderArrayItemType): void {
  open.value = false
  emit("change", {
    type: "array",
    itemType: type,
    properties: type === "object" ? props.field.properties ?? [] : undefined,
    itemEnumValues:
      type === "enum"
        ? props.field.itemEnumValues?.length
          ? props.field.itemEnumValues
          : [{ id: `enum-${Date.now()}`, value: "", description: "" }]
        : undefined,
  })
}
</script>

<template>
  <OfficePopover
    v-model:open="open"
    :align="props.item ? 'end' : 'start'"
    :side-offset="4"
    content-class="sb-type-popover"
  >
    <template #trigger>
      <button
        type="button"
        class="sb-type-trigger"
        :class="{ 'sb-type-trigger--item': props.item }"
        :disabled="props.readOnly"
        :aria-label="`${badgeLabel}, ${props.item ? copy.arrayItemType : copy.fieldType}`"
        :data-testid="props.item ? 'schema-type-item-trigger' : 'schema-type-trigger'"
      >
        <SchemaBuilderTypeBadge :type="badgeType" :label="badgeLabel" />
      </button>
    </template>
    <div class="sb-type-menu">
      <div class="sb-type-menu__label">
        {{ props.item ? copy.nested : copy.jsonTypes }}
      </div>
      <template v-if="props.item">
        <button
          v-for="type in nestedItemTypes"
          :key="type"
          type="button"
          class="sb-type-menu__item"
          @click="selectItemType(type)"
        >
          <SchemaBuilderTypeBadge :type="`array-${type}`" :label="`Array<${copy.types[type].toLowerCase()}>`" />
        </button>
        <div class="sb-type-menu__separator" />
        <div class="sb-type-menu__label">{{ copy.scalars }}</div>
        <button
          v-for="type in scalarItemTypes"
          :key="type"
          type="button"
          class="sb-type-menu__item"
          @click="selectItemType(type)"
        >
          <SchemaBuilderTypeBadge :type="`array-${type}`" :label="`Array<${copy.types[type].toLowerCase()}>`" />
        </button>
      </template>
      <template v-else>
        <button
          v-for="type in SCHEMA_BUILDER_FIELD_TYPES.filter((value) => value !== 'array')"
          :key="type"
          type="button"
          class="sb-type-menu__item"
          @click="selectType(type)"
        >
          <SchemaBuilderTypeBadge :type="type" :label="copy.types[type]" />
        </button>
        <button type="button" class="sb-type-menu__item" @click="selectType('array')">
          <SchemaBuilderTypeBadge type="array" :label="copy.types.array" />
          <HugeIcon
            :icon="ChevronRightIcon"
            :size="14"
            class="sb-type-menu__chevron"
            aria-hidden="true"
          />
        </button>
      </template>
    </div>
  </OfficePopover>
</template>
