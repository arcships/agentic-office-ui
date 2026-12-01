<!-- Adapted from extend-hq/ui 70fe70c6f1e1eee53954c6923f3d9f583557a57e (MIT). Copyright (c) 2026 CrowdView Inc, dba Extend; portions Copyright (c) 2023 shadcn. -->
<script setup lang="ts">
import { computed, inject, reactive } from "vue"
import {
  Add01Icon,
  ChevronDownIcon,
  DragDropVerticalIcon,
} from "@hugeicons/core-free-icons"
import { formatOfficeMessage } from "@arcships/office-interaction"
import { SCHEMA_BUILDER_CONTEXT } from "./schema-builder-context"
import { useOfficeUiMessages } from "../i18n"
import { HugeIcon } from "./HugeIcon"
import SchemaBuilderEnumEditor from "./SchemaBuilderEnumEditor.vue"
import SchemaBuilderTypeMenu from "./SchemaBuilderTypeMenu.vue"
import type { SchemaBuilderField } from "../types"

defineOptions({ name: "SchemaBuilderTable" })

const props = defineProps<{
  properties: SchemaBuilderField[]
  depth?: number
  parentId?: string | null
}>()

const injected = inject(SCHEMA_BUILDER_CONTEXT)
if (!injected) throw new Error("SchemaBuilderTable must be rendered inside SchemaBuilder")
const context = injected
const m = useOfficeUiMessages()
const copy = computed(() => m.value.vueUi.schemaBuilder)
const openState = reactive<Record<string, boolean>>({})

function isOpen(field: SchemaBuilderField): boolean {
  return openState[field.id] ?? true
}

function toggle(field: SchemaBuilderField): void {
  openState[field.id] = !isOpen(field)
}

function hasNested(field: SchemaBuilderField): boolean {
  return field.type === "object"
    || field.type === "enum"
    || (field.type === "array" && (field.itemType === "object" || field.itemType === "enum"))
}

function nestedLabel(field: SchemaBuilderField): string {
  const template = field.type === "enum" || (field.type === "array" && field.itemType === "enum")
    ? copy.value.configureEnums
    : copy.value.configureSchema
  return formatOfficeMessage(template, { name: field.name || copy.value.propertyKey })
}

function nestedProperties(field: SchemaBuilderField): SchemaBuilderField[] {
  return field.properties ?? []
}

function enumValues(field: SchemaBuilderField) {
  return field.enumValues ?? []
}

function itemEnumValues(field: SchemaBuilderField) {
  return field.itemEnumValues ?? []
}

function onDescription(field: SchemaBuilderField, event: Event): void {
  context.updateField(field.id, {
    description: (event.target as HTMLInputElement).value,
  })
}

function onKey(field: SchemaBuilderField, event: Event): void {
  context.updateField(field.id, {
    name: (event.target as HTMLInputElement).value,
  })
}

function onType(field: SchemaBuilderField, patch: Partial<SchemaBuilderField>): void {
  context.updateField(field.id, patch)
}

function dragLabel(field: SchemaBuilderField): string {
  return formatOfficeMessage(copy.value.dragField, {
    name: field.name || copy.value.propertyKey,
  })
}
</script>

<template>
  <div class="sb-table" :data-schema-builder-container="props.parentId ?? 'schema-root'">
    <table class="sb-table__element">
      <thead>
        <tr class="sb-table__head">
          <th class="sb-table__key-head">{{ copy.propertyKey }}</th>
          <th class="sb-table__type-head">{{ copy.type }}</th>
          <th class="sb-table__description-head">{{ copy.description }}</th>
        </tr>
      </thead>
      <tbody
        v-for="field in props.properties"
        :key="field.id"
        class="sb-property"
        :class="{
          'is-dragging': context.draggingId() === field.id,
          'is-drop-target': context.dropTargetId() === field.id,
          'has-nested': hasNested(field),
        }"
        :data-schema-builder-property-id="field.id"
        :data-schema-builder-property-row-id="field.id"
        :data-field-id="field.id"
        :data-field-type="field.type"
        data-slot="schema-builder-field"
      >
        <tr class="sb-property__row">
          <td class="sb-property__key-cell">
            <button
              v-if="!context.readOnly()"
              type="button"
              class="sb-drag-handle"
              :aria-label="dragLabel(field)"
              :aria-pressed="context.draggingId() === field.id"
              :data-testid="`schema-drag-${field.id}`"
              @pointerdown="context.beginPointerDrag(field.id, $event)"
              @keydown="context.onDragKeydown(field.id, $event)"
            >
              <HugeIcon :icon="DragDropVerticalIcon" :size="14" />
            </button>
            <input
              class="sb-inline-input sb-inline-input--key"
              :value="field.name"
              :readonly="context.readOnly()"
              :placeholder="props.depth ? copy.nestedKeyPlaceholder : copy.propertyKeyPlaceholder"
              :aria-label="copy.fieldName"
              spellcheck="false"
              @input="onKey(field, $event)"
            >
          </td>
          <td class="sb-property__type-cell">
            <SchemaBuilderTypeMenu
              :field="field"
              :read-only="context.readOnly()"
              @change="onType(field, $event)"
            />
          </td>
          <td class="sb-property__description-cell">
            <input
              class="sb-inline-input"
              :value="field.description ?? ''"
              :readonly="context.readOnly()"
              :placeholder="copy.fieldDescriptionPlaceholder"
              :aria-label="copy.fieldDescription"
              @input="onDescription(field, $event)"
            >
            <span
              v-if="context.issuesFor(field.id).length"
              class="sb-row-issue"
              role="alert"
            >{{ context.issuesFor(field.id).map((issue) => issue.code).join(", ") }}</span>
          </td>
        </tr>
        <tr v-if="hasNested(field)" class="sb-nested">
          <td colspan="3" class="sb-nested__cell">
            <div class="sb-collapsible">
              <div class="sb-collapsible__header">
                <button type="button" class="sb-collapsible__trigger" @click="toggle(field)">
                  <HugeIcon
                    :icon="ChevronDownIcon"
                    :size="14"
                    :class="{ 'is-collapsed': !isOpen(field) }"
                  />
                  <span>{{ nestedLabel(field) }}</span>
                </button>
                <div v-if="field.type === 'array'" class="sb-array-item-type">
                  <SchemaBuilderTypeMenu
                    :field="field"
                    :read-only="context.readOnly()"
                    item
                    @change="onType(field, $event)"
                  />
                </div>
              </div>
              <div v-if="isOpen(field)" class="sb-collapsible__panel">
                <SchemaBuilderEnumEditor
                  v-if="field.type === 'enum'"
                  :values="enumValues(field)"
                  :read-only="context.readOnly()"
                  @change="(values) => context.updateField(field.id, { enumValues: values })"
                />
                <SchemaBuilderEnumEditor
                  v-else-if="field.type === 'array' && field.itemType === 'enum'"
                  :values="itemEnumValues(field)"
                  :read-only="context.readOnly()"
                  item
                  @change="(values) => context.updateField(field.id, { itemEnumValues: values })"
                />
                <SchemaBuilderTable
                  v-else
                  :properties="nestedProperties(field)"
                  :depth="(props.depth ?? 0) + 1"
                  :parent-id="field.id"
                />
              </div>
            </div>
          </td>
        </tr>
      </tbody>
      <tbody>
        <tr>
          <td colspan="3" class="sb-add-cell">
            <button
              v-if="!context.readOnly()"
              type="button"
              class="sb-add-row"
              @click="context.addProperty(props.parentId ?? null)"
            >
              <HugeIcon :icon="Add01Icon" :size="16" />
              {{ copy.addProperty }}
            </button>
          </td>
        </tr>
      </tbody>
    </table>
  </div>
</template>
