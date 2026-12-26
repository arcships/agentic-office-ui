<!-- Adapted from extend-hq/ui 70fe70c6f1e1eee53954c6923f3d9f583557a57e (MIT). Copyright (c) 2026 CrowdView Inc, dba Extend; portions Copyright (c) 2023 shadcn. -->
<script setup lang="ts">
import { computed, nextTick, provide, ref, watch } from "vue"
import {
  SourceCodeSquareIcon,
  TableIcon,
} from "@hugeicons/core-free-icons"
import { SCHEMA_BUILDER_CONTEXT, type SchemaBuilderRowContext } from "./schema-builder-context"
import SchemaBuilderTable from "./SchemaBuilderTable.vue"
import SchemaJsonView from "./SchemaJsonView.vue"
import { HugeIcon } from "./HugeIcon"
import { useOfficeTheme } from "../composables/office-theme"
import { useOfficeUiMessages } from "../i18n"
import {
  createSchemaBuilderField,
  findSchemaBuilderField,
  nextSchemaBuilderFieldName,
  serializeSchemaBuilderSchema,
  validateSchemaBuilderSchema,
  type SchemaBuilderIssue,
  type SerializedSchema,
} from "../schema-builder"
import type {
  SchemaBuilderEnumValue,
  SchemaBuilderField,
  SchemaBuilderFieldType,
  SchemaBuilderProps,
  SchemaBuilderSchema,
} from "../types"

const props = withDefaults(defineProps<SchemaBuilderProps>(), {
  title: undefined,
  description: undefined,
  readOnly: false,
  loading: false,
  error: undefined,
  emptyMessage: undefined,
  className: "",
})

const emit = defineEmits<{
  "update:schema": [schema: SchemaBuilderSchema]
  "schema-change": [schema: SchemaBuilderSchema]
  "validation-change": [issues: SchemaBuilderIssue[]]
  export: [schema: SerializedSchema]
}>()

const m = useOfficeUiMessages()
const copy = computed(() => m.value.vueUi.schemaBuilder)
const rootRef = ref<HTMLElement | null>(null)
const activeTab = ref<"form" | "json">("form")
const fieldCounter = ref(0)
const dragging = ref<string | null>(null)
const dropTarget = ref<string | null>(null)
const keyboardSnapshot = ref<SchemaBuilderSchema | null>(null)
const pointer = ref({ x: 0, y: 0 })

const draft = ref<SchemaBuilderSchema>(props.schema)
watch(
  () => props.schema,
  (next) => {
    if (next !== draft.value) draft.value = next
  },
)

const schema = computed(() => draft.value)
const fields = computed(() => schema.value.properties ?? [])
const issues = computed(() => validateSchemaBuilderSchema(schema.value))
const issuesByField = computed(() => {
  const map = new Map<string, SchemaBuilderIssue[]>()
  for (const issue of issues.value) {
    const list = map.get(issue.fieldId) ?? []
    list.push(issue)
    map.set(issue.fieldId, list)
  }
  return map
})
const officeTheme = useOfficeTheme()
const documentTheme = computed<"light" | "dark">(() => {
  if (officeTheme.isDark.value) return "dark"
  const scoped = rootRef.value?.closest?.("[data-office-theme]")
  if (scoped?.getAttribute("data-office-theme") === "dark") return "dark"
  if (typeof document === "undefined") return "light"
  return document.documentElement.classList.contains("dark")
    || document.documentElement.dataset.officeTheme === "dark"
    ? "dark"
    : "light"
})
const jsonText = computed(() =>
  JSON.stringify(serializeSchemaBuilderSchema(schema.value), null, 2),
)
const activeDragField = computed(() =>
  dragging.value ? findSchemaBuilderField(schema.value, dragging.value)?.field ?? null : null,
)
const showContent = computed(() => !props.error && !props.loading)

function cloneSchema(value: SchemaBuilderSchema): SchemaBuilderSchema {
  return JSON.parse(JSON.stringify(value)) as SchemaBuilderSchema
}

function commit(next: SchemaBuilderSchema): void {
  draft.value = next
  emit("update:schema", next)
  emit("schema-change", next)
}

function typeLabel(type: SchemaBuilderFieldType): string {
  return copy.value.types[type]
}

function typeLabelForArray(field: SchemaBuilderField): string {
  return `Array<${copy.value.types[field.itemType ?? "string"]}>`
}

function nextFieldId(next: SchemaBuilderSchema): string {
  for (;;) {
    fieldCounter.value += 1
    const candidate = `schema-field-${fieldCounter.value}`
    if (!findSchemaBuilderField(next, candidate)) return candidate
  }
}

function focusFieldName(fieldId: string): void {
  void nextTick(() => {
    const row = rootRef.value?.querySelector<HTMLElement>(
      `[data-schema-builder-property-id="${fieldId}"]`,
    )
    row?.querySelector<HTMLInputElement>(".sb-inline-input--key")?.focus()
  })
}

function addProperty(parentId: string | null): void {
  if (props.readOnly) return
  const next = cloneSchema(schema.value)
  let siblings = next.properties
  if (parentId) {
    const parent = findSchemaBuilderField(next, parentId)?.field
    if (!parent) return
    parent.properties = parent.properties ?? []
    siblings = parent.properties
  }
  const field = createSchemaBuilderField(nextFieldId(next), "string")
  field.name = nextSchemaBuilderFieldName(siblings)
  siblings.push(field)
  commit(next)
  focusFieldName(field.id)
}

function updateField(fieldId: string, patch: Partial<SchemaBuilderField>): void {
  if (props.readOnly) return
  const next = cloneSchema(schema.value)
  const location = findSchemaBuilderField(next, fieldId)
  if (!location) return
  Object.assign(location.field, patch)
  commit(next)
}

function removeField(fieldId: string): void {
  if (props.readOnly) return
  const next = cloneSchema(schema.value)
  const location = findSchemaBuilderField(next, fieldId)
  if (!location) return
  const index = location.siblings.findIndex((field) => field.id === fieldId)
  if (index < 0) return
  location.siblings.splice(index, 1)
  commit(next)
}

function moveFieldInSchema(
  base: SchemaBuilderSchema,
  fieldId: string,
  delta: -1 | 1,
): SchemaBuilderSchema | null {
  const next = cloneSchema(base)
  const location = findSchemaBuilderField(next, fieldId)
  if (!location) return null
  const index = location.siblings.findIndex((field) => field.id === fieldId)
  const target = index + delta
  if (index < 0 || target < 0 || target >= location.siblings.length) return null
  const [moved] = location.siblings.splice(index, 1)
  if (!moved) return null
  location.siblings.splice(target, 0, moved)
  return next
}

function moveField(fieldId: string, delta: -1 | 1): void {
  if (props.readOnly) return
  const next = moveFieldInSchema(schema.value, fieldId, delta)
  if (next) commit(next)
}

function isDescendant(ancestorId: string, candidateId: string): boolean {
  const ancestor = findSchemaBuilderField(schema.value, ancestorId)?.field
  if (!ancestor) return false
  return Boolean(findSchemaBuilderField({ properties: [ancestor] }, candidateId))
}

function commitDrop(activeId: string, targetId: string): void {
  if (activeId === targetId || isDescendant(activeId, targetId)) return
  const base = cloneSchema(schema.value)
  const activeLocation = findSchemaBuilderField(base, activeId)
  const targetLocation = findSchemaBuilderField(base, targetId)
  if (!activeLocation || !targetLocation) return
  const activeIndex = activeLocation.siblings.findIndex((field) => field.id === activeId)
  const targetIndex = targetLocation.siblings.findIndex((field) => field.id === targetId)
  if (activeIndex < 0 || targetIndex < 0) return
  const [moved] = activeLocation.siblings.splice(activeIndex, 1)
  if (!moved) return
  targetLocation.siblings.splice(targetIndex, 0, moved)
  commit(base)
}

function findRowAtPoint(x: number, y: number): string | null {
  if (typeof document === "undefined") return null
  const element = document.elementFromPoint(x, y)
    ?.closest<HTMLElement>("[data-schema-builder-property-id]")
  return element?.getAttribute("data-schema-builder-property-id") ?? null
}

function stopPointerDrag(): void {
  if (typeof window === "undefined") return
  window.removeEventListener("pointermove", onPointerMove)
  window.removeEventListener("pointerup", onPointerUp)
  window.removeEventListener("pointercancel", onPointerUp)
}

function onPointerMove(event: PointerEvent): void {
  pointer.value = { x: event.clientX, y: event.clientY }
  const target = findRowAtPoint(event.clientX, event.clientY)
  dropTarget.value = target && target !== dragging.value ? target : null
}

function onPointerUp(): void {
  if (dragging.value && dropTarget.value) {
    commitDrop(dragging.value, dropTarget.value)
  }
  dragging.value = null
  dropTarget.value = null
  stopPointerDrag()
}

function beginPointerDrag(fieldId: string, event: PointerEvent): void {
  if (props.readOnly || event.button !== 0) return
  event.preventDefault()
  pointer.value = { x: event.clientX, y: event.clientY }
  dragging.value = fieldId
  dropTarget.value = null
  if (typeof window !== "undefined") {
    window.addEventListener("pointermove", onPointerMove)
    window.addEventListener("pointerup", onPointerUp)
    window.addEventListener("pointercancel", onPointerUp)
  }
}

function onDragKeydown(fieldId: string, event: KeyboardEvent): void {
  if (props.readOnly) return
  if (event.key === " " || event.key === "Enter") {
    event.preventDefault()
    if (dragging.value) {
      commit(schema.value)
      dragging.value = null
      dropTarget.value = null
      keyboardSnapshot.value = null
    } else {
      keyboardSnapshot.value = cloneSchema(schema.value)
      dragging.value = fieldId
      dropTarget.value = null
    }
    return
  }
  if (!dragging.value) return
  if (event.key === "ArrowUp" || event.key === "ArrowDown") {
    event.preventDefault()
    const next = moveFieldInSchema(
      schema.value,
      dragging.value,
      event.key === "ArrowUp" ? -1 : 1,
    )
    if (next) draft.value = next
  } else if (event.key === "Escape") {
    event.preventDefault()
    if (keyboardSnapshot.value) draft.value = keyboardSnapshot.value
    keyboardSnapshot.value = null
    dragging.value = null
    dropTarget.value = null
  }
}

function reorderEnumValues(
  fieldId: string,
  item: boolean,
  values: SchemaBuilderEnumValue[],
): void {
  updateField(
    fieldId,
    item ? { itemEnumValues: values } : { enumValues: values },
  )
}

const rowContext: SchemaBuilderRowContext = {
  readOnly: () => props.readOnly,
  issuesFor: (fieldId: string) => issuesByField.value.get(fieldId) ?? [],
  updateField,
  removeField,
  moveField,
  addProperty,
  typeLabel,
  typeLabelForArray,
  draggingId: () => dragging.value,
  dropTargetId: () => dropTarget.value,
  beginPointerDrag,
  onDragKeydown,
  reorderEnumValues,
}

provide(SCHEMA_BUILDER_CONTEXT, rowContext)

watch(
  issues,
  (next) => emit("validation-change", next),
  { immediate: true },
)

function exportJson(): void {
  emit("export", serializeSchemaBuilderSchema(schema.value))
}

defineExpose({
  toJSONSchema: (): SerializedSchema => serializeSchemaBuilderSchema(schema.value),
  issues: (): SchemaBuilderIssue[] => issues.value,
  exportJson,
})
</script>

<template>
  <section
    ref="rootRef"
    :class="['schema-builder', 'office-ui', props.className]"
    :data-read-only="props.readOnly ? 'true' : undefined"
    data-slot="schema-builder"
  >
    <header v-if="props.title || props.description" class="sb-host-header">
      <h2 v-if="props.title" class="sb-host-header__title">{{ props.title }}</h2>
      <p v-if="props.description" class="sb-host-header__description">{{ props.description }}</p>
    </header>
    <div class="sb-tabbar">
      <div class="sb-tabs" role="tablist">
        <button
          type="button"
          role="tab"
          class="sb-tab"
          :aria-selected="activeTab === 'form'"
          data-testid="schema-tab-form"
          @click="activeTab = 'form'"
        >
          <HugeIcon :icon="TableIcon" :size="16" />
          {{ copy.formTab }}
        </button>
        <button
          type="button"
          role="tab"
          class="sb-tab"
          :aria-selected="activeTab === 'json'"
          data-testid="schema-tab-json"
          @click="activeTab = 'json'"
        >
          <HugeIcon :icon="SourceCodeSquareIcon" :size="16" />
          {{ copy.jsonTab }}
        </button>
      </div>
    </div>

    <div v-if="props.error" class="sb-state sb-state--error" role="alert" data-slot="schema-builder-error">
      {{ props.error }}
    </div>
    <div v-else-if="props.loading" class="sb-state" role="status" data-slot="schema-builder-loading">
      {{ copy.loading }}
    </div>
    <div v-else-if="showContent" class="sb-content">
      <div v-show="activeTab === 'form'" class="sb-form" role="tabpanel">
        <div class="sb-form__inner">
          <SchemaBuilderTable :properties="fields" :depth="0" :parent-id="null" />
          <ul v-if="issues.length" class="sb-issues" role="alert" data-slot="schema-builder-issues">
            <li
              v-for="issue in issues"
              :key="`${issue.fieldId}-${issue.code}`"
              :data-issue-code="issue.code"
              :data-issue-path="issue.path"
            >{{ issue.path }} — {{ issue.code }}</li>
          </ul>
        </div>
      </div>
      <div v-show="activeTab === 'json'" class="sb-json" role="tabpanel" data-slot="schema-builder-json-panel">
        <SchemaJsonView
          v-if="activeTab === 'json'"
          :code="jsonText"
          :theme="documentTheme"
        />
      </div>
    </div>

    <div
      v-if="dragging && activeDragField"
      class="sb-drag-overlay"
      :style="{ left: `${pointer.x + 12}px`, top: `${pointer.y + 12}px` }"
    >
      <span class="sb-drag-overlay__key">{{ activeDragField.name || copy.propertyKey }}</span>
      <span class="sb-drag-overlay__type">{{ typeLabel(activeDragField.type) }}</span>
      <span class="sb-drag-overlay__description">{{ activeDragField.description }}</span>
    </div>
  </section>
</template>
