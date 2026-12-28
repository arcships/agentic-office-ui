<script setup lang="ts">
import { computed, ref, watch } from "vue"
import { useRoute } from "vue-router"
import { isBareBlockRoute } from "../lib/host-layout"
import {
  OfficeThemeProvider,
  SchemaBuilder,
  parseJsonSchema,
  type OfficeTheme,
  type SchemaBuilderIssue,
  type SchemaBuilderSchema,
  type SerializedSchema,
} from "@arcships/vue-ui"
import { SCHEMA_BUILDER_FIXTURE, SCHEMA_BUILDER_IMPORT_SAMPLE } from "../lib/schema-builder-fixture"
import { SCHEMA_BUILDER_REFERENCE_FIXTURE } from "../lib/schema-builder-reference-fixture"
import { readDemoTheme } from "../lib/demo-visual-settings"

const route = useRoute()
const bare = computed(() => isBareBlockRoute(route.path, route.query))
const theme = ref<OfficeTheme>(readDemoTheme())
const readOnly = ref(false)
// Bare mode mirrors the reference route's sample schema (#348); the docs demo
// keeps the invoice fixture.
const activeFixture = () =>
  bare.value ? SCHEMA_BUILDER_REFERENCE_FIXTURE : SCHEMA_BUILDER_FIXTURE
const schema = ref<SchemaBuilderSchema>(structuredClone(activeFixture()))
watch(bare, () => {
  schema.value = structuredClone(activeFixture())
  issues.value = []
  lastEvent.value = "—"
  exported.value = "—"
})
const issues = ref<SchemaBuilderIssue[]>([])
const lastEvent = ref("—")
const exported = ref("—")

const fieldCount = computed(() => {
  let count = 0
  const visit = (fields: SchemaBuilderSchema["properties"]) => {
    for (const field of fields) {
      count += 1
      if (field.properties?.length) visit(field.properties)
    }
  }
  visit(schema.value.properties)
  return count
})

function onValidationChange(next: SchemaBuilderIssue[]): void {
  issues.value = next
  lastEvent.value = `validation-change → ${next.length} issue(s)`
}

function onSchemaChange(): void {
  lastEvent.value = "schema-change"
}

function onExport(next: SerializedSchema): void {
  const text = JSON.stringify(next)
  exported.value = text.length > 160 ? `${text.slice(0, 160)}…` : text
  lastEvent.value = "export"
}

function loadImportSample(): void {
  const result = parseJsonSchema(JSON.parse(SCHEMA_BUILDER_IMPORT_SAMPLE))
  schema.value = result.schema
  lastEvent.value = `load sample → ${result.warnings.length} warning(s)`
}

function reset(): void {
  schema.value = structuredClone(activeFixture())
  lastEvent.value = "reset"
}
</script>

<template>
  <OfficeThemeProvider :theme="theme">
    <section :class="['sb-page', { 'sb-page--bare': bare }]" data-testid="schema-builder-demo">
      <header v-if="!bare" class="sb-page__header">
        <div>
          <p class="sb-page__eyebrow">@arcships/vue-ui</p>
          <h1>SchemaBuilder</h1>
          <p class="sb-page__lead">
            Extraction schema editor: named fields with type, required flag and
            description, nested object/array fields, JSON Schema import/export and
            live validation. Resize to 390 / 768 / 1440 for the responsive states.
          </p>
        </div>
        <div class="sb-page__controls">
          <label>
            Theme
            <select v-model="theme" data-testid="schema-builder-theme">
              <option value="light">Light</option>
              <option value="dark">Dark</option>
              <option value="system">System</option>
            </select>
          </label>
          <label class="sb-page__toggle">
            <input v-model="readOnly" type="checkbox" data-testid="schema-builder-readonly">
            Read only
          </label>
          <button type="button" class="sb-page__button" data-testid="schema-builder-sample" @click="loadImportSample">
            Load sample JSON
          </button>
          <button type="button" class="sb-page__button" data-testid="schema-builder-reset" @click="reset">
            Reset
          </button>
        </div>
      </header>

      <div class="sb-page__layout">
        <div class="sb-page__stage">
          <SchemaBuilder
          v-model:schema="schema"
          :read-only="readOnly"
          :description="
            bare ? undefined : 'Invoice extraction schema used by the review surfaces.'
          "
          data-testid="schema-builder-block"
          @schema-change="onSchemaChange"
          @validation-change="onValidationChange"
          @export="onExport"
        />
        </div>

        <aside v-if="!bare" class="sb-page__panel">
          <h2>Events</h2>
          <dl>
            <dt>Last event</dt>
            <dd data-testid="schema-builder-last-event">{{ lastEvent }}</dd>
            <dt>Fields</dt>
            <dd data-testid="schema-builder-field-count">{{ fieldCount }}</dd>
            <dt>Validation issues</dt>
            <dd data-testid="schema-builder-issue-count">{{ issues.length }}</dd>
            <dt>Exported JSON</dt>
            <dd data-testid="schema-builder-exported">{{ exported }}</dd>
          </dl>
          <p class="sb-page__hint">
            Reorder with the drag handles, or focus a handle and use Space/Enter
            then ArrowUp/ArrowDown. Add nested fields on object rows and on array
            rows whose item type is object. The JSON tab renders the serialized
            JSON Schema; “Load sample JSON” imports a JSON Schema object and
            reports unsupported keywords as warnings.
          </p>
        </aside>
      </div>
    </section>
  </OfficeThemeProvider>
</template>

<style scoped>
/* Bare 390 matches the reference stage height (#348). */
/* Reference stage height at phone widths (#348); transparent above 480. */
.sb-page__stage {
  display: contents;
}
@media (max-width: 480px) {
  .sb-page__stage {
    display: block;
    height: 720px;
  }
  .sb-page__stage > * {
    height: 100%;
    min-height: 0;
  }
}

.sb-page {
  display: flex;
  flex: 1 0 auto;
  flex-direction: column;
  gap: 20px;
  padding: 24px;
  background: var(--office-background);
  color: var(--office-foreground);
}
.sb-page__header {
  display: flex;
  flex-wrap: wrap;
  align-items: flex-start;
  justify-content: space-between;
  gap: 16px;
}
.sb-page__eyebrow {
  margin: 0 0 4px;
  color: var(--office-muted-foreground);
  font-size: 12px;
  letter-spacing: .08em;
  text-transform: uppercase;
}
.sb-page h1,
.sb-page h2 { margin: 0 0 6px; font-size: 22px; letter-spacing: -.02em; color: var(--office-foreground); }
.sb-page__lead { margin: 0; max-width: 720px; color: var(--office-muted-foreground); font-size: 13px; line-height: 1.5; }
.sb-page__controls { display: flex; flex-wrap: wrap; align-items: center; gap: 12px; font-size: 13px; }
.sb-page__controls label { display: inline-flex; align-items: center; gap: 6px; color: var(--office-muted-foreground); }
.sb-page__controls select {
  border: 0.5px solid var(--office-border);
  border-radius: var(--office-radius-md);
  background: var(--office-field-bg, var(--office-background));
  color: var(--office-foreground);
  font: inherit;
  padding: 5px 8px;
}
.sb-page__button {
  border: 0.5px solid var(--office-border);
  border-radius: var(--office-radius-md);
  background: var(--office-background);
  color: var(--office-foreground);
  font: inherit;
  padding: 5px 10px;
  cursor: pointer;
}
.sb-page__layout {
  display: grid;
  grid-template-columns: minmax(0, 1fr) 260px;
  align-items: start;
  gap: 20px;
}
.sb-page__panel {
  border: 0.5px solid var(--office-border);
  border-radius: var(--office-radius-lg);
  background: var(--office-card);
  box-shadow: var(--office-shadow-card);
  color: var(--office-card-foreground);
  padding: 16px;
}
.sb-page__panel h2 { margin: 0 0 12px; font-size: 14px; font-weight: 650; color: var(--office-card-foreground); }
.sb-page__panel dl { display: grid; gap: 4px; margin: 0; }
.sb-page__panel dt { color: var(--office-muted-foreground); font-size: 11px; text-transform: uppercase; letter-spacing: .06em; }
.sb-page__panel dd { margin: 0 0 10px; font-size: 13px; color: var(--office-card-foreground); overflow-wrap: anywhere; }
.sb-page__hint { margin: 0; color: var(--office-muted-foreground); font-size: 12px; line-height: 1.5; }
.sb-page--bare {
  height: 100%;
  box-sizing: border-box;
  padding: 17px;
  gap: 0;
}
.sb-page--bare .sb-page__layout {
  display: block;
  height: 100%;
}
.sb-page--bare .sb-page__layout :deep(.schema-builder) {
  height: 100%;
  block-size: 100%;
}
@media (max-width: 900px) {
  .sb-page__layout { grid-template-columns: minmax(0, 1fr); }
}
@media (max-width: 640px) {
  .sb-page { padding: 16px 12px; }
}
</style>
