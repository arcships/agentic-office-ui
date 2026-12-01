<script setup lang="ts">
import { onBeforeUnmount, onMounted, ref, watch } from "vue"
import { mountSchemaJson, type SchemaJsonHandle } from "../schema-json-view"

const props = defineProps<{
  code: string
  theme: "light" | "dark"
}>()

const host = ref<HTMLElement | null>(null)
const handle = ref<SchemaJsonHandle | null>(null)
let mounted = false

const canRender =
  typeof window !== "undefined" &&
  typeof document !== "undefined" &&
  typeof Worker !== "undefined"

onMounted(async () => {
  if (!canRender || !host.value) return
  handle.value = await mountSchemaJson(host.value, props.code, props.theme)
  mounted = true
})

watch(
  () => [props.code, props.theme] as const,
  ([code, theme]) => {
    if (!mounted) return
    handle.value?.update(code, theme)
  },
)

onBeforeUnmount(() => {
  handle.value?.destroy()
  handle.value = null
  mounted = false
})
</script>

<template>
  <div v-if="canRender" ref="host" class="sb-json-react" data-slot="schema-builder-json"></div>
  <pre v-else class="sb-json__code" data-slot="schema-builder-json">{{ props.code }}</pre>
</template>
