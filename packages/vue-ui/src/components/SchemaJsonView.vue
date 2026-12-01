<script setup lang="ts">
import { computed } from "vue"

const props = defineProps<{
  code: string
  theme: "light" | "dark"
}>()

interface JsonSegment {
  text: string
  kind: "plain" | "key" | "string" | "number" | "literal" | "punctuation"
}

interface JsonLine {
  number: number
  segments: JsonSegment[]
}

const TOKEN = /("(?:\\.|[^"\\])*")(\s*:)?|(-?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)|\b(true|false|null)\b|([{}[\],:])/g

function tokenizeLine(text: string): JsonSegment[] {
  const segments: JsonSegment[] = []
  let cursor = 0
  for (const match of text.matchAll(TOKEN)) {
    const index = match.index ?? 0
    if (index > cursor) {
      segments.push({ text: text.slice(cursor, index), kind: "plain" })
    }
    if (match[1]) {
      segments.push({
        text: match[1],
        kind: match[2] ? "key" : "string",
      })
      if (match[2]) {
        segments.push({ text: match[2], kind: "punctuation" })
      }
    } else if (match[3]) {
      segments.push({ text: match[3], kind: "number" })
    } else if (match[4]) {
      segments.push({ text: match[4], kind: "literal" })
    } else if (match[5]) {
      segments.push({ text: match[5], kind: "punctuation" })
    }
    cursor = index + match[0].length
  }
  if (cursor < text.length) {
    segments.push({ text: text.slice(cursor), kind: "plain" })
  }
  return segments.length ? segments : [{ text: "", kind: "plain" }]
}

const lines = computed<JsonLine[]>(() =>
  props.code.split("\n").map((text, index) => ({
    number: index + 1,
    segments: tokenizeLine(text),
  })),
)
</script>

<template>
  <div
    class="sb-json-view"
    :data-json-theme="props.theme"
    data-slot="schema-builder-json"
  >
    <div class="sb-json-view__lines">
      <div
        v-for="line in lines"
        :key="line.number"
        class="sb-json-line"
      >
        <span class="sb-json-line__number" aria-hidden="true">{{ line.number }}</span>
        <span class="sb-json-line__content"><span
          v-for="(segment, index) in line.segments"
          :key="index"
          :class="`sb-json-token--${segment.kind}`"
        >{{ segment.text }}</span></span>
      </div>
    </div>
  </div>
</template>
