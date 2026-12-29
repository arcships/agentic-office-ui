<script setup lang="ts">
import { onMounted, shallowRef } from "vue"
import { PptxViewer } from "@arcships/vue-pptx"
import BeforeAfterSplitStage, { type CompareMode } from "../BeforeAfterSplitStage.vue"
import RefinedPptxPlaybackView from "../RefinedPptxPlaybackView.vue"

const props = withDefaults(defineProps<{
  mode: CompareMode
  splitPct: number
  viewportWidth: number | null
  viewportHeight: number | null
  isDark: boolean
  reduceMotion: boolean
  showSelection?: boolean
}>(), {
  showSelection: true,
})

const emit = defineEmits<{ (e: "update:splitPct", value: number): void }>()

const beforeSource = shallowRef<File | null>(null)
const afterSource = shallowRef<File | null>(null)

onMounted(async () => {
  try {
    const res = await fetch("/samples/deck-structure.pptx")
    if (!res.ok) return
    const buf = await res.arrayBuffer()
    const mime = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
    beforeSource.value = new File([buf.slice(0)], "deck-structure.pptx", { type: mime })
    afterSource.value = new File([buf.slice(0)], "deck-structure.pptx", { type: mime })
  } catch { /* ignore */ }
})
</script>

<template>
  <BeforeAfterSplitStage
    :mode="props.mode"
    :split-pct="props.splitPct"
    :viewport-width="props.viewportWidth"
    :viewport-height="props.viewportHeight"
    :is-dark="true"
    before-label="BEFORE · 线上 PptxViewer (mode=present 裸底栏)"
    after-label="AFTER · PPTX 演播影院 HUD × Kubai v2"
    @update:split-pct="emit('update:splitPct', $event)"
  >
    <template #before>
      <div class="fill-box pb-before">
        <PptxViewer
          v-if="beforeSource"
          :source="beforeSource"
          mode="present"
          file-name="deck-structure.pptx"
          :is-dark="true"
          :show-toolbar="false"
          :show-sidebar="false"
          :show-playback-controls="true"
          :show-notes="true"
          :show-present-toggle="false"
          height="100%"
        />
      </div>
    </template>

    <template #after="{ bp }">
      <RefinedPptxPlaybackView
        :source="afterSource"
        file-name="deck-structure.pptx"
        :bp="bp"
        :reduce-motion="props.reduceMotion"
        :show-exit="false"
      />
    </template>
  </BeforeAfterSplitStage>
</template>

<style scoped>
.fill-box {
  width: 100%;
  height: 100%;
}
.pb-before {
  background: #0d0f13;
}
</style>
