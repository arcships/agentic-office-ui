<template>
  <div class="pptx-demo">
    <header class="pptx-demo__header">
      <div>
        <h2>PowerPoint 网页预览与播放</h2>
        <p>同一份文件可以切换浏览和演示模式，演示模式支持动画、媒体、键盘与全屏控制。</p>
      </div>
      <div class="pptx-demo__actions">
        <div class="pptx-demo__mode" aria-label="PPTX 显示模式">
          <button type="button" :aria-pressed="mode === 'browse'" data-testid="pptx-mode-browse" @click="mode = 'browse'">浏览</button>
          <button type="button" :aria-pressed="mode === 'present'" data-testid="pptx-mode-present" @click="mode = 'present'">演示</button>
        </div>
        <label class="pptx-demo__upload">
          <span>选择 PowerPoint</span>
          <input data-testid="pptx-file-input" type="file" accept=".pptx,.pptm,.ppsx,.ppsm,.potx,.potm,application/vnd.openxmlformats-officedocument.presentationml.presentation" @change="onFileChange" />
        </label>
      </div>
    </header>

    <p v-if="fileName" class="pptx-demo__file">当前文件：{{ fileName }}</p>
    <PptxViewer
      v-model:mode="mode"
      :source="source"
      :is-dark="isDark"
      :autoplay="false"
      :default-sidebar-open="false"
      :loading="loadingDefault"
      :show-fullscreen-control="false"
      :show-notes-toggle="false"
      :show-present-toggle="false"
      :show-search="false"
      :show-view-mode="false"
      height="710px"
      @action="status = `动作：${$event.kind}`"
      @capability="status = `发现 ${$event.discovered} 项播放能力，严格执行 ${$event.strict} 项`"
      @load-error="status = $event.message"
      @load-start="status = '正在加载…'"
      @load-success="status = `已加载 ${$event.slides.length} 页`"
      @file-drop="onDropFile"
      @media-request="status = `媒体 ${$event} 等待用户继续`"
      @playback-state-change="status = `演示状态：${$event.status}，第 ${$event.slideIndex + 1} 页`"
      @playback-error="status = `演示错误：${$event.message}`"
    />
    <p class="pptx-demo__status" data-testid="pptx-demo-status" role="status">{{ status }}</p>
  </div>
</template>

<script setup lang="ts">
import { onMounted, ref } from "vue"
import { PptxViewer } from "@arcships/vue-pptx"
import { readDemoTheme } from "../lib/demo-visual-settings"

const DEFAULT_SAMPLE = "/samples/deck-structure.pptx"
const source = ref<File | null>(null)
const isDark = readDemoTheme() === "dark"
const mode = ref<"browse" | "present">("browse")
const fileName = ref("")
const loadingDefault = ref(true)
const status = ref("正在加载默认演示文稿…")
let userSelected = false

// The reference route opens its fixture immediately. Fetch the same deck so a
// cold `/pptx-viewer` capture matches without an upload step; an explicit user
// upload always wins the race.
onMounted(async () => {
  try {
    const response = await fetch(DEFAULT_SAMPLE)
    if (!response.ok) throw new Error(`HTTP ${response.status}`)
    if (userSelected) return
    const blob = await response.blob()
    const file = new File([blob], "deck-structure.pptx", {
      type: blob.type || "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    })
    source.value = file
    fileName.value = file.name
  } catch {
    if (!userSelected) status.value = "无法加载默认演示文稿。"
  } finally {
    if (!userSelected) loadingDefault.value = false
  }
})

function onFileChange(event: Event): void {
  const file = (event.target as HTMLInputElement).files?.[0] ?? null
  userSelected = true
  loadingDefault.value = false
  source.value = file
  fileName.value = file?.name ?? ""
  if (!file) status.value = "请选择一个 PowerPoint 文件。"
}

// The viewer opens the dropped deck itself; the page mirrors its name and the
// loading status that follows through the load events above.
function onDropFile(file: File): void {
  userSelected = true
  loadingDefault.value = false
  fileName.value = file.name
  status.value = "正在加载…"
}
</script>

<style scoped>
.pptx-demo { display: flex; flex: 1; flex-direction: column; gap: 10px; min-height: 0; padding: 18px 24px 24px; }
.pptx-demo__header { align-items: center; display: flex; gap: 24px; justify-content: space-between; }
.pptx-demo__header h2 { font-size: 20px; margin: 0 0 4px; }
.pptx-demo__header p,
.pptx-demo__file,
.pptx-demo__status { color: var(--muted-foreground); font-size: 13px; margin: 0; }
.pptx-demo__upload { background: var(--primary); border-radius: 8px; color: var(--primary-foreground); cursor: pointer; flex: 0 0 auto; font-size: 13px; font-weight: 600; padding: 8px 12px; }
.pptx-demo__upload input { display: none; }
.pptx-demo__actions,
.pptx-demo__mode { align-items: center; display: flex; gap: 8px; }
.pptx-demo__mode { background: var(--muted); border-radius: 8px; padding: 3px; }
.pptx-demo__mode button { background: transparent; border: 0; border-radius: 6px; color: var(--muted-foreground); cursor: pointer; font: inherit; padding: 6px 10px; }
.pptx-demo__mode button[aria-pressed="true"] { background: var(--background); color: var(--foreground); font-weight: 600; }
.pptx-demo :deep(.pptx-viewer) { border: 1px solid var(--border); border-radius: 12px; flex: 1; font-family: "Geist Variable", ui-sans-serif, system-ui, -apple-system, "Segoe UI", sans-serif; font-feature-settings: normal; }
@media (max-width: 640px) {
  .pptx-demo { padding: 24px; }
  .pptx-demo__header { align-items: flex-start; flex-direction: column; gap: 10px; }
}
</style>
