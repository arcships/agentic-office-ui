<template>
  <DemoStageShell
    title="PPTX Editor"
    icon="presentation"
    accent="pptx"
    :file-name="fileName"
    file-name-test-id="pptx-editor-filename"
    page-test-id="pptx-editor-page"
    stage-test-id="pptx-editor-region"
    stage-class="product-surface"
    bar-label="PPTX editor controls"
  >
    <template #meta>
      <span class="ds-sr-only" data-testid="pptx-editor-status" role="status">{{ status }}</span>
    </template>

    <template #actions>
      <button
        type="button"
        class="ds-btn"
        data-testid="pptx-editor-load-sample"
        @click="loadSample"
      >
        <OfficeIcon name="file-text" :size="13" />
        <span>示例</span>
      </button>
      <button
        type="button"
        class="ds-btn"
        data-testid="pptx-editor-new-blank"
        @click="createBlank"
      >
        <OfficeIcon name="plus" :size="13" />
        <span>新建</span>
      </button>
      <label class="ds-upload">
        <OfficeIcon name="upload" :size="13" />
        <span>本地文件</span>
        <input
          data-testid="pptx-editor-file-input"
          type="file"
          accept=".pptx,.pptm,.ppsx,.ppsm,.potx,.potm,application/vnd.openxmlformats-officedocument.presentationml.presentation"
          @change="onFileChange"
        />
      </label>
    </template>

    <PptxEditor
      ref="editorRef"
      :source="source"
      :file-name="fileName"
      :is-dark="isDark"
      height="100%"
      :initial-zoom="0.72"
      @error="onEditorError"
      @save="onEditorSave"
    />
  </DemoStageShell>
</template>

<script setup lang="ts">
import { onMounted, ref } from "vue"
import { PptxEditor } from "@arcships/vue-pptx"
import { OfficeIcon } from "@arcships/vue-ui"
import DemoStageShell from "../site/components/DemoStageShell.vue"
import { readDemoTheme } from "../lib/demo-visual-settings"

const DEFAULT_SAMPLE = "/samples/deck-structure.pptx"
const isDark = readDemoTheme() === "dark"
const source = ref<File | null>(null)
const fileName = ref("deck-structure.pptx")
const status = ref("正在加载默认演示文稿…")
const editorRef = ref<InstanceType<typeof PptxEditor> | null>(null)
let userSelected = false

async function loadSample(): Promise<void> {
  userSelected = false
  status.value = "正在加载示例 deck-structure.pptx…"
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
    status.value = "已加载示例演示文稿"
  } catch (err) {
    if (!userSelected) {
      status.value = `加载失败：${err instanceof Error ? err.message : String(err)}`
    }
  }
}

function createBlank(): void {
  userSelected = true
  source.value = null
  fileName.value = "untitled.pptx"
  editorRef.value?.editor.loadBlank({ title: "Untitled Deck", slideCount: 1 })
  status.value = "已创建空白演示文稿"
}

function onFileChange(event: Event): void {
  const file = (event.target as HTMLInputElement).files?.[0] ?? null
  if (!file) return
  userSelected = true
  source.value = file
  fileName.value = file.name
  status.value = `已打开 ${file.name}`
}

function onEditorError(error: Error): void {
  status.value = `错误：${error.message}`
}

function onEditorSave(result: { method: string; byteLength: number; fileName: string }): void {
  status.value = `已导出 ${result.fileName}（${result.byteLength} 字节，${result.method}）`
}

onMounted(() => {
  void loadSample()
})
</script>
