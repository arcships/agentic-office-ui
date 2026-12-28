<template>
  <div class="pptx-editor-page" data-testid="pptx-editor-page">
    <header class="pptx-editor-page__header">
      <div class="pptx-editor-page__title">
        <h1>PPTX Editor</h1>
        <span class="pptx-editor-page__pill" data-testid="pptx-editor-filename">{{ fileName }}</span>
        <span class="pptx-editor-page__pill" data-testid="pptx-editor-status" role="status">{{ status }}</span>
      </div>
      <div class="pptx-editor-page__actions">
        <button
          type="button"
          class="pptx-editor-page__btn"
          data-testid="pptx-editor-load-sample"
          @click="loadSample"
        >
          加载示例 Deck
        </button>
        <button
          type="button"
          class="pptx-editor-page__btn"
          data-testid="pptx-editor-new-blank"
          @click="createBlank"
        >
          新建空白
        </button>
        <label class="pptx-editor-page__upload">
          <span>打开本地 .pptx</span>
          <input
            data-testid="pptx-editor-file-input"
            type="file"
            accept=".pptx,.pptm,.ppsx,.ppsm,.potx,.potm,application/vnd.openxmlformats-officedocument.presentationml.presentation"
            @change="onFileChange"
          />
        </label>
      </div>
    </header>

    <div class="pptx-editor-page__surface product-surface" data-testid="pptx-editor-region">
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
    </div>
  </div>
</template>

<script setup lang="ts">
import { onMounted, ref } from "vue"
import { PptxEditor } from "@arcships/vue-pptx"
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

<style scoped>
.pptx-editor-page {
  display: flex;
  flex: 1;
  flex-direction: column;
  gap: 4px;
  min-height: 0;
  padding: 4px 12px 10px;
}

.pptx-editor-page__header {
  align-items: center;
  background: transparent;
  border: 0;
  border-bottom: 0.5px solid var(--border);
  border-radius: 0;
  display: flex;
  flex-wrap: wrap;
  gap: 4px 10px;
  justify-content: space-between;
  min-height: 32px;
  padding: 2px 10px;
}

.pptx-editor-page__title {
  align-items: center;
  display: flex;
  flex-wrap: wrap;
  gap: 6px;
  min-width: 0;
}

.pptx-editor-page__header h1 {
  color: var(--muted-foreground);
  font-size: 12px;
  font-weight: 600;
  letter-spacing: -0.01em;
  margin: 0;
}

.pptx-editor-page__pill {
  background: var(--surface-subtle);
  border: 0.5px solid var(--border);
  border-radius: 999px;
  color: var(--muted-foreground);
  font-size: 11px;
  padding: 1px 7px;
}

.pptx-editor-page__actions {
  align-items: center;
  display: flex;
  flex-wrap: wrap;
  gap: 6px;
}

.pptx-editor-page__btn {
  background: var(--background);
  border: 0.5px solid var(--border);
  border-radius: var(--radius-md);
  box-shadow: var(--shadow-sm);
  color: var(--foreground);
  cursor: pointer;
  font: inherit;
  font-size: 11.5px;
  font-weight: 500;
  min-height: 24px;
  padding: 2px 8px;
}

.pptx-editor-page__btn:hover {
  background: var(--accent);
}

.pptx-editor-page__upload {
  align-items: center;
  background: var(--secondary);
  border: 0.5px solid var(--border);
  border-radius: var(--radius-md);
  box-shadow: var(--shadow-sm);
  color: var(--foreground);
  cursor: pointer;
  display: inline-flex;
  flex: 0 0 auto;
  font-size: 11.5px;
  font-weight: 600;
  min-height: 24px;
  padding: 2px 8px;
}

.pptx-editor-page__upload:hover {
  background: var(--accent);
}

.pptx-editor-page__upload input {
  display: none;
}

.pptx-editor-page__surface {
  border: 0.5px solid var(--border);
  border-radius: var(--radius-lg);
  box-shadow: var(--shadow-sm);
  flex: 0 0 auto;
  height: calc(100dvh - 88px);
  min-height: 640px;
  overflow: hidden;
}

@media (max-width: 720px) {
  .pptx-editor-page {
    padding: 6px 8px 10px;
  }

  .pptx-editor-page__header {
    align-items: flex-start;
    flex-direction: column;
    gap: 6px;
  }
}
</style>
