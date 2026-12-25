<template>
  <div class="pptx-editor-page" data-testid="pptx-editor-page">
    <header class="pptx-editor-page__header">
      <div>
        <h2>PPTX Editor — 原生编辑与演示</h2>
        <p>支持可视化拖拽/缩放/文本编辑、布局审计、安全脚本、Agent 修订与无损导出，一键切换 Edit / Present 播放模式。</p>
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

    <div class="pptx-editor-page__meta">
      <span><strong>文件：</strong><span data-testid="pptx-editor-filename">{{ fileName }}</span></span>
      <span><strong>状态：</strong><span data-testid="pptx-editor-status" role="status">{{ status }}</span></span>
    </div>

    <div class="pptx-editor-page__surface product-surface" data-testid="pptx-editor-region">
      <PptxEditor
        ref="editorRef"
        :source="source"
        :file-name="fileName"
        :is-dark="isDark"
        height="720px"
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
  gap: 10px;
  min-height: 0;
  padding: 18px 24px 24px;
}

.pptx-editor-page__header {
  align-items: center;
  display: flex;
  gap: 24px;
  justify-content: space-between;
}

.pptx-editor-page__header h2 {
  font-size: 20px;
  margin: 0 0 4px;
}

.pptx-editor-page__header p,
.pptx-editor-page__meta {
  color: var(--muted-foreground);
  font-size: 13px;
  margin: 0;
}

.pptx-editor-page__actions {
  align-items: center;
  display: flex;
  flex-wrap: wrap;
  gap: 8px;
}

.pptx-editor-page__btn {
  background: var(--background);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  color: var(--foreground);
  cursor: pointer;
  font: inherit;
  font-size: 13px;
  font-weight: 500;
  padding: 7px 12px;
}

.pptx-editor-page__btn:hover {
  background: var(--muted);
}

.pptx-editor-page__upload {
  background: var(--primary);
  border-radius: var(--radius);
  color: var(--primary-foreground);
  cursor: pointer;
  flex: 0 0 auto;
  font-size: 13px;
  font-weight: 600;
  padding: 7px 12px;
}

.pptx-editor-page__upload input {
  display: none;
}

.pptx-editor-page__meta {
  align-items: center;
  background: var(--muted);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  display: flex;
  flex-wrap: wrap;
  gap: 16px;
  padding: 8px 12px;
}

.pptx-editor-page__surface {
  border: 1px solid var(--border);
  border-radius: var(--radius);
  flex: 1;
  min-height: 720px;
  overflow: hidden;
}

@media (max-width: 720px) {
  .pptx-editor-page {
    padding: 16px;
  }

  .pptx-editor-page__header {
    align-items: flex-start;
    flex-direction: column;
    gap: 10px;
  }
}
</style>
