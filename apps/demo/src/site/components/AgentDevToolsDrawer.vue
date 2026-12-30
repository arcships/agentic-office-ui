<script setup lang="ts">
import { nextTick, onBeforeUnmount, onMounted, ref, watch } from "vue"
import type { OfficeAgentToolDefinition } from "@arcships/office-interaction"
import { OfficeIcon } from "@arcships/vue-ui"
import type {
  BridgeRpcPresetId,
  BridgeSchemaFormat,
  BridgeSessionView,
} from "./agent-workspace-types"

const props = defineProps<{
  open: boolean
  isDark: boolean
  isZh: boolean
  webMcpAvailable: boolean
  bridgeSessions: readonly BridgeSessionView[]
  allFormatsAccept: string
  bridgeSchemaFormat: BridgeSchemaFormat
  bridgeSchemaPreview: string
  bridgeRpcInput: string
  bridgeRpcOutput: string
  isRunningBridgeRpc: boolean
  previewDataUrl: string
  previewMetaLabel: string
  globalHandleEnabled: boolean
  activeToolDefinitions: readonly OfficeAgentToolDefinition[]
  selectedToolName: string
  toolArgsJson: string
  lastToolOutput: string
  isRunningTool: boolean
  lastSavedInfo: { byteLength: number; hash: string } | null
}>()

const emit = defineEmits<{
  (e: "close"): void
  (e: "update:bridgeSchemaFormat", value: BridgeSchemaFormat): void
  (e: "update:bridgeRpcInput", value: string): void
  (e: "update:globalHandleEnabled", value: boolean): void
  (e: "update:selectedToolName", value: string): void
  (e: "update:toolArgsJson", value: string): void
  (e: "select-preset", preset: BridgeRpcPresetId): void
  (e: "run-rpc"): void
  (e: "clear-preview"): void
  (e: "headless-open", event: Event): void
  (e: "close-session", sessionId: string): void
  (e: "toggle-global"): void
  (e: "apply-tool-template"): void
  (e: "run-tool"): void
  (e: "save-local"): void
  (e: "reload-saved"): void
}>()

type DrawerTab = "rpc" | "tools" | "sessions"
const activeTab = ref<DrawerTab>("rpc")
const navBtnRefs = ref<(HTMLButtonElement | null)[]>([])
const navThumbStyle = ref<{ transform: string; width: string }>({
  transform: "translateX(0px)",
  width: "0px",
})

const drawerTabs: Array<{ id: DrawerTab; zh: string; en: string; testId: string }> = [
  { id: "rpc", zh: "协议 / RPC", en: "Protocol & RPC", testId: "devtools-tab-rpc" },
  { id: "tools", zh: "工具与 Schema", en: "Tools & Schema", testId: "devtools-tab-tools" },
  { id: "sessions", zh: "会话与字节", en: "Sessions & Bytes", testId: "devtools-tab-sessions" },
]

function setNavBtnRef(el: unknown, index: number): void {
  navBtnRefs.value[index] = el instanceof HTMLButtonElement ? el : null
}

function syncNavThumb(): void {
  const idx = drawerTabs.findIndex((t) => t.id === activeTab.value)
  const btn = navBtnRefs.value[idx]
  if (!btn) return
  navThumbStyle.value = {
    transform: `translateX(${btn.offsetLeft}px)`,
    width: `${btn.offsetWidth}px`,
  }
}

watch(
  [activeTab, () => props.open],
  async () => {
    await nextTick()
    syncNavThumb()
  },
)

const bridgeSchemaTabs: Array<{ id: BridgeSchemaFormat; label: string }> = [
  { id: "native", label: "Native" },
  { id: "openai", label: "OpenAI" },
  { id: "anthropic", label: "Anthropic" },
  { id: "gemini", label: "Gemini" },
  { id: "mcp", label: "MCP" },
]

const bridgeRpcPresets: Array<{ id: BridgeRpcPresetId; label: string }> = [
  { id: "sessions", label: "listSessions" },
  { id: "mcp", label: "MCP tools/list" },
  { id: "createDocument", label: "createDocument" },
  { id: "query", label: "query" },
  { id: "mutate", label: "mutate" },
  { id: "mergeTemplate", label: "mergeTemplate" },
  { id: "extractContent", label: "extractContent" },
  { id: "validate", label: "validate" },
  { id: "capturePreview", label: "capturePreview" },
  { id: "describe", label: "describe" },
  { id: "rawListParts", label: "rawListParts" },
  { id: "rawGet", label: "rawGet" },
]

function onKeydown(event: KeyboardEvent): void {
  if (event.key === "Escape" && props.open) {
    emit("close")
  }
}

function onGlobalChange(event: Event): void {
  const checked = (event.target as HTMLInputElement).checked
  emit("update:globalHandleEnabled", checked)
  emit("toggle-global")
}

function onToolSelectChange(event: Event): void {
  emit("update:selectedToolName", (event.target as HTMLSelectElement).value)
  emit("apply-tool-template")
}

onMounted(() => {
  document.addEventListener("keydown", onKeydown)
})

onBeforeUnmount(() => {
  document.removeEventListener("keydown", onKeydown)
})
</script>

<template>
  <!-- Subtle backdrop scrim when open so click-outside dismisses smoothly -->
  <div
    class="aw-dt-scrim"
    :class="{ 'is-open': open }"
    aria-hidden="true"
    @click="emit('close')"
  />

  <!-- Keep outer drawer mounted with non-zero box (transform/opacity hidden when closed)
       so benchmark scripts calling waitForSelector('[data-testid="workspace-bridge-panel"]')
       succeed immediately, while #workspace-bridge-body mounts strictly when open. -->
  <aside
    class="aw-dt"
    :class="{ 'is-open': open, 'is-dark': isDark }"
    :data-office-theme="isDark ? 'dark' : 'light'"
    :aria-hidden="open ? undefined : 'true'"
    aria-labelledby="workspace-bridge-heading"
    data-testid="workspace-bridge-panel"
  >
    <header class="aw-dt__head">
      <div class="aw-dt__head-left">
        <h2 id="workspace-bridge-heading" class="aw-dt__title">
          {{ isZh ? "Agent 开发工具" : "Agent DevTools" }}
        </h2>
        <span
          class="aw-dt__badge"
          :class="{ 'is-active': webMcpAvailable }"
          data-testid="bridge-webmcp-badge"
        >
          {{ webMcpAvailable ? "WebMCP Ready" : "WebMCP N/A" }}
        </span>
      </div>
      <button
        type="button"
        class="aw-dt__close"
        :aria-label="isZh ? '关闭开发工具' : 'Close DevTools'"
        :title="isZh ? '关闭 (Esc)' : 'Close (Esc)'"
        @click="emit('close')"
      >
        <OfficeIcon name="x" :size="14" />
      </button>
    </header>

    <div v-if="open" id="workspace-bridge-body" class="aw-dt__body">
      <div
        class="aw-dt__nav"
        role="tablist"
        :aria-label="isZh ? '开发工具分页' : 'DevTools sections'"
      >
        <span class="aw-dt__nav-thumb" :style="navThumbStyle" aria-hidden="true" />
        <button
          v-for="(tab, idx) in drawerTabs"
          :key="tab.id"
          :ref="(el) => setNavBtnRef(el, idx)"
          type="button"
          role="tab"
          :aria-selected="activeTab === tab.id"
          class="aw-dt__nav-btn"
          :class="{ 'is-active': activeTab === tab.id }"
          :data-testid="tab.testId"
          @click="activeTab = tab.id"
        >
          {{ isZh ? tab.zh : tab.en }}
        </button>
      </div>

      <div class="aw-dt__scroll">
        <!-- Tab 1 (default): Protocol, RPC presets, Preview capture & Global Handle -->
        <template v-if="activeTab === 'rpc'">
          <section class="aw-dt__section">
            <div class="aw-dt__row">
              <label class="aw-dt__label" for="bridge-rpc-input">
                {{ isZh ? "JSON-RPC / MCP 请求" : "JSON-RPC / MCP Request" }}
              </label>
            </div>
            <div
              class="aw-dt__chips"
              role="group"
              :aria-label="isZh ? 'RPC 快捷预设' : 'RPC quick presets'"
            >
              <button
                v-for="preset in bridgeRpcPresets"
                :key="preset.id"
                type="button"
                class="aw-dt__btn aw-dt__btn--xs"
                :data-testid="`bridge-preset-${preset.id}`"
                @click="emit('select-preset', preset.id)"
              >
                {{ preset.label }}
              </button>
            </div>
            <textarea
              id="bridge-rpc-input"
              :value="bridgeRpcInput"
              class="aw-dt__textarea"
              rows="6"
              spellcheck="false"
              data-testid="bridge-rpc-input"
              @input="emit('update:bridgeRpcInput', ($event.target as HTMLTextAreaElement).value)"
            />
            <button
              type="button"
              class="aw-dt__btn aw-dt__btn--primary"
              :disabled="isRunningBridgeRpc"
              data-testid="bridge-rpc-run"
              @click="emit('run-rpc')"
            >
              {{ isRunningBridgeRpc ? (isZh ? "执行中…" : "Running…") : (isZh ? "执行 RPC" : "Run RPC") }}
            </button>

            <div v-if="previewDataUrl" class="aw-dt__preview" data-testid="bridge-preview-container">
              <div class="aw-dt__row">
                <span class="aw-dt__hint">{{ previewMetaLabel }}</span>
                <button
                  type="button"
                  class="aw-dt__btn aw-dt__btn--xs"
                  data-testid="bridge-preview-clear"
                  @click="emit('clear-preview')"
                >
                  {{ isZh ? "清除预览" : "Clear" }}
                </button>
              </div>
              <img
                :src="previewDataUrl"
                :alt="isZh ? '文档预览截图' : 'Document preview capture'"
                class="aw-dt__preview-img"
                data-testid="bridge-preview-image"
              />
            </div>

            <pre
              tabindex="0"
              role="region"
              :aria-label="isZh ? 'JSON-RPC / MCP 响应' : 'JSON-RPC / MCP response'"
              class="aw-dt__pre"
              data-testid="bridge-rpc-output"
            >{{ bridgeRpcOutput || (isZh ? "等待执行 RPC 请求…" : "Waiting for RPC request…") }}</pre>
          </section>

          <section class="aw-dt__section aw-dt__section--last">
            <label class="aw-dt__switch">
              <input
                :checked="globalHandleEnabled"
                type="checkbox"
                data-testid="bridge-global-toggle"
                @change="onGlobalChange"
              />
              <span>
                {{ isZh ? "挂载全局句柄" : "Mount global handle" }}
                <code>window.__AGENTIC_OFFICE__</code>
                {{ isZh ? "（默认关闭）" : "(off by default)" }}
              </span>
            </label>
            <div class="aw-dt__hint" data-testid="bridge-global-status">
              {{
                globalHandleEnabled
                  ? (isZh ? "当前状态：已挂载（仅当前页生命周期）" : "Status: Mounted for current page session")
                  : (isZh ? "当前状态：未挂载" : "Status: Not mounted")
              }}
            </div>
          </section>
        </template>

        <!-- Tab 2: Raw Tool Console & Provider Schema Preview -->
        <template v-else-if="activeTab === 'tools'">
          <section class="aw-dt__section">
            <label class="aw-dt__label" for="workspace-tool-select">
              {{ isZh ? "底层工具控制台" : "Raw Tool Console" }}
            </label>
            <select
              id="workspace-tool-select"
              :value="selectedToolName"
              class="aw-dt__select"
              data-testid="workspace-tool-select"
              @change="onToolSelectChange"
            >
              <option v-for="tool in activeToolDefinitions" :key="tool.name" :value="tool.name">
                {{ tool.name }}{{ tool.readOnly ? " (read)" : "" }}
              </option>
            </select>

            <label class="aw-dt__label" for="workspace-tool-args">
              {{ isZh ? "参数 JSON" : "Arguments JSON" }}
            </label>
            <textarea
              id="workspace-tool-args"
              :value="toolArgsJson"
              rows="6"
              spellcheck="false"
              class="aw-dt__textarea"
              data-testid="workspace-tool-args"
              @input="emit('update:toolArgsJson', ($event.target as HTMLTextAreaElement).value)"
            />
            <button
              type="button"
              class="aw-dt__btn aw-dt__btn--primary"
              :disabled="isRunningTool || !selectedToolName"
              data-testid="workspace-run-tool"
              @click="emit('run-tool')"
            >
              {{ isRunningTool ? (isZh ? "执行中…" : "Running…") : (isZh ? "执行工具" : "Run Tool") }}
            </button>
            <pre
              v-if="lastToolOutput"
              tabindex="0"
              role="region"
              :aria-label="isZh ? '工具执行输出' : 'Tool output'"
              class="aw-dt__pre"
              data-testid="workspace-tool-output"
            >{{ lastToolOutput }}</pre>
          </section>

          <section class="aw-dt__section aw-dt__section--last">
            <span class="aw-dt__label">{{ isZh ? "工具 Schema 预览" : "Tool Schema Preview" }}</span>
            <div
              class="aw-dt__schema-tabs"
              role="tablist"
              :aria-label="isZh ? '工具 Schema 格式' : 'Tool schema format'"
            >
              <button
                v-for="tab in bridgeSchemaTabs"
                :key="tab.id"
                type="button"
                role="tab"
                :aria-selected="bridgeSchemaFormat === tab.id"
                class="aw-dt__schema-tab"
                :class="{ 'is-active': bridgeSchemaFormat === tab.id }"
                :data-testid="`bridge-schema-tab-${tab.id}`"
                @click="emit('update:bridgeSchemaFormat', tab.id)"
              >
                {{ tab.label }}
              </button>
            </div>
            <pre
              tabindex="0"
              role="region"
              :aria-label="isZh ? '工具 Schema JSON 预览' : 'Tool schema JSON preview'"
              class="aw-dt__pre aw-dt__pre--tall"
              data-testid="bridge-schema-preview"
            >{{ bridgeSchemaPreview }}</pre>
          </section>
        </template>

        <!-- Tab 3: Headless Memory Sessions & Byte Round-Trip Verification -->
        <template v-else>
          <section class="aw-dt__section">
            <div class="aw-dt__row">
              <span class="aw-dt__label">
                {{
                  isZh
                    ? `活动与后台会话 (${bridgeSessions.length})`
                    : `Active & Headless Sessions (${bridgeSessions.length})`
                }}
              </span>
              <label class="aw-dt__upload">
                <OfficeIcon name="upload" :size="12" />
                <span>{{ isZh ? "后台打开" : "Open Headless" }}</span>
                <input
                  type="file"
                  :accept="allFormatsAccept"
                  data-testid="bridge-headless-open-input"
                  @change="emit('headless-open', $event)"
                />
              </label>
            </div>

            <p v-if="bridgeSessions.length === 0" class="aw-dt__hint">
              {{
                isZh
                  ? "暂无活动会话。切换格式或通过“后台打开”加载无头文档。"
                  : "No active sessions yet. Switch format or open a headless file."
              }}
            </p>
            <ul v-else class="aw-dt__sessions" :aria-label="isZh ? '会话列表' : 'Agent Bridge sessions'">
              <li
                v-for="item in bridgeSessions"
                :key="item.id"
                class="aw-dt__session"
                :data-testid="`bridge-session-${item.id}`"
              >
                <div class="aw-dt__session-meta">
                  <span class="aw-dt__session-title">{{ item.label }}</span>
                  <span class="aw-dt__session-sub">
                    {{ item.format.toUpperCase() }} · {{ item.attached ? "UI Attached" : "Headless" }}
                  </span>
                </div>
                <button
                  v-if="!item.attached"
                  type="button"
                  class="aw-dt__btn aw-dt__btn--xs"
                  :aria-label="isZh ? `关闭后台会话 ${item.label}` : `Close headless session ${item.label}`"
                  @click="emit('close-session', item.id)"
                >
                  {{ isZh ? "关闭" : "Close" }}
                </button>
              </li>
            </ul>
          </section>

          <section class="aw-dt__section aw-dt__section--last">
            <span class="aw-dt__label">
              {{ isZh ? "持久化与字节往返验证" : "Byte Round-Trip Verification" }}
            </span>
            <div class="aw-dt__chips">
              <button
                type="button"
                class="aw-dt__btn"
                :disabled="isRunningTool"
                data-testid="workspace-save-local"
                @click="emit('save-local')"
              >
                <OfficeIcon name="download" :size="12" />
                <span>Save to Local</span>
              </button>
              <button
                type="button"
                class="aw-dt__btn aw-dt__btn--primary"
                :disabled="isRunningTool"
                data-testid="workspace-reload-saved"
                @click="emit('reload-saved')"
              >
                <span>Reload Saved Bytes</span>
              </button>
            </div>
            <div v-if="lastSavedInfo" class="aw-dt__saved" data-testid="workspace-saved-info">
              <span>{{ isZh ? "最近导出：" : "Last export: " }}</span>
              <code>{{ lastSavedInfo.byteLength }} bytes · {{ lastSavedInfo.hash }}</code>
            </div>
          </section>
        </template>
      </div>
    </div>
  </aside>
</template>

<style scoped>
/* High-contrast concrete tokens guarantee >= 4.5:1 WCAG AA in both themes */
.aw-dt {
  --dt-bg: #ffffff;
  --dt-subtle: #f4f4f5;
  --dt-border: rgb(24 24 27 / 0.14);
  --dt-text: #18181b;
  --dt-muted: #52525b;
  --dt-hover: #e4e4e7;
  --dt-primary-bg: #18181b;
  --dt-primary-text: #ffffff;

  background: var(--dt-bg);
  border-left: 0.5px solid var(--dt-border);
  bottom: 0;
  box-shadow: -12px 0 36px rgb(0 0 0 / 0.12);
  color: var(--dt-text);
  display: flex;
  flex-direction: column;
  max-width: calc(100% - 12px);
  opacity: 0;
  pointer-events: none;
  position: absolute;
  right: 0;
  top: 0;
  transform: translateX(100%);
  transition:
    transform var(--dur-base) var(--ease-out-expo),
    opacity var(--dur-fast) var(--ease-swift);
  width: 400px;
  z-index: 45;
}

.aw-dt.is-dark {
  --dt-bg: #141418;
  --dt-subtle: #1c1c22;
  --dt-border: rgb(255 255 255 / 0.16);
  --dt-text: #f4f4f5;
  --dt-muted: #b4b4c0;
  --dt-hover: #272730;
  --dt-primary-bg: #f4f4f5;
  --dt-primary-text: #09090b;

  box-shadow: -16px 0 44px rgb(0 0 0 / 0.52);
}

.aw-dt.is-open {
  opacity: 1;
  pointer-events: auto;
  transform: translateX(0);
}

.aw-dt__head {
  align-items: center;
  border-bottom: 0.5px solid var(--dt-border);
  display: flex;
  flex-shrink: 0;
  gap: 8px;
  justify-content: space-between;
  min-height: 46px;
  padding: 8px 14px;
}

.aw-dt__head-left {
  align-items: center;
  display: flex;
  gap: 8px;
  min-width: 0;
}

.aw-dt__title {
  color: var(--dt-text);
  font-size: 13px;
  font-weight: 600;
  letter-spacing: -0.015em;
  line-height: 1.2;
  margin: 0;
  white-space: nowrap;
}

.aw-dt__badge {
  background: var(--dt-subtle);
  border: 0.5px solid var(--dt-border);
  border-radius: 9999px;
  color: var(--dt-muted);
  font-family: var(--ds-font-mono, ui-monospace, SFMono-Regular, Menlo, monospace);
  font-size: 10px;
  font-weight: 600;
  line-height: 1.2;
  padding: 2px 7px;
  white-space: nowrap;
}

.aw-dt__badge.is-active {
  background: var(--dt-primary-bg);
  border-color: var(--dt-primary-bg);
  color: var(--dt-primary-text);
}

.aw-dt__close {
  align-items: center;
  background: transparent;
  border: 0.5px solid transparent;
  border-radius: 7px;
  color: var(--dt-muted);
  cursor: pointer;
  display: inline-flex;
  height: 26px;
  justify-content: center;
  padding: 0;
  width: 26px;
}

.aw-dt__close:hover {
  background: var(--dt-hover);
  color: var(--dt-text);
}

.aw-dt__body {
  display: flex;
  flex: 1 1 auto;
  flex-direction: column;
  min-height: 0;
  overflow: hidden;
}

.aw-dt-scrim {
  background: rgb(0 0 0 / 0.16);
  inset: 0;
  opacity: 0;
  pointer-events: none;
  position: absolute;
  transition: opacity var(--dur-base) var(--ease-out-expo);
  z-index: 44;
}

.aw-dt-scrim.is-open {
  opacity: 1;
  pointer-events: auto;
}

.aw-dt__nav {
  background: var(--dt-subtle);
  border: 0.5px solid var(--dt-border);
  border-radius: 9px;
  display: grid;
  flex-shrink: 0;
  gap: 2px;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  margin: 10px 14px 4px;
  padding: 2px;
  position: relative;
}

.aw-dt__nav-thumb {
  background: var(--dt-primary-bg);
  border-radius: 7px;
  bottom: 2px;
  left: 0;
  pointer-events: none;
  position: absolute;
  top: 2px;
  transition:
    transform var(--dur-fast) var(--ease-spring),
    width var(--dur-fast) var(--ease-spring);
  z-index: 0;
}

.aw-dt__nav-btn {
  background: transparent;
  border: 0;
  border-radius: 7px;
  color: var(--dt-muted);
  cursor: pointer;
  font: inherit;
  font-size: 11px;
  font-weight: 500;
  padding: 5px 6px;
  position: relative;
  transition: color var(--dur-micro) var(--ease-swift);
  white-space: nowrap;
  z-index: 1;
}

.aw-dt__nav-btn:hover:not(.is-active) {
  color: var(--dt-text);
}

.aw-dt__nav-btn.is-active {
  color: var(--dt-primary-text);
  font-weight: 600;
}

.aw-dt__scroll {
  display: flex;
  flex: 1 1 auto;
  flex-direction: column;
  min-height: 0;
  overflow-x: hidden;
  overflow-y: auto;
  padding: 0 14px 16px;
  scrollbar-color: rgb(140 140 155 / 0.35) transparent;
  scrollbar-width: thin;
}

.aw-dt__section {
  border-bottom: 0.5px solid var(--dt-border);
  display: flex;
  flex-direction: column;
  gap: 8px;
  padding: 12px 0;
}

.aw-dt__section--last {
  border-bottom: 0;
}

.aw-dt__row {
  align-items: center;
  display: flex;
  flex-wrap: wrap;
  gap: 6px;
  justify-content: space-between;
}

.aw-dt__label {
  color: var(--dt-text);
  font-size: 11.5px;
  font-weight: 600;
}

.aw-dt__hint {
  color: var(--dt-muted);
  font-size: 11px;
  line-height: 1.45;
  margin: 0;
}

.aw-dt__chips {
  display: flex;
  flex-wrap: wrap;
  gap: 4px;
}

.aw-dt__btn {
  align-items: center;
  background: var(--dt-subtle);
  border: 0.5px solid var(--dt-border);
  border-radius: 6px;
  color: var(--dt-text);
  cursor: pointer;
  display: inline-flex;
  font: inherit;
  font-size: 11.5px;
  font-weight: 500;
  gap: 5px;
  justify-content: center;
  padding: 5px 10px;
  transition:
    background-color var(--dur-micro) var(--ease-swift),
    border-color var(--dur-micro) var(--ease-swift),
    opacity var(--dur-micro) var(--ease-swift);
}

.aw-dt__btn:hover:not(:disabled) {
  background: var(--dt-hover);
}

.aw-dt__btn:disabled {
  cursor: not-allowed;
  opacity: 0.55;
}

.aw-dt__btn--xs {
  font-size: 11px;
  padding: 3px 7px;
}

.aw-dt__btn--primary {
  background: var(--dt-primary-bg);
  border-color: var(--dt-primary-bg);
  color: var(--dt-primary-text);
  font-weight: 600;
}

.aw-dt__btn--primary:hover:not(:disabled) {
  opacity: 0.9;
}

.aw-dt__select,
.aw-dt__textarea {
  background: var(--dt-subtle);
  border: 0.5px solid var(--dt-border);
  border-radius: 7px;
  color: var(--dt-text);
  font-family: var(--ds-font-mono, ui-monospace, SFMono-Regular, Menlo, monospace);
  font-size: 11.5px;
  line-height: 1.45;
  padding: 7px 9px;
  width: 100%;
}

.aw-dt__textarea {
  resize: vertical;
}

.aw-dt__pre {
  background: var(--dt-subtle);
  border: 0.5px solid var(--dt-border);
  border-radius: 7px;
  color: var(--dt-text);
  font-family: var(--ds-font-mono, ui-monospace, SFMono-Regular, Menlo, monospace);
  font-size: 11px;
  line-height: 1.45;
  margin: 0;
  max-height: 13rem;
  overflow: auto;
  padding: 8px 9px;
  white-space: pre-wrap;
  word-break: break-word;
}

.aw-dt__pre--tall {
  max-height: 18rem;
}

.aw-dt__preview {
  background: var(--dt-subtle);
  border: 0.5px solid var(--dt-border);
  border-radius: 7px;
  display: flex;
  flex-direction: column;
  gap: 6px;
  padding: 7px;
}

.aw-dt__preview-img {
  background: var(--dt-bg);
  border: 0.5px solid var(--dt-border);
  border-radius: 5px;
  display: block;
  height: auto;
  max-height: 12rem;
  object-fit: contain;
  width: 100%;
}

.aw-dt__schema-tabs {
  background: var(--dt-subtle);
  border: 0.5px solid var(--dt-border);
  border-radius: 7px;
  display: flex;
  flex-wrap: wrap;
  gap: 2px;
  padding: 2px;
}

.aw-dt__schema-tab {
  background: transparent;
  border: 0;
  border-radius: 5px;
  color: var(--dt-muted);
  cursor: pointer;
  font: inherit;
  font-size: 11px;
  font-weight: 500;
  padding: 4px 8px;
}

.aw-dt__schema-tab:hover:not(.is-active) {
  color: var(--dt-text);
}

.aw-dt__schema-tab.is-active {
  background: var(--dt-primary-bg);
  color: var(--dt-primary-text);
  font-weight: 600;
}

.aw-dt__upload {
  align-items: center;
  background: var(--dt-subtle);
  border: 0.5px solid var(--dt-border);
  border-radius: 6px;
  color: var(--dt-text);
  cursor: pointer;
  display: inline-flex;
  font-size: 11px;
  font-weight: 500;
  gap: 4px;
  padding: 3px 8px;
  position: relative;
}

.aw-dt__upload:hover {
  background: var(--dt-hover);
}

.aw-dt__upload input {
  cursor: pointer;
  height: 100%;
  inset: 0;
  opacity: 0;
  position: absolute;
  width: 100%;
}

.aw-dt__sessions {
  display: flex;
  flex-direction: column;
  gap: 5px;
  list-style: none;
  margin: 0;
  padding: 0;
}

.aw-dt__session {
  align-items: center;
  background: var(--dt-subtle);
  border: 0.5px solid var(--dt-border);
  border-radius: 7px;
  display: flex;
  gap: 8px;
  justify-content: space-between;
  padding: 6px 8px;
}

.aw-dt__session-meta {
  display: flex;
  flex-direction: column;
  min-width: 0;
}

.aw-dt__session-title {
  color: var(--dt-text);
  font-size: 11.5px;
  font-weight: 600;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.aw-dt__session-sub {
  color: var(--dt-muted);
  font-family: var(--ds-font-mono, ui-monospace, SFMono-Regular, Menlo, monospace);
  font-size: 10.5px;
}

.aw-dt__saved {
  background: var(--dt-subtle);
  border: 0.5px solid var(--dt-border);
  border-radius: 7px;
  color: var(--dt-muted);
  font-size: 11px;
  padding: 6px 8px;
}

.aw-dt__saved code {
  color: var(--dt-text);
  font-family: var(--ds-font-mono, ui-monospace, SFMono-Regular, Menlo, monospace);
}

.aw-dt__switch {
  align-items: flex-start;
  color: var(--dt-text);
  cursor: pointer;
  display: flex;
  font-size: 11.5px;
  gap: 7px;
  line-height: 1.45;
}

.aw-dt__switch input {
  accent-color: var(--dt-primary-bg);
  cursor: pointer;
  flex: 0 0 auto;
  margin-top: 2px;
}

.aw-dt__switch code {
  background: var(--dt-subtle);
  border: 0.5px solid var(--dt-border);
  border-radius: 4px;
  color: var(--dt-text);
  font-family: var(--ds-font-mono, ui-monospace, SFMono-Regular, Menlo, monospace);
  font-size: 10.5px;
  padding: 0 4px;
}

.aw-dt__close:focus-visible,
.aw-dt__nav-btn:focus-visible,
.aw-dt__btn:focus-visible,
.aw-dt__schema-tab:focus-visible,
.aw-dt__select:focus-visible,
.aw-dt__textarea:focus-visible,
.aw-dt__pre:focus-visible,
.aw-dt__upload:focus-within,
.aw-dt__switch input:focus-visible {
  outline: 2px solid var(--dt-text);
  outline-offset: 1px;
}

@media (max-width: 768px) {
  .aw-dt {
    max-width: none;
    width: 100%;
  }
}
</style>
