<script setup lang="ts">
import { computed, onBeforeUnmount, ref } from "vue"
import { OfficeIcon } from "@arcships/vue-ui"
import { useSiteLocale } from "../site-theme"

type PkgManager = "pnpm" | "npm" | "yarn" | "bun"

const props = withDefaults(
  defineProps<{
    packages: string[]
    dev?: boolean
    title?: string
  }>(),
  {
    dev: false,
    title: undefined,
  },
)

const { t } = useSiteLocale()
const managers: PkgManager[] = ["pnpm", "npm", "yarn", "bun"]
const active = ref<PkgManager>("pnpm")
const copied = ref(false)
let copyTimer: ReturnType<typeof setTimeout> | null = null

const commandParts = computed(() => {
  const pkgList = props.packages.join(" ")
  switch (active.value) {
    case "pnpm":
      return { verb: `pnpm add${props.dev ? " -D" : ""}`, pkgs: pkgList }
    case "npm":
      return { verb: `npm install${props.dev ? " -D" : ""}`, pkgs: pkgList }
    case "yarn":
      return { verb: `yarn add${props.dev ? " -D" : ""}`, pkgs: pkgList }
    case "bun":
      return { verb: `bun add${props.dev ? " -d" : ""}`, pkgs: pkgList }
  }
})

const command = computed(() => `${commandParts.value.verb} ${commandParts.value.pkgs}`)

async function copyCommand() {
  try {
    await navigator.clipboard.writeText(command.value)
  } catch {
    const area = document.createElement("textarea")
    area.value = command.value
    area.setAttribute("readonly", "")
    area.style.position = "fixed"
    area.style.opacity = "0"
    document.body.appendChild(area)
    area.select()
    document.execCommand("copy")
    document.body.removeChild(area)
  }
  copied.value = true
  if (copyTimer) clearTimeout(copyTimer)
  copyTimer = setTimeout(() => {
    copied.value = false
  }, 1800)
}

onBeforeUnmount(() => {
  if (copyTimer) clearTimeout(copyTimer)
})
</script>

<template>
  <div class="dit">
    <div class="dit-tabs" role="tablist" :aria-label="title || t('包管理器', 'Package manager')">
      <button
        v-for="mgr in managers"
        :key="mgr"
        type="button"
        role="tab"
        :aria-selected="active === mgr"
        :class="['dit-tab', { 'is-active': active === mgr }]"
        @click="active = mgr"
      >
        <!-- Crisp 13×13 monochrome/subtle inline SVG glyph per package manager -->
        <svg v-if="mgr === 'pnpm'" viewBox="0 0 16 16" width="13" height="13" fill="currentColor" class="dit-icon" aria-hidden="true">
          <rect x="1.5" y="1.5" width="3.8" height="3.8" rx="0.5" />
          <rect x="6.1" y="1.5" width="3.8" height="3.8" rx="0.5" />
          <rect x="10.7" y="1.5" width="3.8" height="3.8" rx="0.5" />
          <rect x="6.1" y="6.1" width="3.8" height="3.8" rx="0.5" opacity="0.72" />
          <rect x="10.7" y="6.1" width="3.8" height="3.8" rx="0.5" />
          <rect x="1.5" y="10.7" width="3.8" height="3.8" rx="0.5" opacity="0.72" />
          <rect x="6.1" y="10.7" width="3.8" height="3.8" rx="0.5" opacity="0.72" />
          <rect x="10.7" y="10.7" width="3.8" height="3.8" rx="0.5" opacity="0.72" />
        </svg>
        <svg v-else-if="mgr === 'npm'" viewBox="0 0 16 16" width="13" height="13" fill="currentColor" class="dit-icon" aria-hidden="true">
          <path d="M1.5 2.5h13v11h-3.1V5.6H8.1v7.9H1.5V2.5Z" />
        </svg>
        <svg v-else-if="mgr === 'yarn'" viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor" stroke-width="1.35" stroke-linecap="round" stroke-linejoin="round" class="dit-icon" aria-hidden="true">
          <circle cx="8" cy="8" r="5.6" />
          <path d="M3.6 6.2c2.4.2 4.6 1.5 6.3 3.7" />
          <path d="M4.6 11.4c1.6-1.8 4-3.1 6.9-3.3" />
          <path d="M7.8 2.5c-.5 2.2.1 4.8 1.9 7.2" />
        </svg>
        <svg v-else viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor" stroke-width="1.35" stroke-linecap="round" stroke-linejoin="round" class="dit-icon" aria-hidden="true">
          <path d="M8 2.4c3.4 0 6 2.3 6 5.4 0 3.2-2.6 5.6-6 5.6s-6-2.4-6-5.6c0-3.1 2.6-5.4 6-5.4Z" />
          <path d="M6.4 8.2h.01M9.6 8.2h.01" stroke-width="1.8" />
          <path d="M6.8 10.4c.7.5 1.7.5 2.4 0" />
        </svg>
        <span>{{ mgr }}</span>
      </button>
    </div>

    <div class="dit-body">
      <div class="dit-cmd-row">
        <div class="dit-cmd">
          <span class="dit-prompt" aria-hidden="true">$</span>
          <code><span class="dit-verb">{{ commandParts.verb }}</span> <span class="dit-pkgs">{{ commandParts.pkgs }}</span></code>
        </div>
        <button
          type="button"
          class="dit-copy"
          :aria-label="copied ? t('已复制', 'Copied') : t('复制命令', 'Copy command')"
          :title="copied ? t('已复制', 'Copied') : t('复制命令', 'Copy command')"
          @click="copyCommand"
        >
          <Transition name="site-icon-pop" mode="out-in">
            <OfficeIcon :key="copied ? 'check' : 'copy'" :name="copied ? 'check' : 'copy'" :size="14" />
          </Transition>
        </button>
      </div>
    </div>
  </div>
</template>

<style scoped>
.dit {
  border: 1px solid var(--site-grid-line);
  border-radius: 10px;
  background: var(--site-code-bg);
  overflow: hidden;
  width: 100%;
  min-width: 0;
}

.dit-tabs {
  display: flex;
  align-items: stretch;
  gap: 18px;
  height: 42px;
  padding: 0 18px;
  border-bottom: 1px solid var(--site-grid-line);
  overflow-x: auto;
  scrollbar-width: none;
}

.dit-tabs::-webkit-scrollbar {
  display: none;
}

.dit-tab {
  position: relative;
  display: inline-flex;
  align-items: center;
  gap: 6px;
  padding: 0;
  font-size: 13px;
  font-weight: 500;
  color: var(--site-text-muted);
  white-space: nowrap;
  flex-shrink: 0;
  transition: color 140ms ease;
}

.dit-tab:hover {
  color: var(--site-text-secondary);
}

.dit-tab.is-active {
  color: var(--site-text);
}

.dit-tab.is-active::after {
  content: "";
  position: absolute;
  left: 0;
  right: 0;
  bottom: -1px;
  height: 2px;
  background: var(--site-text);
}

.dit-icon {
  opacity: 0.58;
  flex-shrink: 0;
  transition: opacity 140ms ease;
}

.dit-tab:hover .dit-icon,
.dit-tab.is-active .dit-icon {
  opacity: 0.92;
}

.dit-body {
  padding: 13px 16px;
}

.dit-cmd-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
}

.dit-cmd {
  display: flex;
  align-items: center;
  flex: 1 1 auto;
  gap: 9px;
  min-width: 0;
  overflow-x: auto;
  -webkit-overflow-scrolling: touch;
  scrollbar-width: none;
  padding-right: 6px;
  font-family: var(--site-font-mono);
  font-size: 13px;
  line-height: 1.5;
  white-space: nowrap;
}

.dit-cmd::-webkit-scrollbar {
  display: none;
}

.dit-prompt {
  color: var(--site-text-muted);
  opacity: 0.7;
  user-select: none;
  flex-shrink: 0;
}

.dit-verb {
  color: var(--site-text);
}

.dit-pkgs {
  color: color-mix(in srgb, var(--fmt-docx) 58%, var(--site-text));
}

[data-site-theme="light"] .dit-pkgs {
  color: color-mix(in srgb, var(--fmt-docx) 68%, var(--site-text));
}

.dit-copy {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 26px;
  height: 26px;
  flex-shrink: 0;
  border-radius: 6px;
  border: 0;
  background: transparent;
  color: var(--site-text);
  opacity: 0.45;
  transition: opacity 140ms ease, background-color 140ms ease;
}

.dit-copy:hover {
  opacity: 1;
  background: var(--site-chip-bg);
}

@media (max-width: 640px) {
  .dit-tabs {
    padding: 0 14px;
    gap: 14px;
  }
  .dit-body {
    padding: 12px 14px;
  }
  .dit-cmd {
    font-size: 12px;
    padding-right: 20px;
    mask-image: linear-gradient(to right, black 0%, black calc(100% - 24px), transparent 100%);
    -webkit-mask-image: linear-gradient(to right, black 0%, black calc(100% - 24px), transparent 100%);
  }
}
</style>
