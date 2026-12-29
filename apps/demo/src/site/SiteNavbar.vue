<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref, watch, type ComponentPublicInstance } from "vue"
import { useRoute } from "vue-router"
import { OfficeIcon } from "@arcships/vue-ui"
import {
  ALL_DEMOS,
  NAV_DEMO_GROUPS,
  RELEASES_URL,
  REPO_URL,
  SHOWCASE_DEMOS,
  SITE_VERSION,
} from "./site-data"
import { formatAccentColor, isPortalRoute, useSiteLocale, useSiteTheme } from "./site-theme"
import { studioActionsTarget } from "./studio-shell-state"

const emit = defineEmits<{
  (e: "open-search"): void
}>()

const route = useRoute()
const { isDark, toggleTheme } = useSiteTheme()
const { isZh, toggleLocale, t } = useSiteLocale()

const isPortal = computed(() => isPortalRoute(route.path))
const mobileOpen = ref(false)
const demosMenuOpen = ref(false)
const versionMenuOpen = ref(false)
const switcherOpen = ref(false)
const demosWrapRef = ref<HTMLElement | null>(null)
const versionWrapRef = ref<HTMLElement | null>(null)
const switcherWrapRef = ref<HTMLElement | null>(null)
const studioActionsEl = ref<HTMLElement | null>(null)

function bindStudioActions(el: Element | ComponentPublicInstance | null) {
  const node = el instanceof HTMLElement ? el : null
  if (
    studioActionsEl.value &&
    studioActionsEl.value !== node &&
    studioActionsTarget.value === studioActionsEl.value
  ) {
    studioActionsTarget.value = null
  }
  studioActionsEl.value = node
  studioActionsTarget.value = node
}

function basePath(path: string): string {
  return path.split("?")[0] || path
}

const groupedDemos = computed(() =>
  NAV_DEMO_GROUPS.map((g) => ({
    ...g,
    items: SHOWCASE_DEMOS.filter((d) => d.showcaseCategory === g.category),
  })),
)

const currentDemo = computed(() =>
  ALL_DEMOS.find((d) => basePath(d.path) === route.path),
)

function closeAllMenus() {
  demosMenuOpen.value = false
  versionMenuOpen.value = false
  switcherOpen.value = false
  mobileOpen.value = false
}

function handleOutsideClick(event: MouseEvent) {
  const node = event.target as Node | null
  if (demosMenuOpen.value && demosWrapRef.value && node && !demosWrapRef.value.contains(node)) {
    demosMenuOpen.value = false
  }
  if (versionMenuOpen.value && versionWrapRef.value && node && !versionWrapRef.value.contains(node)) {
    versionMenuOpen.value = false
  }
  if (switcherOpen.value && switcherWrapRef.value && node && !switcherWrapRef.value.contains(node)) {
    switcherOpen.value = false
  }
}

function handleKeydown(event: KeyboardEvent) {
  if (event.key === "Escape") {
    demosMenuOpen.value = false
    versionMenuOpen.value = false
    switcherOpen.value = false
    mobileOpen.value = false
  }
}

watch(
  () => route.fullPath,
  () => {
    closeAllMenus()
  },
)

onMounted(() => {
  document.addEventListener("mousedown", handleOutsideClick)
  document.addEventListener("keydown", handleKeydown)
})

onBeforeUnmount(() => {
  document.removeEventListener("mousedown", handleOutsideClick)
  document.removeEventListener("keydown", handleKeydown)
  if (studioActionsEl.value && studioActionsTarget.value === studioActionsEl.value) {
    studioActionsTarget.value = null
  }
})
</script>

<template>
  <!-- Official Portal Header (68px architectural navbar) -->
  <header v-if="isPortal" class="sn-portal site-portal">
    <div class="sn-portal-inner">
      <div class="sn-left">
        <router-link to="/" class="sn-brand" @click="closeAllMenus">
          <svg
            viewBox="0 0 24 24"
            width="22"
            height="22"
            fill="none"
            class="sn-logo-svg"
            aria-hidden="true"
          >
            <path d="M12 2L21 7V17L12 22L3 17V7L12 2Z" stroke="currentColor" stroke-width="1.8" />
            <path d="M12 7L17 9.8V15.2L12 18L7 15.2V9.8L12 7Z" fill="currentColor" fill-opacity="0.16" stroke="currentColor" stroke-width="1.4" />
            <circle cx="12" cy="12.5" r="2" style="fill: var(--fmt-docx)" />
          </svg>
          <span class="sn-brand-name">Agentic Office UI</span>
        </router-link>

        <nav class="sn-nav" :aria-label="t('主导航', 'Main navigation')">
          <router-link
            to="/docs/getting-started"
            :class="['sn-link', { 'is-active': route.path.startsWith('/docs') && route.params.slug !== 'office-agent' && !String(route.params.slug || '').startsWith('api-') && route.params.slug !== 'agent-tool-schema' && route.params.slug !== 'packages' }]"
          >
            {{ t("文档", "Docs") }}
          </router-link>

          <!-- Demos dropdown -->
          <div
            ref="demosWrapRef"
            class="sn-dropdown-wrap"
            @mouseenter="demosMenuOpen = true"
            @mouseleave="demosMenuOpen = false"
          >
            <div class="sn-link-combo">
              <router-link
                to="/demos"
                :class="['sn-link', { 'is-active': route.path === '/demos' }]"
              >
                {{ t("在线演示", "Demos") }}
              </router-link>
              <button
                type="button"
                class="sn-caret-btn"
                :aria-expanded="demosMenuOpen"
                :aria-label="t('展开演示目录', 'Toggle demos menu')"
                @click.stop="demosMenuOpen = !demosMenuOpen; versionMenuOpen = false"
              >
                <OfficeIcon
                  name="chevron-down"
                  :size="13"
                  :class="demosMenuOpen ? 'sn-caret-svg is-open' : 'sn-caret-svg'"
                />
              </button>
            </div>

            <Transition name="site-pop">
              <div v-if="demosMenuOpen" class="sn-mega" role="menu">
                <div class="sn-mega-grid">
                  <div v-for="group in groupedDemos" :key="group.category" class="sn-mega-col">
                    <div class="sn-mega-head">
                      <span
                        v-if="group.accent !== 'neutral'"
                        class="sn-dot"
                        :style="{ background: formatAccentColor(group.accent) }"
                      />
                      <span>{{ t(group.labelZh, group.labelEn) }}</span>
                    </div>
                    <router-link
                      v-for="item in group.items"
                      :key="item.path"
                      :to="item.path"
                      class="sn-mega-link"
                      role="menuitem"
                      @click="demosMenuOpen = false"
                    >
                      <OfficeIcon
                        :name="item.icon || 'file-text'"
                        :size="16"
                        icon-style="layered"
                        trigger="hover"
                        class="sn-mega-icon"
                        :style="{ color: item.accent === 'neutral' ? 'var(--site-text-secondary)' : formatAccentColor(item.accent) }"
                      />
                      <span>{{ item.title }}</span>
                    </router-link>
                  </div>
                </div>
                <div class="sn-mega-foot">
                  <router-link to="/demos" class="sn-mega-all" @click="demosMenuOpen = false">
                    <span>{{ t("浏览全部 9 个精选在线演示", "Browse all 9 curated live demos") }}</span>
                    <OfficeIcon name="arrow-right" :size="14" />
                  </router-link>
                </div>
              </div>
            </Transition>
          </div>

          <router-link
            to="/docs/office-agent"
            :class="['sn-link', { 'is-active': route.path === '/docs/office-agent' }]"
          >
            Agent &amp; MCP
          </router-link>

          <router-link
            to="/docs/api-components"
            :class="['sn-link', { 'is-active': route.path.startsWith('/docs/api-') || route.path === '/docs/agent-tool-schema' || route.path === '/docs/packages' }]"
          >
            {{ t("API 参考", "API") }}
          </router-link>

          <!-- Version dropdown (clean inline nav trigger) -->
          <div
            ref="versionWrapRef"
            class="sn-dropdown-wrap"
            @mouseenter="versionMenuOpen = true"
            @mouseleave="versionMenuOpen = false"
          >
            <button
              type="button"
              class="sn-version-btn"
              :aria-expanded="versionMenuOpen"
              @click="versionMenuOpen = !versionMenuOpen; demosMenuOpen = false"
            >
              <span>{{ SITE_VERSION }}</span>
              <OfficeIcon
                name="chevron-down"
                :size="13"
                :class="versionMenuOpen ? 'sn-caret-svg is-open' : 'sn-caret-svg'"
              />
            </button>

            <Transition name="site-pop">
              <div v-if="versionMenuOpen" class="sn-pop" role="menu">
                <router-link to="/docs/scenarios-recipes" class="sn-pop-item" role="menuitem" @click="versionMenuOpen = false">
                  <span>{{ t("使用场景与技巧", "Scenarios & Recipes") }}</span>
                </router-link>
                <router-link to="/docs/packages" class="sn-pop-item" role="menuitem" @click="versionMenuOpen = false">
                  <span>{{ t("12 个公开包", "12 Public Packages") }}</span>
                </router-link>
                <router-link to="/docs/benchmarks" class="sn-pop-item" role="menuitem" @click="versionMenuOpen = false">
                  <span>{{ t("开源 Benchmark", "Benchmarks") }}</span>
                </router-link>
                <router-link to="/docs/changelog-migration" class="sn-pop-item" role="menuitem" @click="versionMenuOpen = false">
                  <span>{{ t("更新日志", "Changelog") }}</span>
                </router-link>
                <a :href="RELEASES_URL" target="_blank" rel="noopener noreferrer" class="sn-pop-item" role="menuitem">
                  <span>GitHub Releases</span>
                  <OfficeIcon name="arrow-up-right" :size="13" />
                </a>
              </div>
            </Transition>
          </div>
        </nav>
      </div>

      <div class="sn-right">
        <button
          type="button"
          class="sn-search-pill"
          :aria-label="t('搜索文档与演示', 'Search docs and demos')"
          @click="emit('open-search')"
        >
          <OfficeIcon name="search" :size="14" />
          <span class="sn-search-label">{{ t("搜索", "Search") }}</span>
          <kbd class="sn-kbd">Ctrl K</kbd>
        </button>

        <button
          type="button"
          class="sn-theme-switch"
          role="switch"
          :aria-checked="!isDark"
          :aria-label="isDark ? t('切换到浅色主题', 'Switch to light theme') : t('切换到深色主题', 'Switch to dark theme')"
          :title="isDark ? t('浅色模式', 'Light mode') : t('深色模式', 'Dark mode')"
          @click="toggleTheme"
        >
          <span :class="['sn-theme-knob', { 'is-light': !isDark }]" aria-hidden="true">
            <OfficeIcon :name="isDark ? 'moon' : 'sun'" :size="11" />
          </span>
        </button>

        <button
          type="button"
          class="sn-lang-btn"
          :aria-label="t('Switch language to English', '切换为中文')"
          @click="toggleLocale"
        >
          {{ isZh ? "EN" : "中" }}
        </button>

        <a
          :href="REPO_URL"
          target="_blank"
          rel="noopener noreferrer"
          class="sn-icon-btn sn-hide-sm"
          aria-label="GitHub"
          title="GitHub"
        >
          <svg viewBox="0 0 24 24" width="16" height="16" fill="currentColor" aria-hidden="true">
            <path d="M12 2C6.477 2 2 6.484 2 12.017c0 4.425 2.865 8.18 6.839 9.504.5.092.682-.217.682-.483 0-.237-.008-.868-.013-1.703-2.782.605-3.369-1.343-3.369-1.343-.454-1.158-1.11-1.466-1.11-1.466-.908-.62.069-.608.069-.608 1.003.07 1.53 1.032 1.53 1.032.892 1.53 2.341 1.088 2.91.832.092-.647.35-1.088.636-1.338-2.22-.253-4.555-1.113-4.555-4.951 0-1.093.39-1.988 1.029-2.688-.103-.253-.446-1.272.098-2.65 0 0 .84-.27 2.75 1.026A9.564 9.564 0 0 1 12 6.844a9.59 9.59 0 0 1 2.504.337c1.909-1.296 2.747-1.027 2.747-1.027.546 1.379.202 2.398.1 2.651.64.7 1.028 1.595 1.028 2.688 0 3.848-2.339 4.695-4.566 4.943.359.309.678.92.678 1.855 0 1.338-.012 2.419-.012 2.747 0 .268.18.58.688.482A10.02 10.02 0 0 0 22 12.017C22 6.484 17.522 2 12 2Z" />
          </svg>
        </a>

        <button
          type="button"
          class="sn-icon-btn sn-mobile-toggle"
          :aria-expanded="mobileOpen"
          :aria-label="mobileOpen ? t('关闭菜单', 'Close menu') : t('打开菜单', 'Open menu')"
          @click="mobileOpen = !mobileOpen"
        >
          <OfficeIcon v-if="mobileOpen" name="x" :size="18" />
          <OfficeIcon v-else name="menu" :size="18" />
        </button>
      </div>
    </div>

    <!-- Mobile Drawer -->
    <Transition name="site-drawer">
      <div v-if="mobileOpen" class="sn-drawer">
        <div class="sn-drawer-inner">
          <router-link to="/docs/getting-started" class="sn-drawer-link">{{ t("文档指引", "Documentation") }}</router-link>
          <router-link to="/docs/scenarios-recipes" class="sn-drawer-link">{{ t("使用场景与技巧", "Scenarios & Recipes") }}</router-link>
          <router-link to="/demos" class="sn-drawer-link">{{ t("全部在线演示 (9)", "All Live Demos (9)") }}</router-link>
          <router-link to="/docs/office-agent" class="sn-drawer-link">Agent &amp; MCP</router-link>
          <router-link to="/docs/api-components" class="sn-drawer-link">{{ t("API 参考", "API Reference") }}</router-link>
          <router-link to="/docs/benchmarks" class="sn-drawer-link">{{ t("开源 Benchmark", "Benchmarks") }}</router-link>
          <router-link to="/docs/agent-tool-schema" class="sn-drawer-link">Tool Schema</router-link>
          <router-link to="/docs/changelog-migration" class="sn-drawer-link">{{ t("更新日志", "Changelog") }} · {{ SITE_VERSION }}</router-link>
          <a :href="REPO_URL" target="_blank" rel="noopener noreferrer" class="sn-drawer-link">
            <span>GitHub</span>
            <OfficeIcon name="arrow-up-right" :size="14" />
          </a>
          <div class="sn-drawer-formats">
            <router-link to="/docx-editor" class="sn-fmt-chip" style="--fc: var(--fmt-docx)">DOCX</router-link>
            <router-link to="/xlsx-editor" class="sn-fmt-chip" style="--fc: var(--fmt-xlsx)">XLSX</router-link>
            <router-link to="/pptx-editor" class="sn-fmt-chip" style="--fc: var(--fmt-pptx)">PPTX</router-link>
            <router-link to="/pdf-editor" class="sn-fmt-chip" style="--fc: var(--fmt-pdf)">PDF</router-link>
            <router-link to="/ofd-editor" class="sn-fmt-chip" style="--fc: var(--fmt-ofd)">OFD</router-link>
          </div>
        </div>
      </div>
    </Transition>
  </header>

  <!-- Compact Unified Studio Demo Chrome Bar (46px, light + dark aware) -->
  <nav v-else class="sn-demo" aria-label="Demo navigation">
    <div class="sn-demo-left">
      <router-link to="/" class="sn-demo-back">
        <OfficeIcon name="chevron-left" :size="13" />
        <span>{{ t("官网", "Site") }}</span>
      </router-link>
      <span class="sn-demo-sep" aria-hidden="true" />

      <div ref="switcherWrapRef" class="sn-switcher-wrap">
        <button
          type="button"
          class="sn-switcher-trigger"
          :aria-expanded="switcherOpen"
          aria-haspopup="menu"
          :aria-label="t('切换演示', 'Switch demo')"
          @click="switcherOpen = !switcherOpen"
        >
          <OfficeIcon
            :name="currentDemo?.icon || 'layers'"
            :size="15"
            icon-style="layered"
            trigger="hover"
            :class="`sn-switcher-ico sn-fmt--${currentDemo?.accent || 'neutral'}`"
          />
          <span class="sn-switcher-title">{{ currentDemo?.title || route.path }}</span>
          <OfficeIcon
            name="chevron-down"
            :size="13"
            :class="switcherOpen ? 'sn-switcher-caret sn-caret-svg is-open' : 'sn-switcher-caret sn-caret-svg'"
          />
        </button>

        <Transition name="site-pop">
          <div v-if="switcherOpen" class="sn-switcher-pop" role="menu">
            <div v-for="group in groupedDemos" :key="group.category" class="sn-switcher-group">
              <div class="sn-switcher-group-label">{{ t(group.labelZh, group.labelEn) }}</div>
              <router-link
                v-for="item in group.items"
                :key="item.path"
                :to="item.path"
                :class="['sn-switcher-item', { 'is-active': basePath(item.path) === route.path }]"
                role="menuitem"
                @click="switcherOpen = false"
              >
                <OfficeIcon
                  :name="item.icon || 'file-text'"
                  :size="15"
                  icon-style="layered"
                  trigger="hover"
                  :class="`sn-switcher-item-ico sn-fmt--${item.accent}`"
                />
                <span class="sn-switcher-item-label">{{ item.title }}</span>
                <OfficeIcon
                  v-if="basePath(item.path) === route.path"
                  name="check"
                  :size="13"
                  class="sn-switcher-check"
                />
              </router-link>
            </div>
            <div class="sn-switcher-foot">
              <router-link to="/demos" class="sn-switcher-all" @click="switcherOpen = false">
                <span>{{ t("浏览全部 9 个精选演示", "Browse all 9 demos") }}</span>
                <OfficeIcon name="arrow-right" :size="13" />
              </router-link>
            </div>
          </div>
        </Transition>
      </div>
    </div>

    <div :ref="bindStudioActions" id="studio-demo-actions" class="sn-demo-actions" />

    <div class="sn-demo-right">
      <span class="sn-demo-sep sn-demo-util-sep" aria-hidden="true" />
      <router-link to="/demos" :class="['sn-demo-navlink', { 'is-active': route.path === '/demos' }]">
        {{ t("演示", "Demos") }}
      </router-link>
      <router-link to="/docs/getting-started" class="sn-demo-navlink">
        {{ t("文档", "Docs") }}
      </router-link>
      <button
        type="button"
        class="sn-demo-search"
        :title="t('搜索 (Ctrl K)', 'Search (Ctrl K)')"
        :aria-label="t('搜索', 'Search')"
        @click="emit('open-search')"
      >
        <OfficeIcon name="search" :size="13" />
      </button>
    </div>
  </nav>
</template>

<style scoped>
/* ===== Official Portal Navbar (68px) ===== */
.sn-portal {
  position: sticky;
  top: 0;
  z-index: 50;
  background: var(--site-nav-bg);
  backdrop-filter: blur(16px);
  -webkit-backdrop-filter: blur(16px);
  border-bottom: 1px solid var(--site-grid-line);
}

.sn-portal-inner {
  max-width: var(--site-container-max);
  margin: 0 auto;
  height: var(--site-nav-height);
  padding: 0 28px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 20px;
}

.sn-left {
  display: flex;
  align-items: center;
  gap: 32px;
  min-width: 0;
}

.sn-brand {
  display: inline-flex;
  align-items: center;
  gap: 10px;
  white-space: nowrap;
  flex-shrink: 0;
  color: var(--site-text);
}

.sn-brand-name {
  font-size: 15px;
  font-weight: 600;
  letter-spacing: -0.02em;
}

.sn-nav {
  display: flex;
  align-items: center;
  gap: 8px;
}

.sn-link {
  display: inline-flex;
  align-items: center;
  height: 36px;
  padding: 0 10px;
  border-radius: 6px;
  font-size: 14px;
  font-weight: 400;
  color: var(--site-text-secondary);
  white-space: nowrap;
  transition: color 140ms ease;
}

.sn-link:hover,
.sn-link.is-active {
  color: var(--site-text);
}

.sn-dropdown-wrap {
  position: relative;
  display: flex;
  align-items: center;
}

.sn-link-combo {
  display: inline-flex;
  align-items: center;
}

.sn-link-combo .sn-link {
  padding-right: 2px;
}

.sn-caret-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 18px;
  height: 32px;
  margin-left: -1px;
  border-radius: 6px;
  color: var(--site-text-muted);
  transition: color 140ms ease;
}

.sn-caret-btn:hover {
  color: var(--site-text);
}

.sn-caret-svg {
  transition: transform var(--dur-fast, 180ms) var(--ease-spring, cubic-bezier(0.22, 1, 0.36, 1));
}

.sn-caret-svg.is-open {
  transform: rotate(180deg);
}

.sn-version-btn {
  display: inline-flex;
  align-items: center;
  gap: 5px;
  height: 36px;
  padding: 0 10px;
  margin-left: 2px;
  border: 0;
  background: transparent;
  font-size: 14px;
  font-weight: 500;
  color: var(--site-text-secondary);
  white-space: nowrap;
  transition: color 140ms ease;
}

.sn-version-btn:hover {
  color: var(--site-text);
}

/* Mega Dropdown */
.sn-mega {
  position: absolute;
  top: 100%;
  left: -80px;
  margin-top: 10px;
  width: 560px;
  border-radius: 12px;
  border: 1px solid var(--site-grid-line-strong);
  background: var(--site-surface);
  box-shadow: var(--site-shadow-pop);
  overflow: hidden;
  z-index: 60;
}

.sn-mega::before {
  content: "";
  position: absolute;
  top: -12px;
  left: 0;
  right: 0;
  height: 12px;
}

.sn-mega-grid {
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  gap: 16px 14px;
  padding: 18px;
}

.sn-mega-col {
  display: flex;
  flex-direction: column;
  gap: 3px;
}

.sn-mega-head {
  display: flex;
  align-items: center;
  gap: 6px;
  font-size: 11px;
  font-weight: 600;
  text-transform: uppercase;
  letter-spacing: 0.05em;
  color: var(--site-text-muted);
  margin-bottom: 5px;
}

.sn-dot {
  width: 6px;
  height: 6px;
  border-radius: 999px;
  flex-shrink: 0;
}

.sn-mega-link {
  display: flex;
  align-items: center;
  gap: 8px;
  padding: 6px 8px;
  margin: 0 -8px;
  border-radius: 6px;
  font-size: 13px;
  color: var(--site-text-secondary);
  transition: color 120ms ease, background-color 120ms ease;
}

.sn-mega-icon {
  flex-shrink: 0;
}

.sn-mega-link:hover {
  color: var(--site-text);
  background: var(--site-chip-bg);
}

.sn-mega-foot {
  padding: 10px 18px;
  border-top: 1px solid var(--site-grid-line);
  background: var(--site-bg-elevated);
}

.sn-mega-all {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  font-size: 12.5px;
  font-weight: 500;
  color: var(--site-text);
}

.sn-mega-all:hover {
  text-decoration: underline;
  text-underline-offset: 3px;
}

/* Version Popover */
.sn-pop {
  position: absolute;
  top: 100%;
  left: 0;
  margin-top: 10px;
  min-width: 184px;
  padding: 6px;
  border-radius: 10px;
  border: 1px solid var(--site-grid-line-strong);
  background: var(--site-surface);
  box-shadow: var(--site-shadow-pop);
  display: flex;
  flex-direction: column;
  gap: 2px;
  z-index: 60;
}

.sn-pop::before {
  content: "";
  position: absolute;
  top: -12px;
  left: 0;
  right: 0;
  height: 12px;
}

.sn-pop-item {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  padding: 7px 10px;
  border-radius: 6px;
  font-size: 12.5px;
  color: var(--site-text-secondary);
  transition: color 120ms ease, background-color 120ms ease;
}

.sn-pop-item:hover {
  color: var(--site-text);
  background: var(--site-chip-bg);
}

/* Right actions */
.sn-right {
  display: flex;
  align-items: center;
  gap: 8px;
  flex-shrink: 0;
}

.sn-search-pill {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  height: 36px;
  padding: 0 9px 0 12px;
  border-radius: 8px;
  border: 1px solid var(--site-grid-line);
  background: var(--site-code-bg);
  color: var(--site-text-muted);
  font-size: 13px;
  transition: border-color 140ms ease, color 140ms ease;
}

.sn-search-pill:hover {
  border-color: var(--site-grid-line-strong);
  color: var(--site-text);
}

.sn-kbd {
  font-family: var(--site-font-mono);
  font-size: 10.5px;
  padding: 2px 6px;
  border-radius: 4px;
  border: 1px solid var(--site-grid-line);
  background: var(--site-surface);
  color: var(--site-text-muted);
  white-space: nowrap;
}

.sn-theme-switch {
  position: relative;
  display: inline-flex;
  align-items: center;
  width: 42px;
  height: 24px;
  padding: 2px;
  border-radius: 999px;
  border: 1px solid var(--site-grid-line-strong);
  background: var(--site-code-bg);
  color: var(--site-text-secondary);
  flex-shrink: 0;
  transition: border-color 160ms ease, background-color 160ms ease;
}

.sn-theme-switch:hover {
  border-color: var(--site-text-muted);
  color: var(--site-text);
}

.sn-theme-knob {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 18px;
  height: 18px;
  border: 1px solid transparent;
  border-radius: 999px;
  background: var(--site-surface-hover);
  color: var(--site-text);
  box-shadow: 0 1px 2px rgba(0, 0, 0, 0.36);
  transform: translateX(0);
  transition: transform 200ms cubic-bezier(0.22, 1, 0.36, 1), background-color 160ms ease, color 160ms ease, border-color 160ms ease;
}

.sn-theme-knob.is-light {
  transform: translateX(18px);
  background: #ffffff;
  color: #09090b;
  border-color: rgba(0, 0, 0, 0.08);
  box-shadow: 0 1px 3px rgba(0, 0, 0, 0.14);
}

.sn-icon-btn,
.sn-lang-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 34px;
  height: 34px;
  border-radius: 8px;
  border: 1px solid transparent;
  color: var(--site-text-secondary);
  transition: color 140ms ease, background-color 140ms ease;
}

.sn-lang-btn {
  font-size: 12px;
  font-weight: 600;
  font-family: var(--site-font-mono);
}

.sn-icon-btn:hover,
.sn-lang-btn:hover {
  color: var(--site-text);
  background: var(--site-chip-bg);
}

.sn-mobile-toggle {
  display: none;
}

/* Mobile Drawer */
.sn-drawer {
  border-top: 1px solid var(--site-grid-line);
  background: var(--site-bg);
}

.sn-drawer-inner {
  padding: 14px 20px 20px;
  display: flex;
  flex-direction: column;
  gap: 4px;
}

.sn-drawer-link {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 10px 12px;
  border-radius: 8px;
  font-size: 14px;
  font-weight: 500;
  color: var(--site-text-secondary);
}

.sn-drawer-link:hover {
  color: var(--site-text);
  background: var(--site-chip-bg);
}

.sn-drawer-formats {
  display: flex;
  flex-wrap: wrap;
  gap: 8px;
  padding-top: 12px;
  margin-top: 8px;
  border-top: 1px solid var(--site-grid-line);
}

.sn-fmt-chip {
  padding: 6px 12px;
  border-radius: 999px;
  border: 1px solid color-mix(in srgb, var(--fc) 45%, transparent);
  background: color-mix(in srgb, var(--fc) 12%, transparent);
  color: var(--fc);
  font-family: var(--site-font-mono);
  font-size: 11px;
  font-weight: 600;
}

/* ===== Compact Unified Studio Demo Bar (46px) ===== */
.sn-demo {
  --sn-font-sans: "Geist Variable", "Geist", "Noto Sans SC", "PingFang SC", "Microsoft YaHei", ui-sans-serif, system-ui, sans-serif;
  --sn-font-mono: "JetBrains Mono", "Geist Mono", ui-monospace, SFMono-Regular, Menlo, monospace;
  --sn-fs-2xs: 10px;
  --sn-fs-xs: 11px;
  --sn-fs-sm: 12px;
  --sn-r-sm: var(--radius-sm);
  --sn-r-md: var(--radius-md);
  --sn-r-lg: var(--radius-lg);
  --sn-r-pill: 9999px;
  --sn-ease: var(--dur-micro, 130ms) ease;
  --sn-fmt-docx: oklch(0.488 0.168 262.7);
  --sn-fmt-xlsx: oklch(0.511 0.100 165.2);
  --sn-fmt-pptx: oklch(0.583 0.153 44.8);
  --sn-fmt-pdf: oklch(0.537 0.174 22.7);
  --sn-fmt-ofd: oklch(0.482 0.165 9.1);
  --sn-fmt-neutral: var(--muted-foreground);

  position: sticky;
  top: 0;
  z-index: 200;
  height: 46px;
  min-height: 46px;
  padding: 0 12px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  background: color-mix(in oklch, var(--background) 88%, transparent);
  border-bottom: var(--hairline) solid var(--border);
  backdrop-filter: blur(16px);
  -webkit-backdrop-filter: blur(16px);
  color: var(--foreground);
  font-family: var(--sn-font-sans);
  min-width: 0;
}

:root[data-theme="dark"] .sn-demo {
  --sn-fmt-docx: oklch(0.679 0.152 262.6);
  --sn-fmt-xlsx: oklch(0.694 0.128 164.7);
  --sn-fmt-pptx: oklch(0.712 0.136 51.7);
  --sn-fmt-pdf: oklch(0.668 0.144 19.6);
  --sn-fmt-ofd: oklch(0.634 0.154 5.4);
}

.sn-fmt--docx { color: var(--sn-fmt-docx); }
.sn-fmt--xlsx { color: var(--sn-fmt-xlsx); }
.sn-fmt--pptx { color: var(--sn-fmt-pptx); }
.sn-fmt--pdf { color: var(--sn-fmt-pdf); }
.sn-fmt--ofd { color: var(--sn-fmt-ofd); }
.sn-fmt--neutral { color: var(--sn-fmt-neutral); }

.sn-demo-left {
  display: flex;
  align-items: center;
  gap: 8px;
  min-width: 0;
  flex-shrink: 0;
}

.sn-demo-back {
  display: inline-flex;
  align-items: center;
  gap: 5px;
  height: 28px;
  padding: 0 9px;
  border-radius: var(--sn-r-md);
  font-size: var(--sn-fs-sm);
  font-weight: 500;
  color: var(--muted-foreground);
  text-decoration: none;
  border: var(--hairline) solid transparent;
  background: transparent;
  white-space: nowrap;
  transition: background-color var(--sn-ease), color var(--sn-ease);
}

.sn-demo-back:hover {
  background: var(--accent);
  color: var(--foreground);
}

.sn-demo-sep {
  width: var(--hairline);
  height: 16px;
  background: var(--border);
  flex-shrink: 0;
}

/* Custom Studio Demo Switcher Popover */
.sn-switcher-wrap {
  position: relative;
  display: flex;
  align-items: center;
}

.sn-switcher-trigger {
  display: inline-flex;
  align-items: center;
  gap: 7px;
  height: 30px;
  max-width: 210px;
  padding: 0 9px;
  border-radius: var(--sn-r-md);
  border: var(--hairline) solid var(--border);
  background: var(--background);
  color: var(--foreground);
  font-family: inherit;
  font-size: var(--sn-fs-sm);
  font-weight: 500;
  cursor: pointer;
  white-space: nowrap;
  box-shadow: var(--shadow-sm);
  transition: background-color var(--sn-ease), border-color var(--sn-ease);
}

.sn-switcher-trigger:hover {
  background: var(--accent);
  border-color: var(--input);
}

.sn-switcher-trigger:focus-visible {
  outline: 2px solid var(--ring);
  outline-offset: 1px;
}

.sn-switcher-ico {
  flex-shrink: 0;
}

.sn-switcher-title {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.sn-switcher-caret {
  color: var(--muted-foreground);
  flex-shrink: 0;
}

.sn-switcher-pop {
  position: absolute;
  top: calc(100% + 6px);
  left: 0;
  z-index: 210;
  width: 268px;
  padding: 8px;
  border-radius: var(--sn-r-lg);
  border: var(--hairline) solid var(--border);
  background: var(--background);
  color: var(--foreground);
  box-shadow: var(--shadow-md);
  display: flex;
  flex-direction: column;
  gap: 8px;
}

.sn-switcher-group {
  display: flex;
  flex-direction: column;
  gap: 2px;
}

.sn-switcher-group-label {
  padding: 4px 8px 2px;
  font-size: var(--sn-fs-2xs);
  font-weight: 600;
  letter-spacing: 0.04em;
  text-transform: uppercase;
  color: var(--muted-foreground);
}

.sn-switcher-item {
  display: flex;
  align-items: center;
  gap: 8px;
  height: 30px;
  padding: 0 8px;
  border-radius: var(--sn-r-md);
  color: var(--foreground);
  font-size: var(--sn-fs-sm);
  font-weight: 500;
  text-decoration: none;
  transition: background-color var(--sn-ease), color var(--sn-ease);
}

.sn-switcher-item:hover {
  background: var(--accent);
}

.sn-switcher-item.is-active {
  background: var(--accent);
  font-weight: 600;
  box-shadow: var(--shadow-sm);
}

.sn-switcher-item-ico {
  flex-shrink: 0;
}

.sn-switcher-item-label {
  flex: 1 1 auto;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.sn-switcher-check {
  margin-left: auto;
  color: var(--foreground);
  flex-shrink: 0;
}

.sn-switcher-foot {
  padding-top: 6px;
  border-top: var(--hairline) solid var(--border);
}

.sn-switcher-all {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 6px 8px;
  border-radius: var(--sn-r-md);
  font-size: var(--sn-fs-xs);
  font-weight: 500;
  color: var(--muted-foreground);
  text-decoration: none;
  transition: background-color var(--sn-ease), color var(--sn-ease);
}

.sn-switcher-all:hover {
  background: var(--accent);
  color: var(--foreground);
}

/* Contextual Demo Action Slot (Teleport target from DemoStageShell) */
.sn-demo-actions {
  display: flex;
  align-items: center;
  justify-content: flex-end;
  gap: 6px;
  flex: 1 1 auto;
  min-width: 0;
  overflow-x: auto;
  scrollbar-width: none;
}

.sn-demo-actions > :deep(*) {
  flex-shrink: 0;
}

.sn-demo-actions::-webkit-scrollbar {
  display: none;
}

.sn-demo-right {
  display: flex;
  align-items: center;
  gap: 4px;
  flex-shrink: 0;
}

.sn-demo-util-sep {
  margin: 0 4px;
}

.sn-demo-navlink {
  display: inline-flex;
  align-items: center;
  height: 28px;
  padding: 0 8px;
  border-radius: var(--sn-r-md);
  font-size: var(--sn-fs-sm);
  font-weight: 500;
  color: var(--muted-foreground);
  text-decoration: none;
  white-space: nowrap;
  transition: background-color var(--sn-ease), color var(--sn-ease);
}

.sn-demo-navlink:hover,
.sn-demo-navlink.is-active {
  color: var(--foreground);
  background: var(--accent);
}

.sn-demo-search {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 28px;
  height: 28px;
  margin-left: 2px;
  padding: 0;
  border-radius: var(--sn-r-md);
  border: var(--hairline) solid var(--border);
  background: var(--background);
  color: var(--muted-foreground);
  font-family: inherit;
  cursor: pointer;
  flex-shrink: 0;
  box-shadow: var(--shadow-sm);
  transition: background-color var(--sn-ease), color var(--sn-ease), transform var(--dur-micro, 130ms) var(--ease-spring, cubic-bezier(0.22, 1, 0.36, 1));
}

.sn-demo-search:hover {
  color: var(--foreground);
  background: var(--accent);
}

.sn-demo-search:active {
  transform: scale(0.95);
}

@media (max-width: 1024px) {
  .sn-nav {
    display: none;
  }
  .sn-mobile-toggle {
    display: inline-flex;
  }
}

@media (max-width: 640px) {
  .sn-portal-inner {
    height: 60px;
    padding: 0 16px;
  }
  .sn-demo {
    padding: 0 8px;
    gap: 6px;
  }
  .sn-demo-left {
    gap: 6px;
  }
  .sn-demo-back {
    width: 28px;
    padding: 0;
    justify-content: center;
  }
  .sn-demo-back span {
    display: none;
  }
  .sn-demo-actions {
    justify-content: flex-start;
    padding-right: 14px;
    -webkit-mask-image: linear-gradient(to right, black 82%, transparent 100%);
    mask-image: linear-gradient(to right, black 82%, transparent 100%);
  }
  .sn-search-label,
  .sn-kbd,
  .sn-hide-sm,
  .sn-demo-navlink,
  .sn-demo-util-sep {
    display: none;
  }
  .sn-search-pill {
    width: 34px;
    padding: 0;
    justify-content: center;
  }
  .sn-switcher-trigger {
    max-width: 138px;
    padding: 0 7px;
    gap: 5px;
  }
}
</style>
