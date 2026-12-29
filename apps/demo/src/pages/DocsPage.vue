<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted, ref, watch } from "vue"
import { useRoute, useRouter } from "vue-router"
import { OfficeIcon } from "@arcships/vue-ui"
import SiteFooter from "../site/SiteFooter.vue"
import { useSiteLocale, useSiteTheme } from "../site/site-theme"
import DocRenderer from "../site/docs/DocRenderer.vue"
import {
  adjacentDocs,
  ensureDocsLoaded,
  findDocBySlug,
  getAllDocs,
  getDocGroupLabel,
  getDocGroups,
  isDocsLoaded,
} from "../site/docs/registry"

const route = useRoute()
const router = useRouter()

const { theme } = useSiteTheme()
const { locale, t } = useSiteLocale()

const themeMode = computed(() => theme.value)

const docGroups = computed(() => getDocGroups(locale.value))

const activeSlug = computed(() => {
  const raw = route.params.slug
  return typeof raw === "string" && raw.trim() ? raw.trim() : "getting-started"
})

const docsReady = computed(() => isDocsLoaded(locale.value))

const currentDoc = computed(() => findDocBySlug(activeSlug.value, locale.value))

const currentGroupLabel = computed(() =>
  currentDoc.value ? getDocGroupLabel(currentDoc.value.group, locale.value) : "",
)

// Redirect unknown slugs gracefully to the first doc once the locale bundle is loaded.
watch(
  [activeSlug, currentDoc, docsReady],
  ([slug, doc, ready]) => {
    if (!ready) return
    const all = getAllDocs(locale.value)
    if (!doc && all.length > 0 && slug !== all[0].slug) {
      router.replace(`/docs/${all[0].slug}`)
    }
  },
  { immediate: true },
)

watch(
  currentDoc,
  async (doc) => {
    if (typeof document !== "undefined") {
      document.title = doc ? `${doc.title} — Agentic Office UI` : "Docs — Agentic Office UI"
    }
    await nextTick()
    setupScrollSpy()
  },
)

const navLinks = computed(() => adjacentDocs(activeSlug.value, locale.value))

const mobileSidebarOpen = ref(false)
const activeSectionId = ref("")
let observer: IntersectionObserver | null = null

function closeMobileSidebar(): void {
  mobileSidebarOpen.value = false
}

function disconnectObserver(): void {
  if (observer) {
    observer.disconnect()
    observer = null
  }
}

function setupScrollSpy(): void {
  disconnectObserver()
  const doc = currentDoc.value
  if (!doc || doc.sections.length === 0) {
    activeSectionId.value = ""
    return
  }

  activeSectionId.value = doc.sections[0].id

  if (typeof IntersectionObserver === "undefined") return

  observer = new IntersectionObserver(
    (entries) => {
      const visible = entries
        .filter((entry) => entry.isIntersecting)
        .sort((a, b) => a.boundingClientRect.top - b.boundingClientRect.top)
      if (visible.length > 0 && visible[0].target.id) {
        activeSectionId.value = visible[0].target.id
      }
    },
    {
      rootMargin: "-88px 0px -65% 0px",
      threshold: [0, 0.25, 0.5],
    },
  )

  for (const section of doc.sections) {
    const el = document.getElementById(section.id)
    if (el) observer.observe(el)
  }
}

function scrollToSection(id: string): void {
  activeSectionId.value = id
  const el = document.getElementById(id)
  if (el) {
    el.scrollIntoView({ behavior: "smooth", block: "start" })
  }
}

watch(
  activeSlug,
  async () => {
    mobileSidebarOpen.value = false
    window.scrollTo({ top: 0, behavior: "auto" })
    await nextTick()
    setupScrollSpy()
  },
)

watch(
  locale,
  async (loc) => {
    await ensureDocsLoaded(loc)
    await nextTick()
    setupScrollSpy()
  },
  { immediate: true },
)

onMounted(async () => {
  await nextTick()
  setupScrollSpy()
})

onBeforeUnmount(() => {
  disconnectObserver()
})
</script>

<template>
  <div class="site-portal docs-shell" :data-site-theme="themeMode">
    <!-- Mobile bar for drawer toggle -->
    <div class="docs-mobile-bar">
      <button
        type="button"
        class="docs-mobile-bar__btn"
        :aria-expanded="mobileSidebarOpen"
        aria-controls="docs-left-sidebar"
        @click="mobileSidebarOpen = !mobileSidebarOpen"
      >
        <OfficeIcon :name="mobileSidebarOpen ? 'x' : 'list'" :size="15" />
        <span>{{ t("文档目录", "Docs Menu") }}</span>
      </button>
      <span v-if="currentDoc" class="docs-mobile-bar__crumb">
        {{ currentGroupLabel }} / {{ currentDoc.title }}
      </span>
    </div>

    <!-- Mobile backdrop -->
    <div
      v-if="mobileSidebarOpen"
      class="docs-backdrop"
      aria-hidden="true"
      @click="closeMobileSidebar"
    />

    <div class="docs-layout">
      <!-- Left Sidebar -->
      <aside
        id="docs-left-sidebar"
        class="docs-sidebar"
        :class="{ 'docs-sidebar--open': mobileSidebarOpen }"
        :aria-label="t('文档导航', 'Documentation navigation')"
      >
        <div class="docs-sidebar__inner">
          <div class="docs-sidebar__header">
            <span class="docs-sidebar__ver">v1.0.0-rc.1 Docs</span>
            <button
              type="button"
              class="docs-sidebar__close"
              :aria-label="t('关闭目录', 'Close menu')"
              @click="closeMobileSidebar"
            >
              <OfficeIcon name="x" :size="15" />
            </button>
          </div>

          <nav
            v-for="group in docGroups"
            :key="group.key"
            class="docs-nav-group"
          >
            <h3 class="docs-nav-group__title">{{ group.title }}</h3>
            <ul class="docs-nav-group__list">
              <li v-for="item in group.items" :key="item.slug">
                <router-link
                  :to="`/docs/${item.slug}`"
                  class="docs-nav-link"
                  :class="[
                    { 'docs-nav-link--active': item.slug === activeSlug },
                    `docs-nav-link--${item.accent}`,
                  ]"
                  @click="closeMobileSidebar"
                >
                  <span class="docs-nav-link__label">{{ item.title }}</span>
                </router-link>
              </li>
            </ul>
          </nav>
        </div>
      </aside>

      <!-- Center Prose Column -->
      <main class="docs-main">
        <div v-if="!docsReady && !currentDoc" class="docs-loading" role="status">
          <div class="docs-loading__line docs-loading__line--title" />
          <div class="docs-loading__line docs-loading__line--desc" />
          <div class="docs-loading__line" />
          <div class="docs-loading__line docs-loading__line--short" />
        </div>
        <article v-else-if="currentDoc" class="docs-article" :class="`docs-article--${currentDoc.accent}`">
          <!-- Article Header -->
          <header class="docs-header">
            <h1 class="docs-header__title">{{ currentDoc.title }}</h1>
            <p class="docs-header__desc">{{ currentDoc.description }}</p>
          </header>

          <!-- Document Body -->
          <DocRenderer
            :sections="currentDoc.sections"
            :accent="currentDoc.accent"
          />

          <!-- Prev / Next Navigation Cards -->
          <nav
            v-if="navLinks.prev || navLinks.next"
            class="docs-pager"
            :aria-label="t('上下篇文档', 'Page navigation')"
          >
            <router-link
              v-if="navLinks.prev"
              :to="`/docs/${navLinks.prev.slug}`"
              class="docs-pager__card docs-pager__card--prev"
              :class="`docs-pager__card--${navLinks.prev.accent}`"
            >
              <span class="docs-pager__dir">
                <OfficeIcon name="arrow-left" :size="13" />
                <span>{{ t("上一篇", "Previous") }}</span>
              </span>
              <span class="docs-pager__title">{{ navLinks.prev.title }}</span>
            </router-link>
            <div v-else class="docs-pager__spacer" />

            <router-link
              v-if="navLinks.next"
              :to="`/docs/${navLinks.next.slug}`"
              class="docs-pager__card docs-pager__card--next"
              :class="`docs-pager__card--${navLinks.next.accent}`"
            >
              <span class="docs-pager__dir">
                <span>{{ t("下一篇", "Next") }}</span>
                <OfficeIcon name="arrow-right" :size="13" />
              </span>
              <span class="docs-pager__title">{{ navLinks.next.title }}</span>
            </router-link>
            <div v-else class="docs-pager__spacer" />
          </nav>
        </article>
      </main>

      <!-- Right Outline Sidebar -->
      <aside class="docs-outline" :aria-label="t('本页目录', 'On this page')">
        <div class="docs-outline__inner">
          <div v-if="currentDoc?.sections.length" class="docs-outline__group">
            <h4 class="docs-outline__title">
              <OfficeIcon
                name="table-of-contents"
                :size="14"
                :stroke-width="1.8"
                class="docs-outline__title-icon"
              />
              <span>{{ t("本页目录", "On this page") }}</span>
            </h4>
            <ul class="docs-outline__list">
              <li v-for="section in currentDoc.sections" :key="section.id">
                <button
                  type="button"
                  class="docs-outline__link"
                  :class="{
                    'docs-outline__link--active': activeSectionId === section.id,
                  }"
                  @click="scrollToSection(section.id)"
                >
                  {{ section.title }}
                </button>
              </li>
            </ul>
          </div>

          <router-link
            v-if="currentDoc?.demoRoute"
            :to="currentDoc.demoRoute"
            class="docs-demo-card"
            :class="`docs-demo-card--${currentDoc.accent}`"
          >
            <span class="docs-demo-card__text">
              <span class="docs-demo-card__label">{{ t("在线交互演示", "Interactive Demo") }}</span>
              <span class="docs-demo-card__route">{{ currentDoc.demoRoute }}</span>
            </span>
            <OfficeIcon name="arrow-up-right" :size="14" class="docs-demo-card__icon" />
          </router-link>
        </div>
      </aside>
    </div>

    <SiteFooter />
  </div>
</template>

<style scoped>
.docs-shell {
  min-height: 100vh;
  background: var(--site-bg);
  color: var(--site-text);
}

.docs-mobile-bar {
  display: none;
}

.docs-backdrop {
  display: none;
}

.docs-layout {
  display: grid;
  grid-template-columns: 268px minmax(0, 1fr) 248px;
  max-width: var(--site-container-max, 1408px);
  margin: 0 auto;
  min-height: calc(100vh - var(--site-nav-height, 68px));
  border-left: 1px solid var(--site-grid-line);
  border-right: 1px solid var(--site-grid-line);
}

/* ---- Left Sidebar ---- */
.docs-sidebar {
  position: sticky;
  top: var(--site-nav-height, 68px);
  height: calc(100vh - var(--site-nav-height, 68px));
  overflow-y: auto;
  border-right: 1px solid var(--site-grid-line);
  background: var(--site-bg);
  scrollbar-width: thin;
  scrollbar-color: rgba(142, 150, 170, 0.24) transparent;
}

.docs-sidebar__inner {
  padding: 28px 20px 48px 28px;
}

.docs-sidebar__header {
  display: none;
}

.docs-nav-group {
  margin: 0;
}

.docs-nav-group:not(:first-child) {
  padding-top: 20px;
  margin-top: 20px;
  border-top: 1px solid var(--site-grid-line);
}

.docs-nav-group__title {
  margin: 0 0 8px;
  padding: 0;
  font-size: 13.5px;
  font-weight: 600;
  letter-spacing: 0;
  text-transform: none;
  color: var(--site-text);
}

.docs-nav-group__list {
  list-style: none;
  margin: 0;
  padding: 0;
  display: flex;
  flex-direction: column;
  gap: 0;
}

.docs-nav-link {
  display: block;
  padding: 4px 0;
  border-radius: 0;
  font-size: 14px;
  font-weight: 400;
  line-height: 1.65;
  color: var(--site-text-secondary);
  background: transparent !important;
  text-decoration: none;
  transition: color 0.14s ease;
}

.docs-nav-link:hover {
  color: var(--site-text);
}

.docs-nav-link--active {
  color: var(--site-text);
  font-weight: 500;
}

.docs-nav-link--active.docs-nav-link--docx { color: var(--fmt-docx); }
.docs-nav-link--active.docs-nav-link--xlsx { color: var(--fmt-xlsx); }
.docs-nav-link--active.docs-nav-link--pptx { color: var(--fmt-pptx); }
.docs-nav-link--active.docs-nav-link--pdf { color: var(--fmt-pdf); }
.docs-nav-link--active.docs-nav-link--ofd { color: var(--fmt-ofd); }

.docs-nav-link__label {
  display: block;
  line-height: 1.65;
}

/* ---- Center Prose Column ---- */
.docs-main {
  min-width: 0;
  padding: 44px 48px 96px;
}

.docs-loading {
  max-width: 820px;
  margin: 0 auto;
  display: flex;
  flex-direction: column;
  gap: 14px;
  padding-top: 8px;
}

.docs-loading__line {
  height: 16px;
  border-radius: 6px;
  background: var(--site-chip-bg);
  width: 100%;
}

.docs-loading__line--title {
  height: 36px;
  width: 52%;
  margin-bottom: 6px;
}

.docs-loading__line--desc {
  height: 20px;
  width: 78%;
  margin-bottom: 18px;
}

.docs-loading__line--short {
  width: 64%;
}

.docs-article {
  max-width: 820px;
  margin: 0 auto;
}

.docs-header {
  margin-bottom: 28px;
  padding-bottom: 24px;
  border-bottom: 1px solid var(--site-grid-line);
}

.docs-header__title {
  margin: 0 0 12px;
  font-size: 32px;
  font-weight: 500;
  line-height: 1.25;
  letter-spacing: -0.02em;
  color: var(--site-text);
}

.docs-header__desc {
  margin: 0;
  font-size: 15.5px;
  line-height: 1.7;
  color: var(--site-text-secondary);
}

/* ---- Pager ---- */
.docs-pager {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 14px;
  margin-top: 56px;
  padding-top: 24px;
  border-top: 1px solid var(--site-grid-line);
}

.docs-pager__card {
  --_hover: var(--site-text);
  display: flex;
  flex-direction: column;
  gap: 4px;
  padding: 16px 18px;
  border-radius: 10px;
  border: 1px solid var(--site-grid-line);
  background: var(--site-surface);
  text-decoration: none;
  transition: border-color var(--dur-fast, 180ms) ease, background var(--dur-fast, 180ms) ease, transform var(--dur-fast, 180ms) var(--ease-spring, cubic-bezier(0.22, 1, 0.36, 1));
}

.docs-pager__card--docx { --_hover: var(--fmt-docx); }
.docs-pager__card--xlsx { --_hover: var(--fmt-xlsx); }
.docs-pager__card--pptx { --_hover: var(--fmt-pptx); }
.docs-pager__card--pdf { --_hover: var(--fmt-pdf); }
.docs-pager__card--ofd { --_hover: var(--fmt-ofd); }

.docs-pager__card:hover {
  border-color: color-mix(in srgb, var(--_hover) 55%, var(--site-grid-line));
  background: var(--site-surface-hover);
}

.docs-pager__card--prev:hover {
  transform: translateX(-2px);
}

.docs-pager__card--next:hover {
  transform: translateX(2px);
}

.docs-pager__card--next {
  text-align: right;
  align-items: flex-end;
}

.docs-pager__dir {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  font-size: 12px;
  color: var(--site-text-muted);
}

.docs-pager__title {
  font-size: 14.5px;
  font-weight: 500;
  color: var(--site-text);
}

/* ---- Right Outline Sidebar ---- */
.docs-outline {
  position: sticky;
  top: var(--site-nav-height, 68px);
  height: calc(100vh - var(--site-nav-height, 68px));
  overflow-y: auto;
  scrollbar-width: thin;
  scrollbar-color: rgba(142, 150, 170, 0.24) transparent;
}

[data-site-theme="light"] .docs-sidebar,
[data-site-theme="light"] .docs-outline {
  scrollbar-color: rgba(100, 116, 139, 0.24) transparent;
}

.docs-sidebar::-webkit-scrollbar,
.docs-outline::-webkit-scrollbar {
  width: 6px;
}

.docs-sidebar::-webkit-scrollbar-track,
.docs-outline::-webkit-scrollbar-track {
  background: transparent;
}

.docs-sidebar::-webkit-scrollbar-thumb,
.docs-outline::-webkit-scrollbar-thumb {
  background: rgba(142, 150, 170, 0.2);
  border-radius: 999px;
}

.docs-sidebar::-webkit-scrollbar-thumb:hover,
.docs-outline::-webkit-scrollbar-thumb:hover {
  background: rgba(142, 150, 170, 0.36);
}

[data-site-theme="light"] .docs-sidebar::-webkit-scrollbar-thumb,
[data-site-theme="light"] .docs-outline::-webkit-scrollbar-thumb {
  background: rgba(100, 116, 139, 0.2);
}

[data-site-theme="light"] .docs-sidebar::-webkit-scrollbar-thumb:hover,
[data-site-theme="light"] .docs-outline::-webkit-scrollbar-thumb:hover {
  background: rgba(100, 116, 139, 0.34);
}

.docs-outline__inner {
  padding: 44px 20px 40px 20px;
}

.docs-outline__title {
  display: flex;
  align-items: center;
  gap: 6px;
  margin: 0 0 12px;
  font-size: 13px;
  font-weight: 500;
  line-height: 1.4;
  letter-spacing: 0;
  color: var(--site-text);
}

.docs-outline__title-icon {
  flex-shrink: 0;
  color: var(--site-text-secondary);
}

.docs-outline__list {
  list-style: none;
  margin: 0 0 28px;
  padding: 0;
  border-left: 1px solid var(--site-grid-line);
}

.docs-outline__link {
  display: block;
  width: 100%;
  padding: 4px 0 4px 14px;
  margin-left: -1px;
  border: 0;
  border-left: 1.5px solid transparent;
  background: transparent;
  text-align: left;
  font-size: 13px;
  line-height: 1.55;
  color: var(--site-text-muted);
  cursor: pointer;
  transition: color 0.14s ease, border-color 0.14s ease;
}

.docs-outline__link:hover {
  color: var(--site-text);
}

.docs-outline__link--active {
  color: var(--site-text);
  border-left-color: var(--site-text);
  font-weight: 500;
}

.docs-demo-card {
  --_accent: var(--site-text);
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  padding: 13px 15px;
  border-radius: 8px;
  border: 1px solid var(--site-grid-line);
  background: var(--site-bg-elevated);
  text-decoration: none;
  transition: border-color var(--dur-fast, 180ms) ease, background var(--dur-fast, 180ms) ease, transform var(--dur-fast, 180ms) var(--ease-spring, cubic-bezier(0.22, 1, 0.36, 1));
}

.docs-demo-card--docx { --_accent: var(--fmt-docx); }
.docs-demo-card--xlsx { --_accent: var(--fmt-xlsx); }
.docs-demo-card--pptx { --_accent: var(--fmt-pptx); }
.docs-demo-card--pdf { --_accent: var(--fmt-pdf); }
.docs-demo-card--ofd { --_accent: var(--fmt-ofd); }

.docs-demo-card:hover {
  border-color: color-mix(in srgb, var(--_accent) 45%, var(--site-grid-line));
  background: var(--site-surface-hover);
  transform: translateY(-1px);
}

.docs-demo-card__text {
  display: flex;
  flex-direction: column;
  gap: 2px;
  min-width: 0;
}

.docs-demo-card__label {
  font-size: 13px;
  font-weight: 500;
  line-height: 1.4;
  color: var(--site-text);
}

.docs-demo-card__route {
  font-family: var(--site-font-mono);
  font-size: 11.5px;
  line-height: 1.4;
  color: var(--site-text-muted);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.docs-demo-card__icon {
  flex-shrink: 0;
  color: var(--site-text-muted);
  transition: color var(--dur-fast, 180ms) ease, transform var(--dur-fast, 180ms) var(--ease-spring, cubic-bezier(0.22, 1, 0.36, 1));
}

.docs-demo-card:hover .docs-demo-card__icon {
  color: var(--_accent);
  transform: translate(1.5px, -1.5px);
}

/* ---- Responsive ---- */
@media (max-width: 1200px) {
  .docs-layout {
    grid-template-columns: 248px minmax(0, 1fr);
    border-left: 0;
    border-right: 0;
  }
  .docs-outline {
    display: none;
  }
}

@media (max-width: 900px) {
  .docs-mobile-bar {
    position: sticky;
    top: var(--site-nav-height, 68px);
    z-index: 30;
    display: flex;
    align-items: center;
    gap: 12px;
    padding: 10px 16px;
    border-bottom: 1px solid var(--site-grid-line);
    background: var(--site-bg);
  }

  .docs-mobile-bar__btn {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    padding: 5px 10px;
    border-radius: 6px;
    border: 1px solid var(--site-grid-line-strong);
    background: var(--site-chip-bg);
    color: var(--site-text);
    font-size: 12.5px;
    font-weight: 500;
    cursor: pointer;
  }

  .docs-mobile-bar__crumb {
    min-width: 0;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
    font-size: 12.5px;
    color: var(--site-text-muted);
  }

  .docs-layout {
    grid-template-columns: minmax(0, 1fr);
  }

  .docs-backdrop {
    display: block;
    position: fixed;
    inset: 0;
    z-index: 40;
    background: var(--site-overlay-bg);
  }

  .docs-sidebar {
    position: fixed;
    top: 0;
    left: 0;
    bottom: 0;
    z-index: 50;
    width: 280px;
    height: 100vh;
    transform: translateX(-100%);
    transition: transform 0.22s ease;
    box-shadow: var(--site-shadow-card);
  }

  .docs-sidebar--open {
    transform: translateX(0);
  }

  .docs-sidebar__header {
    display: flex;
    align-items: center;
    justify-content: space-between;
    margin-bottom: 18px;
    padding: 0 8px 12px;
    border-bottom: 1px solid var(--site-grid-line);
  }

  .docs-sidebar__ver {
    font-size: 13px;
    font-weight: 600;
    color: var(--site-text);
  }

  .docs-sidebar__close {
    display: inline-flex;
    align-items: center;
    justify-content: center;
    width: 28px;
    height: 28px;
    border-radius: 6px;
    border: 0;
    background: transparent;
    color: var(--site-text-secondary);
    cursor: pointer;
  }

  .docs-main {
    padding: 24px 18px 64px;
  }

  .docs-header__title {
    font-size: 28px;
  }

  .docs-pager {
    grid-template-columns: 1fr;
  }
}
</style>
