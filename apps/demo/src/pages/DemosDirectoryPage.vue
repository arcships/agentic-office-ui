<script setup lang="ts">
import { computed, ref } from "vue"
import { OfficeIcon } from "@arcships/vue-ui"
import SiteFooter from "../site/SiteFooter.vue"
import {
  SHOWCASE_CATEGORIES,
  SHOWCASE_DEMOS,
  type ShowcaseCategory,
} from "../site/site-data"
import { formatAccentColor, useSiteLocale } from "../site/site-theme"

type FilterValue = "ALL" | ShowcaseCategory

const { t } = useSiteLocale()
const activeCategory = ref<FilterValue>("ALL")

const categoryLabels: Record<FilterValue, { zh: string; en: string }> = {
  ALL: { zh: "全部", en: "All" },
  Agent: { zh: "Agent", en: "Agent" },
  Office: { zh: "Office 五格式", en: "Office Formats" },
  Blocks: { zh: "独立业务块", en: "UI Blocks" },
}

const filteredDemos = computed(() => {
  if (activeCategory.value === "ALL") return SHOWCASE_DEMOS
  return SHOWCASE_DEMOS.filter((demo) => demo.showcaseCategory === activeCategory.value)
})

function countFor(cat: FilterValue): number {
  if (cat === "ALL") return SHOWCASE_DEMOS.length
  return SHOWCASE_DEMOS.filter((d) => d.showcaseCategory === cat).length
}
</script>

<template>
  <div class="dd site-portal">
    <section class="dd-section">
      <div class="site-frame dd-hero">
        <h1 class="dd-title">{{ t("精选在线演示", "Curated Live Demos") }}</h1>
        <p class="dd-sub">
          {{
            t(
              "交互式浏览器沙盒，零后端即刻体验。",
              "Interactive browser sandboxes with zero backend setup.",
            )
          }}
        </p>

        <div class="dd-filters" role="tablist" :aria-label="t('按分类筛选演示', 'Filter demos by category')">
          <button
            v-for="cat in (['ALL', ...SHOWCASE_CATEGORIES] as FilterValue[])"
            :key="cat"
            type="button"
            role="tab"
            :aria-selected="activeCategory === cat"
            :class="['dd-chip', { 'is-active': activeCategory === cat }]"
            @click="activeCategory = cat"
          >
            <span>{{ t(categoryLabels[cat].zh, categoryLabels[cat].en) }}</span>
            <span class="dd-chip-count">{{ countFor(cat) }}</span>
          </button>
        </div>
      </div>
    </section>

    <section class="dd-section dd-grid-section">
      <div class="site-frame dd-grid-wrap">
        <Transition name="site-fade-slide" mode="out-in">
          <div :key="activeCategory" class="dd-grid">
            <router-link
              v-for="demo in filteredDemos"
              :key="demo.path"
              :to="demo.path"
              class="dd-card"
              :style="{
                '--card-accent': demo.accent === 'neutral' ? 'var(--site-text)' : formatAccentColor(demo.accent),
              }"
            >
              <div class="dd-card-top">
                <div class="dd-icon-tile">
                  <OfficeIcon
                    :name="demo.icon || 'file-text'"
                    :size="22"
                    icon-style="layered"
                    trigger="hover"
                    class="dd-icon"
                  />
                </div>
                <span class="dd-card-tag">{{ demo.category }}</span>
              </div>

              <div class="dd-card-body">
                <h2 class="dd-card-title">{{ demo.title }}</h2>
                <p class="dd-card-desc">{{ t(demo.descZh, demo.descEn) }}</p>
              </div>

              <div class="dd-card-foot">
                <span class="dd-card-pkg">{{ demo.pkg || demo.path }}</span>
                <OfficeIcon name="arrow-up-right" :size="15" class="dd-card-arrow" />
              </div>
            </router-link>
          </div>
        </Transition>
      </div>
    </section>

    <SiteFooter />
  </div>
</template>

<style scoped>
.dd {
  width: 100%;
  background: var(--site-bg);
  color: var(--site-text);
  min-height: calc(100vh - var(--site-nav-height));
  overflow-x: clip;
  --dd-r-tile: var(--site-radius-md);
  --dd-r-pill: var(--site-radius-full);
  --dd-fs-2xs: 11px;
  --dd-fs-xs: 12.5px;
  --dd-fs-sm: 13px;
  --dd-fs-base: 14px;
  --dd-fs-lead: 16px;
  --dd-fs-card: 18px;
  --dd-fs-title: clamp(2.1rem, 3.6vw, 3rem);
  --dd-ease: 150ms ease;
}

.dd-section {
  border-bottom: 1px solid var(--site-grid-line);
}

.dd-grid-section {
  border-bottom: 0;
}

.dd-hero {
  padding: 64px 40px 44px;
}

.dd-title {
  font-size: var(--dd-fs-title);
  font-weight: 500;
  letter-spacing: -0.025em;
  line-height: 1.14;
  color: var(--site-text);
  margin: 0 0 12px;
}

.dd-sub {
  max-width: 640px;
  font-size: var(--dd-fs-lead);
  line-height: 1.6;
  color: var(--site-text-secondary);
  margin: 0 0 30px;
}

.dd-filters {
  display: flex;
  flex-wrap: wrap;
  gap: 8px;
}

.dd-chip {
  display: inline-flex;
  align-items: center;
  gap: 7px;
  height: 34px;
  padding: 0 14px;
  border-radius: var(--dd-r-pill);
  border: 1px solid var(--site-grid-line);
  background: transparent;
  font-size: var(--dd-fs-xs);
  font-weight: 500;
  color: var(--site-text-secondary);
  transition: color var(--dd-ease), border-color var(--dd-ease), background-color var(--dd-ease);
}

.dd-chip:hover {
  color: var(--site-text);
  background: var(--site-chip-bg);
}

.dd-chip.is-active {
  border-color: var(--site-text);
  color: var(--site-text);
  background: var(--site-chip-bg);
}

.dd-chip-count {
  font-family: var(--site-font-mono);
  font-size: var(--dd-fs-2xs);
  color: var(--site-text-muted);
}

/* Flush 3x3 architectural hairline grid */
.dd-grid-wrap {
  padding: 0;
}

.dd-grid {
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  gap: 0;
}

.dd-card {
  display: flex;
  flex-direction: column;
  justify-content: space-between;
  gap: 20px;
  padding: 32px 28px;
  border-right: 1px solid var(--site-grid-line);
  border-bottom: 1px solid var(--site-grid-line);
  background: var(--site-bg);
  min-width: 0;
  transition: background-color var(--dd-ease), box-shadow var(--dd-ease);
}

.dd-card:nth-child(3n) {
  border-right: 0;
}

.dd-card:hover {
  background: var(--site-bg-elevated);
  box-shadow: inset 0 1px 0 var(--site-specular, rgba(255, 255, 255, 0.08));
}

.dd-card-top {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
}

.dd-icon-tile {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 44px;
  height: 44px;
  border-radius: var(--dd-r-tile);
  border: 1px solid var(--site-grid-line-strong);
  background: var(--site-surface-subtle);
  color: var(--card-accent);
  transition: border-color var(--dd-ease), background-color var(--dd-ease), transform var(--dd-ease);
}

.dd-card:hover .dd-icon-tile {
  border-color: color-mix(in srgb, var(--card-accent) 45%, var(--site-grid-line-strong));
  background: var(--site-surface-hover);
  transform: translateY(-1px);
}

.dd-card-tag {
  font-family: var(--site-font-mono);
  font-size: var(--dd-fs-2xs);
  font-weight: 500;
  letter-spacing: 0.03em;
  color: var(--site-text-muted);
  padding: 3px 8px;
  border-radius: var(--dd-r-pill);
  border: 1px solid var(--site-grid-line);
  background: var(--site-code-bg);
}

.dd-card-body {
  display: flex;
  flex-direction: column;
  gap: 8px;
  flex: 1;
}

.dd-card-title {
  font-size: var(--dd-fs-card);
  font-weight: 500;
  letter-spacing: -0.015em;
  color: var(--site-text);
  margin: 0;
}

.dd-card-desc {
  font-size: var(--dd-fs-base);
  line-height: 1.55;
  color: var(--site-text-secondary);
  margin: 0;
}

.dd-card-foot {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  padding-top: 4px;
}

.dd-card-pkg {
  font-family: var(--site-font-mono);
  font-size: 11.5px;
  font-weight: 450;
  color: var(--site-text-muted);
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
  transition: color var(--dd-ease);
}

.dd-card:hover .dd-card-pkg {
  color: var(--site-text-secondary);
}

.dd-card-arrow {
  color: var(--site-text-muted);
  flex-shrink: 0;
  transition: color var(--dd-ease), transform var(--dur-fast, 180ms) var(--ease-spring, cubic-bezier(0.22, 1, 0.36, 1));
}

.dd-card:hover .dd-card-arrow {
  color: var(--site-text);
  transform: translate(2px, -2px);
}

@media (max-width: 1040px) {
  .dd-grid {
    grid-template-columns: repeat(2, minmax(0, 1fr));
  }
  .dd-card:nth-child(3n) {
    border-right: 1px solid var(--site-grid-line);
  }
  .dd-card:nth-child(2n) {
    border-right: 0;
  }
}

@media (max-width: 640px) {
  .dd-hero {
    padding: 40px 20px 32px;
  }
  .dd-grid {
    grid-template-columns: 1fr;
  }
  .dd-card,
  .dd-card:nth-child(3n),
  .dd-card:nth-child(2n) {
    border-right: 0;
    padding: 24px 20px;
  }
}
</style>
