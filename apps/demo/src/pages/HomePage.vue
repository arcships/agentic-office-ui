<script setup lang="ts">
import { computed, ref } from "vue"
import { OfficeIcon } from "@arcships/vue-ui"
import DocCodeBlock from "../site/components/DocCodeBlock.vue"
import DocInstallTabs from "../site/components/DocInstallTabs.vue"
import HeroIsometricDiagram from "../site/components/HeroIsometricDiagram.vue"
import HomeBentoVisuals from "../site/components/HomeBentoVisuals.vue"
import SiteFooter from "../site/SiteFooter.vue"
import { FORMAT_SPECS, QUICKSTART_TABS, REPO_URL } from "../site/site-data"
import type { FormatAccent } from "../site/docs/types"
import { useSiteLocale } from "../site/site-theme"

const { t } = useSiteLocale()
const activeTabId = ref<FormatAccent>("docx")

const activeQuickStart = computed(
  () => QUICKSTART_TABS.find((tab) => tab.id === activeTabId.value) ?? QUICKSTART_TABS[0]!,
)

const activeKeyApi = computed(() => {
  const match = FORMAT_SPECS.find((fmt) => fmt.id === activeTabId.value)
  return match ? match.keyApi : "createOfficeAgentRuntime() · registerWebMcpTools()"
})

const formatStrip = [
  { id: "docx", icon: "file-text", label: "Word", subZh: "Office · WPS", subEn: "Office · WPS", to: "/docx-editor", color: "var(--fmt-docx)" },
  { id: "xlsx", icon: "file-spreadsheet", label: "Excel", subZh: "Office · WPS", subEn: "Office · WPS", to: "/xlsx-editor", color: "var(--fmt-xlsx)" },
  { id: "pptx", icon: "presentation", label: "PPT", subZh: "Office · WPS", subEn: "Office · WPS", to: "/pptx-editor", color: "var(--fmt-pptx)" },
  { id: "pdf", icon: "file-pdf", label: "PDF", subZh: "PDFium · 表单", subEn: "PDFium · Forms", to: "/pdf-editor", color: "var(--fmt-pdf)" },
  { id: "ofd", icon: "stamp", label: "OFD", subZh: "国标版式 · 签章", subEn: "GB/T · e-Seal", to: "/ofd-editor", color: "var(--fmt-ofd)" },
  { id: "agent", icon: "bot", label: "Agent", subZh: "MCP · Diff", subEn: "MCP · Diff", to: "/agent-workspace", color: "var(--site-text)" },
]

const quickStartIcons: Record<FormatAccent, string> = {
  docx: "file-text",
  xlsx: "file-spreadsheet",
  pptx: "presentation",
  pdf: "file-pdf",
  ofd: "stamp",
  neutral: "bot",
}
</script>

<template>
  <div class="hp site-portal">
    <!-- Section 1: 50/50 Split Hero -->
    <section class="hp-section">
      <div class="site-frame hp-hero">
        <div class="hp-hero-copy">
          <div class="hp-byline site-reveal-up" style="--stagger-delay: 0ms">BY <strong>ARCSHIPS</strong></div>

          <h1 class="hp-h1 site-reveal-up" style="--stagger-delay: 50ms">
            {{ t("面向 AI Agent 的", "The Native Office") }}
            <br />
            {{ t("原生 Office 引擎", "Engine for Agents") }}
          </h1>

          <p class="hp-lead site-reveal-up" style="--stagger-delay: 100ms">
            {{
              t(
                "直接在浏览器里打开、编辑和引用五种文档，不用后端转码。",
                "Render, edit, and cite five Office formats natively in the browser.",
              )
            }}
          </p>

          <div class="hp-hero-ctas site-reveal-up" style="--stagger-delay: 150ms">
            <router-link to="/docs/getting-started" class="hp-btn hp-btn-hero">
              {{ t("快速上手", "Get Started") }}
            </router-link>
            <a
              :href="REPO_URL"
              target="_blank"
              rel="noopener noreferrer"
              class="hp-btn hp-btn-secondary hp-btn-github"
            >
              <svg viewBox="0 0 24 24" width="15" height="15" fill="currentColor" aria-hidden="true">
                <path d="M12 2C6.477 2 2 6.484 2 12.017c0 4.425 2.865 8.18 6.839 9.504.5.092.682-.217.682-.483 0-.237-.008-.868-.013-1.703-2.782.605-3.369-1.343-3.369-1.343-.454-1.158-1.11-1.466-1.11-1.466-.908-.62.069-.608.069-.608 1.003.07 1.53 1.032 1.53 1.032.892 1.53 2.341 1.088 2.91.832.092-.647.35-1.088.636-1.338-2.22-.253-4.555-1.113-4.555-4.951 0-1.093.39-1.988 1.029-2.688-.103-.253-.446-1.272.098-2.65 0 0 .84-.27 2.75 1.026A9.564 9.564 0 0 1 12 6.844a9.59 9.59 0 0 1 2.504.337c1.909-1.296 2.747-1.027 2.747-1.027.546 1.379.202 2.398.1 2.651.64.7 1.028 1.595 1.028 2.688 0 3.848-2.339 4.695-4.566 4.943.359.309.678.92.678 1.855 0 1.338-.012 2.419-.012 2.747 0 .268.18.58.688.482A10.02 10.02 0 0 0 22 12.017C22 6.484 17.522 2 12 2Z" />
              </svg>
              <span>GitHub</span>
            </a>
          </div>

          <div class="hp-hero-install site-reveal-up" style="--stagger-delay: 210ms">
            <DocInstallTabs :packages="['@arcships/vue-docx', '@arcships/office-agent']" />
          </div>
        </div>

        <div class="hp-hero-visual site-reveal-up" style="--stagger-delay: 150ms">
          <HeroIsometricDiagram />
        </div>
      </div>
    </section>

    <!-- Section 2: 6-Column Format & Capability Strip -->
    <section class="hp-section">
      <div class="site-frame">
        <div class="hp-strip-head">
          {{
            t(
              "五大文档生态 · 一套浏览器引擎",
              "Five Document Ecosystems · One Browser Engine",
            )
          }}
        </div>
        <div class="hp-strip-grid">
          <router-link
            v-for="item in formatStrip"
            :key="item.label"
            :to="item.to"
            class="hp-strip-cell"
            :style="{ '--strip-color': item.color }"
          >
            <OfficeIcon
              :name="item.icon"
              :size="20"
              icon-style="layered"
              trigger="hover"
              class="hp-strip-icon"
            />
            <span class="hp-strip-text">
              <span class="hp-strip-label">{{ item.label }}</span>
              <span class="hp-strip-sub">{{ t(item.subZh, item.subEn) }}</span>
            </span>
          </router-link>
        </div>
      </div>
    </section>

    <!-- Section 3: DX Centered Heading + Flush 2×2 Bento Grid -->
    <section class="hp-section">
      <div class="site-frame">
        <header class="hp-center-band">
          <h2 class="hp-h2">{{ t("在浏览器里流畅打开和编辑文档", "Redefining Office in the Browser") }}</h2>
          <p class="hp-sub">
            {{ t("全部在前端完成，不需要后端服务器转换格式", "Pure-browser WASM engines with zero server transcoding.") }}
          </p>
        </header>

        <div class="hp-bento">
          <router-link to="/docx-editor" class="hp-bento-cell">
            <div class="hp-bento-copy">
              <div class="hp-bento-head">
                <h3>{{ t("DOCX 分页保真", "DOCX Paginated Fidelity") }}</h3>
                <OfficeIcon name="arrow-up-right" :size="16" class="hp-bento-arrow" />
              </div>
              <p>
                {{
                  t(
                    "连续、单页与双页显示，导出保留原样。",
                    "Continuous, single, and spread views with lossless export.",
                  )
                }}
              </p>
            </div>
            <HomeBentoVisuals kind="docx-pages" />
          </router-link>

          <router-link to="/xlsx-editor" class="hp-bento-cell">
            <div class="hp-bento-copy">
              <div class="hp-bento-head">
                <h3>{{ t("XLSX 公式与图表", "XLSX Formulas & Charts") }}</h3>
                <OfficeIcon name="arrow-up-right" :size="16" class="hp-bento-arrow" />
              </div>
              <p>
                {{
                  t(
                    "支持 500+ 公式，后台计算不卡页面。",
                    "WASM formula engine with Worker isolation and 500+ functions.",
                  )
                }}
              </p>
            </div>
            <HomeBentoVisuals kind="xlsx-formula" />
          </router-link>

          <router-link to="/demos" class="hp-bento-cell">
            <div class="hp-bento-copy">
              <div class="hp-bento-head">
                <h3>{{ t("开箱即用的组件", "Batteries-Included Components") }}</h3>
                <OfficeIcon name="arrow-up-right" :size="16" class="hp-bento-arrow" />
              </div>
              <p>
                {{
                  t(
                    "纯文档画布、编辑器和基础组件齐备。",
                    "From headless surfaces to editors, file browser & primitives.",
                  )
                }}
              </p>
            </div>
            <HomeBentoVisuals kind="tiles-grid" />
          </router-link>

          <router-link to="/pptx-editor" class="hp-bento-cell">
            <div class="hp-bento-copy">
              <div class="hp-bento-head">
                <h3>{{ t("PPTX、PDF 与 OFD 支持", "Pro PPTX, PDF & OFD") }}</h3>
                <OfficeIcon name="arrow-up-right" :size="16" class="hp-bento-arrow" />
              </div>
              <p>
                {{
                  t(
                    "支持放映、PDF 涂黑和 OFD 验签。",
                    "Slide playback, PDFium redaction & OFD seal verification.",
                  )
                }}
              </p>
            </div>
            <HomeBentoVisuals kind="multi-stage" />
          </router-link>
        </div>
      </div>
    </section>

    <!-- Section 4: Agent Centered Heading + Flush 2×2 Bento Grid -->
    <section class="hp-section">
      <div class="site-frame">
        <header class="hp-center-band">
          <h2 class="hp-h2">{{ t("让 AI 安全可靠地改文档", "Built for Controllable AI Agents") }}</h2>
          <p class="hp-sub">
            {{
              t(
                "精准选中文档内容，先看修改对比再确认，支持多种接入方式",
                "Structured citations, reviewable proposal diffs, and six browser transports.",
              )
            }}
          </p>
        </header>

        <div class="hp-bento">
          <router-link to="/docs/reference-selection" class="hp-bento-cell">
            <div class="hp-bento-copy">
              <div class="hp-bento-head">
                <h3>{{ t("三种精准引用方式", "3-Layer Reference Protocol") }}</h3>
                <OfficeIcon name="arrow-up-right" :size="16" class="hp-bento-arrow" />
              </div>
              <p>
                {{
                  t(
                    "选中文字、对象或区域，改后仍能定位。",
                    "Unified selections, objects & regions as revision-safe handles.",
                  )
                }}
              </p>
            </div>
            <HomeBentoVisuals kind="ref-stack" />
          </router-link>

          <router-link to="/docs/office-agent" class="hp-bento-cell">
            <div class="hp-bento-copy">
              <div class="hp-bento-head">
                <h3>{{ t("前端直接跑 Agent", "In-Memory Agent Runtime") }}</h3>
                <OfficeIcon name="arrow-up-right" :size="16" class="hp-bento-arrow" />
              </div>
              <p>
                {{
                  t(
                    "一次加载生成工具，改动先预览再确认。",
                    "One runtime generates multi-LLM tools with proposal diffs.",
                  )
                }}
              </p>
            </div>
            <HomeBentoVisuals kind="agent-code" />
          </router-link>

          <router-link to="/agent-workspace" class="hp-bento-cell">
            <div class="hp-bento-copy">
              <div class="hp-bento-head">
                <h3>{{ t("6 种接入方式", "6 Browser Transports") }}</h3>
                <OfficeIcon name="arrow-up-right" :size="16" class="hp-bento-arrow" />
              </div>
              <p>
                {{
                  t(
                    "内置 WebMCP、MCP 与 WebSocket。",
                    "Built-in WebMCP, MCP, MessagePort & WebSocket bridges.",
                  )
                }}
              </p>
            </div>
            <HomeBentoVisuals kind="transports" />
          </router-link>

          <router-link to="/runtime-limits" class="hp-bento-cell">
            <div class="hp-bento-copy">
              <div class="hp-bento-head">
                <h3>{{ t("完善的自动化测试与校验", "Production CI Quality Gates") }}</h3>
                <OfficeIcon name="arrow-up-right" :size="16" class="hp-bento-arrow" />
              </div>
              <p>
                {{
                  t(
                    "全量构建、无障碍和导出回存自动校验。",
                    "Monorepo builds, axe-core audits & 12-package round-trips.",
                  )
                }}
              </p>
            </div>
            <HomeBentoVisuals kind="ci-gates" />
          </router-link>
        </div>
      </div>
    </section>

    <!-- Section 5: Ecosystem Hub (cn.vite.dev horizontal pill rail) -->
    <section class="hp-section">
      <div class="site-frame">
        <header class="hp-center-band hp-center-eco">
          <h2 class="hp-h2">{{ t("适配多种文档格式与 AI 工具", "Powering Every Format & Agent Workflow") }}</h2>
        </header>
        <div class="hp-eco-body">
          <HomeBentoVisuals kind="ecosystem-hub" />
        </div>
      </div>
    </section>

    <!-- Section 6: Flush Quick-Start Code Switcher -->
    <section class="hp-section">
      <div class="site-frame">
        <header class="hp-center-band hp-center-qs">
          <h2 class="hp-h2">{{ t("几行代码就能接入", "Drop-in Code for Every Format") }}</h2>
        </header>

        <div class="hp-qs-tabs" role="tablist" :aria-label="t('快速开始格式切换', 'Quick start format tabs')">
          <button
            v-for="tab in QUICKSTART_TABS"
            :key="tab.id"
            type="button"
            role="tab"
            :aria-selected="activeTabId === tab.id"
            :class="['hp-qs-tab', { 'is-active': activeTabId === tab.id }]"
            :style="
              activeTabId === tab.id
                ? { '--tab-accent': tab.id === 'neutral' ? 'var(--site-text)' : tab.color }
                : undefined
            "
            @click="activeTabId = tab.id"
          >
            <OfficeIcon
              :name="quickStartIcons[tab.id]"
              :size="16"
              icon-style="layered"
              trigger="hover"
              class="hp-qs-icon"
              :style="{
                color:
                  activeTabId === tab.id
                    ? tab.id === 'neutral'
                      ? 'var(--site-text)'
                      : tab.color
                    : 'var(--site-text-muted)',
              }"
            />
            <span>{{ tab.label }}</span>
          </button>
        </div>

        <Transition name="site-fade-slide" mode="out-in">
          <div :key="activeQuickStart.id" class="hp-qs-split">
            <div class="hp-qs-left">
              <p class="hp-qs-summary">{{ t(activeQuickStart.summaryZh, activeQuickStart.summaryEn) }}</p>
              <DocInstallTabs :packages="activeQuickStart.packages" />
              <div class="hp-qs-spec">
                <div class="hp-qs-spec-row">
                  <span class="hp-qs-spec-k">{{ t("常用 API", "Primary API") }}</span>
                  <code class="hp-qs-spec-v">{{ activeKeyApi }}</code>
                </div>
                <div class="hp-qs-spec-row">
                  <span class="hp-qs-spec-k">{{ t("安装包", "Core Package") }}</span>
                  <code class="hp-qs-spec-v">{{ activeQuickStart.packages.join(" · ") }}</code>
                </div>
              </div>
              <div class="hp-qs-links">
                <router-link :to="activeQuickStart.demoRoute" class="hp-qs-link-primary">
                  <span>{{ t("看在线演示", "Open Demo") }}</span>
                  <OfficeIcon name="arrow-right" :size="14" :stroke-width="1.75" />
                </router-link>
                <router-link :to="`/docs/${activeQuickStart.docSlug}`" class="hp-qs-link-muted">
                  {{ t("查看文档", "Read Docs") }}
                </router-link>
              </div>
            </div>

            <div class="hp-qs-right">
              <DocCodeBlock
                :code="activeQuickStart.code"
                :lang="activeQuickStart.lang"
                :title="activeQuickStart.title"
                :accent="activeQuickStart.id"
                :bare="true"
              />
            </div>
          </div>
        </Transition>
      </div>
    </section>

    <!-- Section 7: Iconic cn.vite.dev CTA Banner -->
    <section class="hp-section hp-cta-section">
      <div class="site-frame hp-cta">
        <h2 class="hp-cta-title">{{ t("开始接入 Agentic Office UI", "Start Building with Agentic Office UI") }}</h2>
        <p class="hp-cta-sub">
          {{
            t(
              "12 个按需安装的 npm 包，配 9 个可交互演示",
              "12 modular npm packages and 9 curated live demos, ready out of the box.",
            )
          }}
        </p>
        <div class="hp-cta-actions">
          <router-link to="/docs/getting-started" class="hp-btn hp-btn-cta-solid">
            {{ t("快速上手", "Get Started") }}
          </router-link>
          <router-link to="/demos" class="hp-btn hp-btn-secondary hp-btn-cta-sec">
            {{ t("浏览演示", "Live Demos") }}
          </router-link>
        </div>
      </div>
    </section>

    <SiteFooter />
  </div>
</template>

<style scoped>
.hp {
  width: 100%;
  background: var(--site-bg);
  color: var(--site-text);
  overflow-x: clip;
}

.hp-section {
  border-bottom: 1px solid var(--site-grid-line);
}

.hp-cta-section {
  border-bottom: 0;
}

/* ===== Section 1: 50/50 Split Hero ===== */
.hp-hero {
  display: grid;
  grid-template-columns: 1fr 1fr;
  padding: 0;
}

.hp-hero-copy {
  padding: 72px 56px 64px 52px;
  border-right: 1px solid var(--site-grid-line);
  display: flex;
  flex-direction: column;
  align-items: flex-start;
  justify-content: center;
  min-width: 0;
}

.hp-byline {
  font-family: var(--site-font-mono);
  font-size: 11.5px;
  letter-spacing: 0.08em;
  color: var(--site-text-muted);
  margin-bottom: 22px;
}

.hp-byline strong {
  color: var(--site-text);
  font-weight: 600;
}

.hp-h1 {
  font-size: clamp(2.85rem, 4.4vw, 3.85rem);
  font-weight: 500;
  line-height: 1.14;
  letter-spacing: -0.025em;
  color: var(--site-text);
  margin: 0 0 20px;
}

.hp-lead {
  font-size: 16.5px;
  line-height: 1.65;
  color: var(--site-text-secondary);
  max-width: 500px;
  margin: 0 0 32px;
}

.hp-hero-ctas {
  display: flex;
  align-items: center;
  flex-wrap: wrap;
  gap: 12px;
  margin-bottom: 56px;
}

.hp-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  height: 38px;
  padding: 0 18px;
  border-radius: 8px;
  font-size: 13.5px;
  font-weight: 500;
  white-space: nowrap;
  transition: transform 140ms ease, background-color 140ms ease, border-color 140ms ease, box-shadow 140ms ease, color 140ms ease;
}

.hp-btn:hover {
  transform: translateY(-1px);
}

.hp-btn-hero {
  background: var(--site-primary-bg);
  color: var(--site-primary-text) !important;
  border: 1px solid var(--site-primary-bg);
  box-shadow: 0 1px 2px rgba(0, 0, 0, 0.26), inset 0 1px 0 rgba(255, 255, 255, 0.2);
}

.hp-btn-hero:hover {
  background: var(--site-primary-hover);
  border-color: var(--site-primary-hover);
}

.hp-btn-hero:active {
  transform: scale(0.985);
}

.hp-btn-github {
  gap: 7px;
}

.hp-btn-secondary {
  background: transparent;
  color: var(--site-text-prose) !important;
  border: 1px solid var(--site-grid-line-strong);
}

.hp-btn-secondary:hover {
  color: var(--site-text) !important;
  background: var(--site-chip-bg);
}

.hp-hero-install {
  width: 100%;
  max-width: 480px;
}

.hp-hero-visual {
  padding: 0;
  display: flex;
  align-items: stretch;
  justify-content: center;
  position: relative;
  overflow: hidden;
  min-width: 0;
}

/* ===== Section 2: Format & Capability Strip ===== */
.hp-strip-head {
  padding: 16px 40px;
  border-bottom: 1px solid var(--site-grid-line);
  font-family: var(--site-font-mono);
  font-size: 11.5px;
  letter-spacing: 0.06em;
  text-transform: uppercase;
  color: var(--site-text-muted);
}

.hp-strip-grid {
  display: grid;
  grid-template-columns: repeat(6, 1fr);
}

.hp-strip-cell {
  height: 82px;
  display: flex;
  align-items: center;
  justify-content: center;
  gap: 10px;
  border-right: 1px solid var(--site-grid-line);
  color: var(--site-text-prose);
  transition: background-color 140ms ease, color 140ms ease;
}

.hp-strip-cell:last-child {
  border-right: 0;
}

.hp-strip-cell:hover {
  background: var(--site-bg-elevated);
  color: var(--site-text);
}

.hp-strip-icon {
  flex-shrink: 0;
  color: var(--site-text-muted);
  transition: color 160ms ease;
}

.hp-strip-cell:hover .hp-strip-icon {
  color: var(--strip-color, var(--site-text));
}

.hp-strip-text {
  display: flex;
  flex-direction: column;
  gap: 2px;
  min-width: 0;
}

.hp-strip-label {
  font-size: 14px;
  font-weight: 600;
  line-height: 1.2;
  letter-spacing: -0.015em;
}

.hp-strip-sub {
  font-size: 10.5px;
  line-height: 1.2;
  color: var(--site-text-muted);
  white-space: nowrap;
}

/* ===== Centered Header Bands ===== */
.hp-center-band {
  padding: 96px 32px 84px;
  text-align: center;
  border-bottom: 1px solid var(--site-grid-line);
}

.hp-center-eco {
  padding: 92px 32px 80px;
}

.hp-center-qs {
  padding: 84px 32px 56px;
}

.hp-h2 {
  font-size: clamp(2rem, 3.3vw, 2.8rem);
  font-weight: 500;
  letter-spacing: -0.025em;
  line-height: 1.18;
  color: var(--site-text);
  margin: 0;
}

.hp-sub {
  font-size: 17px;
  line-height: 1.6;
  color: var(--site-text-secondary);
  margin: 14px auto 0;
  max-width: 580px;
}

/* ===== Flush 2×2 Bento Grid ===== */
.hp-bento {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
}

.hp-bento-cell {
  display: flex;
  flex-direction: column;
  justify-content: space-between;
  background: var(--site-bg);
  border-bottom: 1px solid var(--site-grid-line);
  border-right: 1px solid var(--site-grid-line);
  min-width: 0;
  transition: background-color 180ms ease;
}

.hp-bento-cell:nth-child(2n) {
  border-right: 0;
}

.hp-bento-cell:nth-last-child(-n + 2) {
  border-bottom: 0;
}

.hp-bento-cell:hover {
  background: var(--site-bg-elevated);
}

.hp-bento-copy {
  padding: 36px 40px 28px;
}

.hp-bento-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  margin-bottom: 10px;
}

.hp-bento-copy h3 {
  font-size: 19.5px;
  font-weight: 500;
  letter-spacing: -0.02em;
  color: var(--site-text);
  margin: 0;
}

.hp-bento-arrow {
  color: var(--site-text-muted);
  opacity: 0;
  transform: translate(-3px, 3px);
  transition: opacity 160ms ease, transform 160ms ease;
  flex-shrink: 0;
}

.hp-bento-cell:hover .hp-bento-arrow {
  opacity: 1;
  transform: translate(0, 0);
}

.hp-bento-copy p {
  font-size: 15px;
  line-height: 1.6;
  color: var(--site-text-secondary);
  max-width: 440px;
  margin: 0;
}

/* ===== Section 5: Ecosystem Hub ===== */
.hp-eco-body {
  padding: 76px 36px;
}

/* ===== Section 6: Flush Quick-Start Code Switcher ===== */
.hp-qs-tabs {
  display: flex;
  align-items: center;
  gap: 6px;
  padding: 0 36px;
  border-bottom: 1px solid var(--site-grid-line);
  overflow-x: auto;
  scrollbar-width: none;
}

.hp-qs-tabs::-webkit-scrollbar {
  display: none;
}

.hp-qs-tab {
  position: relative;
  display: inline-flex;
  align-items: center;
  gap: 8px;
  height: 50px;
  padding: 0 14px;
  font-family: var(--site-font-mono);
  font-size: 13px;
  font-weight: 500;
  color: var(--site-text-muted);
  white-space: nowrap;
  flex-shrink: 0;
  transition: color 140ms ease;
}

.hp-qs-tab:hover {
  color: var(--site-text-prose);
}

.hp-qs-tab.is-active {
  color: var(--site-text);
}

.hp-qs-tab.is-active::after {
  content: "";
  position: absolute;
  left: 12px;
  right: 12px;
  bottom: 0;
  height: 2px;
  background: var(--tab-accent, var(--site-text));
}

.hp-qs-icon {
  flex-shrink: 0;
  transition: color 140ms ease;
}

.hp-qs-split {
  display: grid;
  grid-template-columns: minmax(0, 0.94fr) minmax(0, 1.06fr);
}

.hp-qs-left {
  padding: 32px 32px 36px;
  border-right: 1px solid var(--site-grid-line);
  display: flex;
  flex-direction: column;
  justify-content: flex-start;
  gap: 22px;
  min-width: 0;
}

.hp-qs-summary {
  font-size: 15px;
  line-height: 1.65;
  color: var(--site-text-secondary);
  margin: 0;
}

.hp-qs-spec {
  display: flex;
  flex-direction: column;
  border: 1px solid var(--site-grid-line);
  border-radius: 8px;
  background: var(--site-surface-subtle);
  overflow: hidden;
}

.hp-qs-spec-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  padding: 9px 14px;
  font-size: 12.5px;
  min-width: 0;
}

.hp-qs-spec-row + .hp-qs-spec-row {
  border-top: 1px solid var(--site-grid-line);
}

.hp-qs-spec-k {
  color: var(--site-text-muted);
  white-space: nowrap;
  flex-shrink: 0;
}

.hp-qs-spec-v {
  font-family: var(--site-font-mono);
  font-size: 11.5px;
  color: var(--site-text);
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}

.hp-qs-links {
  display: flex;
  align-items: center;
  gap: 20px;
}

.hp-qs-link-primary {
  display: inline-flex;
  align-items: center;
  gap: 5px;
  font-size: 14px;
  font-weight: 550;
  color: var(--site-text);
}

.hp-qs-link-primary:hover {
  text-decoration: underline;
  text-underline-offset: 4px;
}

.hp-qs-link-muted {
  font-size: 14px;
  color: var(--site-text-secondary);
}

.hp-qs-link-muted:hover {
  color: var(--site-text);
}

.hp-qs-right {
  padding: 20px 28px;
  background: var(--site-code-bg);
  min-width: 0;
  display: flex;
  align-items: flex-start;
}

/* ===== Section 7: Iconic CTA Banner ===== */
.hp-cta {
  padding: 120px 32px;
  text-align: center;
  display: flex;
  flex-direction: column;
  align-items: center;
}

.hp-cta-title {
  font-size: clamp(2.1rem, 3.5vw, 2.95rem);
  font-weight: 500;
  letter-spacing: -0.025em;
  line-height: 1.18;
  color: var(--site-text);
  margin: 0 0 14px;
}

.hp-cta-sub {
  font-size: 16.5px;
  line-height: 1.6;
  color: var(--site-text-secondary);
  margin: 0 0 32px;
  max-width: 540px;
}

.hp-cta-actions {
  display: flex;
  align-items: center;
  justify-content: center;
  flex-wrap: wrap;
  gap: 12px;
}

.hp-btn-cta-solid {
  height: 42px;
  padding: 0 26px;
  background: var(--site-primary-bg);
  color: var(--site-primary-text) !important;
  border: 1px solid var(--site-primary-bg);
  font-weight: 600;
}

.hp-btn-cta-solid:hover {
  background: var(--site-primary-hover);
  border-color: var(--site-primary-hover);
}

.hp-btn-cta-sec {
  height: 42px;
  padding: 0 22px;
}

/* ===== Responsive ===== */
@media (max-width: 1040px) {
  .hp-hero {
    grid-template-columns: 1fr;
  }
  .hp-hero-copy {
    border-right: 0;
    border-bottom: 1px solid var(--site-grid-line);
    padding: 52px 32px 44px;
  }
  .hp-strip-grid {
    grid-template-columns: repeat(3, 1fr);
  }
  .hp-strip-cell:nth-child(3) {
    border-right: 0;
  }
  .hp-strip-cell:nth-child(-n + 3) {
    border-bottom: 1px solid var(--site-grid-line);
  }
  .hp-qs-split {
    grid-template-columns: 1fr;
  }
  .hp-qs-left {
    border-right: 0;
    border-bottom: 1px solid var(--site-grid-line);
  }
}

@media (max-width: 760px) {
  .hp-hero-copy {
    padding: 40px 20px 36px;
  }
  .hp-h1 {
    font-size: clamp(2.15rem, 9vw, 2.75rem);
  }
  .hp-lead {
    font-size: 15.5px;
    margin-bottom: 24px;
  }
  .hp-hero-ctas {
    margin-bottom: 32px;
  }
  .hp-strip-head {
    padding: 16px 20px;
    font-size: 13px;
  }
  .hp-strip-grid {
    grid-template-columns: repeat(2, 1fr);
  }
  .hp-strip-cell {
    height: 68px;
    border-right: 1px solid var(--site-grid-line);
    border-bottom: 1px solid var(--site-grid-line);
  }
  .hp-strip-cell:nth-child(2n) {
    border-right: 0;
  }
  .hp-strip-cell:nth-last-child(-n + 2) {
    border-bottom: 0;
  }
  .hp-center-band,
  .hp-center-eco,
  .hp-center-qs {
    padding: 64px 20px 48px;
  }
  .hp-bento {
    grid-template-columns: 1fr;
  }
  .hp-bento-cell {
    border-right: 0;
    border-bottom: 1px solid var(--site-grid-line);
  }
  .hp-bento-cell:last-child {
    border-bottom: 0;
  }
  .hp-bento-cell:nth-last-child(2) {
    border-bottom: 1px solid var(--site-grid-line);
  }
  .hp-bento-copy {
    padding: 28px 20px 20px;
  }
  .hp-eco-body {
    padding: 48px 18px;
  }
  .hp-qs-tabs {
    padding: 0 16px;
  }
  .hp-qs-left {
    padding: 28px 20px;
  }
  .hp-qs-right {
    padding: 20px 16px;
  }
  .hp-cta {
    padding: 80px 20px;
  }
}
</style>
