<script setup lang="ts">
import { ref } from "vue"
import { OfficeIcon } from "@arcships/vue-ui"
import beamCobaltUrl from "../assets/beam-cobalt.webp"
import beamWarmUrl from "../assets/beam-warm.webp"
import { isoTangentHalfWidth, roundedIsoPath, roundedIsoWallPath } from "../lib/iso-geometry"
import { useSiteLocale } from "../site-theme"

export type BentoVisualKind =
  | "docx-pages"
  | "xlsx-formula"
  | "tiles-grid"
  | "multi-stage"
  | "ref-stack"
  | "agent-code"
  | "transports"
  | "ci-gates"
  | "ecosystem-hub"

defineProps<{
  kind: BentoVisualKind
}>()

const { t } = useSiteLocale()

// 3×2 sculpted isometric keycap lattice coordinates (viewBox 420x236)
interface IsoKeycap {
  id: string
  icon: string
  cx: number
  cy: number
  color: string
  label: string
}

const keyRx = 40
const keyRy = 23.1
const keyDepth = 9
const keyTopD = roundedIsoPath(0, 0, keyRx, keyRy, 0.24)
const keyWallD = roundedIsoWallPath(0, 0, keyRx, keyRy, keyDepth, 0.24)
const keyRimD = roundedIsoPath(0, 0, keyRx - 2.6, keyRy - 1.5, 0.24)

// Arranged on a true 3×2 isometric lattice, sorted back-to-front for proper painter's order
const isoStepX = 48
const isoStepY = 27.7
const keyBaseX = 186
const keyBaseY = 74
const isoKeys: IsoKeycap[] = [
  // Row 0 (back row: col 0, 1, 2)
  { id: "docx", icon: "file-text", cx: keyBaseX + 0 * isoStepX - 0 * isoStepX, cy: keyBaseY + 0 * isoStepY + 0 * isoStepY, color: "var(--fmt-docx)", label: "DOCX" },
  { id: "xlsx", icon: "file-spreadsheet", cx: keyBaseX + 1 * isoStepX - 0 * isoStepX, cy: keyBaseY + 1 * isoStepY + 0 * isoStepY, color: "var(--fmt-xlsx)", label: "XLSX" },
  { id: "pptx", icon: "presentation", cx: keyBaseX + 2 * isoStepX - 0 * isoStepX, cy: keyBaseY + 2 * isoStepY + 0 * isoStepY, color: "var(--fmt-pptx)", label: "PPTX" },
  // Row 1 (front row: col 0, 1, 2)
  { id: "pdf", icon: "file-pdf", cx: keyBaseX + 0 * isoStepX - 1 * isoStepX, cy: keyBaseY + 0 * isoStepY + 1 * isoStepY + 2, color: "var(--fmt-pdf)", label: "PDF" },
  { id: "ofd", icon: "stamp", cx: keyBaseX + 1 * isoStepX - 1 * isoStepX, cy: keyBaseY + 1 * isoStepY + 1 * isoStepY + 2, color: "var(--fmt-ofd)", label: "OFD" },
  { id: "ui", icon: "blocks", cx: keyBaseX + 2 * isoStepX - 1 * isoStepX, cy: keyBaseY + 2 * isoStepY + 1 * isoStepY + 2, color: "var(--site-text-secondary)", label: "UI" },
]

// 3-layer sculpted anodized ref-stack plates
const refPlateRx = 86
const refPlateRy = 42
const refPlateDepth = 7
const refRightApexX = 154 + isoTangentHalfWidth(refPlateRx, 0.2)
const refTopD = roundedIsoPath(0, 0, refPlateRx, refPlateRy, 0.2)
const refWallD = roundedIsoWallPath(0, 0, refPlateRx, refPlateRy, refPlateDepth, 0.2)

const refLayers = [
  { id: "region", cy: 56, color: "var(--fmt-pptx)", label: "REGION" },
  { id: "object", cy: 108, color: "var(--fmt-xlsx)", label: "OBJECT" },
  { id: "content", cy: 160, color: "var(--fmt-docx)", label: "CONTENT" },
]

// Central sculpted 180×126 diamond chip for Ecosystem Hub
const ecoChipCx = 90
const ecoChipCy = 55
const ecoChipRx = 82
const ecoChipRy = 47.3
const ecoChipDepth = 16
const ecoChipTop = roundedIsoPath(ecoChipCx, ecoChipCy, ecoChipRx, ecoChipRy, 0.2)
const ecoChipWall = roundedIsoWallPath(ecoChipCx, ecoChipCy, ecoChipRx, ecoChipRy, ecoChipDepth, 0.2)
const ecoChipRim = roundedIsoPath(ecoChipCx, ecoChipCy, 79, 45.6, 0.2)
const ecoChipShadow = roundedIsoPath(ecoChipCx, 76, 80, 45.6, 0.2)

interface EcoTile {
  id: string
  icon: string
  abbr: string
  pkg: string
  labelZh: string
  labelEn: string
  to: string
  color: string
  fade: number
}

const leftEcosystem: EcoTile[] = [
  { id: "docx", icon: "file-text", abbr: "DOCX", pkg: "@arcships/vue-docx", labelZh: "Word 文档引擎", labelEn: "Word Document Engine", to: "/docx-editor", color: "var(--fmt-docx)", fade: 0.84 },
  { id: "xlsx", icon: "file-spreadsheet", abbr: "XLSX", pkg: "@arcships/vue-xlsx", labelZh: "电子表格与公式引擎", labelEn: "Spreadsheet & Formula Engine", to: "/xlsx-editor", color: "var(--fmt-xlsx)", fade: 0.92 },
  { id: "pptx", icon: "presentation", abbr: "PPTX", pkg: "@arcships/vue-pptx", labelZh: "演示文稿与舞台引擎", labelEn: "Presentation & Stage Engine", to: "/pptx-editor", color: "var(--fmt-pptx)", fade: 0.98 },
  { id: "pdf", icon: "file-pdf", abbr: "PDF", pkg: "@arcships/vue-pdf", labelZh: "PDFium 渲染与批注", labelEn: "PDFium Render & Annotate", to: "/pdf-editor", color: "var(--fmt-pdf)", fade: 1 },
  { id: "ofd", icon: "stamp", abbr: "OFD", pkg: "@arcships/vue-ofd", labelZh: "国标 OFD 电子签章", labelEn: "OFD & Electronic Seals", to: "/ofd-editor", color: "var(--fmt-ofd)", fade: 1 },
]

const rightEcosystem: EcoTile[] = [
  { id: "agent", icon: "bot", abbr: "Agent", pkg: "@arcships/office-agent", labelZh: "内存级 Agent Runtime", labelEn: "In-Memory Agent Runtime", to: "/agent-workspace", color: "var(--fmt-docx)", fade: 1 },
  { id: "mcp", icon: "plug", abbr: "MCP", pkg: "createMcpHandler()", labelZh: "MCP JSON-RPC 桥接", labelEn: "MCP JSON-RPC Bridge", to: "/docs/office-agent", color: "var(--fmt-xlsx)", fade: 1 },
  { id: "web", icon: "globe", abbr: "Web", pkg: "registerWebMcpTools()", labelZh: "WebMCP 浏览器工具", labelEn: "WebMCP Browser Tools", to: "/docs/office-agent", color: "var(--fmt-pptx)", fade: 0.98 },
  { id: "ui", icon: "blocks", abbr: "UI", pkg: "@arcships/vue-ui", labelZh: "共享 UI 原语与组件块", labelEn: "Shared UI Primitives & Blocks", to: "/file-system?demo=1", color: "var(--fmt-pdf)", fade: 0.92 },
  { id: "core", icon: "target", abbr: "Core", pkg: "@arcships/office-interaction", labelZh: "三层结构化引用协议", labelEn: "3-Layer Reference Protocol", to: "/docs/reference-selection", color: "var(--fmt-ofd)", fade: 0.84 },
]

const activeEco = ref<EcoTile>(leftEcosystem[0]!)

const transportList = [
  { name: "WebMCP", icon: "globe", tag: "Browser", color: "var(--fmt-docx)" },
  { name: "MCP JSON-RPC", icon: "plug", tag: "HTTP / Stdio", color: "var(--fmt-xlsx)" },
  { name: "BroadcastChannel", icon: "radio", tag: "Multi-Tab", color: "var(--fmt-pptx)" },
  { name: "MessagePort", icon: "send", tag: "iframe", color: "var(--fmt-pdf)" },
  { name: "Window Bridge", icon: "link-2", tag: "postMessage", color: "var(--fmt-ofd)" },
  { name: "WebSocket", icon: "network", tag: "Remote", color: "var(--site-text-secondary)" },
]

const ciSteps = [
  { label: "Set up workspace", time: "2s", highlight: true },
  { label: "pnpm install --frozen-lockfile", time: "4s", highlight: false },
  { label: "turbo build · 31 packages", time: "18s", highlight: false },
  { label: "axe-core a11y · 0 violations", time: "6s", highlight: false },
  { label: "verify-icons & lint:style", time: "3s", highlight: false },
  { label: "npm publish · v1.0.0-rc.1 12/12", time: "9s", highlight: false },
]
</script>

<template>
  <!-- 1. DOCX Paginated Fidelity — Sweeping cobalt volumetric beam + floating dark status pill & terminal -->
  <div v-if="kind === 'docx-pages'" class="bv bv-docx">
    <div
      class="bv-beam"
      :style="{ backgroundImage: `url(${beamCobaltUrl})` }"
      aria-hidden="true"
    />
    <div class="bv-beam-veil" aria-hidden="true" />
    <div class="bv-docx-stack">
      <div class="bv-pill-float">
        <OfficeIcon name="file-text" :size="13" :stroke-width="1.8" class="c-blue bv-pill-ico" />
        <span class="c-blue">DOCX</span>
        <span class="c-dim">v1.0.0-rc.1</span>
        <span class="c-gap" aria-hidden="true" />
        <span class="c-dim">ready in</span>
        <strong class="c-hi">42</strong>
        <span class="c-dim">ms</span>
      </div>
      <div class="bv-term-card">
        <div class="bv-term-line">
          <OfficeIcon name="arrow-right" :size="12" :stroke-width="1.8" class="c-arrow-ico" />
          <span class="c-key">Pages:</span>
          <span class="c-val-blue">12 pages (A4 · 300dpi)</span>
        </div>
        <div class="bv-term-line">
          <OfficeIcon name="arrow-right" :size="12" :stroke-width="1.8" class="c-arrow-ico" />
          <span class="c-key">Review:</span>
          <span class="c-val-dim">4 comment threads · 2 tracked changes</span>
        </div>
        <div class="bv-term-line">
          <OfficeIcon name="arrow-right" :size="12" :stroke-width="1.8" class="c-arrow-ico" />
          <span class="c-key">Export:</span>
          <span class="c-val-dim">byte-preserving OOXML round-trip</span>
        </div>
        <div class="bv-term-foot">
          <span class="c-time">14:22:08</span>
          <span class="c-pkg">[docx]</span>
          <span class="c-scope">(layout)</span>
          <span class="c-act">converged</span>
          <span class="c-path">/clause-4.2 in 11ms</span>
        </div>
      </div>
    </div>
  </div>

  <!-- 2. XLSX Formula & Charts — Glowing emerald pill + light-spill gradient border wrapper -->
  <div v-else-if="kind === 'xlsx-formula'" class="bv bv-xlsx">
    <div class="bv-xlsx-scene">
      <div class="bv-glow-pill bv-glow-xlsx">
        <OfficeIcon name="sigma" :size="13" :stroke-width="1.8" class="bv-pill-ico" />
        <span>=SUM(B2:B5) * 1.08</span>
      </div>
      <div class="bv-spill-wrap bv-spill-xlsx">
        <div class="bv-bleed-win">
          <div class="bv-win-grid">
            <div class="bv-gcell ghead" />
            <div class="bv-gcell ghead">A</div>
            <div class="bv-gcell ghead">B</div>
            <div class="bv-gcell ghead">C</div>
            <div class="bv-gcell gidx">2</div>
            <div class="bv-gcell">Q1 Rev</div>
            <div class="bv-gcell num">12,400</div>
            <div class="bv-gcell num pos">+14.2%</div>
            <div class="bv-gcell gidx">3</div>
            <div class="bv-gcell">Q2 Rev</div>
            <div class="bv-gcell num gactive">16,800</div>
            <div class="bv-gcell num pos">+35.5%</div>
            <div class="bv-gcell gidx">4</div>
            <div class="bv-gcell">Q3 Rev</div>
            <div class="bv-gcell num">16,100</div>
            <div class="bv-gcell num pos">+22.1%</div>
            <div class="bv-gcell gidx">5</div>
            <div class="bv-gcell">Total</div>
            <div class="bv-gcell num strong">48,924</div>
            <div class="bv-gcell num em">WASM</div>
          </div>
        </div>
      </div>
    </div>
  </div>

  <!-- 3. Precision Sculpted SVG 3×2 Isometric Anodized Keycap Lattice -->
  <div v-else-if="kind === 'tiles-grid'" class="bv bv-tiles">
    <svg viewBox="0 0 420 236" class="bv-keys-svg" aria-hidden="true">
      <defs>
        <linearGradient id="bv-key-top" x1="0%" y1="0%" x2="100%" y2="100%">
          <stop offset="0%" class="bv-kt-a" />
          <stop offset="100%" class="bv-kt-b" />
        </linearGradient>
        <linearGradient id="bv-key-wall" x1="0%" y1="0%" x2="100%" y2="0%">
          <stop offset="0%" class="bv-kw-a" />
          <stop offset="50%" class="bv-kw-b" />
          <stop offset="100%" class="bv-kw-c" />
        </linearGradient>
        <filter id="bv-key-shadow" x="-30%" y="-30%" width="160%" height="180%">
          <feDropShadow dx="0" dy="9" stdDeviation="6" flood-color="#000000" flood-opacity="0.48" />
        </filter>
      </defs>

      <g
        v-for="k in isoKeys"
        :key="k.id"
        :transform="`translate(${k.cx}, ${k.cy})`"
        class="bv-svg-key"
        :style="{ '--kc': k.color }"
      >
        <g class="bv-key-lift">
          <path :d="keyWallD" fill="url(#bv-key-wall)" filter="url(#bv-key-shadow)" class="bv-key-wall-p" />
          <path :d="keyTopD" fill="url(#bv-key-top)" class="bv-key-top-p" />
          <path :d="keyRimD" fill="none" class="bv-key-rim-p" stroke-width="0.8" />
          <!-- Isometric-projected Kubai monochrome icons -->
          <g transform="matrix(0.866, 0.5, -0.866, 0.5, 0, 0)" class="bv-key-glyph">
            <g transform="translate(-10, -10)">
              <OfficeIcon :name="k.icon" :size="20" icon-style="layered" trigger="none" />
            </g>
          </g>
        </g>
      </g>
    </svg>
  </div>

  <!-- 4. PPTX / PDF / OFD Multi-Stage — Warm volumetric beam + complete centered floating terminal -->
  <div v-else-if="kind === 'multi-stage'" class="bv bv-multi">
    <div
      class="bv-beam"
      :style="{ backgroundImage: `url(${beamWarmUrl})` }"
      aria-hidden="true"
    />
    <div class="bv-beam-veil bv-beam-veil-warm" aria-hidden="true" />
    <div class="bv-multi-win">
      <div class="bv-m-cmd">
        <OfficeIcon name="terminal" :size="12" :stroke-width="1.8" class="bv-m-ico" />
        <span>$ office-stage render --all</span>
      </div>
      <div class="bv-m-info">
        <span class="bv-m-orange">engines</span>
        <span>&nbsp;booting pure-browser WASM pipeline...</span>
      </div>
      <div class="bv-m-ok-muted">
        <OfficeIcon name="circle-check" :size="12" :stroke-width="1.8" class="bv-m-ico" />
        <span>3 formats initialized in worker pool.</span>
      </div>
      <div class="bv-m-files">
        <div class="bv-m-file">
          <span class="bv-m-name c-orange">pptx/present-stage.wasm</span>
          <span class="bv-m-size">60 fps</span>
        </div>
        <div class="bv-m-file">
          <span class="bv-m-name c-red">pdf/pdfium-char-bbox.wasm</span>
          <span class="bv-m-size">4.63 MB</span>
        </div>
        <div class="bv-m-file">
          <span class="bv-m-name c-rose">ofd/gb33190-seal-verify.wasm</span>
          <span class="bv-m-size">100% ok</span>
        </div>
      </div>
      <div class="bv-m-done">
        <OfficeIcon name="circle-check" :size="12" :stroke-width="1.8" class="bv-m-ico" />
        <span>ready in 186ms</span>
      </div>
    </div>
  </div>

  <!-- 5. 3-Layer Reference Stack — Sculpted rounded obsidian isometric plates -->
  <div v-else-if="kind === 'ref-stack'" class="bv bv-ref">
    <svg viewBox="0 0 460 220" class="bv-ref-svg" aria-hidden="true">
      <defs>
        <linearGradient id="bv-ref-face" x1="0%" y1="0%" x2="100%" y2="100%">
          <stop offset="0%" class="bv-rf-a" />
          <stop offset="100%" class="bv-rf-b" />
        </linearGradient>
      </defs>
      <!-- Render bottom-to-top so top plates overlap naturally -->
      <g
        v-for="layer in [...refLayers].reverse()"
        :key="layer.id"
        :class="['bv-ref-layer', `bv-ref-layer--${layer.id}`]"
      >
        <g :transform="`translate(154, ${layer.cy})`">
          <path :d="refWallD" class="bv-ref-wall" :style="{ stroke: layer.color }" stroke-opacity="0.32" stroke-width="0.7" />
          <path :d="refTopD" fill="url(#bv-ref-face)" :style="{ stroke: layer.color }" stroke-opacity="0.78" stroke-width="1.25" />
          <path :d="refTopD" :style="{ fill: layer.color }" fill-opacity="0.06" />
        </g>
        <line
          :x1="refRightApexX"
          :y1="layer.cy + refPlateDepth / 2"
          x2="314"
          :y2="layer.cy + refPlateDepth / 2"
          :style="{ stroke: layer.color }"
          stroke-opacity="0.48"
          stroke-width="1"
          stroke-dasharray="2 4"
        />
        <circle :cx="refRightApexX" :cy="layer.cy + refPlateDepth / 2" r="2" :style="{ fill: layer.color }" opacity="0.85" />
        <text
          x="326"
          :y="layer.cy + refPlateDepth / 2 + 4"
          class="bv-ref-label"
          font-size="11"
          font-weight="500"
          letter-spacing="0.16em"
        >
          {{ layer.label }}
        </text>
      </g>
    </svg>
  </div>

  <!-- 6. Agent Runtime Code — Cobalt glowing pill + light-spill radial gradient border wrapper -->
  <div v-else-if="kind === 'agent-code'" class="bv bv-agent-code">
    <div class="bv-xlsx-scene">
      <div class="bv-glow-pill bv-glow-agent">
        <OfficeIcon name="bot" :size="13" :stroke-width="1.8" class="bv-pill-ico" />
        <span>createOfficeAgentRuntime()</span>
      </div>
      <div class="bv-spill-wrap bv-spill-agent">
        <div class="bv-bleed-win bv-code-win">
          <pre class="bv-pre"><code><span class="ck">const</span> rt = <span class="cf">createOfficeAgentRuntime</span>()
<span class="ck">const</span> s  = <span class="ck">await</span> rt.<span class="cf">openSession</span>(file)
<span class="cc">// OpenAI · Anthropic · Gemini</span>
<span class="ck">await</span> s.<span class="cf">proposePatch</span>({
  op: <span class="cs">"replace"</span>,
  ref: <span class="cs">"p#18[14..46]"</span>,
})</code></pre>
        </div>
      </div>
    </div>
  </div>

  <!-- 7. 6 Browser Transports — Clean dark architectural protocol grid -->
  <div v-else-if="kind === 'transports'" class="bv bv-transports">
    <div class="bv-tx-grid-bg" aria-hidden="true" />
    <div class="bv-tx-grid">
      <div v-for="tx in transportList" :key="tx.name" class="bv-tx-pill">
        <OfficeIcon
          :name="tx.icon"
          :size="14"
          :stroke-width="1.75"
          trigger="hover"
          class="bv-tx-icon"
          :style="{ color: tx.color }"
        />
        <span class="bv-tx-name">{{ tx.name }}</span>
        <span class="bv-tx-tag">{{ tx.tag }}</span>
      </div>
    </div>
  </div>

  <!-- 8. CI Quality Gates — 6-row GitHub Actions dark card fading smoothly into canvas -->
  <div v-else-if="kind === 'ci-gates'" class="bv bv-gates">
    <div class="bv-ci-card">
      <div v-for="step in ciSteps" :key="step.label" :class="['bv-ci-row', { 'is-top': step.highlight }]">
        <span class="bv-ci-check" aria-hidden="true">
          <OfficeIcon name="circle-check" :size="14" :stroke-width="1.75" trigger="none" />
        </span>
        <span class="bv-ci-label">{{ step.label }}</span>
        <span class="bv-ci-time">{{ step.time }}</span>
      </div>
    </div>
  </div>

  <!-- 9. Ecosystem Hub — Exact cn.vite.dev horizontal fading pill rails + 3D diamond SVG chip -->
  <div v-else-if="kind === 'ecosystem-hub'" class="eco">
    <div class="eco-rail">
      <!-- Left pill rail with left-to-right fading gradient border -->
      <div class="eco-pill-border eco-pill-left" role="group" :aria-label="t('五大文档格式引擎', 'Five document format engines')">
        <div class="eco-pill-inner">
          <router-link
            v-for="item in leftEcosystem"
            :key="item.id"
            :to="item.to"
            class="eco-tile"
            :class="{ 'is-active': activeEco.id === item.id }"
            :style="{ '--tc': item.color, '--tile-fade': item.fade }"
            :aria-label="`${item.abbr} — ${item.pkg}`"
            @mouseenter="activeEco = item"
            @focus="activeEco = item"
          >
            <OfficeIcon
              :name="item.icon"
              :size="22"
              icon-style="layered"
              trigger="hover"
            />
          </router-link>
        </div>
      </div>

      <!-- Crisp 1px glowing horizontal connector -->
      <div class="eco-wire eco-wire-left" :style="{ '--dc': activeEco.color }" aria-hidden="true" />

      <!-- Large sculpted 180×126 3D isometric obsidian diamond SVG chip -->
      <div class="eco-center-svg-wrap" :style="{ '--dc': activeEco.color }" aria-hidden="true">
        <svg viewBox="0 0 180 126" width="180" height="126" class="eco-chip-svg">
          <defs>
            <filter id="eco-grain" x="0%" y="0%" width="100%" height="100%">
              <feTurbulence type="fractalNoise" baseFrequency="0.95" numOctaves="3" stitchTiles="stitch" result="n" />
              <feColorMatrix type="saturate" values="0" in="n" />
            </filter>
            <clipPath id="eco-top-clip">
              <path :d="ecoChipTop" />
            </clipPath>
            <linearGradient id="eco-top-grad" x1="12%" y1="0%" x2="88%" y2="100%">
              <stop offset="0%" class="eco-t-a" />
              <stop offset="55%" class="eco-t-b" />
              <stop offset="100%" class="eco-t-c" />
            </linearGradient>
            <linearGradient id="eco-wall-grad" x1="0%" y1="0%" x2="100%" y2="0%">
              <stop offset="0%" class="eco-w-edge" />
              <stop offset="22%" :style="{ stopColor: activeEco.color }" stop-opacity="0.72" />
              <stop offset="48%" stop-color="#ffffff" stop-opacity="0.88" />
              <stop offset="66%" :style="{ stopColor: activeEco.color }" stop-opacity="0.94" />
              <stop offset="100%" class="eco-w-edge" />
            </linearGradient>
            <linearGradient id="eco-wall-shade" x1="0%" y1="0%" x2="0%" y2="100%">
              <stop offset="0%" stop-color="#ffffff" stop-opacity="0.22" />
              <stop offset="35%" stop-color="#000000" stop-opacity="0" />
              <stop offset="100%" stop-color="#000000" stop-opacity="0.58" />
            </linearGradient>
            <filter id="eco-bloom" x="-40%" y="-40%" width="180%" height="180%">
              <feGaussianBlur stdDeviation="10" />
            </filter>
          </defs>
          <path :d="ecoChipShadow" :style="{ fill: activeEco.color }" opacity="0.24" filter="url(#eco-bloom)" class="eco-bloom-p" />
          <path :d="ecoChipWall" fill="url(#eco-wall-grad)" />
          <path :d="ecoChipWall" fill="url(#eco-wall-shade)" />
          <path :d="ecoChipTop" fill="url(#eco-top-grad)" :style="{ stroke: activeEco.color }" stroke-opacity="0.55" stroke-width="1.1" class="eco-top-p" />
          <rect x="6" y="8" width="168" height="94" filter="url(#eco-grain)" clip-path="url(#eco-top-clip)" class="eco-grain-p" />
          <path :d="ecoChipRim" fill="none" class="eco-rim-p" stroke-width="0.8" />
          <!-- Crisp centered white hexagon emblem -->
          <g :transform="`translate(${ecoChipCx}, ${ecoChipCy}) scale(1, 0.58)`">
            <circle r="21" class="eco-emblem-disc" />
            <path d="M0 -13L11.2 -6.5V6.5L0 13L-11.2 6.5V-6.5Z" fill="none" class="eco-emblem-hex" stroke-width="2.2" stroke-linejoin="round" />
            <circle r="3.4" class="eco-emblem-core" />
          </g>
        </svg>
      </div>

      <!-- Crisp 1px glowing horizontal connector -->
      <div class="eco-wire eco-wire-right" :style="{ '--dc': activeEco.color }" aria-hidden="true" />

      <!-- Right pill rail with right-fading gradient border -->
      <div class="eco-pill-border eco-pill-right" role="group" :aria-label="t('Agent 与 UI 生态', 'Agent & UI ecosystem')">
        <div class="eco-pill-inner">
          <router-link
            v-for="item in rightEcosystem"
            :key="item.id"
            :to="item.to"
            class="eco-tile"
            :class="{ 'is-active': activeEco.id === item.id }"
            :style="{ '--tc': item.color, '--tile-fade': item.fade }"
            :aria-label="`${item.abbr} — ${item.pkg}`"
            @mouseenter="activeEco = item"
            @focus="activeEco = item"
          >
            <OfficeIcon
              :name="item.icon"
              :size="22"
              icon-style="layered"
              trigger="hover"
            />
          </router-link>
        </div>
      </div>
    </div>

    <div class="eco-caption">
      <Transition name="site-fade-slide" mode="out-in">
        <span :key="activeEco.id" class="eco-caption-inner">
          <span class="eco-cap-dot" :style="{ background: activeEco.color }" />
          <code class="eco-cap-pkg">{{ activeEco.pkg }}</code>
          <span class="eco-cap-sep">·</span>
          <span class="eco-cap-label">{{ t(activeEco.labelZh, activeEco.labelEn) }}</span>
        </span>
      </Transition>
    </div>
  </div>
</template>

<style scoped>
/* Base flush full-bleed bento visual container */
.bv {
  position: relative;
  min-height: 268px;
  border: 0;
  border-radius: 0;
  background: transparent;
  overflow: hidden;
  display: flex;
  align-items: center;
  justify-content: center;
  width: 100%;
}

/* Full-bleed studio volumetric light-beam WebP layers */
.bv-beam {
  position: absolute;
  inset: 0;
  background-size: cover;
  background-position: center;
  background-repeat: no-repeat;
  filter: saturate(0.65) contrast(0.96);
  opacity: 0.78;
  pointer-events: none;
}

.bv-beam-veil {
  position: absolute;
  inset: 0;
  background: radial-gradient(ellipse 90% 90% at 50% 50%, rgba(9, 9, 11, 0.14), rgba(9, 9, 11, 0.56));
  pointer-events: none;
}

[data-site-theme="light"] .bv-beam-veil {
  background: linear-gradient(135deg, rgba(250, 250, 248, 0.36), rgba(250, 250, 248, 0.22));
}

[data-site-theme="light"] .bv-beam-veil-warm {
  background: linear-gradient(135deg, rgba(250, 250, 248, 0.38), rgba(250, 250, 248, 0.24));
}

/* 1. DOCX floating dark pill + terminal card */
.bv-docx-stack {
  position: relative;
  z-index: 1;
  width: 84%;
  max-width: 470px;
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 14px;
  padding: 28px 0;
}

.bv-pill-float {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  padding: 10px 20px;
  border-radius: 9px;
  background: #0c0c0e;
  border: 1px solid rgba(255, 255, 255, 0.11);
  font-family: var(--site-font-mono);
  font-size: 12px;
  box-shadow: 0 20px 44px rgba(0, 0, 0, 0.58);
  white-space: nowrap;
}

.c-blue { color: var(--fmt-docx); font-weight: 500; }
.c-dim { color: #8c8c96; }
.c-hi { color: #f4f4f6; font-weight: 600; }
.c-gap { width: 10px; display: inline-block; }

.bv-term-card {
  width: 100%;
  border-radius: 10px;
  background: #09090b;
  border: 1px solid rgba(255, 255, 255, 0.09);
  padding: 22px 26px;
  box-shadow: 0 28px 64px rgba(0, 0, 0, 0.64);
  display: flex;
  flex-direction: column;
  gap: 9px;
  font-family: var(--site-font-mono);
  font-size: 12px;
  line-height: 1.5;
}

.bv-term-line {
  display: flex;
  align-items: center;
  gap: 10px;
  min-width: 0;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}

.c-arrow-ico { color: var(--fmt-docx); flex-shrink: 0; }
.bv-pill-ico { flex-shrink: 0; opacity: 0.9; }
.c-key { color: #f4f4f6; min-width: 56px; flex-shrink: 0; }
.c-val-blue { color: #8ab4f8; }
.c-val-dim { color: #8c8c96; }

.bv-term-foot {
  margin-top: 10px;
  padding-top: 12px;
  border-top: 1px solid rgba(255, 255, 255, 0.06);
  display: flex;
  align-items: center;
  gap: 7px;
  font-size: 11px;
  color: #6b6b76;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}

.c-time { color: #5f5f6a; }
.c-pkg { color: #6495f5; }
.c-scope { color: #7c7c87; }
.c-act { color: #39b588; }
.c-path { color: #9c9ca6; }

/* 2 & 6. Right-bleeding window with light-spill radial gradient border wrapper */
.bv-xlsx,
.bv-agent-code {
  align-items: flex-end;
  justify-content: flex-end;
}

.bv-xlsx-scene {
  position: relative;
  width: 100%;
  height: 100%;
  min-height: 268px;
  display: flex;
  flex-direction: column;
  align-items: flex-end;
  justify-content: flex-end;
  gap: 20px;
  padding-top: 26px;
  padding-left: 60px;
}

.bv-glow-pill {
  display: inline-flex;
  align-items: center;
  gap: 7px;
  align-self: center;
  margin-right: 0;
  padding: 9px 18px;
  border-radius: 8px;
  font-family: var(--site-font-mono);
  font-size: 12.5px;
  font-weight: 500;
  background: var(--site-code-bg);
  color: var(--site-text);
  white-space: nowrap;
}

.bv-glow-xlsx {
  border: 1px solid var(--fmt-xlsx-border);
  box-shadow:
    0 0 18px var(--fmt-xlsx-soft),
    0 0 42px color-mix(in srgb, var(--fmt-xlsx) 10%, transparent);
}

.bv-glow-agent {
  border: 1px solid var(--fmt-docx-border);
  box-shadow:
    0 0 18px var(--fmt-docx-soft),
    0 0 42px color-mix(in srgb, var(--fmt-docx) 10%, transparent);
}

.bv-spill-wrap {
  width: 100%;
  padding: 1px 0 0 1px;
  border-top-left-radius: 10px;
}

.bv-spill-xlsx {
  background: radial-gradient(
    280px 90px at 52% 0%,
    color-mix(in srgb, var(--fmt-xlsx) 58%, transparent),
    var(--site-grid-line-strong) 55%,
    var(--site-grid-line)
  );
}

.bv-spill-agent {
  background: radial-gradient(
    280px 90px at 52% 0%,
    color-mix(in srgb, var(--fmt-docx) 58%, transparent),
    var(--site-grid-line-strong) 55%,
    var(--site-grid-line)
  );
}

.bv-bleed-win {
  width: 100%;
  border-top-left-radius: 9px;
  background: var(--site-code-bg);
  overflow: hidden;
}

[data-site-theme="light"] .bv-bleed-win {
  background: var(--site-surface);
}

.bv-win-grid {
  display: grid;
  grid-template-columns: 38px 1fr 1fr 1fr;
  font-family: var(--site-font-mono);
  font-size: 11.5px;
}

.bv-gcell {
  padding: 11px 14px;
  border-right: 1px solid rgba(255, 255, 255, 0.045);
  border-bottom: 1px solid rgba(255, 255, 255, 0.045);
  color: var(--site-text-secondary);
  white-space: nowrap;
}

[data-site-theme="light"] .bv-gcell {
  border-right-color: rgba(0, 0, 0, 0.06);
  border-bottom-color: rgba(0, 0, 0, 0.06);
}

.bv-gcell:nth-child(4n) {
  border-right: 0;
}

.bv-gcell:nth-last-child(-n + 4) {
  border-bottom: 0;
}

.bv-gcell.ghead,
.bv-gcell.gidx {
  background: rgba(255, 255, 255, 0.02);
  color: var(--site-text-muted);
  text-align: center;
  font-weight: 500;
}

[data-site-theme="light"] .bv-gcell.ghead,
[data-site-theme="light"] .bv-gcell.gidx {
  background: #f7f7f9;
}

.bv-gcell.num {
  text-align: right;
  color: var(--site-text-prose);
}

.bv-gcell.pos { color: var(--fmt-xlsx); }
.bv-gcell.strong { color: var(--site-text); font-weight: 500; }
.bv-gcell.em { color: var(--fmt-xlsx); font-weight: 500; }

.bv-gcell.gactive {
  background: var(--fmt-xlsx-soft);
  box-shadow: inset 0 0 0 1px color-mix(in srgb, var(--fmt-xlsx) 75%, transparent);
  color: var(--site-text);
}

/* 3. Sculpted SVG 3×2 Isometric Keycap Lattice */
.bv-tiles {
  padding: 14px 20px 18px;
}

.bv-keys-svg {
  width: 100%;
  max-width: 420px;
  height: auto;
  display: block;
}

.bv-kt-a { stop-color: #1c1c21; }
.bv-kt-b { stop-color: #121215; }
.bv-kw-a { stop-color: #0e0e11; }
.bv-kw-b { stop-color: #1f1f24; }
.bv-kw-c { stop-color: #09090b; }

.bv-key-top-p {
  stroke: rgba(255, 255, 255, 0.1);
  stroke-width: 0.9;
  transition: stroke 200ms ease;
}

.bv-key-rim-p {
  stroke: rgba(255, 255, 255, 0.08);
}

.bv-key-glyph {
  color: #7a7e8c;
  transition: color 200ms ease;
}

.bv-key-lift {
  transition: transform 200ms cubic-bezier(0.22, 1, 0.36, 1);
}

.bv-svg-key:hover .bv-key-lift {
  transform: translateY(-4px);
}

.bv-svg-key:hover .bv-key-top-p {
  stroke: var(--kc);
}

.bv-svg-key:hover .bv-key-glyph {
  color: var(--kc);
}

[data-site-theme="light"] .bv-kt-a { stop-color: #ffffff; }
[data-site-theme="light"] .bv-kt-b { stop-color: #f1f1ee; }
[data-site-theme="light"] .bv-kw-a { stop-color: #d7d7d0; }
[data-site-theme="light"] .bv-kw-b { stop-color: #e7e7e2; }
[data-site-theme="light"] .bv-kw-c { stop-color: #c8c8c0; }
[data-site-theme="light"] .bv-key-top-p { stroke: rgba(20, 20, 22, 0.09); }
[data-site-theme="light"] .bv-key-rim-p { stroke: rgba(255, 255, 255, 0.78); }
[data-site-theme="light"] .bv-key-glyph { color: #5c5c64; }

/* 4. Multi-stage centered floating dark terminal card */
.bv-multi {
  padding: 28px 24px;
}

.bv-multi-win {
  position: relative;
  z-index: 1;
  width: 86%;
  max-width: 440px;
  border-radius: 10px;
  background: #09090b;
  border: 1px solid rgba(255, 255, 255, 0.1);
  padding: 22px 24px;
  box-shadow: 0 28px 64px rgba(0, 0, 0, 0.64);
  font-family: var(--site-font-mono);
  font-size: 11.8px;
  line-height: 1.65;
  display: flex;
  flex-direction: column;
  gap: 4px;
}

.bv-m-cmd {
  display: inline-flex;
  align-items: center;
  gap: 7px;
  color: #f4f4f6;
}
.bv-m-info { color: #8c8c96; }
.bv-m-orange { color: #e4874b; }
.bv-m-ok-muted {
  display: inline-flex;
  align-items: center;
  gap: 7px;
  color: #39b588;
  opacity: 0.82;
  margin-bottom: 4px;
}
.bv-m-ico { flex-shrink: 0; }

.bv-m-files {
  display: flex;
  flex-direction: column;
  gap: 2px;
}

.bv-m-file {
  display: flex;
  justify-content: space-between;
  align-items: center;
  gap: 12px;
}

.bv-m-name {
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}

.c-orange { color: #e9a473; }
.c-red { color: #e58e91; }
.c-rose { color: #de859d; }

.bv-m-size {
  color: #8c8c96;
  white-space: nowrap;
  flex-shrink: 0;
}

.bv-m-done {
  display: inline-flex;
  align-items: center;
  gap: 7px;
  margin-top: 6px;
  color: #39b588;
}

/* 5. Ref Stack sculpted dark anodized plates */
.bv-ref {
  padding: 16px 24px;
}

.bv-ref-svg {
  width: 100%;
  max-width: 460px;
  height: auto;
}

.bv-ref-layer {
  transition: transform var(--dur-base, 260ms) var(--ease-spring, cubic-bezier(0.22, 1, 0.36, 1));
}

.bv-ref:hover .bv-ref-layer--region {
  transform: translateY(-4px);
}

.bv-ref:hover .bv-ref-layer--content {
  transform: translateY(4px);
}

.bv-rf-a { stop-color: #1a1a1f; }
.bv-rf-b { stop-color: #111115; }
.bv-ref-wall { fill: #09090b; }

[data-site-theme="light"] .bv-rf-a { stop-color: #ffffff; }
[data-site-theme="light"] .bv-rf-b { stop-color: #f1f1ee; }
[data-site-theme="light"] .bv-ref-wall { fill: #dcdcd6; }

.bv-ref-label {
  fill: var(--site-text-muted);
  font-family: var(--site-font-mono);
}

/* 6. Agent code window */
.bv-code-win {
  padding: 24px 28px 28px;
}

.bv-pre {
  margin: 0;
  font-family: var(--site-font-mono);
  font-size: 12.5px;
  line-height: 1.85;
  color: var(--site-text-prose);
  overflow-x: auto;
}

.ck { color: var(--fmt-docx); }
.cf { color: var(--site-text); }
.cs { color: var(--fmt-xlsx); }
.cc { color: var(--site-text-muted); font-style: italic; }

/* 7. Transports 2×3 architectural grid */
.bv-transports {
  padding: 28px 36px;
}

.bv-tx-grid-bg {
  position: absolute;
  inset: 0;
  background-image:
    linear-gradient(to right, var(--site-grid-line) 1px, transparent 1px),
    linear-gradient(to bottom, var(--site-grid-line) 1px, transparent 1px);
  background-size: 40px 40px;
  mask-image: radial-gradient(ellipse 74% 74% at 50% 50%, black 18%, transparent 80%);
  -webkit-mask-image: radial-gradient(ellipse 74% 74% at 50% 50%, black 18%, transparent 80%);
  opacity: 0.42;
  pointer-events: none;
}

.bv-tx-grid {
  position: relative;
  z-index: 1;
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 10px;
  width: 100%;
  max-width: 480px;
}

.bv-tx-pill {
  display: flex;
  align-items: center;
  gap: 9px;
  padding: 12px 14px;
  border-radius: 8px;
  border: 1px solid var(--site-grid-line);
  background: var(--site-code-bg);
  min-width: 0;
  transition: transform var(--dur-fast, 180ms) var(--ease-spring, cubic-bezier(0.22, 1, 0.36, 1)), border-color var(--dur-fast, 180ms) ease, background-color var(--dur-fast, 180ms) ease;
}

.bv-tx-pill:hover {
  transform: translateY(-1.5px);
  border-color: var(--site-grid-line-strong);
  background: var(--site-surface-hover);
}

.bv-tx-icon {
  flex-shrink: 0;
}

.bv-tx-name {
  font-family: var(--site-font-mono);
  font-size: 11.5px;
  font-weight: 500;
  color: var(--site-text);
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}

.bv-tx-tag {
  margin-left: auto;
  font-size: 10px;
  color: var(--site-text-muted);
  white-space: nowrap;
}

/* 8. CI Gates — 6-row card flush to bottom with smooth fade mask */
.bv-gates {
  align-items: flex-end;
  padding: 24px 36px 0;
}

.bv-ci-card {
  width: 100%;
  max-width: 460px;
  border-top-left-radius: 10px;
  border-top-right-radius: 10px;
  border: 1px solid var(--site-grid-line-strong);
  border-bottom: 0;
  background: var(--site-code-bg);
  padding: 6px 0 0;
  mask-image: linear-gradient(to bottom, black 52%, transparent 100%);
  -webkit-mask-image: linear-gradient(to bottom, black 52%, transparent 100%);
}

[data-site-theme="light"] .bv-ci-card {
  background: var(--site-surface);
  border-color: var(--site-grid-line-strong);
}

.bv-ci-row {
  display: flex;
  align-items: center;
  gap: 12px;
  padding: 10px 18px;
  border-bottom: 1px solid var(--site-grid-line);
  font-family: var(--site-font-mono);
  font-size: 11.5px;
  color: var(--site-text-secondary);
}

.bv-ci-row:last-child {
  border-bottom: 0;
}

.bv-ci-check {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  color: var(--site-text-muted);
  flex-shrink: 0;
}

.bv-ci-row.is-top .bv-ci-check {
  color: var(--fmt-xlsx);
}

.bv-ci-row.is-top .bv-ci-label {
  color: var(--site-text);
}

.bv-ci-label {
  flex: 1;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}

.bv-ci-time {
  color: var(--site-text-muted);
  font-size: 11px;
  white-space: nowrap;
}

/* 9. Ecosystem Hub — Exact cn.vite.dev fading gradient-border pill rails + 3D diamond SVG */
.eco {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 28px;
  width: 100%;
}

.eco-rail {
  display: flex;
  align-items: center;
  justify-content: center;
  width: 100%;
  max-width: 1040px;
}

.eco-pill-border {
  padding: 1px;
  border-radius: 16px;
  height: 76px;
  display: flex;
  align-items: stretch;
}

.eco-pill-left {
  background: linear-gradient(
    to right,
    rgba(255, 255, 255, 0) 0%,
    rgba(255, 255, 255, 0.06) 24%,
    rgba(255, 255, 255, 0.22) 100%
  );
}

.eco-pill-right {
  background: linear-gradient(
    to right,
    rgba(255, 255, 255, 0.22) 0%,
    rgba(255, 255, 255, 0.06) 76%,
    rgba(255, 255, 255, 0) 100%
  );
}

[data-site-theme="light"] .eco-pill-left {
  background: linear-gradient(
    to right,
    rgba(0, 0, 0, 0) 0%,
    rgba(0, 0, 0, 0.06) 24%,
    rgba(0, 0, 0, 0.18) 100%
  );
}

[data-site-theme="light"] .eco-pill-right {
  background: linear-gradient(
    to right,
    rgba(0, 0, 0, 0.18) 0%,
    rgba(0, 0, 0, 0.06) 76%,
    rgba(0, 0, 0, 0) 100%
  );
}

.eco-pill-inner {
  display: flex;
  align-items: center;
  gap: 10px;
  padding: 0 14px;
  border-radius: 15px;
  background: var(--site-bg);
}

.eco-tile {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 48px;
  height: 48px;
  border-radius: 10px;
  border: 1px solid var(--site-grid-line);
  background: var(--site-surface-subtle);
  color: var(--tc, var(--site-text));
  opacity: var(--tile-fade, 1);
  transition: transform var(--dur-fast, 180ms) var(--ease-spring, cubic-bezier(0.22, 1, 0.36, 1)), opacity 160ms ease, border-color 160ms ease, background-color 160ms ease, box-shadow 160ms ease;
}

.eco-tile:hover,
.eco-tile.is-active {
  opacity: 1;
  border-color: color-mix(in srgb, var(--tc, var(--site-text)) 58%, transparent);
  background: var(--site-surface-hover);
  transform: translateY(-2px);
  box-shadow: 0 8px 20px color-mix(in srgb, var(--tc, var(--fmt-docx)) 16%, transparent);
}

.eco-wire {
  position: relative;
  z-index: 0;
  flex: 1 1 56px;
  max-width: 82px;
  min-width: 18px;
  height: 1px;
  margin: 0 -17px;
}

.eco-wire-left {
  background: linear-gradient(
    to right,
    var(--site-grid-line-strong),
    color-mix(in srgb, var(--dc, var(--fmt-docx)) 68%, var(--site-grid-line-strong))
  );
}

.eco-wire-right {
  background: linear-gradient(
    to right,
    color-mix(in srgb, var(--dc, var(--fmt-docx)) 68%, var(--site-grid-line-strong)),
    var(--site-grid-line-strong)
  );
}

.eco-center-svg-wrap {
  position: relative;
  z-index: 1;
  flex-shrink: 0;
  width: 180px;
  height: 126px;
  display: flex;
  align-items: center;
  justify-content: center;
}

.eco-chip-svg {
  display: block;
}

.eco-t-a { stop-color: #1a1a1f; }
.eco-t-b { stop-color: #111115; }
.eco-t-c { stop-color: #09090b; }
.eco-w-edge { stop-color: #0c0c0f; }
.eco-grain-p { opacity: 0.085; mix-blend-mode: overlay; }
.eco-rim-p { stroke: rgba(255, 255, 255, 0.1); }
.eco-emblem-disc { fill: rgba(255, 255, 255, 0.05); }
.eco-emblem-hex { stroke: #f4f4f6; }
.eco-emblem-core { fill: #f4f4f6; }

[data-site-theme="light"] .eco-t-a { stop-color: #ffffff; }
[data-site-theme="light"] .eco-t-b { stop-color: #f1f1ee; }
[data-site-theme="light"] .eco-t-c { stop-color: #dfdfd9; }
[data-site-theme="light"] .eco-w-edge { stop-color: #c7c7c0; }
[data-site-theme="light"] .eco-grain-p { opacity: 0.04; mix-blend-mode: multiply; }
[data-site-theme="light"] .eco-rim-p { stroke: rgba(255, 255, 255, 0.82); }
[data-site-theme="light"] .eco-emblem-disc { fill: rgba(20, 20, 22, 0.04); }
[data-site-theme="light"] .eco-emblem-hex { stroke: #111113; }
[data-site-theme="light"] .eco-emblem-core { fill: #111113; }

.eco-bloom-p,
.eco-top-p {
  transition: fill 260ms ease, stroke 260ms ease;
}

.eco-caption {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  min-height: 22px;
}

.eco-caption-inner {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  font-size: 13px;
  color: var(--site-text-secondary);
  flex-wrap: wrap;
  justify-content: center;
}

.eco-cap-dot {
  width: 6px;
  height: 6px;
  border-radius: 999px;
}

.eco-cap-pkg {
  font-family: var(--site-font-mono);
  font-size: 12px;
  color: var(--site-text);
}

.eco-cap-sep { color: var(--site-text-muted); }
.eco-cap-label { color: var(--site-text-secondary); }

@media (max-width: 960px) {
  .eco-rail {
    flex-direction: column;
    gap: 12px;
  }
  .eco-wire {
    width: 1px;
    height: 20px;
    min-width: 0;
    max-width: none;
    flex: none;
    margin: 0;
  }
  .eco-pill-border {
    height: auto;
    max-width: 100%;
    background: var(--site-grid-line-strong);
  }
  .eco-pill-inner {
    flex-wrap: wrap;
    justify-content: center;
    padding: 10px 12px;
  }
  .bv-tx-grid {
    grid-template-columns: 1fr;
  }
  .bv-xlsx-scene {
    padding-left: 20px;
  }
  .bv-glow-pill {
    margin-right: 0;
  }
}

@media (max-width: 480px) {
  .bv-docx-stack {
    width: 92%;
  }
  .bv-term-card {
    padding: 16px 16px;
    font-size: 11px;
  }
  .bv-pill-float {
    padding: 8px 14px;
    font-size: 11px;
  }
  .bv-multi-win {
    width: 96%;
    padding: 16px 16px;
    font-size: 10.5px;
  }
  .eco-tile {
    width: 42px;
    height: 42px;
  }
  .eco-center-svg-wrap {
    width: 156px;
    height: 112px;
  }
  .eco-chip-svg {
    width: 156px;
    height: 112px;
  }
}
</style>
