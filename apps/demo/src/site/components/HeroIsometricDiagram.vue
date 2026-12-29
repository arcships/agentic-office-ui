<script setup lang="ts">
import { computed, ref } from "vue"
import { useRouter } from "vue-router"
import { useSiteLocale } from "../site-theme"

type FormatId = "docx" | "xlsx" | "pptx" | "pdf" | "ofd"

interface PrismNodeSpec {
  id: FormatId
  title: string
  subZh: string
  subEn: string
  deg: number
  dist: number
  facetPath: string
  demoRoute: string
  refLabel: string
  cssVar: string
}

const router = useRouter()
const { t } = useSiteLocale()
const activeId = ref<FormatId>("docx")

const CX = 320
const CY = 278
const SCALE = 3.25
const SPIRAL_DEG = (0.16 * 180) / Math.PI

const nodes: PrismNodeSpec[] = [
  {
    id: "docx",
    title: "Word",
    subZh: "Office · WPS · ODT",
    subEn: "Office · WPS · ODT",
    deg: -54,
    dist: 202,
    facetPath:
      "M 33.68 23.18 L 36.77 7.30 L 37.92 7.84 L 38.58 8.20 L 49.32 14.40 L 50.57 15.20 L 51.69 16.07 L 52.20 16.54 L 53.12 17.53 L 53.91 18.59 L 54.57 19.73 L 55.10 20.95 L 55.49 22.24 L 55.75 23.61 L 55.89 25.05 L 55.90 26.62 L 42.69 28.23 L 40.77 27.92 L 39.57 27.59 L 38.43 27.15 L 37.37 26.61 L 36.38 25.97 L 35.47 25.23 L 34.63 24.38 Z",
    demoRoute: "/docx-editor",
    refLabel: "docx#p[4] · BBox",
    cssVar: "var(--op-docx)",
  },
  {
    id: "xlsx",
    title: "Excel",
    subZh: "Office · WPS · CSV",
    subEn: "Office · WPS · CSV",
    deg: 18,
    dist: 214,
    facetPath:
      "M 40.91 30.87 L 55.90 29.04 L 55.90 38.20 L 55.84 39.68 L 55.64 41.09 L 55.49 41.76 L 55.10 43.05 L 54.57 44.27 L 53.91 45.41 L 53.12 46.47 L 52.20 47.46 L 51.15 48.37 L 49.96 49.21 L 49.32 49.60 L 44.25 52.53 L 38.89 41.00 L 38.59 39.09 L 38.54 37.83 L 38.60 36.62 L 38.79 35.44 L 39.09 34.30 L 39.51 33.20 L 40.05 32.14 Z",
    demoRoute: "/xlsx-editor",
    refLabel: "xlsx#Sheet1!B4:D12",
    cssVar: "var(--op-xlsx)",
  },
  {
    id: "pptx",
    title: "PPT",
    subZh: "Office · WPS · ODP",
    subEn: "Office · WPS · ODP",
    deg: 90,
    dist: 186,
    facetPath:
      "M 35.83 40.12 L 42.16 53.73 L 37.92 56.16 L 37.27 56.48 L 35.95 57.02 L 34.63 57.40 L 33.32 57.62 L 32.00 57.70 L 30.68 57.62 L 29.37 57.40 L 28.05 57.02 L 26.73 56.48 L 26.08 56.16 L 15.92 50.31 L 25.57 41.33 L 27.30 40.46 L 28.47 40.02 L 29.65 39.70 L 30.82 39.52 L 32.00 39.45 L 33.18 39.52 L 34.35 39.70 Z",
    demoRoute: "/pptx-editor",
    refLabel: "pptx#slide[3].shape[2]",
    cssVar: "var(--op-pptx)",
  },
  {
    id: "pdf",
    title: "PDF",
    subZh: "阅读 · 批注 · 编辑",
    subEn: "View · Annotate · Edit",
    deg: 162,
    dist: 214,
    facetPath:
      "M 25.46 38.15 L 13.77 49.03 L 12.85 48.37 L 11.80 47.46 L 10.88 46.47 L 10.09 45.41 L 9.43 44.27 L 8.90 43.05 L 8.51 41.76 L 8.36 41.09 L 8.16 39.68 L 8.10 38.20 L 8.10 25.80 L 8.11 25.05 L 8.25 23.61 L 8.36 22.91 L 8.63 21.82 L 21.14 28.77 L 22.50 30.14 L 23.28 31.12 L 23.95 32.14 L 24.49 33.20 L 24.91 34.30 L 25.21 35.44 L 25.40 36.62 Z",
    demoRoute: "/pdf-editor",
    refLabel: "pdf#p.2 · BBox",
    cssVar: "var(--op-pdf)",
  },
  {
    id: "ofd",
    title: "OFD",
    subZh: "国标版式 · 签章",
    subEn: "GB/T · e-Seal",
    deg: 234,
    dist: 202,
    facetPath:
      "M 24.13 27.68 L 9.52 19.57 L 10.09 18.59 L 10.47 18.05 L 11.32 17.02 L 12.31 16.07 L 13.43 15.20 L 14.68 14.40 L 26.08 7.84 L 27.39 7.23 L 28.05 6.98 L 29.37 6.60 L 30.03 6.47 L 30.68 6.38 L 32.00 6.30 L 33.32 6.38 L 34.47 6.57 L 31.72 20.67 L 30.83 22.40 L 30.14 23.44 L 29.37 24.38 L 28.53 25.23 L 27.62 25.97 L 26.63 26.61 L 25.57 27.15 Z",
    demoRoute: "/ofd-editor",
    refLabel: "ofd#seal[1] · Verified",
    cssVar: "var(--op-ofd)",
  },
]

function roundedHexPath(cx: number, cy: number, r: number, cr: number, rotDeg = -90): string {
  const pts: Array<{ x: number; y: number }> = []
  for (let i = 0; i < 6; i++) {
    const a = ((rotDeg + i * 60) * Math.PI) / 180
    pts.push({ x: cx + r * Math.cos(a), y: cy + r * Math.sin(a) })
  }
  let d = ""
  for (let i = 0; i < 6; i++) {
    const p0 = pts[(i + 5) % 6]!
    const p1 = pts[i]!
    const p2 = pts[(i + 1) % 6]!
    const v1x = p0.x - p1.x
    const v1y = p0.y - p1.y
    const v2x = p2.x - p1.x
    const v2y = p2.y - p1.y
    const l1 = Math.hypot(v1x, v1y)
    const l2 = Math.hypot(v2x, v2y)
    const rr = Math.min(cr, l1 * 0.45, l2 * 0.45)
    const ax = p1.x + (v1x / l1) * rr
    const ay = p1.y + (v1y / l1) * rr
    const bx = p1.x + (v2x / l2) * rr
    const by = p1.y + (v2y / l2) * rr
    d +=
      (i === 0 ? `M ${ax.toFixed(1)} ${ay.toFixed(1)}` : ` L ${ax.toFixed(1)} ${ay.toFixed(1)}`) +
      ` Q ${p1.x.toFixed(1)} ${p1.y.toFixed(1)} ${bx.toFixed(1)} ${by.toFixed(1)}`
  }
  return `${d} Z`
}

function spark5Path(cx: number, cy: number, outerR: number, innerR: number): string {
  let d = ""
  for (let i = 0; i < 5; i++) {
    const a0 = ((-90 + i * 72) * Math.PI) / 180
    const am = ((-90 + (i + 0.5) * 72) * Math.PI) / 180
    const a1 = ((-90 + (i + 1) * 72) * Math.PI) / 180
    if (i === 0) {
      d += `M ${(cx + Math.cos(a0) * outerR).toFixed(1)} ${(cy + Math.sin(a0) * outerR).toFixed(1)}`
    }
    d += ` Q ${(cx + Math.cos(am) * innerR).toFixed(1)} ${(cy + Math.sin(am) * innerR).toFixed(1)} ${(cx + Math.cos(a1) * outerR).toFixed(1)} ${(cy + Math.sin(a1) * outerR).toFixed(1)}`
  }
  return `${d} Z`
}

const outerReticlePath = roundedHexPath(CX, CY, 238, 42, -90)
const stagePlatePath = roundedHexPath(CX, CY, 118, 28, -90)
const coreSparkPath = spark5Path(CX, CY, 11.2, 4.4)

const radialAxes = Array.from({ length: 5 }, (_, i) => {
  const a = ((-90 + i * 72 + SPIRAL_DEG) * Math.PI) / 180
  return {
    id: i,
    x1: (CX + Math.cos(a) * 106).toFixed(1),
    y1: (CY + Math.sin(a) * 106).toFixed(1),
    x2: (CX + Math.cos(a) * 234).toFixed(1),
    y2: (CY + Math.sin(a) * 234).toFixed(1),
  }
})

const PILL_W = 128
const PILL_H = 42

const nodeLayouts = computed(() =>
  nodes.map((node) => {
    const rad = (node.deg * Math.PI) / 180
    const isAct = activeId.value === node.id
    const nx = CX + Math.cos(rad) * node.dist
    const ny = CY + Math.sin(rad) * node.dist
    const startR = isAct ? 101 : 97
    const endR = node.dist - 36
    const liftDist = isAct ? 4.8 : 0
    return {
      ...node,
      isAct,
      x0: CX + Math.cos(rad) * startR,
      y0: CY + Math.sin(rad) * startR,
      x1: CX + Math.cos(rad) * endR,
      y1: CY + Math.sin(rad) * endR,
      nx,
      ny,
      px: nx - PILL_W / 2,
      py: ny - PILL_H / 2,
      liftX: Math.cos(rad) * liftDist,
      liftY: Math.sin(rad) * liftDist,
    }
  }),
)

const activeNode = computed(
  () => nodes.find((item) => item.id === activeId.value) ?? nodes[0]!,
)

function select(id: FormatId) {
  activeId.value = id
}

function openFormat(id: FormatId) {
  const target = nodes.find((item) => item.id === id)
  if (target) router.push(target.demoRoute)
}
</script>

<template>
  <div class="hid hid-op" :style="{ '--hid-accent': activeNode.cssVar }">
    <div class="hid-ambient" aria-hidden="true" />

    <svg
      viewBox="0 0 640 580"
      class="hid-svg"
      role="img"
      :aria-label="
        t(
          'Hex Prism 五大文档生态交互图：Word、Excel、PPT、PDF 与 OFD',
          'Interactive Optical Hex Prism mapping Word, Excel, PPT, PDF, and OFD ecosystems',
        )
      "
    >
      <defs>
        <radialGradient id="op-core-glow" cx="50%" cy="50%" r="50%">
          <stop offset="0%" stop-color="var(--op-spark-glow)" stop-opacity="0.72" />
          <stop offset="100%" stop-color="var(--op-spark-glow)" stop-opacity="0" />
        </radialGradient>

        <filter id="op-card-shadow" x="-25%" y="-40%" width="150%" height="200%">
          <feDropShadow
            dx="0"
            dy="8"
            stdDeviation="10"
            flood-color="var(--op-shadow-color)"
            flood-opacity="var(--op-shadow-opacity)"
          />
        </filter>

        <filter id="op-facet-glow" x="-30%" y="-30%" width="160%" height="160%">
          <feDropShadow
            dx="0"
            dy="0"
            stdDeviation="2.8"
            flood-color="var(--hid-accent)"
            flood-opacity="var(--op-facet-glow-opacity)"
          />
        </filter>
      </defs>

      <!-- Architectural compass reticle -->
      <path
        :d="outerReticlePath"
        class="op-reticle-dash"
        stroke-width="1"
        stroke-dasharray="4 6"
      />
      <circle :cx="CX" :cy="CY" r="202" class="op-reticle-soft" stroke-width="1" />
      <circle :cx="CX" :cy="CY" r="142" class="op-reticle-line" stroke-width="1" />
      <path :d="stagePlatePath" class="op-stage-plate" stroke-width="1" />

      <line
        v-for="axis in radialAxes"
        :key="axis.id"
        :x1="axis.x1"
        :y1="axis.y1"
        :x2="axis.x2"
        :y2="axis.y2"
        class="op-reticle-soft"
        stroke-width="1"
      />

      <!-- Connector rays -->
      <g class="op-rays">
        <template v-for="n in nodeLayouts" :key="`ray-${n.id}`">
          <line
            :x1="n.x0.toFixed(1)"
            :y1="n.y0.toFixed(1)"
            :x2="n.x1.toFixed(1)"
            :y2="n.y1.toFixed(1)"
            :class="['op-ray', { 'is-active': n.isAct }]"
            :style="{ stroke: n.isAct ? n.cssVar : undefined }"
          />
          <circle
            :cx="n.x0.toFixed(1)"
            :cy="n.y0.toFixed(1)"
            :r="n.isAct ? 3.5 : 2.2"
            :class="['op-ray-dot', { 'is-active': n.isAct }]"
            :style="{ fill: n.isAct ? n.cssVar : undefined }"
          />
        </template>
      </g>

      <!-- Centerpiece Official 5-Path Hex Prism -->
      <g :transform="`translate(${CX - 32 * SCALE}, ${CY - 32 * SCALE}) scale(${SCALE})`">
        <g
          v-for="n in nodeLayouts"
          :key="`facet-${n.id}`"
          :class="['op-facet', { 'is-active': n.isAct }]"
          :style="{
            transform: `translate(${n.liftX.toFixed(2)}px, ${n.liftY.toFixed(2)}px)`,
          }"
          :filter="n.isAct ? 'url(#op-facet-glow)' : undefined"
          role="button"
          tabindex="-1"
          :aria-label="`${n.title} — ${t(n.subZh, n.subEn)}`"
          @mouseenter="select(n.id)"
          @click="openFormat(n.id)"
        >
          <path
            :d="n.facetPath"
            class="op-facet-path"
            :style="{ fill: n.cssVar }"
          />
        </g>
      </g>

      <!-- Subtle central 5-point Agentic spark -->
      <circle :cx="CX" :cy="CY" r="24" fill="url(#op-core-glow)" class="op-core-glow" />
      <path :d="coreSparkPath" class="op-core-spark" />

      <!-- Interactive Ecosystem Nodes -->
      <g
        v-for="n in nodeLayouts"
        :key="`node-${n.id}`"
        :class="['op-node', { 'is-active': n.isAct }]"
        :filter="n.isAct ? 'url(#op-card-shadow)' : undefined"
        role="button"
        tabindex="0"
        :aria-label="`${n.title} (${t(n.subZh, n.subEn)})`"
        @mouseenter="select(n.id)"
        @focus="select(n.id)"
        @click="openFormat(n.id)"
        @keydown.enter="openFormat(n.id)"
        @keydown.space.prevent="openFormat(n.id)"
      >
        <rect
          :x="n.px.toFixed(1)"
          :y="n.py.toFixed(1)"
          :width="PILL_W"
          :height="PILL_H"
          rx="11"
          class="op-pill-bg"
          :style="{ stroke: n.isAct ? n.cssVar : undefined }"
        />
        <circle
          :cx="(n.px + 15).toFixed(1)"
          :cy="n.ny.toFixed(1)"
          r="4"
          :style="{ fill: n.cssVar }"
        />
        <text
          :x="(n.px + 27).toFixed(1)"
          :y="(n.ny - 2.5).toFixed(1)"
          class="op-pill-title"
        >
          {{ n.title }}
        </text>
        <text
          :x="(n.px + 27).toFixed(1)"
          :y="(n.ny + 11).toFixed(1)"
          class="op-pill-sub"
        >
          {{ t(n.subZh, n.subEn) }}
        </text>
      </g>

      <!-- Top-left Compatibility Eyebrow Pill -->
      <g transform="translate(26, 26)">
        <rect width="236" height="28" rx="14" class="op-badge-bg" />
        <circle cx="15" cy="14" r="3.2" style="fill: var(--op-xlsx)" />
        <text x="26" y="17.8" class="op-badge-text">
          {{ t("兼容 Office · WPS · ODF · 50+ 格式", "Office · WPS · ODF · 50+ Formats") }}
        </text>
      </g>

      <!-- Bottom-right Live Active Reference Card -->
      <g transform="translate(390, 514)" filter="url(#op-card-shadow)">
        <rect width="224" height="44" rx="11" class="op-ref-card" />
        <rect
          x="11"
          y="13"
          width="18"
          height="18"
          rx="5"
          :style="{ fill: activeNode.cssVar, fillOpacity: 0.16 }"
        />
        <circle cx="20" cy="22" r="3.6" :style="{ fill: activeNode.cssVar }" />
        <text x="38" y="19.5" class="op-ref-kicker">ACTIVE REFERENCE</text>
        <text x="38" y="34" class="op-ref-code">{{ activeNode.refLabel }}</text>
      </g>
    </svg>
  </div>
</template>

<style>
.hid-op {
  --op-docx: #2b74f5;
  --op-xlsx: #18b87e;
  --op-pptx: #f97824;
  --op-pdf: #ee4252;
  --op-ofd: #d43c8a;
  --op-line-soft: rgba(17, 17, 19, 0.06);
  --op-line: rgba(17, 17, 19, 0.11);
  --op-line-strong: rgba(17, 17, 19, 0.18);
  --op-plate-fill: rgba(255, 255, 255, 0.78);
  --op-card-fill: #ffffff;
  --op-card-active: #ffffff;
  --op-text: #111113;
  --op-sec: #5c5c64;
  --op-muted: #71717a;
  --op-spark-fill: #111113;
  --op-spark-opacity: 0.16;
  --op-spark-glow: #2b74f5;
  --op-facet-stroke: rgba(255, 255, 255, 0.48);
  --op-shadow-color: #111113;
  --op-shadow-opacity: 0.10;
  --op-facet-glow-opacity: 0.34;
  --op-ambient-opacity: 0.14;
}

:root[data-site-theme="dark"] .hid-op,
:root[data-theme="dark"] .hid-op {
  --op-docx: #4f93ff;
  --op-xlsx: #32d49a;
  --op-pptx: #ff964a;
  --op-pdf: #ff6270;
  --op-ofd: #ee60a9;
  --op-line-soft: rgba(255, 255, 255, 0.06);
  --op-line: rgba(255, 255, 255, 0.11);
  --op-line-strong: rgba(255, 255, 255, 0.18);
  --op-plate-fill: rgba(18, 18, 22, 0.62);
  --op-card-fill: #121216;
  --op-card-active: #161820;
  --op-text: #f4f4f6;
  --op-sec: #9a9aa6;
  --op-muted: #7e7e8a;
  --op-spark-fill: #ffffff;
  --op-spark-opacity: 0.92;
  --op-spark-glow: #ffffff;
  --op-facet-stroke: rgba(255, 255, 255, 0.22);
  --op-shadow-color: #000000;
  --op-shadow-opacity: 0.48;
  --op-facet-glow-opacity: 0.62;
  --op-ambient-opacity: 0.22;
}
</style>

<style scoped>
.hid {
  position: relative;
  width: 100%;
  min-height: 520px;
  display: flex;
  align-items: center;
  justify-content: center;
  padding: 20px 12px 16px;
  overflow: hidden;
  user-select: none;
}

.hid-ambient {
  position: absolute;
  inset: 0;
  background: radial-gradient(
    46% 46% at 50% 48%,
    color-mix(in srgb, var(--hid-accent) calc(var(--op-ambient-opacity) * 100%), transparent),
    transparent 76%
  );
  transition: background 280ms var(--ease-out-expo, ease);
  pointer-events: none;
}

.hid-svg {
  position: relative;
  z-index: 1;
  width: 100%;
  max-width: 640px;
  height: auto;
  overflow: visible;
}

.op-reticle-dash,
.op-reticle-soft,
.op-reticle-line {
  fill: none;
}

.op-reticle-dash,
.op-reticle-soft {
  stroke: var(--op-line-soft);
}

.op-reticle-line {
  stroke: var(--op-line);
}

.op-stage-plate {
  fill: var(--op-plate-fill);
  stroke: var(--op-line-strong);
}

.op-ray {
  stroke: var(--op-line-strong);
  stroke-width: 1;
  stroke-dasharray: 3 4;
  opacity: 0.8;
  transition: stroke 180ms ease, stroke-width 180ms ease, opacity 180ms ease;
}

.op-ray.is-active {
  stroke-width: 1.5;
  stroke-dasharray: none;
  opacity: 0.95;
}

.op-ray-dot {
  fill: var(--op-line-strong);
  transition: fill 180ms ease, r 180ms ease;
}

.op-facet {
  cursor: pointer;
  outline: none;
  transition:
    transform 240ms var(--ease-spring, cubic-bezier(0.22, 1, 0.36, 1)),
    opacity 180ms ease;
  opacity: 0.9;
}

.op-facet.is-active {
  opacity: 1;
}

.op-facet-path {
  stroke: var(--op-facet-stroke);
  stroke-width: 0.35;
  transition: stroke 180ms ease, stroke-width 180ms ease;
}

.op-facet.is-active .op-facet-path {
  stroke: rgba(255, 255, 255, 0.62);
  stroke-width: 0.6;
}

.op-core-glow {
  opacity: 0.44;
  pointer-events: none;
}

.op-core-spark {
  fill: var(--op-spark-fill);
  opacity: var(--op-spark-opacity);
  pointer-events: none;
}

.op-node {
  cursor: pointer;
  outline: none;
}

.op-pill-bg {
  fill: var(--op-card-fill);
  stroke: var(--op-line-strong);
  stroke-width: 0.95;
  transition: fill 180ms ease, stroke 180ms ease, stroke-width 180ms ease;
}

.op-node.is-active .op-pill-bg,
.op-node:focus-visible .op-pill-bg {
  fill: var(--op-card-active);
  stroke-width: 1.3;
}

.op-pill-title {
  fill: var(--op-text);
  font-family: var(--site-font-sans);
  font-size: 12.5px;
  font-weight: 600;
  letter-spacing: -0.01em;
}

.op-pill-sub {
  fill: var(--op-muted);
  font-family: var(--site-font-sans);
  font-size: 9.2px;
  font-weight: 450;
  letter-spacing: 0.01em;
}

.op-badge-bg {
  fill: var(--op-card-fill);
  stroke: var(--op-line);
  stroke-width: 1;
}

.op-badge-text {
  fill: var(--op-sec);
  font-family: var(--site-font-sans);
  font-size: 10.5px;
  font-weight: 500;
  letter-spacing: 0.02em;
}

.op-ref-card {
  fill: var(--op-card-fill);
  stroke: var(--op-line-strong);
  stroke-width: 1;
}

.op-ref-kicker {
  fill: var(--op-muted);
  font-family: var(--site-font-mono);
  font-size: 9px;
  letter-spacing: 0.06em;
}

.op-ref-code {
  fill: var(--op-text);
  font-family: var(--site-font-mono);
  font-size: 11.2px;
  font-weight: 500;
}

@media (max-width: 640px) {
  .hid {
    min-height: 320px;
    padding: 12px 6px 8px;
  }
}

@media (prefers-reduced-motion: reduce) {
  .hid-ambient,
  .op-ray,
  .op-ray-dot,
  .op-facet,
  .op-facet-path,
  .op-pill-bg {
    transition: none;
  }
}
</style>
