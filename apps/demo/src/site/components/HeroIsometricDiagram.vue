<script setup lang="ts">
import { computed, ref } from "vue"
import { useRouter } from "vue-router"
import { roundedIsoPath, roundedIsoWallPath } from "../lib/iso-geometry"
import { FORMAT_SPECS } from "../site-data"
import { useSiteLocale } from "../site-theme"

type FormatId = "docx" | "xlsx" | "pptx" | "pdf" | "ofd"

const router = useRouter()
const { t } = useSiteLocale()
const activeId = ref<FormatId>("docx")

// Precomputed studio geometries (600x580 canvas, centered at x=300)
const topGlassOuter = roundedIsoPath(300, 92, 114, 64, 0.19)
const topGlassDie = roundedIsoPath(300, 84, 22, 12.7, 0.22)
const topGlassDieInner = roundedIsoPath(300, 84, 12, 6.9, 0.22)

const midFramePath = roundedIsoPath(300, 236, 122, 70, 0.19)

const chipCx = 300
const chipCy = 352
const chipRx = 114
const chipRy = 66
const chipDepth = 26
const chipTopPath = roundedIsoPath(chipCx, chipCy, chipRx, chipRy, 0.2)
const chipWallPath = roundedIsoWallPath(chipCx, chipCy, chipRx, chipRy, chipDepth, 0.2)
const chipInnerRim = roundedIsoPath(chipCx, chipCy, chipRx - 4, chipRy - 2.3, 0.2)
const chipShadowPath = roundedIsoPath(chipCx, chipCy + chipDepth + 14, chipRx + 4, chipRy + 2, 0.2)

const satRx = 41
const satRy = 23.7
const satDepth = 10
const satTopPath = roundedIsoPath(0, 0, satRx, satRy, 0.24)
const satWallPath = roundedIsoWallPath(0, 0, satRx, satRy, satDepth, 0.24)
const satInnerRim = roundedIsoPath(0, 0, satRx - 2.5, satRy - 1.45, 0.24)

interface SatelliteMeta {
  x: number
  y: number
  trace: string
  labelRotate: string
}

const nodeMeta: Record<FormatId, SatelliteMeta> = {
  docx: {
    x: 138,
    y: 266,
    trace: `M 138 266 L ${chipCx} ${chipCy}`,
    labelRotate: "matrix(0.866 0.5 -0.866 0.5 0 0)",
  },
  xlsx: {
    x: 462,
    y: 266,
    trace: `M 462 266 L ${chipCx} ${chipCy}`,
    labelRotate: "matrix(0.866 -0.5 0.866 0.5 0 0)",
  },
  pdf: {
    x: 146,
    y: 456,
    trace: `M 146 456 L ${chipCx} ${chipCy}`,
    labelRotate: "matrix(0.866 -0.5 0.866 0.5 0 0)",
  },
  pptx: {
    x: 454,
    y: 456,
    trace: `M 454 456 L ${chipCx} ${chipCy}`,
    labelRotate: "matrix(0.866 0.5 -0.866 0.5 0 0)",
  },
  ofd: {
    x: 300,
    y: 504,
    trace: `M 300 504 L ${chipCx} ${chipCy}`,
    labelRotate: "matrix(0.866 -0.5 0.866 0.5 0 0)",
  },
}

const activeSpec = computed(
  () => FORMAT_SPECS.find((f) => f.id === activeId.value) ?? FORMAT_SPECS[0]!,
)

function select(id: FormatId) {
  activeId.value = id
}

function openFormat(id: FormatId) {
  const target = FORMAT_SPECS.find((f) => f.id === id)
  if (target) router.push(target.demoRoute)
}
</script>

<template>
  <div class="hid" :style="{ '--hid-accent': activeSpec.color }">
    <div class="hid-ambient" aria-hidden="true" />

    <svg
      viewBox="0 0 600 580"
      class="hid-svg"
      role="img"
      :aria-label="t('Agentic Office 引擎与五格式节点拓扑图', 'Agentic Office Engine and 5-format isometric hardware stack')"
    >
      <defs>
        <!-- Anodized bead-blasted micro-grain texture -->
        <filter id="hid-grain" x="0%" y="0%" width="100%" height="100%">
          <feTurbulence
            type="fractalNoise"
            baseFrequency="0.95"
            numOctaves="3"
            stitchTiles="stitch"
            result="noise"
          />
          <feColorMatrix type="saturate" values="0" in="noise" result="gray" />
          <feComponentTransfer in="gray">
            <feFuncA type="linear" slope="0.9" />
          </feComponentTransfer>
        </filter>

        <!-- Clip paths -->
        <clipPath id="hid-chip-clip">
          <path :d="chipTopPath" />
        </clipPath>

        <!-- Layer 1 frosted glass top plane -->
        <linearGradient id="hid-glass-fill" x1="0%" y1="0%" x2="100%" y2="100%">
          <stop offset="0%" class="hid-glass-a" />
          <stop offset="55%" class="hid-glass-b" />
          <stop offset="100%" class="hid-glass-c" />
        </linearGradient>

        <!-- Central chip dark anodized top face -->
        <linearGradient id="hid-chip-top-grad" x1="12%" y1="0%" x2="88%" y2="100%">
          <stop offset="0%" class="hid-top-a" />
          <stop offset="50%" class="hid-top-b" />
          <stop offset="100%" class="hid-top-c" />
        </linearGradient>

        <!-- Subtle specular radial sheen on top face -->
        <radialGradient id="hid-chip-sheen" cx="50%" cy="28%" r="65%">
          <stop offset="0%" :style="{ stopColor: activeSpec.color }" stop-opacity="0.22" />
          <stop offset="45%" stop-color="#ffffff" stop-opacity="0.06" />
          <stop offset="100%" stop-color="#000000" stop-opacity="0" />
        </radialGradient>

        <!-- 7-stop gleaming metallic specular side-wall gradient wrapping rounded front corner -->
        <linearGradient id="hid-chip-wall-grad" x1="0%" y1="0%" x2="100%" y2="0%">
          <stop offset="0%" class="hid-wall-edge" />
          <stop offset="16%" :style="{ stopColor: activeSpec.color }" stop-opacity="0.72" />
          <stop offset="34%" :style="{ stopColor: activeSpec.color }" stop-opacity="0.96" />
          <stop offset="49%" stop-color="#ffffff" stop-opacity="0.92" />
          <stop offset="61%" :style="{ stopColor: activeSpec.color }" stop-opacity="0.95" />
          <stop offset="82%" :style="{ stopColor: activeSpec.color }" stop-opacity="0.48" />
          <stop offset="100%" class="hid-wall-edge" />
        </linearGradient>

        <!-- Dark-side vertical bevel shading overlaid on metallic wall -->
        <linearGradient id="hid-wall-depth" x1="0%" y1="0%" x2="0%" y2="100%">
          <stop offset="0%" stop-color="#ffffff" stop-opacity="0.26" />
          <stop offset="28%" stop-color="#000000" stop-opacity="0" />
          <stop offset="100%" stop-color="#000000" stop-opacity="0.58" />
        </linearGradient>

        <!-- Satellite chip metallic wall gradients per format -->
        <linearGradient
          v-for="fmt in FORMAT_SPECS"
          :id="`hid-sat-wall-${fmt.id}`"
          :key="`grad-${fmt.id}`"
          x1="0%"
          y1="0%"
          x2="100%"
          y2="0%"
        >
          <stop offset="0%" class="hid-sat-edge" />
          <stop offset="28%" :style="{ stopColor: fmt.color }" stop-opacity="0.65" />
          <stop offset="50%" :style="{ stopColor: fmt.color }" stop-opacity="0.98" />
          <stop offset="60%" stop-color="#ffffff" stop-opacity="0.62" />
          <stop offset="78%" :style="{ stopColor: fmt.color }" stop-opacity="0.45" />
          <stop offset="100%" class="hid-sat-edge" />
        </linearGradient>

        <linearGradient id="hid-sat-top-grad" x1="0%" y1="0%" x2="100%" y2="100%">
          <stop offset="0%" class="hid-sat-top-a" />
          <stop offset="100%" class="hid-sat-top-b" />
        </linearGradient>

        <!-- Luminous glow filters -->
        <filter id="hid-soft-bloom" x="-50%" y="-50%" width="200%" height="200%">
          <feGaussianBlur stdDeviation="16" />
        </filter>
        <filter id="hid-frame-glow" x="-40%" y="-40%" width="180%" height="180%">
          <feGaussianBlur stdDeviation="2.4" result="b" />
          <feMerge>
            <feMergeNode in="b" />
            <feMergeNode in="SourceGraphic" />
          </feMerge>
        </filter>
        <filter id="hid-core-glow" x="-80%" y="-80%" width="260%" height="260%">
          <feGaussianBlur stdDeviation="9" />
        </filter>
      </defs>

      <!-- Delicate 1px connector lines rendered underneath chip walls -->
      <g v-for="fmt in FORMAT_SPECS" :key="`trace-${fmt.id}`" class="hid-trace-group">
        <path
          :d="nodeMeta[fmt.id].trace"
          fill="none"
          :style="{ stroke: activeId === fmt.id ? fmt.color : 'currentColor' }"
          :stroke-opacity="activeId === fmt.id ? 0.65 : 0.16"
          :stroke-width="activeId === fmt.id ? 1.25 : 1"
          stroke-linecap="round"
          class="hid-trace"
        />
      </g>

      <!-- Soft ambient floor shadow / bloom directly under the central chip -->
      <path
        :d="chipShadowPath"
        :style="{ fill: activeSpec.color }"
        opacity="0.22"
        filter="url(#hid-soft-bloom)"
        class="hid-floor-bloom"
      />

      <!-- Layer 3: Sculpted 3D Anodized Central Processor Chip -->
      <g class="hid-chip-group">
        <!-- Extruded curved metallic side wall (7-stop specular gradient + vertical bevel shading) -->
        <path :d="chipWallPath" fill="url(#hid-chip-wall-grad)" class="hid-chip-wall" />
        <path :d="chipWallPath" fill="url(#hid-wall-depth)" style="pointer-events: none" />

        <!-- Top anodized obsidian face -->
        <path
          :d="chipTopPath"
          fill="url(#hid-chip-top-grad)"
          :style="{ stroke: activeSpec.color }"
          stroke-opacity="0.58"
          stroke-width="1.2"
          class="hid-chip-top"
        />

        <!-- Specular radial sheen clipped inside top face -->
        <path
          :d="chipTopPath"
          fill="url(#hid-chip-sheen)"
          style="pointer-events: none"
        />

        <!-- Micro-grain bead-blasted texture overlay clipped cleanly to top face -->
        <rect
          x="180"
          y="280"
          width="240"
          height="144"
          filter="url(#hid-grain)"
          clip-path="url(#hid-chip-clip)"
          class="hid-grain-overlay"
          style="pointer-events: none"
        />

        <!-- Whisper inner bevel rim -->
        <path
          :d="chipInnerRim"
          fill="none"
          class="hid-chip-inner-rim"
          stroke-width="0.9"
          style="pointer-events: none"
        />

        <!-- Subtle soft core bloom under emblem -->
        <ellipse
          :cx="chipCx"
          :cy="chipCy"
          rx="30"
          ry="17"
          :style="{ fill: activeSpec.color }"
          opacity="0.28"
          filter="url(#hid-core-glow)"
          class="hid-core-bloom"
        />

        <!-- Recessed rounded center ring + pure white hexagon emblem -->
        <g :transform="`translate(${chipCx}, ${chipCy}) scale(1, 0.58)`">
          <circle r="31" class="hid-emblem-disc" />
          <circle
            r="31"
            fill="none"
            class="hid-emblem-ring"
            stroke-width="1.4"
            stroke-dasharray="32 10 32 10"
          />
          <path
            d="M 0 -17 L 14.7 -8.5 L 14.7 8.5 L 0 17 L -14.7 8.5 L -14.7 -8.5 Z"
            fill="none"
            class="hid-emblem-hex"
            stroke-width="2.4"
            stroke-linejoin="round"
          />
          <path
            d="M 0 -7.5 L 6.5 -3.75 L 6.5 3.75 L 0 7.5 L -6.5 3.75 L -6.5 -3.75 Z"
            class="hid-emblem-core"
          />
        </g>

        <!-- Whisper-etched true isometric-projected corner marks -->
        <g :transform="`translate(${chipCx + 28}, ${chipCy - 24}) matrix(0.866, 0.5, -0.866, 0.5, 0, 0)`">
          <text
            x="0"
            y="0"
            text-anchor="middle"
            class="hid-chip-etch"
            font-size="11"
            font-weight="500"
            letter-spacing="0.06em"
          >
            .CORE
          </text>
        </g>
        <g :transform="`translate(${chipCx - 24}, ${chipCy + 32}) matrix(0.866, 0.5, -0.866, 0.5, 0, 0)`">
          <text
            x="0"
            y="0"
            text-anchor="middle"
            class="hid-chip-etch"
            font-size="11"
            font-weight="500"
            letter-spacing="0.06em"
          >
            .WASM
          </text>
        </g>
      </g>

      <!-- Layer 2 (Mid): Floating crisp luminous rounded-corner outline diamond -->
      <g class="hid-float-mid" style="pointer-events: none">
        <path
          :d="midFramePath"
          fill="none"
          :style="{ stroke: activeSpec.color }"
          stroke-opacity="0.76"
          stroke-width="1.25"
          filter="url(#hid-frame-glow)"
          class="hid-mid-frame"
        />
      </g>

      <!-- Layer 1 (Top): Floating translucent frosted-glass rounded diamond -->
      <g class="hid-float-top" style="pointer-events: none">
        <path
          :d="topGlassOuter"
          fill="url(#hid-glass-fill)"
          class="hid-glass-plane"
        />
        <!-- Tiny inner rounded-square die outline -->
        <path
          :d="topGlassDie"
          fill="none"
          class="hid-glass-die"
        />
        <path
          :d="topGlassDieInner"
          fill="none"
          class="hid-glass-die-inner"
        />
        <!-- True isometric-projected .OOXML watermark -->
        <g transform="translate(300, 128) matrix(0.866, -0.5, 0.866, 0.5, 0, 0)">
          <text
            x="0"
            y="0"
            dominant-baseline="central"
            text-anchor="middle"
            class="hid-glass-etch"
            font-size="10.5"
            font-weight="500"
            letter-spacing="0.08em"
          >
            .OOXML
          </text>
        </g>
      </g>

      <!-- Layer 4: 5 Sculpted Rounded-Corner 3D Satellite Chips -->
      <g
        v-for="fmt in FORMAT_SPECS"
        :key="fmt.id"
        :transform="`translate(${nodeMeta[fmt.id].x}, ${nodeMeta[fmt.id].y})`"
        class="hid-sat"
        :class="{ 'is-active': activeId === fmt.id }"
        :style="{ '--sat-color': fmt.color }"
        role="button"
        tabindex="0"
        :aria-label="`${fmt.ext} ${t(fmt.titleZh, fmt.titleEn)}`"
        @mouseenter="select(fmt.id)"
        @focus="select(fmt.id)"
        @click="openFormat(fmt.id)"
        @keydown.enter.prevent="openFormat(fmt.id)"
        @keydown.space.prevent="openFormat(fmt.id)"
      >
        <!-- Subtle drop bloom beneath satellite -->
        <path
          :d="satTopPath"
          transform="translate(0, 14)"
          :style="{ fill: fmt.color }"
          :opacity="activeId === fmt.id ? 0.24 : 0.08"
          filter="url(#hid-core-glow)"
          class="hid-sat-bloom"
        />

        <g class="hid-sat-lift">
          <!-- Thick metallic-beveled side wall -->
          <path :d="satWallPath" :fill="`url(#hid-sat-wall-${fmt.id})`" />
          <path :d="satWallPath" fill="url(#hid-wall-depth)" style="pointer-events: none" />

          <!-- Anodized top face -->
          <path
            :d="satTopPath"
            fill="url(#hid-sat-top-grad)"
            :style="{ stroke: fmt.color }"
            :stroke-opacity="activeId === fmt.id ? 0.92 : 0.42"
            :stroke-width="activeId === fmt.id ? 1.35 : 1"
            class="hid-sat-top"
          />
          <path
            :d="satInnerRim"
            fill="none"
            class="hid-sat-inner"
            stroke-width="0.7"
            style="pointer-events: none"
          />

          <!-- True isometric-projected monospace text flat on the chip surface -->
          <g :transform="nodeMeta[fmt.id].labelRotate">
            <text
              x="0"
              y="0"
              dominant-baseline="central"
              text-anchor="middle"
              class="hid-sat-text"
              font-size="10.5"
              font-weight="600"
              letter-spacing="0.06em"
            >
              {{ fmt.ext }}
            </text>
          </g>
        </g>
      </g>
    </svg>
  </div>
</template>

<style scoped>
.hid {
  position: relative;
  width: 100%;
  height: 100%;
  min-height: 500px;
  display: flex;
  align-items: center;
  justify-content: center;
  background: transparent;
  color: var(--site-text);
  overflow: hidden;
}

.hid-ambient {
  position: absolute;
  inset: 0;
  background: radial-gradient(
    ellipse 52% 44% at 50% 60%,
    color-mix(in srgb, var(--hid-accent) 18%, transparent),
    transparent 72%
  );
  pointer-events: none;
  transition: background 380ms ease;
}

.hid-svg {
  position: relative;
  z-index: 1;
  width: 100%;
  max-width: 560px;
  height: auto;
  display: block;
}

/* Dark theme anodized obsidian palette */
.hid-glass-a { stop-color: rgba(255, 255, 255, 0.055); }
.hid-glass-b { stop-color: rgba(255, 255, 255, 0.02); }
.hid-glass-c { stop-color: rgba(255, 255, 255, 0.008); }

.hid-glass-plane {
  stroke: rgba(255, 255, 255, 0.22);
  stroke-width: 0.9;
}

.hid-glass-die {
  stroke: rgba(255, 255, 255, 0.14);
  stroke-width: 0.85;
}

.hid-glass-die-inner {
  stroke: rgba(255, 255, 255, 0.08);
  stroke-width: 0.7;
}

.hid-glass-etch {
  fill: rgba(255, 255, 255, 0.34);
  font-family: var(--site-font-mono);
}

.hid-top-a { stop-color: #1a1a1f; }
.hid-top-b { stop-color: #111115; }
.hid-top-c { stop-color: #09090b; }

.hid-wall-edge { stop-color: #0c0c0f; }
.hid-sat-edge { stop-color: #09090b; }

.hid-grain-overlay {
  opacity: 0.085;
  mix-blend-mode: overlay;
}

.hid-chip-inner-rim {
  stroke: rgba(255, 255, 255, 0.1);
}

.hid-emblem-disc {
  fill: rgba(255, 255, 255, 0.045);
}

.hid-emblem-ring {
  stroke: rgba(255, 255, 255, 0.36);
}

.hid-emblem-hex {
  stroke: #ffffff;
}

.hid-emblem-core {
  fill: #ffffff;
}

.hid-chip-etch {
  fill: rgba(255, 255, 255, 0.36);
  font-family: var(--site-font-mono);
}

.hid-sat-top-a { stop-color: #1a1a1f; }
.hid-sat-top-b { stop-color: #111115; }

.hid-sat-inner {
  stroke: rgba(255, 255, 255, 0.1);
}

.hid-sat-text {
  fill: rgba(255, 255, 255, 0.88);
  font-family: var(--site-font-mono);
}

/* Light theme: CNC-milled silver-titanium plates */
[data-site-theme="light"] .hid-glass-a { stop-color: rgba(255, 255, 255, 0.72); }
[data-site-theme="light"] .hid-glass-b { stop-color: rgba(244, 244, 248, 0.48); }
[data-site-theme="light"] .hid-glass-c { stop-color: rgba(232, 232, 240, 0.32); }
[data-site-theme="light"] .hid-glass-plane { stroke: rgba(0, 0, 0, 0.16); }
[data-site-theme="light"] .hid-glass-die { stroke: rgba(0, 0, 0, 0.12); }
[data-site-theme="light"] .hid-glass-die-inner { stroke: rgba(0, 0, 0, 0.08); }
[data-site-theme="light"] .hid-glass-etch { fill: rgba(9, 9, 11, 0.32); }

[data-site-theme="light"] .hid-top-a { stop-color: #ffffff; }
[data-site-theme="light"] .hid-top-b { stop-color: #f1f1ee; }
[data-site-theme="light"] .hid-top-c { stop-color: #dfdfd9; }
[data-site-theme="light"] .hid-wall-edge { stop-color: #c7c7c0; }
[data-site-theme="light"] .hid-sat-edge { stop-color: #cecec7; }
[data-site-theme="light"] .hid-grain-overlay { opacity: 0.04; mix-blend-mode: multiply; }
[data-site-theme="light"] .hid-chip-inner-rim { stroke: rgba(255, 255, 255, 0.8); }
[data-site-theme="light"] .hid-emblem-disc { fill: rgba(20, 20, 22, 0.04); }
[data-site-theme="light"] .hid-emblem-ring { stroke: rgba(17, 17, 19, 0.28); }
[data-site-theme="light"] .hid-emblem-hex { stroke: #111113; }
[data-site-theme="light"] .hid-emblem-core { fill: #111113; }
[data-site-theme="light"] .hid-chip-etch { fill: rgba(17, 17, 19, 0.34); }
[data-site-theme="light"] .hid-sat-top-a { stop-color: #ffffff; }
[data-site-theme="light"] .hid-sat-top-b { stop-color: #f1f1ee; }
[data-site-theme="light"] .hid-sat-inner { stroke: rgba(255, 255, 255, 0.78); }
[data-site-theme="light"] .hid-sat-text { fill: #111113; }

.hid-float-top {
  animation: site-float-slow 8s ease-in-out infinite;
}

.hid-float-mid {
  animation: site-float-slow 6.4s ease-in-out infinite;
  animation-delay: -1.8s;
}

.hid-chip-top,
.hid-mid-frame,
.hid-floor-bloom,
.hid-core-bloom,
.hid-trace,
.hid-sat-top,
.hid-sat-bloom {
  transition: stroke 280ms ease, fill 280ms ease, opacity 280ms ease, stroke-opacity 280ms ease;
}

.hid-sat {
  cursor: pointer;
  outline: none;
}

.hid-sat-lift {
  transition: transform var(--dur-base, 260ms) var(--ease-spring, cubic-bezier(0.22, 1, 0.36, 1));
}

.hid-sat:hover .hid-sat-lift,
.hid-sat:focus-visible .hid-sat-lift {
  transform: translateY(-4px);
}

.hid-sat:focus-visible .hid-sat-top {
  stroke-width: 2;
}

.hid-sat:hover .hid-sat-top,
.hid-sat.is-active .hid-sat-top {
  stroke-opacity: 0.96;
}

@media (max-width: 760px) {
  .hid {
    min-height: 0;
    padding: 16px 0 24px;
  }
  .hid-svg {
    max-width: 390px;
  }
}
</style>
