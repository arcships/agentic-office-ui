<script setup lang="ts">
/**
 * Border colour panel for the editor's border dropdown (issue #271).
 *
 * The upstream editor opens its shared `ColorPickerPanel` inside the
 * "Border color" submenu: a 558 x 246 popover with a saturation/value plane,
 * a hue slider, OKLCH/HSL/RGB channel rows, a hex field and a format button.
 * This component reproduces that panel geometry and content with the Office
 * tokens; it is intentionally local to the XLSX editor chrome.
 */
import { computed, onMounted, ref, watch } from "vue"
import { useXlsxMessages } from "../i18n"

const m = useXlsxMessages()

const props = withDefaults(defineProps<{
  color?: string
  onChange?: (value: string) => void
}>(), {
  color: "#111827",
  onChange: undefined,
})

interface Rgb {
  r: number
  g: number
  b: number
}

function parseHex(value: string): Rgb {
  const match = /^#?([0-9a-f]{6})$/i.exec(value.trim())
  const hex = match?.[1] ?? "111827"
  return {
    r: Number.parseInt(hex.slice(0, 2), 16),
    g: Number.parseInt(hex.slice(2, 4), 16),
    b: Number.parseInt(hex.slice(4, 6), 16),
  }
}

function rgbToHsl({ r, g, b }: Rgb) {
  const red = r / 255
  const green = g / 255
  const blue = b / 255
  const max = Math.max(red, green, blue)
  const min = Math.min(red, green, blue)
  const l = (max + min) / 2
  const d = max - min
  if (d === 0) return { h: 0, s: 0, l: l * 100 }
  const s = d / (1 - Math.abs(2 * l - 1))
  let h: number
  if (max === red) h = ((green - blue) / d) % 6
  else if (max === green) h = (blue - red) / d + 2
  else h = (red - green) / d + 4
  h *= 60
  if (h < 0) h += 360
  return { h, s: s * 100, l: l * 100 }
}

function srgbToLinear(channel: number): number {
  const value = channel / 255
  return value <= 0.04045 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4
}

function rgbToOklch({ r, g, b }: Rgb) {
  const red = srgbToLinear(r)
  const green = srgbToLinear(g)
  const blue = srgbToLinear(b)
  const l = 0.4122214708 * red + 0.5363325363 * green + 0.0514459929 * blue
  const m = 0.2119034982 * red + 0.6806995451 * green + 0.1073969566 * blue
  const s = 0.0883024619 * red + 0.2817188376 * green + 0.6299787005 * blue
  const lRoot = Math.cbrt(l)
  const mRoot = Math.cbrt(m)
  const sRoot = Math.cbrt(s)
  const lightness = 0.2104542553 * lRoot + 0.793617785 * mRoot - 0.0040720468 * sRoot
  const aAxis = 1.9779984951 * lRoot - 2.428592205 * mRoot + 0.4505937099 * sRoot
  const bAxis = 0.0259040371 * lRoot + 0.7827717662 * mRoot - 0.808675766 * sRoot
  const chroma = Math.hypot(aAxis, bAxis)
  let hue = (Math.atan2(bAxis, aAxis) * 180) / Math.PI
  if (hue < 0) hue += 360
  return { l: lightness * 100, c: chroma, h: hue }
}

const rgb = computed(() => parseHex(props.color))
const hsl = computed(() => rgbToHsl(rgb.value))
const oklch = computed(() => rgbToOklch(rgb.value))
const hue = computed(() => Math.round(hsl.value.h))

function linearToSrgbByte(channel: number): number {
  const value = channel <= 0.0031308
    ? channel * 12.92
    : 1.055 * Math.pow(channel, 1 / 2.4) - 0.055
  return value * 255
}

function oklabToLinearSrgb(l: number, a: number, b: number) {
  const lp = l + 0.3963377774 * a + 0.2158037573 * b
  const mp = l - 0.1055613458 * a - 0.0638541728 * b
  const sp = l - 0.0894841775 * a - 1.291485548 * b
  const lc = lp * lp * lp
  const mc = mp * mp * mp
  const sc = sp * sp * sp
  return {
    r: 4.0767416621 * lc - 3.3077115913 * mc + 0.2309699292 * sc,
    g: -1.2684380046 * lc + 2.6097574011 * mc - 0.3413193965 * sc,
    b: -0.0041960863 * lc - 0.7034186147 * mc + 1.707614701 * sc,
  }
}

function computeMaxSaturation(a: number, b: number): number {
  let k0: number
  let k1: number
  let k2: number
  let k3: number
  let k4: number
  let wl: number
  let wm: number
  let ws: number
  if (-1.88170328 * a - 0.80936493 * b > 1) {
    k0 = 1.19086277
    k1 = 1.76576728
    k2 = 0.59662641
    k3 = 0.75515197
    k4 = 0.56771245
    wl = 4.0767416621
    wm = -3.3077115913
    ws = 0.2309699292
  } else if (1.81444104 * a - 1.19445276 * b > 1) {
    k0 = 0.73956515
    k1 = -0.45954404
    k2 = 0.08285427
    k3 = 0.1254107
    k4 = 0.14503204
    wl = -1.2684380046
    wm = 2.6097574011
    ws = -0.3413193965
  } else {
    k0 = 1.35733652
    k1 = -0.00915799
    k2 = -1.1513021
    k3 = -0.50559606
    k4 = 0.00692167
    wl = -0.0041960863
    wm = -0.7034186147
    ws = 1.707614701
  }
  let s = k0 + k1 * a + k2 * b + k3 * a * a + k4 * a * b
  const kl = 0.3963377774 * a + 0.2158037573 * b
  const km = -0.1055613458 * a - 0.0638541728 * b
  const ks = -0.0894841775 * a - 1.291485548 * b
  const lp = 1 + s * kl
  const mp = 1 + s * km
  const sp = 1 + s * ks
  const l = lp * lp * lp
  const m = mp * mp * mp
  const s3 = sp * sp * sp
  const lds = 3 * kl * lp * lp
  const mds = 3 * km * mp * mp
  const sds = 3 * ks * sp * sp
  const lds2 = 6 * kl * kl * lp
  const mds2 = 6 * km * km * mp
  const sds2 = 6 * ks * ks * sp
  const f = wl * l + wm * m + ws * s3
  const f1 = wl * lds + wm * mds + ws * sds
  const f2 = wl * lds2 + wm * mds2 + ws * sds2
  return s - (f * f1) / (f1 * f1 - 0.5 * f * f2)
}

function findCusp(a: number, b: number) {
  const sCusp = computeMaxSaturation(a, b)
  const rgbAtMax = oklabToLinearSrgb(1, sCusp * a, sCusp * b)
  const lCusp = Math.cbrt(1 / Math.max(rgbAtMax.r, rgbAtMax.g, rgbAtMax.b))
  return { l: lCusp, c: lCusp * sCusp }
}

function normalizeHue(value: number): number {
  return ((value % 360) + 360) % 360
}

function oklchPlanePixels(width: number, height: number, hueDegrees: number): Uint8ClampedArray {
  const data = new Uint8ClampedArray(width * height * 4)
  const hueRad = (normalizeHue(hueDegrees) * Math.PI) / 180
  const aUnit = Math.cos(hueRad)
  const bUnit = Math.sin(hueRad)
  const cMax = findCusp(aUnit, bUnit).c
  const planeMinL = 0.25
  for (let x = 0; x < width; x += 1) {
    const s01 = width === 1 ? 0 : x / (width - 1)
    const chroma = s01 * cMax
    const aChroma = chroma * aUnit
    const bChroma = chroma * bUnit
    const floor = planeMinL * s01
    for (let y = 0; y < height; y += 1) {
      const v01 = height === 1 ? 1 : 1 - y / (height - 1)
      const linear = oklabToLinearSrgb(
        floor + v01 * (1 - floor),
        aChroma,
        bChroma,
      )
      const index = (y * width + x) * 4
      data[index] = linearToSrgbByte(linear.r)
      data[index + 1] = linearToSrgbByte(linear.g)
      data[index + 2] = linearToSrgbByte(linear.b)
      data[index + 3] = 255
    }
  }
  return data
}

function cuspHex(hueDegrees: number): string {
  const hueRad = (normalizeHue(hueDegrees) * Math.PI) / 180
  const aUnit = Math.cos(hueRad)
  const bUnit = Math.sin(hueRad)
  const cusp = findCusp(aUnit, bUnit)
  const linear = oklabToLinearSrgb(cusp.l, cusp.c * aUnit, cusp.c * bUnit)
  const channel = (value: number) => Math.max(0, Math.min(255, Math.round(linearToSrgbByte(value))))
    .toString(16)
    .padStart(2, "0")
  return `#${channel(linear.r)}${channel(linear.g)}${channel(linear.b)}`
}

const hueTrackStyle = computed(() => ({
  background: `linear-gradient(to bottom, ${Array.from({ length: 25 }, (_, index) => cuspHex(index * 15)).join(", ")})`,
}))

const planeCanvas = ref<HTMLCanvasElement | null>(null)

function maxChromaForHue(hueDegrees: number): number {
  const hueRad = (normalizeHue(hueDegrees) * Math.PI) / 180
  return findCusp(Math.cos(hueRad), Math.sin(hueRad)).c
}

function drawPlane(): void {
  const canvas = planeCanvas.value
  const context = canvas?.getContext("2d")
  if (!canvas || !context) return
  const image = context.createImageData(canvas.width, canvas.height)
  image.data.set(oklchPlanePixels(canvas.width, canvas.height, Math.round(oklch.value.h * 2) / 2))
  context.putImageData(image, 0, 0)
}

onMounted(drawPlane)
watch(() => oklch.value.h, drawPlane)

const thumbStyle = computed(() => {
  const cMax = maxChromaForHue(oklch.value.h)
  const s01 = cMax > 0 ? Math.max(0, Math.min(1, oklch.value.c / cMax)) : 0
  const floor = 0.25 * s01
  const lightness = oklch.value.l / 100
  const v01 = Math.max(0, Math.min(1, (lightness - floor) / (1 - floor)))
  return {
    left: `calc(7px + (100% - 14px) * ${s01})`,
    top: `calc(7px + (100% - 14px) * ${1 - v01})`,
    backgroundColor: props.color,
  }
})
const hexValue = computed(() => props.color.replace("#", "").toUpperCase())
const format = (value: number, digits = 1) => value.toFixed(digits)

function commitHex(event: Event) {
  const input = event.target as HTMLInputElement
  if (/^[0-9a-f]{6}$/i.test(input.value.trim())) {
    props.onChange?.(`#${input.value.trim().toUpperCase()}`)
  }
}
</script>

<template>
  <div class="xlsx-border-color-panel" data-testid="xlsx-border-color-panel">
    <button
      type="button"
      class="xlsx-border-color-panel__plane"
      :aria-label="m.xlsx.ribbon.chromaAndLightness"
    >
      <canvas ref="planeCanvas" class="xlsx-border-color-panel__plane-canvas" width="168" height="168" aria-hidden="true" />
      <span class="xlsx-border-color-panel__thumb" :style="thumbStyle" />
    </button>
    <div class="xlsx-border-color-panel__sliders">
      <span class="xlsx-border-color-panel__hue" aria-hidden="true" :style="hueTrackStyle">
        <span class="xlsx-border-color-panel__hue-thumb" :style="{ top: `${(hsl.h / 360) * 100}%` }" />
      </span>
      <button type="button" class="xlsx-border-color-panel__eyedropper" :aria-label="m.xlsx.ribbon.pickColorFromScreen">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="m2 22 1-1h3l9-9" />
          <path d="M3 21v-3l9-9" />
          <path d="m15 6 3.4-3.4a2.1 2.1 0 1 1 3 3L18 9l.4.4a2.1 2.1 0 1 1-3 3l-3.8-3.8a2.1 2.1 0 1 1 3-3l.4.4Z" />
        </svg>
      </button>
    </div>
    <div class="xlsx-border-color-panel__fields">
      <div class="xlsx-border-color-panel__group">
        <div class="xlsx-border-color-panel__row">
          <div class="xlsx-border-color-panel__channels">
            <span class="xlsx-border-color-panel__input">{{ format(oklch.l) }}</span>
            <span class="xlsx-border-color-panel__input">{{ format(oklch.c, 3) }}</span>
            <span class="xlsx-border-color-panel__input">{{ format(oklch.h) }}</span>
          </div>
          <button type="button" class="xlsx-border-color-panel__copy" :aria-label="m.xlsx.ribbon.copyOklchValue">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect width="14" height="14" x="8" y="8" rx="2" /><path d="M4 16c-1.1 0-2-.9-2-2V4c0-1.1.9-2 2-2h10c1.1 0 2 .9 2 2" /></svg>
          </button>
        </div>
        <div class="xlsx-border-color-panel__labels"><span>L</span><span>C</span><span>H</span></div>
      </div>
      <div class="xlsx-border-color-panel__group">
        <div class="xlsx-border-color-panel__row">
          <div class="xlsx-border-color-panel__channels">
            <span class="xlsx-border-color-panel__input">{{ format(hsl.h) }}</span>
            <span class="xlsx-border-color-panel__input">{{ format(hsl.s) }}</span>
            <span class="xlsx-border-color-panel__input">{{ format(hsl.l) }}</span>
          </div>
          <button type="button" class="xlsx-border-color-panel__copy" :aria-label="m.xlsx.ribbon.copyHslValue">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect width="14" height="14" x="8" y="8" rx="2" /><path d="M4 16c-1.1 0-2-.9-2-2V4c0-1.1.9-2 2-2h10c1.1 0 2 .9 2 2" /></svg>
          </button>
        </div>
        <div class="xlsx-border-color-panel__labels"><span>H</span><span>S</span><span>L</span></div>
      </div>
      <div class="xlsx-border-color-panel__group">
        <div class="xlsx-border-color-panel__row">
          <div class="xlsx-border-color-panel__channels">
            <span class="xlsx-border-color-panel__input">{{ Math.round(rgb.r) }}</span>
            <span class="xlsx-border-color-panel__input">{{ Math.round(rgb.g) }}</span>
            <span class="xlsx-border-color-panel__input">{{ Math.round(rgb.b) }}</span>
          </div>
          <button type="button" class="xlsx-border-color-panel__copy" :aria-label="m.xlsx.ribbon.copyRgbValue">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect width="14" height="14" x="8" y="8" rx="2" /><path d="M4 16c-1.1 0-2-.9-2-2V4c0-1.1.9-2 2-2h10c1.1 0 2 .9 2 2" /></svg>
          </button>
        </div>
        <div class="xlsx-border-color-panel__labels"><span>R</span><span>G</span><span>B</span></div>
      </div>
      <div class="xlsx-border-color-panel__hex-row">
        <input
          class="xlsx-border-color-panel__hex"
          :value="hexValue"
          :aria-label="m.xlsx.ribbon.colorValue"
          spellcheck="false"
          @change="commitHex"
        />
        <button type="button" class="xlsx-border-color-panel__format" :aria-label="m.xlsx.ribbon.colorFormat">
          <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <path d="m7 15 5 5 5-5" />
            <path d="m7 9 5-5 5 5" />
          </svg>
        </button>
      </div>
    </div>
  </div>
</template>

<style scoped>
.xlsx-border-color-panel {
  --xlsx-color-thumb-shadow: 0 0 0 1px color-mix(in oklab, black 24%, transparent),
    0 1px 2px color-mix(in oklab, black 32%, transparent);
  display: flex;
  box-sizing: border-box;
  gap: 12px;
  inline-size: 532px;
  block-size: 220px;
  padding: 4px;
  color: var(--office-popover-foreground);
  font-size: var(--office-text-sm);
  line-height: var(--office-leading-sm);
}

.xlsx-border-color-panel__plane {
  position: relative;
  flex: none;
  inline-size: 212px;
  block-size: 212px;
  padding: 0;
  border: 0;
  border-radius: var(--office-radius-lg);
  background: var(--office-popover);
  cursor: crosshair;
  overflow: hidden;
}

.xlsx-border-color-panel__plane-canvas {
  position: absolute;
  inset: 0;
  inline-size: 100%;
  block-size: 100%;
  border-radius: inherit;
}

.xlsx-border-color-panel__thumb {
  position: absolute;
  inline-size: 14px;
  block-size: 14px;
  border: 1.5px solid white;
  border-radius: var(--office-radius-full);
  box-shadow: var(--xlsx-color-thumb-shadow);
  translate: -50% -50%;
}

.xlsx-border-color-panel__sliders {
  display: flex;
  flex: none;
  flex-direction: column;
  align-items: center;
  gap: 8px;
  inline-size: 32px;
  block-size: 220px;
}

.xlsx-border-color-panel__hue {
  position: relative;
  flex: 1 1 auto;
  inline-size: 12px;
  min-block-size: 0;
  border-radius: var(--office-radius-full);
}

.xlsx-border-color-panel__hue-thumb {
  position: absolute;
  left: 50%;
  inline-size: 12px;
  block-size: 12px;
  border: 1.5px solid white;
  border-radius: var(--office-radius-full);
  box-shadow: var(--xlsx-color-thumb-shadow);
  translate: -50% -50%;
}

.xlsx-border-color-panel__eyedropper {
  display: inline-flex;
  flex: none;
  align-items: center;
  justify-content: center;
  inline-size: 32px;
  block-size: 32px;
  padding: 0;
  border: var(--office-border-width) solid var(--office-input);
  border-radius: var(--office-radius-md);
  background: var(--office-popover);
  color: var(--office-muted-foreground);
  cursor: pointer;
}

.xlsx-border-color-panel__eyedropper svg,
.xlsx-border-color-panel__copy svg,
.xlsx-border-color-panel__format svg {
  inline-size: 16px;
  block-size: 16px;
}

.xlsx-border-color-panel__fields {
  display: flex;
  flex: 1 1 auto;
  flex-direction: column;
  gap: 8px;
  min-inline-size: 0;
}

.xlsx-border-color-panel__group {
  display: flex;
  flex-direction: column;
}

.xlsx-border-color-panel__row {
  display: flex;
  align-items: stretch;
  gap: 6px;
  block-size: 32px;
}

.xlsx-border-color-panel__input {
  display: flex;
  align-items: center;
  justify-content: center;
  min-inline-size: 0;
  font-size: var(--office-text-sm);
  font-variant-numeric: tabular-nums;
  line-height: var(--office-leading-sm);
}

.xlsx-border-color-panel__channels {
  display: grid;
  flex: 1 1 auto;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  min-inline-size: 0;
  border: var(--office-border-width) solid var(--office-input);
  border-radius: var(--office-radius-md);
  background: var(--office-popover);
  box-shadow: var(--office-shadow-xs);
  overflow: hidden;
}

.xlsx-border-color-panel__input + .xlsx-border-color-panel__input {
  border-inline-start: var(--office-border-width) solid var(--office-input);
}

.xlsx-border-color-panel__copy {
  display: inline-flex;
  flex: none;
  align-items: center;
  justify-content: center;
  inline-size: 32px;
  padding: 0;
  border: var(--office-border-width) solid var(--office-input);
  border-radius: var(--office-radius-md);
  background: var(--office-popover);
  color: var(--office-foreground);
  cursor: pointer;
}

.xlsx-border-color-panel__labels {
  display: grid;
  grid-template-columns: 1fr 1fr 1fr;
  align-items: center;
  margin-block-start: 4px;
  block-size: 16px;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
  font-weight: 500;
  text-align: center;
}

.xlsx-border-color-panel__labels span:last-child {
  padding-inline-end: 38px;
}

.xlsx-border-color-panel__hex-row {
  display: flex;
  align-items: stretch;
  gap: 6px;
  block-size: 32px;
}

.xlsx-border-color-panel__hex {
  flex: 1 1 auto;
  min-inline-size: 0;
  border: var(--office-border-width) solid var(--office-input);
  border-radius: var(--office-radius-md);
  background: var(--office-popover);
  color: var(--office-foreground);
  font: inherit;
  font-variant-numeric: tabular-nums;
  text-align: center;
  box-shadow: var(--office-shadow-xs);
}

.xlsx-border-color-panel__format {
  display: inline-flex;
  flex: none;
  align-items: center;
  justify-content: center;
  inline-size: 32px;
  padding: 0;
  border: var(--office-border-width) solid var(--office-input);
  border-radius: var(--office-radius-md);
  background: var(--office-popover);
  color: var(--office-foreground);
  cursor: pointer;
}

[data-office-theme="dark"] .xlsx-border-color-panel__channels,
[data-office-theme="dark"] .xlsx-border-color-panel__hex,
[data-office-theme="dark"] .xlsx-border-color-panel__copy,
[data-office-theme="dark"] .xlsx-border-color-panel__format,
[data-office-theme="dark"] .xlsx-border-color-panel__eyedropper {
  border-color: color-mix(in oklab, white 8%, transparent);
  background: color-mix(in oklab, var(--office-input) 32%, transparent);
}
</style>
