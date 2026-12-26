<script setup lang="ts">
import { computed } from "vue"
import {
  MM_TO_PX_96,
  type OfdAnnotation,
  type OfdDocument,
  type OfdGraphicObject,
  type OfdLayer,
  type OfdPage,
  type OfdPathObject,
  type OfdSealInfo,
  type OfdTextObject,
} from "@arcships/ofd-core"

export interface OfdPageCanvasProps {
  doc: OfdDocument
  page: OfdPage
  zoom?: number
  annotations?: readonly OfdAnnotation[]
  showSeals?: boolean
  editableText?: boolean
  highlightedObjectId?: string
  searchQuery?: string
  isThumbnail?: boolean
}

const props = withDefaults(defineProps<OfdPageCanvasProps>(), {
  zoom: 1,
  annotations: () => [],
  showSeals: true,
  editableText: false,
  highlightedObjectId: undefined,
  searchQuery: "",
  isThumbnail: false,
})

const emit = defineEmits<{
  (e: "text-dblclick", payload: { pageIndex: number; obj: OfdTextObject }): void
  (e: "seal-click", seal: OfdSealInfo): void
  (e: "annotation-click", annot: OfdAnnotation): void
}>()

const widthPx = computed(() => Math.round(props.page.widthMm * MM_TO_PX_96 * props.zoom * 100) / 100)
const heightPx = computed(() => Math.round(props.page.heightMm * MM_TO_PX_96 * props.zoom * 100) / 100)

const orderedLayers = computed<OfdLayer[]>(() => {
  const result: OfdLayer[] = []
  for (const ref of props.page.templateRefs) {
    if (ref.zOrder === "Foreground") continue
    const tpl = props.doc.templates[ref.templateId]
    if (tpl) result.push(...tpl.layers)
  }
  result.push(...props.page.layers)
  for (const ref of props.page.templateRefs) {
    if (ref.zOrder !== "Foreground") continue
    const tpl = props.doc.templates[ref.templateId]
    if (tpl) result.push(...tpl.layers)
  }
  return result
})

const pageSeals = computed(() => {
  if (!props.showSeals) return []
  const items: Array<{ key: string; seal: OfdSealInfo; x: number; y: number; width: number; height: number }> = []
  for (const seal of props.doc.seals) {
    for (const stamp of seal.stampAnnots) {
      if (stamp.pageIndex !== props.page.pageIndex) continue
      items.push({
        key: `${seal.signId}-${stamp.id || "0"}`,
        seal,
        x: stamp.boundaryMm.x,
        y: stamp.boundaryMm.y,
        width: stamp.boundaryMm.width,
        height: stamp.boundaryMm.height,
      })
    }
  }
  return items
})

const pageAnnotations = computed(() =>
  props.annotations.filter((a) => a.pageIndex === props.page.pageIndex),
)

const clipDefs = computed(() => {
  const defs: Array<{ id: string; svgPath: string; transform?: string }> = []
  for (const layer of orderedLayers.value) {
    for (const obj of layer.objects) {
      obj.clips.forEach((clip, idx) => {
        if (!clip.svgPath) return
        const bx = clip.boundaryMm?.x ?? 0
        const by = clip.boundaryMm?.y ?? 0
        const parts: string[] = []
        if (bx !== 0 || by !== 0) parts.push(`translate(${bx}, ${by})`)
        if (clip.ctm) {
          const [a, b, c, d, e, f] = clip.ctm
          parts.push(`matrix(${a}, ${b}, ${c}, ${d}, ${e}, ${f})`)
        }
        defs.push({
          id: `ofd-clip-${props.page.pageIndex}-${obj.id}-${idx}`,
          svgPath: clip.svgPath,
          transform: parts.length > 0 ? parts.join(" ") : undefined,
        })
      })
    }
  }
  return defs
})

function objectTransform(obj: OfdGraphicObject): string {
  const parts = [`translate(${obj.boundaryMm.x}, ${obj.boundaryMm.y})`]
  if (obj.effectiveCtm) {
    const [a, b, c, d, e, f] = obj.effectiveCtm
    parts.push(`matrix(${a}, ${b}, ${c}, ${d}, ${e}, ${f})`)
  }
  return parts.join(" ")
}

function objectClipUrl(obj: OfdGraphicObject): string | undefined {
  if (obj.clips.length === 0 || !obj.clips[0].svgPath) return undefined
  return `url(#ofd-clip-${props.page.pageIndex}-${obj.id}-0)`
}

function pathDashArray(obj: OfdPathObject): string | undefined {
  if (!obj.dashPattern || obj.dashPattern.length === 0) return undefined
  return obj.dashPattern.join(" ")
}

function buildTextCharPositions(obj: OfdTextObject): Array<{ x: number; y: number; text: string; key: string }> {
  const lines: Array<{ x: number; y: number; text: string; key: string }> = []
  obj.textCodes.forEach((tc, idx) => {
    lines.push({
      x: tc.x,
      y: tc.y,
      text: tc.text,
      key: `${obj.id}-tc-${idx}`,
    })
  })
  return lines
}

function freehandPoints(annot: OfdAnnotation): string {
  if (!annot.pointsMm || annot.pointsMm.length === 0) return ""
  return annot.pointsMm.map((p) => `${p.x},${p.y}`).join(" ")
}

function isSearchMatch(obj: OfdTextObject): boolean {
  const q = props.searchQuery?.trim().toLowerCase()
  if (!q) return false
  return obj.text.toLowerCase().includes(q)
}
</script>

<template>
  <svg
    class="ofd-page-svg"
    :class="{ 'ofd-page-svg--thumbnail': isThumbnail }"
    :width="widthPx"
    :height="heightPx"
    :viewBox="`0 0 ${page.widthMm} ${page.heightMm}`"
    xmlns="http://www.w3.org/2000/svg"
    role="img"
    :data-ofd-page-index="page.pageIndex"
    :data-ofd-width-mm="page.widthMm"
    :data-ofd-height-mm="page.heightMm"
  >
    <defs>
      <clipPath v-for="clip in clipDefs" :id="clip.id" :key="clip.id">
        <path :d="clip.svgPath" :transform="clip.transform" />
      </clipPath>
    </defs>

    <!-- White paper background -->
    <rect x="0" y="0" :width="page.widthMm" :height="page.heightMm" fill="white" />

    <!-- Template + page content layers -->
    <g v-for="(layer, lIdx) in orderedLayers" :key="`${layer.id}-${lIdx}`" :data-ofd-layer-id="layer.id">
      <template v-for="obj in layer.objects" :key="`${layer.id}-${obj.id}`">
        <!-- PathObject -->
        <g
          v-if="obj.kind === 'path'"
          :transform="objectTransform(obj)"
          :clip-path="objectClipUrl(obj)"
          :data-ofd-object-id="obj.id"
          data-ofd-object-kind="path"
        >
          <path
            :d="obj.svgPath"
            :fill="obj.fill ? (obj.fillColor?.css ?? 'rgb(0,0,0)') : 'none'"
            :stroke="obj.stroke ? (obj.strokeColor?.css ?? 'rgb(0,0,0)') : 'none'"
            :stroke-width="obj.lineWidthMm"
            :stroke-linecap="obj.lineCap"
            :stroke-linejoin="obj.lineJoin"
            :stroke-dasharray="pathDashArray(obj)"
            :stroke-dashoffset="obj.dashOffset"
          />
        </g>

        <!-- ImageObject -->
        <g
          v-else-if="obj.kind === 'image' && obj.dataUrl"
          :transform="objectTransform(obj)"
          :clip-path="objectClipUrl(obj)"
          :data-ofd-object-id="obj.id"
          data-ofd-object-kind="image"
        >
          <image
            :href="obj.dataUrl"
            x="0"
            y="0"
            :width="obj.boundaryMm.width"
            :height="obj.boundaryMm.height"
            preserveAspectRatio="none"
          />
        </g>

        <!-- TextObject -->
        <g
          v-else-if="obj.kind === 'text'"
          :transform="objectTransform(obj)"
          :clip-path="objectClipUrl(obj)"
          :data-ofd-object-id="obj.id"
          data-ofd-object-kind="text"
          :class="{
            'ofd-text-obj--editable': editableText && !isThumbnail,
            'ofd-text-obj--highlight': obj.id === highlightedObjectId || isSearchMatch(obj),
          }"
          @dblclick.stop="editableText && emit('text-dblclick', { pageIndex: page.pageIndex, obj })"
        >
          <rect
            v-if="obj.id === highlightedObjectId || isSearchMatch(obj)"
            x="0"
            y="0"
            :width="obj.boundaryMm.width"
            :height="obj.boundaryMm.height"
            fill="rgba(255, 214, 10, 0.32)"
            rx="0.5"
          />
          <text
            v-for="line in buildTextCharPositions(obj)"
            :key="line.key"
            :x="line.x"
            :y="line.y"
            :fill="obj.fill === false ? 'none' : (obj.fillColor?.css ?? 'rgb(0,0,0)')"
            :stroke="obj.stroke ? (obj.strokeColor?.css ?? 'rgb(0,0,0)') : 'none'"
            :stroke-width="obj.stroke ? (obj.lineWidthMm ?? 0.1) : undefined"
            :font-family="obj.fontFamily ? `'${obj.fontFamily}', 'Noto Sans SC', sans-serif` : `'Noto Sans SC', 'Microsoft YaHei', sans-serif`"
            :font-size="obj.sizeMm"
            :font-weight="obj.weight ?? 400"
            :font-style="obj.italic ? 'italic' : 'normal'"
            xml:space="preserve"
          >{{ line.text }}</text>
        </g>
      </template>
    </g>

    <!-- Electronic seals (GB/T 38540-2020: raster PNG/GIF/BMP or nested sub-OFD vector seal) -->
    <g v-for="entry in pageSeals" :key="entry.key" :data-ofd-seal-id="entry.seal.signId" class="ofd-seal-overlay" @click.stop="emit('seal-click', entry.seal)">
      <image
        v-if="entry.seal.pictureDataUrl && entry.seal.pictureType !== 'ofd'"
        :href="entry.seal.pictureDataUrl"
        :x="entry.x"
        :y="entry.y"
        :width="entry.width"
        :height="entry.height"
        preserveAspectRatio="xMidYMid meet"
      />
      <svg
        v-else-if="entry.seal.pictureType === 'ofd' && entry.seal.nestedOfd && entry.seal.nestedOfd.pages.length > 0"
        :x="entry.x"
        :y="entry.y"
        :width="entry.width"
        :height="entry.height"
        :viewBox="`0 0 ${entry.seal.nestedOfd.pages[0].widthMm} ${entry.seal.nestedOfd.pages[0].heightMm}`"
        preserveAspectRatio="xMidYMid meet"
      >
        <g v-for="(sLayer, sIdx) in entry.seal.nestedOfd.pages[0].layers" :key="`sub-${sIdx}`">
          <template v-for="sObj in sLayer.objects" :key="`sub-${sObj.id}`">
            <path
              v-if="sObj.kind === 'path'"
              :transform="objectTransform(sObj)"
              :d="sObj.svgPath"
              :fill="sObj.fill ? (sObj.fillColor?.css ?? 'rgb(204,0,0)') : 'none'"
              :stroke="sObj.stroke ? (sObj.strokeColor?.css ?? 'rgb(204,0,0)') : 'none'"
              :stroke-width="sObj.lineWidthMm"
            />
            <text
              v-else-if="sObj.kind === 'text'"
              v-for="(tc, tcIdx) in sObj.textCodes"
              :key="`sub-tc-${sObj.id}-${tcIdx}`"
              :transform="objectTransform(sObj)"
              :x="tc.x"
              :y="tc.y"
              :fill="sObj.fillColor?.css ?? 'rgb(204,0,0)'"
              :font-size="sObj.sizeMm"
              :font-family="sObj.fontFamily ?? 'SimSun, serif'"
            >{{ tc.text }}</text>
          </template>
        </g>
      </svg>
      <rect
        v-else
        :x="entry.x"
        :y="entry.y"
        :width="entry.width"
        :height="entry.height"
        fill="rgba(204, 0, 0, 0.08)"
        stroke="rgb(204, 0, 0)"
        stroke-width="0.5"
        stroke-dasharray="2 1"
      />
    </g>

    <!-- Annotations overlay -->
    <g v-for="annot in pageAnnotations" :key="annot.id" :data-ofd-annot-id="annot.id" class="ofd-annot-overlay" @click.stop="emit('annotation-click', annot)">
      <rect
        v-if="annot.type === 'Highlight'"
        :x="annot.boundaryMm.x"
        :y="annot.boundaryMm.y"
        :width="annot.boundaryMm.width"
        :height="annot.boundaryMm.height"
        :fill="annot.color ?? 'rgba(255, 226, 66, 0.38)'"
      />
      <line
        v-else-if="annot.type === 'Underline'"
        :x1="annot.boundaryMm.x"
        :y1="annot.boundaryMm.y + annot.boundaryMm.height"
        :x2="annot.boundaryMm.x + annot.boundaryMm.width"
        :y2="annot.boundaryMm.y + annot.boundaryMm.height"
        :stroke="annot.color ?? 'rgb(220, 38, 38)'"
        stroke-width="0.5"
      />
      <rect
        v-else-if="annot.type === 'Rect'"
        :x="annot.boundaryMm.x"
        :y="annot.boundaryMm.y"
        :width="annot.boundaryMm.width"
        :height="annot.boundaryMm.height"
        fill="none"
        :stroke="annot.color ?? 'rgb(37, 99, 235)'"
        stroke-width="0.6"
      />
      <line
        v-else-if="annot.type === 'Arrow'"
        :x1="annot.boundaryMm.x"
        :y1="annot.boundaryMm.y"
        :x2="annot.boundaryMm.x + annot.boundaryMm.width"
        :y2="annot.boundaryMm.y + annot.boundaryMm.height"
        :stroke="annot.color ?? 'rgb(220, 38, 38)'"
        stroke-width="0.6"
      />
      <polyline
        v-else-if="annot.type === 'Freehand' && annot.pointsMm?.length"
        :points="freehandPoints(annot)"
        fill="none"
        :stroke="annot.color ?? 'rgb(37, 99, 235)'"
        stroke-width="0.6"
        stroke-linecap="round"
        stroke-linejoin="round"
      />
      <rect
        v-else-if="annot.type === 'Redact'"
        :x="annot.boundaryMm.x"
        :y="annot.boundaryMm.y"
        :width="annot.boundaryMm.width"
        :height="annot.boundaryMm.height"
        fill="rgb(0, 0, 0)"
      />
      <image
        v-else-if="annot.type === 'Stamp' && annot.dataUrl"
        :href="annot.dataUrl"
        :x="annot.boundaryMm.x"
        :y="annot.boundaryMm.y"
        :width="annot.boundaryMm.width"
        :height="annot.boundaryMm.height"
        preserveAspectRatio="xMidYMid meet"
      />
      <g v-else-if="annot.type === 'FreeText' || annot.type === 'Comment'">
        <rect
          :x="annot.boundaryMm.x"
          :y="annot.boundaryMm.y"
          :width="Math.max(annot.boundaryMm.width, 8)"
          :height="Math.max(annot.boundaryMm.height, 6)"
          :fill="annot.type === 'Comment' ? 'rgba(254, 240, 138, 0.92)' : 'rgba(255, 255, 255, 0.92)'"
          :stroke="annot.color ?? 'rgb(202, 138, 4)'"
          stroke-width="0.35"
          rx="0.8"
        />
        <text
          :x="annot.boundaryMm.x + 1.5"
          :y="annot.boundaryMm.y + 4"
          fill="rgb(15, 23, 42)"
          font-size="3.2"
          font-family="'Noto Sans SC', sans-serif"
        >{{ annot.remark ?? '' }}</text>
      </g>
    </g>
  </svg>
</template>
