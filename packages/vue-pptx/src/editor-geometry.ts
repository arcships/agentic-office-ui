import { officeMessagesEn } from "@arcships/office-interaction"
import {
  emuToPx,
  type EditablePptxElement,
  type PptxChartData,
  type PptxFillStyle,
  type PptxShapePreset,
  type PptxStrokeStyle,
  type PptxTextRunStyle,
  type PptxTheme,
} from "@arcships/pptx-core/editor"

export interface RectPx {
  x: number
  y: number
  width: number
  height: number
}

export interface SnapGuide {
  axis: "x" | "y"
  positionPx: number
}

export interface SnapResult {
  xPx: number
  yPx: number
  guides: SnapGuide[]
}

export function pptxHexToCss(hex: string | undefined, fallback = "transparent"): string {
  if (!hex) return fallback
  const cleaned = hex.trim().replace(/^#/u, "")
  if (!/^[0-9a-fA-F]{3,8}$/u.test(cleaned)) return fallback
  return `#${cleaned}`
}

export function pptxFillToCss(fill: PptxFillStyle | undefined): string {
  if (!fill || fill.type === "none") return "transparent"
  if (fill.type === "solid") {
    const color = pptxHexToCss(fill.color, "transparent")
    if (fill.opacity !== undefined && fill.opacity < 1 && color.startsWith("#") && color.length === 7) {
      const r = Number.parseInt(color.slice(1, 3), 16)
      const g = Number.parseInt(color.slice(3, 5), 16)
      const b = Number.parseInt(color.slice(5, 7), 16)
      return `rgba(${r}, ${g}, ${b}, ${Math.max(0, Math.min(1, fill.opacity))})`
    }
    return color
  }
  if (fill.type === "gradient") {
    const stops = (fill.stops && fill.stops.length > 0 ? fill.stops : [
      { position: 0, color: "2563EB" },
      { position: 1, color: "0EA5E9" },
    ])
      .map((s) => `${pptxHexToCss(s.color, "#2563EB")} ${Math.round(Math.max(0, Math.min(1, s.position)) * 100)}%`)
      .join(", ")
    const angle = fill.gradientAngle ?? 135
    return `linear-gradient(${angle}deg, ${stops})`
  }
  return "transparent"
}

export function pptxStrokeToSvgDash(dash: PptxStrokeStyle["dash"]): string | undefined {
  if (!dash || dash === "solid") return undefined
  if (dash === "dot") return "2 3"
  if (dash === "dash") return "6 4"
  if (dash === "dashDot") return "6 3 2 3"
  if (dash === "lgDash") return "10 5"
  return undefined
}

export function pptxTextRunToStyle(
  runStyle: PptxTextRunStyle | undefined,
  fallbackStyle: PptxTextRunStyle | undefined,
  scale: number,
): Record<string, string> {
  const fontSizePt = runStyle?.fontSize ?? fallbackStyle?.fontSize ?? 16
  // 1pt = 96/72 px = 1.3333px
  const fontSizePx = fontSizePt * (96 / 72) * scale
  const fontFamily = runStyle?.fontFamily ?? fallbackStyle?.fontFamily
  const bold = runStyle?.bold ?? fallbackStyle?.bold
  const italic = runStyle?.italic ?? fallbackStyle?.italic
  const underline = runStyle?.underline ?? fallbackStyle?.underline
  const strikethrough = runStyle?.strikethrough ?? fallbackStyle?.strikethrough
  const color = runStyle?.color ?? fallbackStyle?.color
  const letterSpacing = runStyle?.letterSpacing ?? fallbackStyle?.letterSpacing

  const decorations: string[] = []
  if (underline) decorations.push("underline")
  if (strikethrough) decorations.push("line-through")

  return {
    ...(fontFamily ? { fontFamily } : {}),
    fontSize: `${Math.max(1, fontSizePx)}px`,
    fontWeight: bold ? "700" : "400",
    fontStyle: italic ? "italic" : "normal",
    ...(decorations.length > 0 ? { textDecoration: decorations.join(" ") } : {}),
    ...(color ? { color: pptxHexToCss(color) } : {}),
    ...(letterSpacing !== undefined ? { letterSpacing: `${letterSpacing * scale}px` } : {}),
  }
}

export function elementBoxToRectPx(el: Pick<EditablePptxElement, "box">): RectPx {
  return {
    x: emuToPx(el.box.x),
    y: emuToPx(el.box.y),
    width: emuToPx(el.box.width),
    height: emuToPx(el.box.height),
  }
}

export function computeSnapGuides(
  moving: RectPx,
  otherRects: readonly RectPx[],
  slideSize: { width: number; height: number },
  options: { snapToGuides?: boolean; snapToGrid?: boolean; gridSizePx?: number; thresholdPx?: number } = {},
): SnapResult {
  const threshold = options.thresholdPx ?? 6
  const snapToGuides = options.snapToGuides !== false
  const snapToGrid = options.snapToGrid === true
  const gridSize = Math.max(1, options.gridSizePx ?? 8)

  let nextX = moving.x
  let nextY = moving.y
  const guides: SnapGuide[] = []

  if (snapToGuides) {
    const xTargets: number[] = [0, slideSize.width / 2, slideSize.width]
    const yTargets: number[] = [0, slideSize.height / 2, slideSize.height]
    for (const r of otherRects) {
      xTargets.push(r.x, r.x + r.width / 2, r.x + r.width)
      yTargets.push(r.y, r.y + r.height / 2, r.y + r.height)
    }

    const movingXAnchors = [
      { offset: 0, value: moving.x },
      { offset: moving.width / 2, value: moving.x + moving.width / 2 },
      { offset: moving.width, value: moving.x + moving.width },
    ]
    let bestDx = threshold + 0.001
    let bestGuideX: number | null = null
    for (const anchor of movingXAnchors) {
      for (const target of xTargets) {
        const dist = Math.abs(anchor.value - target)
        if (dist < bestDx) {
          bestDx = dist
          nextX = target - anchor.offset
          bestGuideX = target
        }
      }
    }
    if (bestGuideX !== null) {
      guides.push({ axis: "x", positionPx: bestGuideX })
    }

    const movingYAnchors = [
      { offset: 0, value: moving.y },
      { offset: moving.height / 2, value: moving.y + moving.height / 2 },
      { offset: moving.height, value: moving.y + moving.height },
    ]
    let bestDy = threshold + 0.001
    let bestGuideY: number | null = null
    for (const anchor of movingYAnchors) {
      for (const target of yTargets) {
        const dist = Math.abs(anchor.value - target)
        if (dist < bestDy) {
          bestDy = dist
          nextY = target - anchor.offset
          bestGuideY = target
        }
      }
    }
    if (bestGuideY !== null) {
      guides.push({ axis: "y", positionPx: bestGuideY })
    }
  }

  if (snapToGrid) {
    if (!guides.some((g) => g.axis === "x")) {
      nextX = Math.round(nextX / gridSize) * gridSize
    }
    if (!guides.some((g) => g.axis === "y")) {
      nextY = Math.round(nextY / gridSize) * gridSize
    }
  }

  return { xPx: nextX, yPx: nextY, guides }
}

export interface ShapeSvgSpec {
  kind: "path" | "rect" | "ellipse" | "line"
  d?: string
  rx?: number
}

export function getShapeSvgSpec(preset: PptxShapePreset, cornerRadius = 0.14): ShapeSvgSpec {
  switch (preset) {
    case "line":
    case "connector":
      return { kind: "line" }
    case "ellipse":
      return { kind: "ellipse" }
    case "roundRect":
      return { kind: "rect", rx: Math.max(4, Math.min(40, Math.round(cornerRadius * 100))) }
    case "triangle":
      return { kind: "path", d: "M50 4 L96 96 L4 96 Z" }
    case "rtTriangle":
      return { kind: "path", d: "M4 4 L96 96 L4 96 Z" }
    case "diamond":
      return { kind: "path", d: "M50 4 L96 50 L50 96 L4 50 Z" }
    case "parallelogram":
      return { kind: "path", d: "M22 4 L96 4 L78 96 L4 96 Z" }
    case "trapezoid":
      return { kind: "path", d: "M20 4 L80 4 L96 96 L4 96 Z" }
    case "pentagon":
      return { kind: "path", d: "M50 4 L95 38 L78 96 L22 96 L5 38 Z" }
    case "hexagon":
      return { kind: "path", d: "M24 4 L76 4 L96 50 L76 96 L24 96 L4 50 Z" }
    case "chevron":
      return { kind: "path", d: "M4 4 L74 4 L96 50 L74 96 L4 96 L26 50 Z" }
    case "rightArrow":
      return { kind: "path", d: "M4 28 L60 28 L60 6 L96 50 L60 94 L60 72 L4 72 Z" }
    case "leftArrow":
      return { kind: "path", d: "M96 28 L40 28 L40 6 L4 50 L40 94 L40 72 L96 72 Z" }
    case "upArrow":
      return { kind: "path", d: "M28 96 L28 40 L6 40 L50 4 L94 40 L72 40 L72 96 Z" }
    case "downArrow":
      return { kind: "path", d: "M28 4 L28 60 L6 60 L50 96 L94 60 L72 60 L72 4 Z" }
    case "star5":
      return { kind: "path", d: "M50 4 L63 35 L96 38 L71 60 L79 93 L50 75 L21 93 L29 60 L4 38 L37 35 Z" }
    case "cloud":
      return {
        kind: "path",
        d: "M24 78 C12 78 6 69 8 59 C9 50 17 44 26 44 C29 29 42 20 55 24 C63 26 69 32 72 40 C83 40 92 49 92 60 C92 71 83 78 72 78 Z",
      }
    case "calloutRect":
      return { kind: "path", d: "M4 4 L96 4 L96 74 L42 74 L24 96 L28 74 L4 74 Z" }
    case "rect":
    default:
      return { kind: "rect", rx: 0 }
  }
}

export function getChartSeriesColors(data: PptxChartData, theme: PptxTheme): string[] {
  const palette = [
    theme.colors.accent1,
    theme.colors.accent2,
    theme.colors.accent3,
    theme.colors.accent4,
    theme.colors.accent5,
    theme.colors.accent6,
  ]
  return data.series.map((s, idx) => pptxHexToCss(s.color ?? palette[idx % palette.length], "currentColor"))
}

export function buildPieSlicePath(
  cx: number,
  cy: number,
  r: number,
  startAngle: number,
  endAngle: number,
): string {
  const sweep = endAngle - startAngle
  if (sweep >= Math.PI * 2 - 0.0001) {
    return `M ${cx} ${cy - r} A ${r} ${r} 0 1 1 ${cx - 0.01} ${cy - r} Z`
  }
  const x1 = cx + r * Math.cos(startAngle)
  const y1 = cy + r * Math.sin(startAngle)
  const x2 = cx + r * Math.cos(endAngle)
  const y2 = cy + r * Math.sin(endAngle)
  const largeArc = sweep > Math.PI ? 1 : 0
  return `M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${largeArc} 1 ${x2} ${y2} Z`
}

export const PPTX_SHAPE_PRESETS: ReadonlyArray<{ preset: PptxShapePreset; label: string }> = [
  { preset: "rect", label: officeMessagesEn.pptx.shapes.rect },
  { preset: "roundRect", label: officeMessagesEn.pptx.shapes.roundRect },
  { preset: "ellipse", label: officeMessagesEn.pptx.shapes.ellipse },
  { preset: "triangle", label: officeMessagesEn.pptx.shapes.triangle },
  { preset: "diamond", label: officeMessagesEn.pptx.shapes.diamond },
  { preset: "rightArrow", label: officeMessagesEn.pptx.shapes.rightArrow },
  { preset: "calloutRect", label: officeMessagesEn.pptx.shapes.calloutRect },
  { preset: "star5", label: officeMessagesEn.pptx.shapes.star5 },
  { preset: "line", label: officeMessagesEn.pptx.shapes.line },
]

export const PPTX_FONT_FAMILIES: readonly string[] = [
  "Calibri",
  "Arial",
  "Segoe UI",
  "Inter",
  "Georgia",
  "Times New Roman",
  "Consolas",
  "Microsoft YaHei",
  "PingFang SC",
]
