import type {
  OfdColor,
  OfdCtm,
  OfdCtmDecomposition,
  OfdPathCommand,
  OfdRectMm,
  OfdRectPx,
} from "./types"

export const MM_TO_PX_96 = 96 / 25.4
export const MM_TO_PT = 72 / 25.4
export const IDENTITY_CTM: OfdCtm = [1, 0, 0, 1, 0, 0]

export function mmToPx96(mm: number): number {
  return mm * MM_TO_PX_96
}

export function px96ToMm(px: number): number {
  return px / MM_TO_PX_96
}

export function mmToPt(mm: number): number {
  return mm * MM_TO_PT
}

export function rectMmToPx96(rect: OfdRectMm): OfdRectPx {
  return {
    x: mmToPx96(rect.x),
    y: mmToPx96(rect.y),
    width: mmToPx96(rect.width),
    height: mmToPx96(rect.height),
  }
}

export function parseNumberList(raw: string | undefined): number[] {
  if (!raw) return []
  const tokens = raw.trim().split(/[\s,]+/u).filter(Boolean)
  const nums: number[] = []
  for (const token of tokens) {
    const n = Number(token)
    if (Number.isFinite(n)) nums.push(n)
  }
  return nums
}

/**
 * Parse OFD DeltaX / DeltaY array supporting `g count value` repeat syntax.
 * Example: `g 3 5.0 4.2` -> `[5.0, 5.0, 5.0, 4.2]`.
 */
export function parseDeltaList(raw: string | undefined): number[] {
  if (!raw) return []
  const tokens = raw.trim().split(/[\s,]+/u).filter(Boolean)
  const out: number[] = []
  for (let i = 0; i < tokens.length; i += 1) {
    if (tokens[i] === "g" && i + 2 < tokens.length) {
      const count = Math.min(Math.max(0, Math.floor(Number(tokens[i + 1]))), 4096)
      const val = Number(tokens[i + 2])
      if (Number.isFinite(val)) {
        for (let k = 0; k < count; k += 1) {
          out.push(val)
        }
      }
      i += 2
      continue
    }
    const n = Number(tokens[i])
    if (Number.isFinite(n)) out.push(n)
  }
  return out
}

export function parseBoxMm(raw: string | undefined, fallback: OfdRectMm = { x: 0, y: 0, width: 210, height: 297 }): OfdRectMm {
  const nums = parseNumberList(raw)
  if (nums.length >= 4) {
    return {
      x: nums[0],
      y: nums[1],
      width: nums[2],
      height: nums[3],
    }
  }
  return { ...fallback }
}

export function parseCtm(raw: string | undefined): OfdCtm | undefined {
  const nums = parseNumberList(raw)
  if (nums.length < 6) return undefined
  return [nums[0], nums[1], nums[2], nums[3], nums[4], nums[5]]
}

/**
 * Multiply two affine matrices in standard 2D transform order:
 * `multiplyCtm(parent, child)` applies `child` first, then `parent`.
 * Matrix layout: [a, b, c, d, e, f] represents:
 *   | a c e |
 *   | b d f |
 *   | 0 0 1 |
 */
export function multiplyCtm(m1: OfdCtm, m2: OfdCtm): OfdCtm {
  const [a1, b1, c1, d1, e1, f1] = m1
  const [a2, b2, c2, d2, e2, f2] = m2
  return [
    a1 * a2 + c1 * b2,
    b1 * a2 + d1 * b2,
    a1 * c2 + c1 * d2,
    b1 * c2 + d1 * d2,
    a1 * e2 + c1 * f2 + e1,
    b1 * e2 + d1 * f2 + f1,
  ]
}

export function composeOptionalCtm(parent: OfdCtm | undefined, child: OfdCtm | undefined): OfdCtm | undefined {
  if (!parent && !child) return undefined
  if (!parent) return child
  if (!child) return parent
  return multiplyCtm(parent, child)
}

export function applyCtm(ctm: OfdCtm, x: number, y: number): { x: number; y: number } {
  const [a, b, c, d, e, f] = ctm
  return {
    x: a * x + c * y + e,
    y: b * x + d * y + f,
  }
}

export function decomposeCtm(ctm: OfdCtm): OfdCtmDecomposition {
  const [a, b, c, d, e, f] = ctm
  const scaleX = Math.hypot(a, b)
  const det = a * d - b * c
  const scaleY = scaleX > 1e-12 ? det / scaleX : Math.hypot(c, d)
  const rotationDeg = (Math.atan2(b, a) * 180) / Math.PI
  const skewXDeg = scaleX > 1e-12
    ? (Math.atan2(a * c + b * d, scaleX * scaleX) * 180) / Math.PI
    : 0
  return {
    translateX: e,
    translateY: f,
    scaleX,
    scaleY,
    rotationDeg,
    skewXDeg,
  }
}

export function ctmToCssMatrix(ctm: OfdCtm, scaleTranslatePx = 1): string {
  const [a, b, c, d, e, f] = ctm
  return `matrix(${a}, ${b}, ${c}, ${d}, ${e * scaleTranslatePx}, ${f * scaleTranslatePx})`
}

export function parseOfdColor(rawValue: string | undefined, alphaAttr?: string | undefined): OfdColor | undefined {
  const nums = parseNumberList(rawValue)
  if (nums.length === 0) return undefined

  let r = 0
  let g = 0
  let b = 0
  if (nums.length >= 3) {
    r = clampByte(nums[0])
    g = clampByte(nums[1])
    b = clampByte(nums[2])
  } else if (nums.length === 1) {
    const gray = clampByte(nums[0])
    r = gray
    g = gray
    b = gray
  }

  const alphaRaw = alphaAttr !== undefined ? Number(alphaAttr) : 255
  const aByte = Number.isFinite(alphaRaw) ? clampByte(alphaRaw) : 255
  const a = aByte / 255
  const css = aByte < 255 ? `rgba(${r}, ${g}, ${b}, ${round(a, 3)})` : `rgb(${r}, ${g}, ${b})`
  return { r, g, b, a, css }
}

function clampByte(n: number): number {
  return Math.max(0, Math.min(255, Math.round(n)))
}

function round(n: number, digits = 4): number {
  const factor = 10 ** digits
  return Math.round(n * factor) / factor
}

/**
 * Parse GB/T 33190-2016 PathObject `AbbreviatedData` commands:
 * `S` (Start/Move), `M` (Move), `L` (Line), `Q` (Quadratic),
 * `B` (Cubic Bezier), `A` (Elliptical Arc), `C` (Close).
 */
export function parseAbbreviatedData(raw: string): OfdPathCommand[] {
  const tokens = raw.trim().split(/[\s,]+/u).filter(Boolean)
  const commands: OfdPathCommand[] = []
  let i = 0

  const nextNum = (): number => {
    const n = Number(tokens[i])
    i += 1
    return Number.isFinite(n) ? n : 0
  }

  while (i < tokens.length) {
    const token = tokens[i]
    switch (token) {
      case "S":
      case "M": {
        i += 1
        if (i + 1 < tokens.length) {
          commands.push({ type: "M", x: nextNum(), y: nextNum() })
        }
        break
      }
      case "L": {
        i += 1
        if (i + 1 < tokens.length) {
          commands.push({ type: "L", x: nextNum(), y: nextNum() })
        }
        break
      }
      case "Q": {
        i += 1
        if (i + 3 < tokens.length) {
          commands.push({
            type: "Q",
            x1: nextNum(),
            y1: nextNum(),
            x: nextNum(),
            y: nextNum(),
          })
        }
        break
      }
      case "B": {
        i += 1
        if (i + 5 < tokens.length) {
          commands.push({
            type: "B",
            x1: nextNum(),
            y1: nextNum(),
            x2: nextNum(),
            y2: nextNum(),
            x: nextNum(),
            y: nextNum(),
          })
        }
        break
      }
      case "A": {
        i += 1
        if (i + 6 < tokens.length) {
          commands.push({
            type: "A",
            rx: nextNum(),
            ry: nextNum(),
            rotation: nextNum(),
            largeArcFlag: nextNum() ? 1 : 0,
            sweepFlag: nextNum() ? 1 : 0,
            x: nextNum(),
            y: nextNum(),
          })
        }
        break
      }
      case "C": {
        i += 1
        commands.push({ type: "C" })
        break
      }
      default: {
        // Skip unrecognized token safely to prevent infinite loop.
        i += 1
        break
      }
    }
  }

  return commands
}

export function commandsToSvgPath(commands: readonly OfdPathCommand[], scale = 1): string {
  const parts: string[] = []
  const s = (v: number) => round(v * scale, 3)
  for (const cmd of commands) {
    switch (cmd.type) {
      case "M":
        parts.push(`M ${s(cmd.x)} ${s(cmd.y)}`)
        break
      case "L":
        parts.push(`L ${s(cmd.x)} ${s(cmd.y)}`)
        break
      case "Q":
        parts.push(`Q ${s(cmd.x1)} ${s(cmd.y1)} ${s(cmd.x)} ${s(cmd.y)}`)
        break
      case "B":
        parts.push(`C ${s(cmd.x1)} ${s(cmd.y1)} ${s(cmd.x2)} ${s(cmd.y2)} ${s(cmd.x)} ${s(cmd.y)}`)
        break
      case "A":
        parts.push(
          `A ${s(cmd.rx)} ${s(cmd.ry)} ${round(cmd.rotation, 3)} ${cmd.largeArcFlag} ${cmd.sweepFlag} ${s(cmd.x)} ${s(cmd.y)}`,
        )
        break
      case "C":
        parts.push("Z")
        break
    }
  }
  return parts.join(" ")
}

export function rectsIntersect(a: OfdRectMm, b: OfdRectMm): boolean {
  return (
    a.x < b.x + b.width &&
    a.x + a.width > b.x &&
    a.y < b.y + b.height &&
    a.y + a.height > b.y
  )
}
