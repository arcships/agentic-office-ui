/**
 * Exact tangent-smooth isometric rounded diamond geometry utilities.
 *
 * The extruded front side-wall skirt uses exact de Casteljau subdivision at u = 0.5
 * on the West and East quadratic corner Beziers so the vertical drop walls meet the
 * rounded corners with exact G1 continuity (vertical tangent, zero horn/kink).
 */

type Point = readonly [number, number]

function lerpPoint(a: Point, b: Point, k: number): Point {
  return [a[0] + (b[0] - a[0]) * k, a[1] + (b[1] - a[1]) * k]
}

/**
 * Horizontal half-width from the diamond center to the exact vertical tangent points
 * M_W and M_E on the rounded West/East corner quadratic Beziers at u = 0.5.
 */
export function isoTangentHalfWidth(rx: number, tFrac: number): number {
  return rx * (1 - tFrac / 2)
}

/**
 * Generates an exact tangent-smooth rounded isometric diamond SVG path.
 */
export function roundedIsoPath(
  cx: number,
  cy: number,
  rx: number,
  ry: number,
  tFrac = 0.2,
): string {
  const N: Point = [cx, cy - ry]
  const E: Point = [cx + rx, cy]
  const S: Point = [cx, cy + ry]
  const W: Point = [cx - rx, cy]
  const verts = [N, E, S, W] as const

  const pts: string[] = []
  for (let i = 0; i < 4; i++) {
    const prev = verts[(i + 3) % 4]!
    const curr = verts[i]!
    const next = verts[(i + 1) % 4]!
    const p1 = lerpPoint(curr, prev, tFrac)
    const p2 = lerpPoint(curr, next, tFrac)
    pts.push(i === 0 ? `M ${p1[0].toFixed(2)} ${p1[1].toFixed(2)}` : `L ${p1[0].toFixed(2)} ${p1[1].toFixed(2)}`)
    pts.push(`Q ${curr[0].toFixed(2)} ${curr[1].toFixed(2)} ${p2[0].toFixed(2)} ${p2[1].toFixed(2)}`)
  }
  pts.push("Z")
  return pts.join(" ")
}

/**
 * Generates the exact G1-continuous front extruded side-wall skirt for a rounded
 * isometric diamond using de Casteljau subdivision at u = 0.5 on the W and E corners.
 * Because cwX === mwX and ceX === meX, both vertical edges drop straight down with zero horn.
 */
export function roundedIsoWallPath(
  cx: number,
  cy: number,
  rx: number,
  ry: number,
  depth: number,
  tFrac = 0.2,
): string {
  const halfTangent = isoTangentHalfWidth(rx, tFrac)

  const mwX = cx - halfTangent
  const mwY = cy
  const cwX = mwX
  const cwY = cy + (ry * tFrac) / 2
  const wbX = cx - rx * (1 - tFrac)
  const wbY = cy + ry * tFrac

  const sLeftX = cx - rx * tFrac
  const sLeftY = cy + ry * (1 - tFrac)
  const sx = cx
  const sy = cy + ry
  const sRightX = cx + rx * tFrac
  const sRightY = cy + ry * (1 - tFrac)

  const ebX = cx + rx * (1 - tFrac)
  const ebY = cy + ry * tFrac
  const ceX = cx + halfTangent
  const ceY = cy + (ry * tFrac) / 2
  const meX = ceX
  const meY = cy

  return [
    `M ${mwX.toFixed(2)} ${mwY.toFixed(2)}`,
    `Q ${cwX.toFixed(2)} ${cwY.toFixed(2)} ${wbX.toFixed(2)} ${wbY.toFixed(2)}`,
    `L ${sLeftX.toFixed(2)} ${sLeftY.toFixed(2)}`,
    `Q ${sx.toFixed(2)} ${sy.toFixed(2)} ${sRightX.toFixed(2)} ${sRightY.toFixed(2)}`,
    `L ${ebX.toFixed(2)} ${ebY.toFixed(2)}`,
    `Q ${ceX.toFixed(2)} ${ceY.toFixed(2)} ${meX.toFixed(2)} ${meY.toFixed(2)}`,
    `L ${meX.toFixed(2)} ${(meY + depth).toFixed(2)}`,
    `Q ${ceX.toFixed(2)} ${(ceY + depth).toFixed(2)} ${ebX.toFixed(2)} ${(ebY + depth).toFixed(2)}`,
    `L ${sRightX.toFixed(2)} ${(sRightY + depth).toFixed(2)}`,
    `Q ${sx.toFixed(2)} ${(sy + depth).toFixed(2)} ${sLeftX.toFixed(2)} ${(sLeftY + depth).toFixed(2)}`,
    `L ${wbX.toFixed(2)} ${(wbY + depth).toFixed(2)}`,
    `Q ${cwX.toFixed(2)} ${(cwY + depth).toFixed(2)} ${mwX.toFixed(2)} ${(mwY + depth).toFixed(2)}`,
    "Z",
  ].join(" ")
}
