export const BARE_BLOCK_ROUTES = new Set<string>([
  "/csv-viewer",
  "/file-system",
  "/schema-builder",
])

type RouteQuery = Record<string, unknown>

/**
 * The block demo routes render without demo host chrome by default.
 * `?demo=1` restores the legacy docs/demo page; `?bare=1` is a no-op
 * compatibility alias for the default.
 */
export function isBareBlockRoute(path: string, query: RouteQuery = {}): boolean {
  return BARE_BLOCK_ROUTES.has(path) && query.demo !== "1"
}
