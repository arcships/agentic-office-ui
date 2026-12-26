/**
 * Portal target for token-scoped overlays.
 *
 * `--office-*` tokens live under `[data-office-theme]`. Reka UI portals default
 * to `document.body`, which sits outside that subtree, so a portalled dialog
 * would lose every colour, radius and control metric. `OfficeThemeProvider`
 * renders an inert `display: contents` host inside its themed subtree and
 * provides it here; primitives pass it to their `<XPortal :to="...">`.
 *
 * Without a provider the target is `null` and Teleport keeps its default
 * `body` behaviour (correct when the host itself carries `data-office-theme`).
 */

import {
  computed,
  getCurrentInstance,
  inject,
  onMounted,
  provide,
  ref,
  type ComputedRef,
  type InjectionKey,
  type Ref,
} from "vue"

export const OFFICE_PORTAL_TARGET_INJECTION_KEY: InjectionKey<
  Ref<HTMLElement | null>
> = Symbol.for("@arcships/vue-ui.portal-target") as InjectionKey<
  Ref<HTMLElement | null>
>

/** Provide the portal host owned by an `OfficeThemeProvider`. */
export function provideOfficePortalTarget(
  target: Ref<HTMLElement | null>,
): void {
  provide(OFFICE_PORTAL_TARGET_INJECTION_KEY, target)
}

/** Resolve the nearest themed portal host, or `null` for the default body. */
export function useOfficePortalTarget(): Ref<HTMLElement | null> | null {
  return inject(OFFICE_PORTAL_TARGET_INJECTION_KEY, null)
}

export interface NearestOfficeThemeScope {
  theme: string | null
  density: string | null
}

/** Walk up from `element` to find the nearest `[data-office-theme]` scope. */
export function resolveNearestOfficeTheme(
  element?: Node | null,
): NearestOfficeThemeScope {
  if (typeof Element === "undefined" || !element) {
    return { theme: null, density: null }
  }
  const el =
    element instanceof Element ? element : element.parentElement
  const scoped = el?.closest?.("[data-office-theme]") ?? null
  if (!scoped) return { theme: null, density: null }
  return {
    theme: scoped.getAttribute("data-office-theme"),
    density: scoped.getAttribute("data-office-density"),
  }
}

/**
 * Resolve fallback `data-office-theme` / `data-office-density` attributes for
 * body-portalled overlays rendered outside `OfficeThemeProvider`.
 *
 * Inside an `OfficeThemeProvider`, overlays teleport into the themed subtree
 * and inherit tokens automatically, so both computed refs return `undefined`.
 * Outside a provider, overlays default to `"light"` and mirror the nearest
 * ancestor `[data-office-theme]` / `[data-office-density]` when one exists.
 */
export function useOfficePortalTheme(): {
  portalTheme: ComputedRef<string | undefined>
  portalDensity: ComputedRef<string | undefined>
  refreshPortalTheme: (anchor?: Node | null) => void
} {
  const portalTarget = useOfficePortalTarget()
  const instance = getCurrentInstance()
  const detectedTheme = ref<string | null>(null)
  const detectedDensity = ref<string | null>(null)

  function refreshPortalTheme(anchor?: Node | null): void {
    if (portalTarget?.value) return
    const fallbackNode =
      anchor
      ?? (instance?.proxy?.$el as Node | null | undefined)
      ?? null
    const scope = resolveNearestOfficeTheme(fallbackNode)
    detectedTheme.value = scope.theme
    detectedDensity.value = scope.density
  }

  onMounted(() => {
    refreshPortalTheme()
  })

  const portalTheme = computed<string | undefined>(() => {
    if (portalTarget?.value) return undefined
    return detectedTheme.value ?? "light"
  })

  const portalDensity = computed<string | undefined>(() => {
    if (portalTarget?.value) return undefined
    return detectedDensity.value ?? undefined
  })

  return { portalTheme, portalDensity, refreshPortalTheme }
}
