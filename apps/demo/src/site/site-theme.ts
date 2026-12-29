import { computed, ref } from "vue"
import type { FormatAccent } from "./docs/types"

export type SiteTheme = "dark" | "light"
export type SiteLocale = "zh" | "en"

const THEME_STORAGE_KEY = "agentic-office-site-theme"
const LOCALE_STORAGE_KEY = "agentic-office-site-locale"

function readUrlThemeParam(): SiteTheme | null {
  if (typeof window === "undefined") return null
  const searchParams = new URLSearchParams(window.location.search)
  const hash = window.location.hash
  const hashQueryStart = hash.indexOf("?")
  const hashParams =
    hashQueryStart >= 0 ? new URLSearchParams(hash.slice(hashQueryStart + 1)) : null
  const value = hashParams?.get("theme") ?? searchParams.get("theme")
  if (value === "light" || value === "dark") return value
  return null
}

function readInitialSiteTheme(): SiteTheme {
  const fromUrl = readUrlThemeParam()
  if (fromUrl) return fromUrl
  if (typeof window !== "undefined") {
    try {
      const saved = window.localStorage.getItem(THEME_STORAGE_KEY)
      if (saved === "light" || saved === "dark") return saved
    } catch {
      // Ignore storage access errors in restricted contexts.
    }
  }
  return "dark"
}

function readUrlLocaleParam(): SiteLocale | null {
  if (typeof window === "undefined") return null
  const searchParams = new URLSearchParams(window.location.search)
  const hash = window.location.hash
  const hashQueryStart = hash.indexOf("?")
  const hashParams =
    hashQueryStart >= 0 ? new URLSearchParams(hash.slice(hashQueryStart + 1)) : null
  const raw = (
    hashParams?.get("lang") ??
    hashParams?.get("locale") ??
    searchParams.get("lang") ??
    searchParams.get("locale") ??
    ""
  )
    .trim()
    .toLowerCase()
  if (raw === "en" || raw.startsWith("en-")) return "en"
  if (raw === "zh" || raw.startsWith("zh-")) return "zh"
  return null
}

function readInitialLocale(): SiteLocale {
  const fromUrl = readUrlLocaleParam()
  if (fromUrl) return fromUrl
  if (typeof window !== "undefined") {
    try {
      const saved = window.localStorage.getItem(LOCALE_STORAGE_KEY)
      if (saved === "zh" || saved === "en") return saved
    } catch {
      // Ignore storage access errors.
    }
  }
  return "en"
}

const siteThemeRef = ref<SiteTheme>(readInitialSiteTheme())
const siteLocaleRef = ref<SiteLocale>(readInitialLocale())
const activePortalFlag = ref(false)

/** Returns true for official website portal routes that use the obsidian theme. */
export function isPortalRoute(path: string): boolean {
  return path === "/" || path === "/demos" || path === "/docs" || path.startsWith("/docs/")
}

/** Syncs `data-site-theme` on `<html>` strictly for portal routes. */
export function syncSiteTheme(portal: boolean): void {
  activePortalFlag.value = portal
  if (typeof document === "undefined") return
  if (portal) {
    const urlTheme = readUrlThemeParam()
    if (urlTheme) siteThemeRef.value = urlTheme
    const urlLocale = readUrlLocaleParam()
    if (urlLocale) siteLocaleRef.value = urlLocale
    document.documentElement.dataset.siteTheme = siteThemeRef.value
    document.documentElement.style.colorScheme = siteThemeRef.value
    document.documentElement.lang = siteLocaleRef.value === "zh" ? "zh-CN" : "en"
  } else {
    delete document.documentElement.dataset.siteTheme
  }
}

export function useSiteTheme() {
  const isDark = computed(() => siteThemeRef.value === "dark")

  function setTheme(next: SiteTheme): void {
    siteThemeRef.value = next
    if (typeof window !== "undefined") {
      try {
        window.localStorage.setItem(THEME_STORAGE_KEY, next)
      } catch {
        // Ignore storage errors.
      }
    }
    if (typeof document !== "undefined" && activePortalFlag.value) {
      document.documentElement.dataset.siteTheme = next
      document.documentElement.style.colorScheme = next
    }
  }

  function toggleTheme(): void {
    setTheme(siteThemeRef.value === "dark" ? "light" : "dark")
  }

  return {
    theme: siteThemeRef,
    isDark,
    setTheme,
    toggleTheme,
    syncSiteTheme,
  }
}

export function useSiteLocale() {
  const isZh = computed(() => siteLocaleRef.value === "zh")

  function setLocale(next: SiteLocale): void {
    siteLocaleRef.value = next
    if (typeof window !== "undefined") {
      try {
        window.localStorage.setItem(LOCALE_STORAGE_KEY, next)
      } catch {
        // Ignore storage errors.
      }
    }
    if (typeof document !== "undefined") {
      document.documentElement.lang = next === "zh" ? "zh-CN" : "en"
    }
  }

  function toggleLocale(): void {
    setLocale(siteLocaleRef.value === "zh" ? "en" : "zh")
  }

  function t(zh: string, en: string): string {
    return siteLocaleRef.value === "zh" ? zh : en
  }

  return {
    locale: siteLocaleRef,
    isZh,
    setLocale,
    toggleLocale,
    t,
  }
}

export function formatAccentColor(accent: FormatAccent): string {
  switch (accent) {
    case "docx":
      return "var(--fmt-docx)"
    case "xlsx":
      return "var(--fmt-xlsx)"
    case "pptx":
      return "var(--fmt-pptx)"
    case "pdf":
      return "var(--fmt-pdf)"
    case "ofd":
      return "var(--fmt-ofd)"
    default:
      return "currentColor"
  }
}
