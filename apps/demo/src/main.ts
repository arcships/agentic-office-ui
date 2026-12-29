import { createApp } from "vue"
import { createRouter, createWebHashHistory } from "vue-router"
import App from "./App.vue"
import { applyDemoTheme } from "./lib/demo-visual-settings"
import { isPortalRoute, syncSiteTheme } from "./site/site-theme"
import "./site/site-tokens.css"
import "@fontsource-variable/geist"

// Apply `?theme=dark` before the app mounts so the first paint matches the
// captured state and no light flash can leak into a screenshot.
applyDemoTheme()

const cssCache = new Map<string, Promise<unknown>>()
function loadOnce(key: string, loader: () => Promise<unknown>): Promise<unknown> {
  const existing = cssCache.get(key)
  if (existing) return existing
  const promise = loader().catch((error) => {
    cssCache.delete(key)
    throw error
  })
  cssCache.set(key, promise)
  return promise
}

const loadVueUiCss = () =>
  loadOnce("vue-ui", () =>
    Promise.all([import("@arcships/vue-ui/theme.css"), import("@arcships/vue-ui/style.css")]),
  )
const loadOfficeFontsCss = () => loadOnce("office-fonts", () => import("./office-fonts.css"))
const loadDocxCss = () =>
  loadOnce("docx", () =>
    Promise.all([loadVueUiCss(), loadOfficeFontsCss(), import("@arcships/vue-docx/style.css")]),
  )
const loadXlsxCss = () =>
  loadOnce("xlsx", () => Promise.all([loadVueUiCss(), import("@arcships/vue-xlsx/style.css")]))
const loadPptxCss = () =>
  loadOnce("pptx", () =>
    Promise.all([loadVueUiCss(), loadOfficeFontsCss(), import("@arcships/vue-pptx/style.css")]),
  )
const loadPdfCss = () =>
  loadOnce("pdf", () => Promise.all([loadVueUiCss(), import("@arcships/vue-pdf/style.css")]))
const loadDocxAndXlsxCss = () =>
  loadOnce("docx-xlsx", () => Promise.all([loadDocxCss(), loadXlsxCss()]))
const loadAllFormatCss = () =>
  loadOnce("all", () => Promise.all([loadDocxCss(), loadXlsxCss(), loadPptxCss(), loadPdfCss()]))

const withCss = (loader: () => Promise<unknown>) => async () => {
  await loader()
}

const router = createRouter({
  history: createWebHashHistory(),
  scrollBehavior(to, _from, savedPosition) {
    if (savedPosition) return savedPosition
    if (to.hash && !to.hash.startsWith("#/")) {
      return { el: to.hash, top: 88 }
    }
    return { top: 0 }
  },
  routes: [
    { path: "/", component: () => import("./pages/HomePage.vue") },
    { path: "/demos", component: () => import("./pages/DemosDirectoryPage.vue") },
    { path: "/docs", redirect: "/docs/getting-started" },
    { path: "/docs/:slug", component: () => import("./pages/DocsPage.vue") },
    { path: "/ui-refine-compare", beforeEnter: withCss(loadAllFormatCss), component: () => import("./pages/UiRefineComparePage.vue") },
    { path: "/docx-surface", beforeEnter: withCss(loadDocxCss), component: () => import("./pages/DocxSurfacePage.vue") },
    { path: "/docx-viewer", beforeEnter: withCss(loadDocxCss), component: () => import("./pages/DocxViewerPage.vue") },
    { path: "/docx-editor", beforeEnter: withCss(loadDocxCss), component: () => import("./pages/DocxEditorPage.vue") },
    { path: "/docx-parity", beforeEnter: withCss(loadDocxCss), component: () => import("./pages/DocxParityPage.vue") },
    { path: "/xlsx-surface", beforeEnter: withCss(loadXlsxCss), component: () => import("./pages/XlsxSurfacePage.vue") },
    { path: "/xlsx-viewer", beforeEnter: withCss(loadXlsxCss), component: () => import("./pages/XlsxViewerPage.vue") },
    { path: "/xlsx-editor", beforeEnter: withCss(loadXlsxCss), component: () => import("./pages/XlsxEditorPage.vue") },
    { path: "/csv-viewer", beforeEnter: withCss(loadVueUiCss), component: () => import("./pages/CsvViewerPage.vue") },
    { path: "/pptx-surface", beforeEnter: withCss(loadPptxCss), component: () => import("./pages/PptxSurfacePage.vue") },
    { path: "/pptx-viewer", beforeEnter: withCss(loadPptxCss), component: () => import("./pages/PptxViewerPage.vue") },
    { path: "/pptx-editor", beforeEnter: withCss(loadPptxCss), component: () => import("./pages/PptxEditorPage.vue") },
    { path: "/pptx-headless", beforeEnter: withCss(loadPptxCss), component: () => import("./pages/PptxHeadlessPage.vue") },
    { path: "/pdf-surface", beforeEnter: withCss(loadPdfCss), component: () => import("./pages/PdfSurfacePage.vue") },
    { path: "/pdf-viewer", beforeEnter: withCss(loadPdfCss), component: () => import("./pages/PdfViewerPage.vue") },
    { path: "/pdf-editor", beforeEnter: withCss(loadPdfCss), component: () => import("./pages/PdfEditorPage.vue") },
    { path: "/ofd-viewer", beforeEnter: withCss(loadVueUiCss), component: () => import("./pages/OfdViewerPage.vue") },
    { path: "/ofd-editor", beforeEnter: withCss(loadVueUiCss), component: () => import("./pages/OfdEditorPage.vue") },
    { path: "/agent-workspace", beforeEnter: withCss(loadAllFormatCss), component: () => import("./pages/AgentWorkspacePage.vue") },
    { path: "/components", beforeEnter: withCss(loadVueUiCss), component: () => import("./pages/ComponentsPage.vue") },
    { path: "/file-components", beforeEnter: withCss(loadVueUiCss), component: () => import("./pages/FileComponentsPage.vue") },
    { path: "/file-system", beforeEnter: withCss(loadAllFormatCss), component: () => import("./pages/FileSystemPage.vue") },
    { path: "/schema-builder", beforeEnter: withCss(loadVueUiCss), component: () => import("./pages/SchemaBuilderPage.vue") },
    { path: "/primitives", beforeEnter: withCss(loadVueUiCss), component: () => import("./pages/PrimitivesPage.vue") },
    { path: "/chrome", beforeEnter: withCss(loadXlsxCss), component: () => import("./pages/ChromePage.vue") },
    { path: "/runtime-isolation", beforeEnter: withCss(loadDocxCss), component: () => import("./pages/RuntimeIsolationPage.vue") },
    { path: "/runtime-limits", beforeEnter: withCss(loadDocxAndXlsxCss), component: () => import("./pages/RuntimeLimitsPage.vue") },
    { path: "/runtime-worker", beforeEnter: withCss(loadDocxAndXlsxCss), component: () => import("./pages/RuntimeWorkerPage.vue") },
  ],
})

router.afterEach((to) => {
  applyDemoTheme()
  syncSiteTheme(isPortalRoute(to.path))
})

const app = createApp(App)
app.use(router)
app.mount("#app")
