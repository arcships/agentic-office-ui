<script setup lang="ts">
import { computed, ref, watch } from "vue"
import { useRoute } from "vue-router"
import { isBareBlockRoute } from "./lib/host-layout"

const route = useRoute()
const bare = computed(() => isBareBlockRoute(route.path, route.query))
const navOpen = ref(false)

const navLinks = [
  { to: "/", label: "Home" },
  { to: "/agent-workspace", label: "Agent Workspace" },
  { to: "/docx-surface", label: "DOCX Surface" },
  { to: "/docx-viewer", label: "DOCX Viewer" },
  { to: "/docx-editor", label: "DOCX Editor" },
  { to: "/docx-parity", label: "DOCX Parity" },
  { to: "/xlsx-surface", label: "XLSX Surface" },
  { to: "/xlsx-viewer", label: "XLSX Viewer" },
  { to: "/xlsx-editor", label: "XLSX Editor" },
  { to: "/csv-viewer", label: "CSV Viewer" },
  { to: "/pptx-surface", label: "PPTX Surface" },
  { to: "/pptx-viewer", label: "PPTX Viewer" },
  { to: "/pptx-editor", label: "PPTX Editor" },
  { to: "/pptx-headless", label: "PPTX 最小组合" },
  { to: "/pdf-surface", label: "PDF Surface" },
  { to: "/pdf-viewer", label: "PDF Viewer" },
  { to: "/pdf-editor", label: "PDF Editor" },
  { to: "/ofd-viewer", label: "OFD Viewer" },
  { to: "/ofd-editor", label: "OFD Editor" },
  { to: "/components", label: "Components" },
  { to: "/file-components", label: "File components" },
  { to: "/file-system", label: "File system" },
  { to: "/schema-builder", label: "Schema builder" },
  { to: "/primitives", label: "Primitives" },
  { to: "/chrome", label: "Chrome" },
  { to: "/runtime-limits", label: "Runtime limits" },
  { to: "/runtime-worker", label: "Worker lifecycle" },
  { to: "/runtime-isolation", label: "Runtime isolation" },
]

watch(() => route.fullPath, () => {
  navOpen.value = false
})
</script>

<template>
  <div :class="['app', { 'app--bare': bare }]">
    <nav v-if="!bare" class="nav" aria-label="Demo navigation">
      <div class="nav-bar">
        <router-link to="/" class="nav-title">Agentic Office UI</router-link>
        <button
          type="button"
          class="nav-toggle"
          :aria-expanded="navOpen"
          aria-controls="demo-nav-links"
          @click="navOpen = !navOpen"
        >
          {{ navOpen ? "Close" : "Menu" }}
        </button>
      </div>
      <div id="demo-nav-links" :class="['nav-links', { 'nav-links--open': navOpen }]">
        <router-link v-for="item in navLinks" :key="item.to" :to="item.to">{{ item.label }}</router-link>
      </div>
    </nav>
    <main :class="['main', { 'main--bare': bare }]">
      <router-view />
    </main>
  </div>
</template>

<style>
/* Ensure WCAG AA >= 4.5:1 contrast for muted labels on muted surfaces across demo pages. */
:root {
  --muted-foreground: oklch(0.45 0 0);
}
:root[data-theme="dark"] {
  --muted-foreground: oklch(0.78 0 0);
}
</style>

<style scoped>
.app { min-height: 100vh; display: flex; flex-direction: column; width: 100%; min-width: 0; overflow-x: hidden; background: var(--background); color: var(--foreground); }
.nav {
  display: flex; align-items: center; gap: 12px 20px; flex-wrap: wrap;
  padding: 10px 24px; border-bottom: 1px solid var(--border);
  background: color-mix(in oklch, var(--background) 90%, var(--muted)); min-width: 0;
  position: sticky; top: 0; z-index: 20; backdrop-filter: blur(8px);
}
.nav-bar { display: flex; align-items: center; justify-content: space-between; gap: 12px; flex: 0 0 auto; }
.nav-title { font-size: 15px; font-weight: 650; flex: 0 0 auto; letter-spacing: -0.01em; color: var(--foreground); text-decoration: none; white-space: nowrap; }
.nav-toggle {
  display: none; align-items: center; justify-content: center;
  min-height: 36px; padding: 4px 12px; border: 1px solid var(--border);
  border-radius: var(--radius-md); background: var(--background); color: var(--foreground);
  font-size: 13px; font-weight: 500; cursor: pointer;
}
.nav-links { display: flex; gap: 4px; flex-wrap: wrap; min-width: 0; }
.nav-links a {
  color: var(--muted-foreground); text-decoration: none; font-size: 13px; white-space: nowrap;
  border-radius: var(--radius-md); padding: 6px 9px; line-height: 1.25;
}
.nav-links a:hover { color: var(--foreground); background: var(--accent); }
.nav-links a.router-link-active { color: var(--foreground); background: var(--secondary); font-weight: 600; }
.main { flex: 1; display: flex; flex-direction: column; min-width: 0; overflow-x: hidden; }
.app--bare { min-height: 100dvh; height: 100dvh; overflow: hidden; }
.main--bare { flex: 1 1 auto; min-height: 0; overflow: hidden; }
@media (max-width: 640px) {
  .nav { gap: 0; padding: 6px 12px; flex-direction: column; align-items: stretch; }
  .nav-bar { width: 100%; min-height: 36px; }
  .nav-toggle { display: inline-flex; min-height: 34px; }
  .nav-links {
    display: none; max-height: 55dvh; overflow-y: auto;
    padding: 8px 0 4px; margin-top: 6px; border-top: 1px solid var(--border);
    gap: 4px;
  }
  .nav-links--open { display: flex; flex-wrap: wrap; }
  .nav-links a { font-size: 13px; padding: 8px 10px; min-height: 36px; display: inline-flex; align-items: center; }
}
</style>
