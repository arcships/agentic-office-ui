<script setup lang="ts">
import { computed, defineAsyncComponent, onBeforeUnmount, onMounted, ref, watch } from "vue"
import { useRoute } from "vue-router"
import { isBareBlockRoute } from "./lib/host-layout"
import SiteNavbar from "./site/SiteNavbar.vue"
import { isPortalRoute, syncSiteTheme } from "./site/site-theme"

const SiteSearchModal = defineAsyncComponent(() => import("./site/SiteSearchModal.vue"))

const route = useRoute()
const bare = computed(() => isBareBlockRoute(route.path, route.query))
const portal = computed(() => isPortalRoute(route.path))
const searchOpen = ref(false)
const searchActivated = ref(false)

function openSearch() {
  searchActivated.value = true
  searchOpen.value = true
}

function closeSearch() {
  searchOpen.value = false
}

function handleGlobalKeydown(event: KeyboardEvent) {
  if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "k") {
    event.preventDefault()
    if (!searchOpen.value) {
      searchActivated.value = true
    }
    searchOpen.value = !searchOpen.value
  }
}

watch(
  () => route.path,
  (path) => {
    syncSiteTheme(isPortalRoute(path))
  },
  { immediate: true },
)

onMounted(() => {
  window.addEventListener("keydown", handleGlobalKeydown)
})

onBeforeUnmount(() => {
  window.removeEventListener("keydown", handleGlobalKeydown)
})
</script>

<template>
  <div :class="['app', { 'app--bare': bare, 'app--portal': portal }]">
    <SiteNavbar v-if="!bare" @open-search="openSearch" />
    <main :class="['main', { 'main--bare': bare }]">
      <router-view />
    </main>
    <SiteSearchModal v-if="searchActivated" :open="searchOpen" @close="closeSearch" />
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
.app {
  min-height: 100vh;
  display: flex;
  flex-direction: column;
  width: 100%;
  min-width: 0;
  overflow-x: hidden;
  background: var(--background);
  color: var(--foreground);
}
.app--portal {
  background: var(--site-bg);
  color: var(--site-text);
}
.main {
  flex: 1;
  display: flex;
  flex-direction: column;
  min-width: 0;
  overflow-x: hidden;
}
.app--bare {
  min-height: 100dvh;
  height: 100dvh;
  overflow: hidden;
}
.main--bare {
  flex: 1 1 auto;
  min-height: 0;
  overflow: hidden;
}
</style>
