<script setup lang="ts">
withDefaults(
  defineProps<{
    size?: number
    mono?: boolean
    ariaLabel?: string
  }>(),
  {
    size: 24,
    mono: false,
    ariaLabel: undefined,
  },
)

const FACETS = [
  {
    id: "docx",
    d: "M 33.68 23.18 L 36.77 7.30 L 37.92 7.84 L 38.58 8.20 L 49.32 14.40 L 50.57 15.20 L 51.69 16.07 L 52.20 16.54 L 53.12 17.53 L 53.91 18.59 L 54.57 19.73 L 55.10 20.95 L 55.49 22.24 L 55.75 23.61 L 55.89 25.05 L 55.90 26.62 L 42.69 28.23 L 40.77 27.92 L 39.57 27.59 L 38.43 27.15 L 37.37 26.61 L 36.38 25.97 L 35.47 25.23 L 34.63 24.38 Z",
  },
  {
    id: "xlsx",
    d: "M 40.91 30.87 L 55.90 29.04 L 55.90 38.20 L 55.84 39.68 L 55.64 41.09 L 55.49 41.76 L 55.10 43.05 L 54.57 44.27 L 53.91 45.41 L 53.12 46.47 L 52.20 47.46 L 51.15 48.37 L 49.96 49.21 L 49.32 49.60 L 44.25 52.53 L 38.89 41.00 L 38.59 39.09 L 38.54 37.83 L 38.60 36.62 L 38.79 35.44 L 39.09 34.30 L 39.51 33.20 L 40.05 32.14 Z",
  },
  {
    id: "pptx",
    d: "M 35.83 40.12 L 42.16 53.73 L 37.92 56.16 L 37.27 56.48 L 35.95 57.02 L 34.63 57.40 L 33.32 57.62 L 32.00 57.70 L 30.68 57.62 L 29.37 57.40 L 28.05 57.02 L 26.73 56.48 L 26.08 56.16 L 15.92 50.31 L 25.57 41.33 L 27.30 40.46 L 28.47 40.02 L 29.65 39.70 L 30.82 39.52 L 32.00 39.45 L 33.18 39.52 L 34.35 39.70 Z",
  },
  {
    id: "pdf",
    d: "M 25.46 38.15 L 13.77 49.03 L 12.85 48.37 L 11.80 47.46 L 10.88 46.47 L 10.09 45.41 L 9.43 44.27 L 8.90 43.05 L 8.51 41.76 L 8.36 41.09 L 8.16 39.68 L 8.10 38.20 L 8.10 25.80 L 8.11 25.05 L 8.25 23.61 L 8.36 22.91 L 8.63 21.82 L 21.14 28.77 L 22.50 30.14 L 23.28 31.12 L 23.95 32.14 L 24.49 33.20 L 24.91 34.30 L 25.21 35.44 L 25.40 36.62 Z",
  },
  {
    id: "ofd",
    d: "M 24.13 27.68 L 9.52 19.57 L 10.09 18.59 L 10.47 18.05 L 11.32 17.02 L 12.31 16.07 L 13.43 15.20 L 14.68 14.40 L 26.08 7.84 L 27.39 7.23 L 28.05 6.98 L 29.37 6.60 L 30.03 6.47 L 30.68 6.38 L 32.00 6.30 L 33.32 6.38 L 34.47 6.57 L 31.72 20.67 L 30.83 22.40 L 30.14 23.44 L 29.37 24.38 L 28.53 25.23 L 27.62 25.97 L 26.63 26.61 L 25.57 27.15 Z",
  },
] as const
</script>

<template>
  <svg
    viewBox="0 0 64 64"
    :width="size"
    :height="size"
    fill="none"
    xmlns="http://www.w3.org/2000/svg"
    :class="['brand-logo-mark', { 'brand-logo-mark--mono': mono }]"
    :role="ariaLabel ? 'img' : undefined"
    :aria-label="ariaLabel"
    :aria-hidden="ariaLabel ? undefined : 'true'"
  >
    <path
      v-for="facet in FACETS"
      :key="facet.id"
      :d="facet.d"
      :class="`hp-${facet.id}`"
    />
  </svg>
</template>

<style>
.brand-logo-mark {
  --blm-docx: #2b74f5;
  --blm-xlsx: #18b87e;
  --blm-pptx: #f97824;
  --blm-pdf: #ee4252;
  --blm-ofd: #d43c8a;
}

:root[data-site-theme="dark"] .brand-logo-mark,
:root[data-theme="dark"] .brand-logo-mark {
  --blm-docx: #4f93ff;
  --blm-xlsx: #32d49a;
  --blm-pptx: #ff964a;
  --blm-pdf: #ff6270;
  --blm-ofd: #ee60a9;
}
</style>

<style scoped>
.brand-logo-mark {
  display: block;
  flex-shrink: 0;
}

.hp-docx {
  fill: var(--blm-docx);
}
.hp-xlsx {
  fill: var(--blm-xlsx);
}
.hp-pptx {
  fill: var(--blm-pptx);
}
.hp-pdf {
  fill: var(--blm-pdf);
}
.hp-ofd {
  fill: var(--blm-ofd);
}

.brand-logo-mark--mono path {
  fill: currentColor !important;
}
</style>
