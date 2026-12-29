<script setup lang="ts">
import { OfficeIcon } from "@arcships/vue-ui"
import { studioActionsTarget } from "../studio-shell-state"
import "../demo-shell.css"

export type DemoStageAccent = "neutral" | "docx" | "xlsx" | "pptx" | "pdf" | "ofd"

withDefaults(
  defineProps<{
    title: string
    icon: string
    accent?: DemoStageAccent
    fileName?: string
    fileNameTestId?: string
    pageTestId?: string
    stageTestId?: string
    stageClass?: string
    stageRouteRegion?: string
    fullViewport?: boolean
    barLabel?: string
  }>(),
  {
    accent: "neutral",
    fileName: undefined,
    fileNameTestId: undefined,
    pageTestId: undefined,
    stageTestId: undefined,
    stageClass: undefined,
    stageRouteRegion: undefined,
    fullViewport: true,
    barLabel: undefined,
  },
)
</script>

<template>
  <div
    :class="['ds-page', `ds-page--${accent}`, { 'ds-page--full': fullViewport }]"
    :data-testid="pageTestId"
  >
    <template v-if="studioActionsTarget">
      <Teleport :to="studioActionsTarget">
        <slot name="actions" />
      </Teleport>
      <div class="ds-sr-only">
        <h1 class="ds-sr-only">{{ title }}</h1>
        <span
          v-if="fileName && fileNameTestId"
          class="ds-sr-only"
          :data-testid="fileNameTestId"
        >
          {{ fileName }}
        </span>
        <slot name="meta" />
      </div>
    </template>

    <header v-else class="ds-bar" :aria-label="barLabel || title">
      <div class="ds-bar__lead">
        <OfficeIcon
          :name="icon"
          :size="17"
          icon-style="layered"
          trigger="hover"
          class="ds-bar__icon"
        />
        <h1 class="ds-bar__title">{{ title }}</h1>
        <span
          v-if="fileName"
          class="ds-pill"
          :data-testid="fileNameTestId"
          :title="fileName"
        >
          {{ fileName }}
        </span>
        <slot name="meta" />
      </div>
      <div class="ds-bar__actions">
        <slot name="actions" />
      </div>
    </header>

    <div v-if="$slots.alert" class="ds-alert-slot">
      <slot name="alert" />
    </div>

    <div
      :class="['ds-stage', stageClass]"
      :data-testid="stageTestId"
      :data-route-region="stageRouteRegion"
    >
      <slot />
    </div>

    <div v-if="$slots.footer" class="ds-dev-foot">
      <slot name="footer" />
    </div>
  </div>
</template>
