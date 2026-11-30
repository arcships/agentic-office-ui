<template>
  <!--
    Zoom cluster shared by the viewer app bar and the editor's sheet row.
    Upstream `xlsx-toolbar.tsx` renders it as `[Zoom out] [84px trigger] [Zoom in]`
    right after the sheet controls; the markup and classes stay here so the
    viewer row and the editor row cannot drift apart.
  -->
  <div
    class="xlsx-toolbar__zoom"
    role="group"
    :aria-label="m.xlsx.toolbar.zoomGroup"
  >
    <OfficeIconButton
      class="xlsx-toolbar__icon-button"
      :label="m.common.zoom.out"
      size="icon-sm"
      data-testid="xlsx-zoom-out"
      :disabled="!controller.canZoomOut"
      @click="controller.zoomOut()"
    >
      <HugeIcon :icon="CircleMinusIcon" class="xlsx-toolbar__icon" />
    </OfficeIconButton>
    <!--
      The resting SelectTrigger is painted here and a real <select> covers it:
      the upstream row shows the closed trigger, while the keyboard/native
      listbox behaviour stays with the platform control.
    -->
    <span class="xlsx-toolbar__zoom-select-wrap">
      <button
        type="button"
        class="xlsx-toolbar__zoom-trigger"
        tabindex="-1"
        aria-hidden="true"
      >
        <span class="xlsx-toolbar__zoom-value">{{ zoomPercent }}%</span>
        <OfficeIcon name="chevron-down" class="xlsx-toolbar__zoom-icon" />
      </button>
      <select
        class="office-ui xlsx-toolbar__zoom-native xlsx-toolbar__zoom-select"
        :aria-label="m.common.zoom.level"
        :value="zoomPercent"
        data-testid="xlsx-zoom-select"
        @change="onZoomChange"
      >
        <option v-for="z in zoomPresets" :key="z" :value="z">{{ z }}%</option>
      </select>
    </span>
    <OfficeIconButton
      class="xlsx-toolbar__icon-button"
      :label="m.common.zoom.in"
      size="icon-sm"
      data-testid="xlsx-zoom-in"
      :disabled="!controller.canZoomIn"
      @click="controller.zoomIn()"
    >
      <HugeIcon :icon="CirclePlusIcon" class="xlsx-toolbar__icon" />
    </OfficeIconButton>
  </div>
</template>

<script setup lang="ts">
import { computed } from "vue";
import type { XlsxViewerController } from "@arcships/xlsx-core";
import { CircleMinusIcon, CirclePlusIcon } from "@hugeicons/core-free-icons";
import { HugeIcon, OfficeIcon, OfficeIconButton } from "@arcships/vue-ui";
import { useXlsxMessages } from "../i18n";

const props = withDefaults(defineProps<{
  controller: XlsxViewerController;
  /** Upstream viewer options (10–400%) or editor options (50–400%). */
  preset?: "viewer" | "editor";
}>(), {
  preset: "viewer",
});

/** Upstream `ZOOM_OPTIONS` in `xlsx-viewer.tsx` and `xlsx-editor.tsx`. */
const VIEWER_ZOOM_PRESETS = [10, 25, 50, 75, 100, 125, 150, 175, 200, 400];
const EDITOR_ZOOM_PRESETS = [50, 75, 100, 125, 150, 200, 400];
const zoomPresets = computed(() => props.preset === "editor" ? EDITOR_ZOOM_PRESETS : VIEWER_ZOOM_PRESETS);
const m = useXlsxMessages();
const zoomPercent = computed(() => Math.round(props.controller.zoomScale));

function onZoomChange(event: Event): void {
  const value = Number((event.target as HTMLSelectElement).value);
  if (Number.isFinite(value)) props.controller.setZoomScale(value);
}
</script>

<style scoped>
.xlsx-toolbar__icon {
  display: block;
  flex-shrink: 0;
  opacity: 0.8;
}

.xlsx-toolbar__zoom {
  display: flex;
  flex: none;
  flex-wrap: nowrap;
  align-items: center;
  gap: var(--office-ui-space-1, 0.25rem);
}

/* Upstream `SelectTrigger size="sm" className="w-[84px] min-w-[84px]"`. */
.xlsx-toolbar__zoom-select-wrap {
  position: relative;
  display: inline-flex;
  flex: none;
  inline-size: 84px;
  min-inline-size: 84px;
  block-size: 28px;
}

.xlsx-toolbar__zoom-trigger {
  position: relative;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 6px;
  inline-size: 100%;
  block-size: 100%;
  margin: 0;
  padding: 0 9px;
  border: 1px solid var(--office-input);
  border-radius: var(--office-radius-lg);
  background: light-dark(
    var(--office-background),
    color-mix(in oklab, var(--office-input) 32%, transparent)
  );
  /* Upstream is `not-dark:bg-clip-padding`: in light the translucent border
   * paints over the row, in dark over the trigger's own fill. */
  background-clip: padding-box;
  color: var(--office-foreground);
  font: inherit;
  font-size: var(--office-text-sm);
  line-height: var(--office-leading-sm);
  text-align: start;
  box-shadow:
    0 0 0 0 transparent,
    0 0 0 0 transparent,
    0 0 0 0 transparent,
    0 0 0 0 transparent,
    color-mix(in oklab, black 5%, transparent) 0 1px 2px 0;
  cursor: pointer;
}

.xlsx-toolbar__zoom-trigger::before {
  content: "";
  position: absolute;
  inset: 0;
  border-radius: calc(var(--office-radius-lg) - 1px);
  box-shadow: 0 1px 0 0 color-mix(in srgb, black 4%, transparent);
  pointer-events: none;
}

/* Upstream swaps the light 1px bottom inset for a 1px top inset in dark. */
[data-office-theme="dark"] .xlsx-toolbar__zoom-trigger {
  background-clip: border-box;
}

[data-office-theme="dark"] .xlsx-toolbar__zoom-trigger::before {
  /* `oklab` keeps the same rounding as the reference's
   * `--alpha(var(--color-white) / 6%)` inset line; `srgb` lands 1/255 lower. */
  box-shadow: 0 -1px 0 0 color-mix(in oklab, white 6%, transparent);
}

.xlsx-toolbar__zoom-value {
  flex: 1 1 0%;
  min-inline-size: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.xlsx-toolbar__zoom-icon {
  flex: none;
  margin-inline-end: -4px;
  opacity: 0.8;
}

/* Below the `sm` breakpoint the upstream trigger is `min-h-8 text-base` with the
 * `size-4.5` chevron, and only shrinks to `sm:min-h-7 text-sm size-4` at >=640px. */
@media (max-width: 639.98px) {
  .xlsx-toolbar__zoom-select-wrap {
    block-size: 2rem;
  }

  .xlsx-toolbar__zoom-trigger {
    font-size: var(--office-text-base);
    line-height: var(--office-leading-base);
  }

  .xlsx-toolbar__zoom-icon {
    inline-size: 1.125rem;
    block-size: 1.125rem;
  }
}

/* The native listbox covers the painted trigger so the platform control keeps
 * its keyboard behaviour without changing the captured row. */
.xlsx-toolbar__zoom-native {
  position: absolute;
  inset: 0;
  inline-size: 100%;
  block-size: 100%;
  margin: 0;
  padding: 0;
  border: 0;
  background: transparent;
  color: transparent;
  font: inherit;
  appearance: none;
  outline: none;
  cursor: pointer;
}

@media (pointer: coarse) {
  /* The painted trigger keeps its 28/32 px box; the native select grows an
   * invisible 44 px hit area around it, like the reference Button::after. */
  .xlsx-toolbar__zoom-native {
    inset-block-start: 50%;
    block-size: max(100%, var(--office-ui-touch-target));
    translate: 0 -50%;
  }
}
</style>
