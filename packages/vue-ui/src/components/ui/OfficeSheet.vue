<!-- Adapted from extend-hq/ui 70fe70c6f1e1eee53954c6923f3d9f583557a57e (MIT). Copyright (c) 2026 CrowdView Inc, dba Extend; portions Copyright (c) 2023 shadcn. -->
<script setup lang="ts">
import { computed } from "vue"
import {
  DialogClose,
  DialogContent,
  DialogDescription,
  DialogOverlay,
  DialogPortal,
  DialogRoot,
  DialogTitle,
  DialogTrigger,
  VisuallyHidden,
} from "reka-ui"
import {
  useOfficePortalTarget,
  useOfficePortalTheme,
} from "../../composables/office-portal"
import OfficeIcon from "../OfficeIcon.vue"
import { useOfficeUiLabels } from "./labels"
import type { OfficeSide } from "./types"

export interface OfficeSheetProps {
  /** Controlled open state (`v-model:open`). */
  open?: boolean
  /** Panel heading. Falls back to a localized "Dialog" label. */
  title?: string
  description?: string
  /** Edge the panel slides in from. Defaults to the right. */
  side?: OfficeSide
  titleHidden?: boolean
  showClose?: boolean
  closeLabel?: string
  modal?: boolean
  closeOnEscape?: boolean
  closeOnBackdrop?: boolean
  /** Extra classes merged on the panel surface. */
  class?: string
  /** Extra classes merged on the trigger slot wrapper. */
  triggerClass?: string
}

const props = withDefaults(defineProps<OfficeSheetProps>(), {
  open: undefined,
  title: undefined,
  description: undefined,
  side: "right",
  titleHidden: false,
  showClose: true,
  closeLabel: undefined,
  modal: true,
  closeOnEscape: true,
  closeOnBackdrop: true,
  class: "",
  triggerClass: "",
})

const emit = defineEmits<{
  "update:open": [value: boolean]
}>()

const portalTarget = useOfficePortalTarget()
const { portalTheme, portalDensity, refreshPortalTheme } = useOfficePortalTheme()

const labels = useOfficeUiLabels()
const resolvedCloseLabel = computed(() => props.closeLabel ?? labels.value.close)
const resolvedTitle = computed(() => props.title ?? labels.value.dialog)

const contentClasses = computed(() =>
  [
    "office-ui",
    "office-sheet__content",
    `office-sheet__content--${props.side}`,
    props.class,
  ]
    .filter(Boolean)
    .join(" "),
)

function onEscapeKeyDown(event: KeyboardEvent) {
  if (!props.closeOnEscape) event.preventDefault()
}

function onPointerDownOutside(event: Event) {
  if (!props.closeOnBackdrop) event.preventDefault()
}
</script>

<template>
  <DialogRoot
    :open="props.open"
    :modal="props.modal"
    @update:open="refreshPortalTheme(); emit('update:open', $event)"
  >
    <DialogTrigger
      v-if="$slots.trigger"
      as-child
      :class="props.triggerClass"
      data-slot="sheet-trigger"
    >
      <slot name="trigger" />
    </DialogTrigger>
    <DialogPortal :to="portalTarget ?? undefined">
      <DialogOverlay
        class="office-ui office-overlay__backdrop"
        :data-office-theme="portalTheme"
        :data-office-density="portalDensity"
        data-slot="sheet-overlay"
      />
      <DialogContent
        :class="contentClasses"
        :data-office-theme="portalTheme"
        :data-office-density="portalDensity"
        data-slot="sheet-content"
        @escape-key-down="onEscapeKeyDown"
        @pointer-down-outside="onPointerDownOutside"
      >
        <VisuallyHidden v-if="props.titleHidden">
          <DialogTitle>{{ resolvedTitle }}</DialogTitle>
          <DialogDescription v-if="props.description || $slots.description">
            <slot name="description">{{ props.description }}</slot>
          </DialogDescription>
        </VisuallyHidden>
        <div v-else class="office-sheet__header" data-slot="sheet-header">
          <DialogTitle class="office-sheet__title" data-slot="sheet-title">
            <slot name="title">{{ resolvedTitle }}</slot>
          </DialogTitle>
          <DialogDescription
            v-if="props.description || $slots.description"
            class="office-sheet__description"
            data-slot="sheet-description"
          >
            <slot name="description">{{ props.description }}</slot>
          </DialogDescription>
          <slot name="header" />
        </div>
        <VisuallyHidden v-if="!props.description && !$slots.description">
          <DialogDescription>{{ resolvedTitle }}</DialogDescription>
        </VisuallyHidden>
        <div class="office-sheet__body" data-slot="sheet-body">
          <slot />
        </div>
        <div v-if="$slots.footer" class="office-sheet__footer" data-slot="sheet-footer">
          <slot name="footer" />
        </div>
        <DialogClose v-if="props.showClose" as-child :aria-label="resolvedCloseLabel">
          <button
            type="button"
            class="office-ui office-button office-button--ghost office-button--size-icon office-sheet__close"
            data-slot="sheet-close"
            :aria-label="resolvedCloseLabel"
          >
            <span class="office-button__content">
              <OfficeIcon name="x" />
            </span>
          </button>
        </DialogClose>
      </DialogContent>
    </DialogPortal>
  </DialogRoot>
</template>
