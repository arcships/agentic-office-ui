<!-- Adapted from extend-hq/ui 70fe70c6f1e1eee53954c6923f3d9f583557a57e (MIT). Copyright (c) 2026 CrowdView Inc, dba Extend; portions Copyright (c) 2023 shadcn. -->
<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, ref, watch } from "vue"
import {
  SelectContent,
  SelectGroup,
  SelectIcon,
  SelectItem,
  SelectItemIndicator,
  SelectItemText,
  SelectLabel,
  SelectPortal,
  SelectRoot,
  SelectSeparator,
  SelectTrigger,
  SelectValue,
  SelectViewport,
} from "reka-ui"
import {
  useOfficePortalTarget,
  useOfficePortalTheme,
} from "../../composables/office-portal"
import { HugeIcon, type HugeIconData } from "../HugeIcon"
import OfficeIcon from "../OfficeIcon.vue"
import {
  officeClass,
  type OfficeAlign,
  type OfficeControlSize,
  type OfficeSelectEntry,
  type OfficeSelectOption,
  type OfficeSide,
} from "./types"

export interface OfficeSelectProps {
  /** Selected value (`v-model`). */
  modelValue?: string
  /** Flat options, groups and separators. */
  options: OfficeSelectEntry[]
  placeholder?: string
  size?: OfficeControlSize
  disabled?: boolean
  invalid?: boolean
  /** Optional Hugeicons glyph for the trigger chevron (pixel-parity hosts). */
  triggerHugeicon?: HugeIconData
  /** Accessible name for the trigger when no external `<label>` is used. */
  ariaLabel?: string
  /** Native form field name (Reka renders a hidden select). */
  name?: string
  id?: string
  required?: boolean
  side?: OfficeSide
  align?: OfficeAlign
  sideOffset?: number
  /**
   * Align the selected item with the trigger (upstream `alignItemWithTrigger`).
   * The editor sheet selector uses this; other selects stay in popper mode.
   */
  alignItemWithTrigger?: boolean
  /** Displayed trigger text when it must differ from the selected option label. */
  displayValue?: string
  /** Extra classes merged on the value node. */
  valueClass?: string
  /** Extra classes merged on the trigger. */
  class?: string
  /** Extra classes merged on the portalled content. */
  contentClass?: string
  /** Theme attribute for the portalled content (the body has no office tokens). */
  contentTheme?: string
}

const props = withDefaults(defineProps<OfficeSelectProps>(), {
  modelValue: undefined,
  placeholder: undefined,
  size: "default",
  disabled: false,
  invalid: false,
  ariaLabel: undefined,
  name: undefined,
  id: undefined,
  required: false,
  side: "bottom",
  align: "start",
  sideOffset: 4,
  alignItemWithTrigger: false,
  displayValue: undefined,
  valueClass: "",
  class: "",
  contentClass: "",
  contentTheme: undefined,
})

const emit = defineEmits<{
  "update:modelValue": [value: string]
  "update:open": [value: boolean]
}>()

const portalTarget = useOfficePortalTarget()
const { portalTheme, portalDensity, refreshPortalTheme } = useOfficePortalTheme()
// The DOM-free component renderer has no `document.body`; render the popup in
// place there instead of teleporting into an undefined parent.
const canPortal = typeof document !== "undefined" && Boolean(document.body)

interface NormalizedGroup {
  kind: "group"
  label?: string
  options: OfficeSelectOption[]
}

interface NormalizedSeparator {
  kind: "separator"
}

const normalizedOptions = computed<Array<NormalizedGroup | NormalizedSeparator>>(() => {
  const result: Array<NormalizedGroup | NormalizedSeparator> = []
  for (const entry of props.options) {
    if ((entry as { type?: string }).type === "separator") {
      result.push({ kind: "separator" })
      continue
    }
    if ((entry as { type?: string }).type === "group") {
      const group = entry as { label?: string; options: OfficeSelectOption[] }
      result.push({ kind: "group", label: group.label, options: group.options })
      continue
    }
    result.push({ kind: "group", options: [entry as OfficeSelectOption] })
  }
  return result
})

const triggerClasses = computed(() =>
  officeClass(
    "office-ui",
    "office-select__trigger",
    props.size !== "default" && `office-select__trigger--${props.size}`,
    props.class,
  ),
)

// Reka opens on pointerdown; the reference opens on the click gesture and
// keeps the popup closed while the trigger is merely pressed. `open` is
// controlled so the trigger gesture and the Tab handler below can decide.
const open = ref(false)
const pressed = ref(false)
const pointerGesture = ref(false)
const openAtPointerDown = ref(false)
const triggerRef = ref<{ $el?: Element } | null>(null)
const viewportRef = ref<{ $el?: Element } | null>(null)

const scrollUpVisible = ref(false)
const scrollDownVisible = ref(false)
let scrollViewport: HTMLElement | null = null
let scrollObserver: ResizeObserver | null = null
let arrowTimer: ReturnType<typeof setInterval> | null = null
let arrowFrame: number | null = null

function elementOf(value: { $el?: Element } | null): HTMLElement | null {
  if (typeof HTMLElement === "undefined") return null
  const element = value?.$el
  return element instanceof HTMLElement ? element : null
}

function setOpen(value: boolean) {
  if (open.value === value) return
  if (value) refreshPortalTheme(elementOf(triggerRef.value))
  open.value = value
  emit("update:open", value)
}

function onTriggerPointerDown(event: PointerEvent) {
  if (event.button !== 0 || event.ctrlKey) return
  pointerGesture.value = true
  openAtPointerDown.value = open.value
  pressed.value = true
  // Mouse presses open on click in the reference; stop Reka's pointerdown
  // open so the pressed capture stays closed. Touch keeps its pointerup path.
  if (event.pointerType !== "touch") event.preventDefault()
}

function onTriggerPointerUp() {
  pressed.value = false
  // `click` follows pointerup in the same task; clear the gesture after it so
  // a later keyboard-generated click is not mistaken for a pointer click.
  setTimeout(() => {
    pointerGesture.value = false
  }, 0)
}

function onTriggerPointerCancel() {
  pressed.value = false
  pointerGesture.value = false
}

function onTriggerPointerLeave() {
  // A press that ends outside the trigger never fires its pointerup here.
  if (!pressed.value) return
  pressed.value = false
  pointerGesture.value = false
}

function onTriggerClick(event: MouseEvent) {
  // Keyboard activation is handled by Reka's keydown path.
  if (!pointerGesture.value) return
  event.preventDefault()
  pointerGesture.value = false
  pressed.value = false
  setOpen(!openAtPointerDown.value)
}

function updateScrollArrows() {
  if (!scrollViewport) {
    scrollUpVisible.value = false
    scrollDownVisible.value = false
    return
  }
  const max = scrollViewport.scrollHeight - scrollViewport.clientHeight
  scrollUpVisible.value = scrollViewport.scrollTop > 1
  scrollDownVisible.value = max > 1 && scrollViewport.scrollTop < max - 1
}

// Removing the bottom arrow in the same frame as a programmatic scroll to the
// end makes Chromium restore the focused item to the top of the list. Defer
// the visibility update by one frame so the scroll offset is committed first.
function scheduleScrollArrows() {
  if (typeof requestAnimationFrame === "undefined") {
    updateScrollArrows()
    return
  }
  if (arrowFrame !== null) return
  arrowFrame = requestAnimationFrame(() => {
    arrowFrame = null
    updateScrollArrows()
  })
}

function bindScrollViewport() {
  const element = elementOf(viewportRef.value)
  if (!element || element === scrollViewport) return
  unbindScrollViewport()
  scrollViewport = element
  element.addEventListener("scroll", scheduleScrollArrows, { passive: true })
  if (typeof ResizeObserver !== "undefined") {
    scrollObserver = new ResizeObserver(scheduleScrollArrows)
    scrollObserver.observe(element)
  }
  updateScrollArrows()
}

function unbindScrollViewport() {
  scrollObserver?.disconnect()
  scrollObserver = null
  scrollViewport?.removeEventListener("scroll", scheduleScrollArrows)
  scrollViewport = null
  if (arrowFrame !== null) {
    cancelAnimationFrame(arrowFrame)
    arrowFrame = null
  }
}

function stopArrowScroll() {
  if (arrowTimer === null) return
  clearInterval(arrowTimer)
  arrowTimer = null
}

function scrollByItem(direction: -1 | 1) {
  if (!scrollViewport) return
  const item = scrollViewport.querySelector<HTMLElement>("[data-slot=select-item]")
  const step = item?.offsetHeight || 32
  const max = scrollViewport.scrollHeight - scrollViewport.clientHeight
  scrollViewport.scrollTop = Math.max(
    0,
    Math.min(scrollViewport.scrollTop + direction * step, max),
  )
  scheduleScrollArrows()
  if (
    (direction < 0 && scrollViewport.scrollTop <= 0) ||
    (direction > 0 && scrollViewport.scrollTop >= max - 1)
  ) {
    stopArrowScroll()
  }
}

function startArrowScroll(direction: -1 | 1) {
  stopArrowScroll()
  // The reference clears the active option when the pointer enters a scroll
  // arrow; keeping focus inside the popup preserves Escape and keyboard use.
  const content = elementOf(viewportRef.value)?.parentElement
  const active = document.activeElement
  if (
    content &&
    active instanceof HTMLElement &&
    active.matches("[data-slot=select-item]")
  ) {
    content.focus({ preventScroll: true })
  }
  arrowTimer = setInterval(() => scrollByItem(direction), 40)
}

function onViewportKeydown(event: KeyboardEvent) {
  if (event.key !== "Tab" || !open.value) return
  event.preventDefault()
  event.stopPropagation()
  setOpen(false)
  void nextTick(() => elementOf(triggerRef.value)?.focus())
}

// Reka focuses the first option when the select has no value; the reference
// puts focus on the popup itself, so no row is highlighted in that state.
function focusContentWithoutSelection() {
  if (props.modelValue) return
  const content = elementOf(viewportRef.value)?.parentElement
  if (!content) return
  content.focus({ preventScroll: true })
}

watch(open, async (value) => {
  if (!value) {
    stopArrowScroll()
    unbindScrollViewport()
    scrollUpVisible.value = false
    scrollDownVisible.value = false
    return
  }
  await nextTick()
  requestAnimationFrame(() => {
    bindScrollViewport()
    focusContentWithoutSelection()
    scheduleScrollArrows()
  })
})

watch(
  () => props.options,
  async () => {
    if (!open.value) return
    await nextTick()
    scheduleScrollArrows()
  },
  { deep: true },
)

onBeforeUnmount(() => {
  stopArrowScroll()
  unbindScrollViewport()
})
</script>

<template>
  <SelectRoot
    :open="open"
    :model-value="props.modelValue"
    :disabled="props.disabled"
    :name="props.name"
    :required="props.required"
    @update:model-value="emit('update:modelValue', String($event))"
    @update:open="setOpen"
  >
    <SelectTrigger
      ref="triggerRef"
      :id="props.id"
      :class="triggerClasses"
      :aria-label="props.ariaLabel"
      aria-haspopup="listbox"
      :aria-invalid="props.invalid ? 'true' : undefined"
      :data-pressed="pressed ? '' : undefined"
      data-slot="select-trigger"
      @pointerdown.capture="onTriggerPointerDown"
      @pointerup="onTriggerPointerUp"
      @pointercancel="onTriggerPointerCancel"
      @pointerleave="onTriggerPointerLeave"
      @click.capture="onTriggerClick"
    >
      <slot name="prefix" />
      <span
        v-if="props.displayValue !== undefined"
        :class="officeClass('office-select__value', props.valueClass)"
      >{{ props.displayValue }}</span>
      <SelectValue
        v-else
        :class="officeClass('office-select__value', props.valueClass)"
        :placeholder="props.placeholder"
      />
      <SelectIcon class="office-select__icon">
        <HugeIcon
          v-if="props.triggerHugeicon"
          :icon="props.triggerHugeicon"
          :size="16"
          class="office-select__hugeicon"
        />
        <OfficeIcon v-else name="chevron-down" />
      </SelectIcon>
    </SelectTrigger>
    <SelectPortal :to="portalTarget ?? undefined" :disabled="!canPortal">
      <SelectContent
        :class="officeClass('office-ui', 'office-select__content', props.contentClass)"
        :side="props.side"
        :align="props.align"
        :side-offset="props.sideOffset"
        :data-office-theme="props.contentTheme ?? portalTheme"
        :data-office-density="portalDensity"
        :position="props.alignItemWithTrigger ? 'item-aligned' : 'popper'"
        data-slot="select-content"
      >
        <div
          v-show="scrollUpVisible"
          class="office-select__scroll-arrow office-select__scroll-arrow--up"
          data-slot="select-scroll-up-arrow"
          data-direction="up"
          aria-hidden="true"
          @pointerenter="startArrowScroll(-1)"
          @pointerleave="stopArrowScroll"
        >
          <OfficeIcon name="chevron-up" />
        </div>
        <SelectViewport
          ref="viewportRef"
          class="office-select__viewport"
          @keydown.capture="onViewportKeydown"
        >
          <template v-for="(entry, index) in normalizedOptions" :key="index">
            <SelectSeparator
              v-if="entry.kind === 'separator'"
              class="office-select__separator"
              data-slot="select-separator"
            />
            <SelectGroup v-else class="office-select__group" data-slot="select-group">
              <SelectLabel
                v-if="entry.label"
                class="office-select__label"
                data-slot="select-label"
              >
                {{ entry.label }}
              </SelectLabel>
              <SelectItem
                v-for="option in entry.options"
                :key="option.value"
                :value="option.value"
                :disabled="option.disabled"
                :text-value="option.label"
                class="office-select__item"
                data-slot="select-item"
              >
                <span class="office-select__item-indicator">
                  <SelectItemIndicator>
                    <OfficeIcon name="check" />
                  </SelectItemIndicator>
                </span>
                <span class="office-select__item-content">
                  <HugeIcon v-if="option.hugeicon" :icon="option.hugeicon" />
                  <OfficeIcon v-else-if="option.iconComponent" :icon="option.iconComponent" />
                  <OfficeIcon v-else-if="option.icon" :name="option.icon" />
                  <SelectItemText class="office-select__item-text">
                    <span v-if="option.fontFamily" :style="{ fontFamily: option.fontFamily }">{{ option.label }}</span>
                    <template v-else>{{ option.label }}</template>
                  </SelectItemText>
                </span>
              </SelectItem>
            </SelectGroup>
          </template>
        </SelectViewport>
        <div
          v-show="scrollDownVisible"
          class="office-select__scroll-arrow office-select__scroll-arrow--down"
          data-slot="select-scroll-down-arrow"
          data-direction="down"
          aria-hidden="true"
          @pointerenter="startArrowScroll(1)"
          @pointerleave="stopArrowScroll"
        >
          <OfficeIcon name="chevron-down" />
        </div>
      </SelectContent>
    </SelectPortal>
  </SelectRoot>
</template>
