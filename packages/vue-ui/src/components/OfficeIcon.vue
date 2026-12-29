<script setup lang="ts">
import { computed, onBeforeUnmount, onErrorCaptured, onMounted, ref, type Component } from "vue"
import { useOfficeTheme } from "../composables/office-theme"
import {
  resolveCustomOfficeIcon,
  resolveOfficeIconForStyle,
  useOfficeIcons,
  type OfficeIconStyle,
} from "../icons"
import { HugeIcon } from "./HugeIcon"
import type { HugeIconData } from "./HugeIcon"

export type OfficeIconTrigger = "auto" | "hover" | "click" | "none"

export interface OfficeIconProps {
  /** Registry name, e.g. `chevron-down`, `ChevronDown`, or custom office icon `border-all`. */
  name?: string
  /** Explicit component; wins over `name` (host icons, one-off overrides). */
  icon?: Component
  /**
   * @deprecated Use `name` backed by `kubai-icons-vue`.
   * Hugeicons icon data (the pinned upstream icon set).
   */
  hugeicon?: HugeIconData
  /** Size override. Numbers are pixels; strings accept any CSS length. */
  size?: number | string
  /** Stroke width for line icons (Kubai line and custom office icons). Defaults to `2`. */
  strokeWidth?: number | string
  /** Kubai visual style: `"line"` (default), `"duotone"`, or `"layered"`. */
  iconStyle?: OfficeIconStyle
  /** Optional Kubai variant (`"outline"`, `"line-duo"`, `"fill"`, `"solid-tint"`, `"color"`, `"soft"`). */
  variant?: string
  /** Motion trigger policy. Automatically becomes `"none"` under reduced motion. */
  trigger?: OfficeIconTrigger
  /** Optional foreground color override. */
  color?: string
  /** Optional active state forwarded to stateful Kubai icons. */
  active?: boolean
  /** Optional native SVG `<title>` tooltip text. */
  title?: string
  /** Accessible name. Without it the icon is decorative (`aria-hidden`). */
  label?: string
  /** Mark icon purely decorative (defaults to `!label`). */
  decorative?: boolean
  /** Extra CSS classes forwarded to the SVG element. */
  class?: string
}

const props = withDefaults(defineProps<OfficeIconProps>(), {
  name: undefined,
  icon: undefined,
  hugeicon: undefined,
  size: undefined,
  strokeWidth: 2,
  iconStyle: "line",
  variant: undefined,
  trigger: "auto",
  color: undefined,
  active: undefined,
  title: undefined,
  label: undefined,
  decorative: undefined,
  class: undefined,
})

const theme = useOfficeTheme()
const registry = useOfficeIcons()
const warnedIcons = new Set<string>()
const prefersReducedMotion = ref(false)
const ancestorReducedMotion = ref(false)
const rootEl = ref<HTMLElement | SVGElement | null>(null)
let motionMq: MediaQueryList | undefined

// Non-DOM renderers (SSR / lightweight unit-test renderers) do not implement
// `SVGElement.querySelector`, which `kubai-icons-vue` calls inside its
// `onMounted` motion hook. Swallow only that missing-DOM error so static
// icon rendering still completes cleanly outside a real browser DOM.
onErrorCaptured((error) => {
  if (
    error instanceof TypeError &&
    typeof error.message === "string" &&
    error.message.includes("querySelector")
  ) {
    return false
  }
  return undefined
})

function handleMotionChange(event: MediaQueryListEvent): void {
  prefersReducedMotion.value = event.matches
}

function checkAncestorReducedMotion(): void {
  const el = rootEl.value as { closest?: (sel: string) => Element | null } | null
  if (el && typeof el.closest === "function") {
    ancestorReducedMotion.value = Boolean(el.closest('[data-office-reduce-motion="true"]'))
  }
}

onMounted(() => {
  checkAncestorReducedMotion()
  if (typeof window === "undefined" || typeof window.matchMedia !== "function") return
  motionMq = window.matchMedia("(prefers-reduced-motion: reduce)")
  prefersReducedMotion.value = motionMq.matches
  if (typeof motionMq.addEventListener === "function") {
    motionMq.addEventListener("change", handleMotionChange)
  } else {
    motionMq.addListener?.(handleMotionChange)
  }
})

onBeforeUnmount(() => {
  if (!motionMq) return
  if (typeof motionMq.removeEventListener === "function") {
    motionMq.removeEventListener("change", handleMotionChange)
  } else {
    motionMq.removeListener?.(handleMotionChange)
  }
  motionMq = undefined
})

const reduceMotionActive = computed(
  () =>
    Boolean(theme.reduceMotion?.value) ||
    ancestorReducedMotion.value ||
    prefersReducedMotion.value,
)

const effectiveTrigger = computed<"auto" | "hover" | "none">(() => {
  if (reduceMotionActive.value || props.trigger === "none" || props.trigger === "click") {
    return "none"
  }
  return props.trigger
})

const customDef = computed(() => {
  if (props.icon || props.hugeicon || !props.name) return undefined
  return resolveCustomOfficeIcon(props.name)
})

const resolvedIcon = computed<Component | undefined>(() => {
  if (props.icon) return props.icon
  if (!props.name || customDef.value) return undefined
  const icon = resolveOfficeIconForStyle(props.name, props.iconStyle, registry)
  if (!icon) warnMissingIcon(props.name)
  return icon
})

const isKubaiComponent = computed(() => {
  const comp = resolvedIcon.value as { name?: string; props?: Record<string, unknown> } | undefined
  if (!comp || props.icon) return false
  return Boolean(comp.props && "trigger" in comp.props && "variant" in comp.props)
})

const isDecorative = computed(() => {
  if (props.decorative !== undefined) return props.decorative
  return !props.label
})

const styleAttr = computed<Record<string, string> | undefined>(() => {
  const out: Record<string, string> = {}
  if (props.size !== undefined) out["--office-icon-size"] = toCssLength(props.size)
  if (props.color) out.color = props.color
  return Object.keys(out).length ? out : undefined
})

// Keep the SVG width/height attributes correct for SSR and for hosts that
// render without the package stylesheet. CSS (and the size token) still wins
// whenever the styles are present.
const attributeSize = computed(() =>
  typeof props.size === "number" ? props.size : 16,
)

const accessibleTitle = computed(() => props.title ?? props.label)

function toCssLength(value: number | string): string {
  return typeof value === "number" ? `${value}px` : value
}

function warnMissingIcon(name: string): void {
  if (warnedIcons.has(name)) return
  warnedIcons.add(name)
  const processLike = (globalThis as {
    process?: { env?: Record<string, string | undefined> }
  }).process
  if (processLike?.env?.NODE_ENV === "production") return
  console.warn(
    `[OfficeIcon] Unknown icon "${name}". Use a built-in name, pass the \`icon\` prop, or register it with provideOfficeIcons().`,
  )
}
</script>

<template>
  <HugeIcon
    v-if="props.hugeicon"
    ref="rootEl"
    :class="['office-icon', props.class]"
    :icon="props.hugeicon"
    :size="attributeSize"
    :style="styleAttr"
    :aria-hidden="isDecorative ? 'true' : undefined"
    :aria-label="label"
    :role="label ? 'img' : undefined"
  />
  <svg
    v-else-if="customDef"
    ref="rootEl"
    :class="[
      'office-icon',
      'office-custom-icon',
      { 'office-custom-icon--anim': effectiveTrigger !== 'none' },
      props.class,
    ]"
    :width="attributeSize"
    :height="attributeSize"
    :viewBox="customDef.viewBox"
    fill="none"
    stroke="currentColor"
    :stroke-width="strokeWidth"
    stroke-linecap="round"
    stroke-linejoin="round"
    :style="styleAttr"
    :aria-hidden="isDecorative ? 'true' : undefined"
    :aria-label="label"
    :role="label ? 'img' : undefined"
    :data-office-custom-icon="props.name"
    focusable="false"
  >
    <title v-if="accessibleTitle">{{ accessibleTitle }}</title>
    <g v-html="customDef.body" />
  </svg>
  <component
    :is="resolvedIcon"
    v-else-if="resolvedIcon && isKubaiComponent"
    ref="rootEl"
    :class="['office-icon', props.class]"
    :size="attributeSize"
    :style="styleAttr"
    :color="color"
    :variant="variant"
    :stroke-width="iconStyle === 'line' ? strokeWidth : undefined"
    :trigger="effectiveTrigger"
    :active="active"
    :title="accessibleTitle"
    :aria-hidden="isDecorative ? 'true' : undefined"
    :aria-label="label"
    :role="label ? 'img' : undefined"
    focusable="false"
  />
  <component
    :is="resolvedIcon"
    v-else-if="resolvedIcon"
    ref="rootEl"
    :class="['office-icon', props.class]"
    :size="attributeSize"
    :style="styleAttr"
    :stroke-width="strokeWidth"
    :aria-hidden="isDecorative ? 'true' : undefined"
    :aria-label="label"
    :role="label ? 'img' : undefined"
    focusable="false"
  />
</template>

<style scoped>
/* Size comes from the token so a host can scale every Office icon at once.
 * No colour is set: icons inherit `currentColor` from the control. */
.office-icon {
  display: inline-block;
  block-size: var(--office-icon-size, 1rem);
  flex-shrink: 0;
  inline-size: var(--office-icon-size, 1rem);
  vertical-align: middle;
}

.office-custom-icon :deep(path),
.office-custom-icon :deep(rect) {
  transform-box: fill-box;
  transform-origin: center;
  transition:
    transform var(--office-transition-fast),
    opacity var(--office-transition-fast);
}

.office-custom-icon--anim:hover :deep(.oc-anim-up),
button:hover > .office-custom-icon--anim :deep(.oc-anim-up) {
  transform: translateY(-1.2px);
}

.office-custom-icon--anim:hover :deep(.oc-anim-down),
button:hover > .office-custom-icon--anim :deep(.oc-anim-down) {
  transform: translateY(1.2px);
}

.office-custom-icon--anim:hover :deep(.oc-anim-left),
button:hover > .office-custom-icon--anim :deep(.oc-anim-left) {
  transform: translateX(-1.2px);
}

.office-custom-icon--anim:hover :deep(.oc-anim-right),
button:hover > .office-custom-icon--anim :deep(.oc-anim-right) {
  transform: translateX(1.2px);
}

.office-custom-icon--anim:hover :deep(.oc-anim-pop),
button:hover > .office-custom-icon--anim :deep(.oc-anim-pop) {
  transform: scale(1.16);
}

.office-custom-icon--anim:hover :deep(.oc-anim-dim),
button:hover > .office-custom-icon--anim :deep(.oc-anim-dim) {
  opacity: 0.4;
}

.office-custom-icon--anim:hover :deep(.oc-anim-slash),
button:hover > .office-custom-icon--anim :deep(.oc-anim-slash) {
  transform: scale(1.06);
}

@media (prefers-reduced-motion: reduce) {
  .office-custom-icon :deep(path),
  .office-custom-icon :deep(rect) {
    transition: none;
  }
}
</style>
