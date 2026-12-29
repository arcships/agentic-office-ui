/**
 * 15 custom Office-domain line icons drawn strictly to the kubai-icons/styles/line spec:
 * - 24×24 viewBox (rendered cleanly inside kubai's visual box)
 * - stroke="currentColor", fill="none", round linecap & linejoin
 * - stroke-width bound to --rf-icon-stroke / prop
 * - Subtle hover micro-motion honoring [data-refine-reduce-motion="true"]
 */
export interface CustomOfficeIconDef {
  readonly viewBox: string
  readonly body: string
  readonly label: string
}

export const CUSTOM_OFFICE_ICONS: Record<string, CustomOfficeIconDef> = {
  "border-all": {
    label: "所有框线",
    viewBox: "0 0 24 24",
    body: `<rect x="3.5" y="3.5" width="17" height="17" rx="2" /><path class="oc-anim-fade" d="M12 3.5v17M3.5 12h17" />`,
  },
  "border-top": {
    label: "上框线",
    viewBox: "0 0 24 24",
    body: `<path class="oc-anim-dim" stroke-dasharray="2 2.5" d="M3.5 7v11.5a2 2 0 0 0 2 2h13a2 2 0 0 0 2-2V7M12 7v13.5M3.5 12h17" /><path class="oc-anim-up" stroke-width="2.3" d="M3.5 3.5h17" />`,
  },
  "border-bottom": {
    label: "下框线",
    viewBox: "0 0 24 24",
    body: `<path class="oc-anim-dim" stroke-dasharray="2 2.5" d="M3.5 17V5.5a2 2 0 0 1 2-2h13a2 2 0 0 1 2 2V17M12 3.5V17M3.5 12h17" /><path class="oc-anim-down" stroke-width="2.3" d="M3.5 20.5h17" />`,
  },
  "border-left": {
    label: "左框线",
    viewBox: "0 0 24 24",
    body: `<path class="oc-anim-dim" stroke-dasharray="2 2.5" d="M7 3.5h11.5a2 2 0 0 1 2 2v13a2 2 0 0 1-2 2H7M7 12h13.5M12 3.5v17" /><path class="oc-anim-left" stroke-width="2.3" d="M3.5 3.5v17" />`,
  },
  "border-right": {
    label: "右框线",
    viewBox: "0 0 24 24",
    body: `<path class="oc-anim-dim" stroke-dasharray="2 2.5" d="M17 3.5H5.5a2 2 0 0 0-2 2v13a2 2 0 0 0 2 2H17M3.5 12H17M12 3.5v17" /><path class="oc-anim-right" stroke-width="2.3" d="M20.5 3.5v17" />`,
  },
  "border-none": {
    label: "无框线",
    viewBox: "0 0 24 24",
    body: `<rect class="oc-anim-dim" x="3.5" y="3.5" width="17" height="17" rx="2" stroke-dasharray="2.2 2.6" /><path class="oc-anim-slash" d="M4.5 19.5 19.5 4.5" />`,
  },
  "cells": {
    label: "单元格",
    viewBox: "0 0 24 24",
    body: `<rect x="3.5" y="4.5" width="17" height="15" rx="2" /><path d="M3.5 9.5h17M3.5 14.5h17M9.5 4.5v15M14.5 4.5v15" /><rect class="oc-anim-pop" x="9.5" y="9.5" width="5" height="5" fill="currentColor" fill-opacity="0.22" stroke="none" />`,
  },
  "column-insert": {
    label: "插入列",
    viewBox: "0 0 24 24",
    body: `<rect x="3.5" y="4" width="6" height="16" rx="1.4" /><rect class="oc-anim-right" x="14.5" y="4" width="6" height="16" rx="1.4" /><path class="oc-anim-pop" d="M12 8.5v7M9.5 12h5" />`,
  },
  "column-delete": {
    label: "删除列",
    viewBox: "0 0 24 24",
    body: `<rect x="3.5" y="4" width="5" height="16" rx="1.2" /><rect x="15.5" y="4" width="5" height="16" rx="1.2" /><path class="oc-anim-pop" d="m10 9.5 4 5m0-5-4 5" />`,
  },
  "row-insert-above": {
    label: "上方插行",
    viewBox: "0 0 24 24",
    body: `<rect class="oc-anim-down" x="3.5" y="13.5" width="17" height="6.5" rx="1.5" /><path d="M12 10.5V4.5m-2.5 2.5L12 4.5l2.5 2.5" class="oc-anim-up" />`,
  },
  "row-insert-below": {
    label: "下方插行",
    viewBox: "0 0 24 24",
    body: `<rect class="oc-anim-up" x="3.5" y="4" width="17" height="6.5" rx="1.5" /><path d="M12 13.5v6m-2.5-2.5L12 19.5l2.5-2.5" class="oc-anim-down" />`,
  },
  "row-delete": {
    label: "删除行",
    viewBox: "0 0 24 24",
    body: `<rect x="3.5" y="3.5" width="17" height="5" rx="1.2" /><rect x="3.5" y="15.5" width="17" height="5" rx="1.2" /><path class="oc-anim-pop" d="m9.5 10 5 4m0-4-5 4" />`,
  },
  "merge-cells": {
    label: "合并单元格",
    viewBox: "0 0 24 24",
    body: `<rect x="3.5" y="4.5" width="17" height="15" rx="2" /><path class="oc-anim-right" d="M6.5 12h3.5m-2-2 2 2-2 2" /><path class="oc-anim-left" d="M17.5 12H14m2-2-2 2 2 2" />`,
  },
  "split-cells": {
    label: "拆分单元格",
    viewBox: "0 0 24 24",
    body: `<rect x="3.5" y="4.5" width="17" height="15" rx="2" /><path class="oc-anim-left" d="M10.5 12H6.5m2-2-2 2 2 2" /><path class="oc-anim-right" d="M13.5 12h4m-2-2 2 2-2 2" /><path stroke-dasharray="2 2" d="M12 5v14" />`,
  },
  "grid-off": {
    label: "隐藏网格线",
    viewBox: "0 0 24 24",
    body: `<rect class="oc-anim-dim" x="3.5" y="4.5" width="17" height="15" rx="2" /><path class="oc-anim-dim" d="M3.5 12h17M12 4.5v15" /><path class="oc-anim-slash" d="M4 20 20 4" />`,
  },
}

export const CUSTOM_OFFICE_ICON_NAMES = Object.keys(CUSTOM_OFFICE_ICONS)
