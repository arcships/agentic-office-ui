/** Adapted from extend-hq/ui 70fe70c6f1e1eee53954c6923f3d9f583557a57e (MIT). Copyright (c) 2026 CrowdView Inc, dba Extend; portions Copyright (c) 2023 shadcn. */
/**
 * Internal recursive renderer for `OfficeDropdownMenu` and `OfficeContextMenu`.
 *
 * The public API is the `items` array; this file maps each entry to the
 * matching Reka UI menu part. Keeping one renderer means both menus stay
 * visually and behaviourally identical (highlight, typeahead, submenu, ARIA).
 */

import { defineComponent, h, type Component, type PropType, type VNode } from "vue"
import {
  ContextMenuCheckboxItem,
  ContextMenuGroup,
  ContextMenuItem,
  ContextMenuItemIndicator,
  ContextMenuLabel,
  ContextMenuSeparator,
  ContextMenuSub,
  ContextMenuSubContent,
  ContextMenuSubTrigger,
  DropdownMenuCheckboxItem,
  DropdownMenuGroup,
  DropdownMenuItem,
  DropdownMenuItemIndicator,
  DropdownMenuLabel,
  DropdownMenuSeparator,
  DropdownMenuSub,
  DropdownMenuSubContent,
  DropdownMenuSubTrigger,
} from "reka-ui"
import OfficeIcon from "../OfficeIcon.vue"
import type { HugeIconData } from "../HugeIcon"
import type { OfficeIconName } from "../../icons"
import type { OfficeMenuEntry } from "./types"

export type OfficeMenuKind = "dropdown" | "context"

interface MenuParts {
  CheckboxItem: Component
  Group: Component
  Item: Component
  ItemIndicator: Component
  Label: Component
  Separator: Component
  Sub: Component
  SubContent: Component
  SubTrigger: Component
}

const PARTS: Record<OfficeMenuKind, MenuParts> = {
  dropdown: {
    CheckboxItem: DropdownMenuCheckboxItem,
    Group: DropdownMenuGroup,
    Item: DropdownMenuItem,
    ItemIndicator: DropdownMenuItemIndicator,
    Label: DropdownMenuLabel,
    Separator: DropdownMenuSeparator,
    Sub: DropdownMenuSub,
    SubContent: DropdownMenuSubContent,
    SubTrigger: DropdownMenuSubTrigger,
  },
  context: {
    CheckboxItem: ContextMenuCheckboxItem,
    Group: ContextMenuGroup,
    Item: ContextMenuItem,
    ItemIndicator: ContextMenuItemIndicator,
    Label: ContextMenuLabel,
    Separator: ContextMenuSeparator,
    Sub: ContextMenuSub,
    SubContent: ContextMenuSubContent,
    SubTrigger: ContextMenuSubTrigger,
  },
}

export interface OfficeMenuItemsOptions {
  kind: OfficeMenuKind
  items: OfficeMenuEntry[]
  onSelect: (entry: OfficeMenuEntry, event: Event) => void
}

/** Render a list of menu entries for the given Reka menu flavour. */
export function renderOfficeMenuItems(
  options: OfficeMenuItemsOptions,
): VNode[] {
  const parts = PARTS[options.kind]
  return options.items.map((entry, index) => renderEntry(entry, index, parts, options))
}

/**
 * Internal menu body: a padded viewport plus the mapped Reka menu parts.
 * Rendered by `OfficeDropdownMenu` and `OfficeContextMenu` so both share one
 * implementation of separators, groups, submenus and checkbox rows.
 */
export const OfficeMenuList = defineComponent({
  name: "OfficeMenuList",
  props: {
    kind: {
      type: String as PropType<OfficeMenuKind>,
      required: true,
    },
    items: {
      type: Array as PropType<OfficeMenuEntry[]>,
      required: true,
    },
    onSelect: {
      type: Function as PropType<(entry: OfficeMenuEntry, event: Event) => void>,
      required: true,
    },
  },
  setup(props) {
    return () =>
      h(
        "div",
        { class: "office-menu__viewport", "data-slot": "menu-viewport" },
        renderOfficeMenuItems({
          kind: props.kind,
          items: props.items,
          onSelect: props.onSelect,
        }),
      )
  },
})

function entryKey(entry: OfficeMenuEntry, index: number, kind: OfficeMenuKind): string {
  return entry.id ?? `${kind}-${index}`
}

function renderIcon(entry: {
  icon?: OfficeIconName
  iconComponent?: Component
  hugeicon?: HugeIconData
}): VNode | null {
  if (entry.hugeicon) {
    return h(OfficeIcon, { hugeicon: entry.hugeicon, class: "office-menu__item-icon" })
  }
  if (entry.iconComponent) {
    return h(OfficeIcon, { icon: entry.iconComponent, class: "office-menu__item-icon" })
  }
  if (!entry.icon) return null
  return h(OfficeIcon, { name: entry.icon, class: "office-menu__item-icon" })
}

function renderEntry(
  entry: OfficeMenuEntry,
  index: number,
  parts: MenuParts,
  options: OfficeMenuItemsOptions,
): VNode {
  const key = entryKey(entry, index, options.kind)

  if (entry.type === "separator") {
    return h(parts.Separator, {
      key,
      class: "office-menu__separator",
      "data-slot": "menu-separator",
      "data-testid": entry.testId,
    })
  }

  if (entry.type === "label") {
    return h(
      parts.Label,
      {
        key,
        class: "office-menu__label",
        "data-slot": "menu-label",
        "data-testid": entry.testId,
      },
      () => entry.label,
    )
  }

  if (entry.type === "group") {
    return h(
      parts.Group,
      {
        key,
        class: "office-menu__group",
        "data-slot": "menu-group",
        "data-testid": entry.testId,
      },
      () => [
        entry.label
          ? h(
              parts.Label,
              { class: "office-menu__label", "data-slot": "menu-label" },
              () => entry.label,
            )
          : null,
        ...renderOfficeMenuItems({
          ...options,
          items: entry.items,
        }),
      ],
    )
  }

  if (entry.type === "sub") {
    return h(parts.Sub, { key, disabled: entry.disabled }, () => [
      h(
        parts.SubTrigger,
        {
          class: `office-menu__item office-menu__sub-trigger${entry.chevronIcon ? " office-menu__sub-trigger--icon" : ""}`,
          "data-slot": "menu-sub-trigger",
          "data-testid": entry.testId,
          disabled: entry.disabled,
        },
        () => [
          renderIcon(entry),
          h("span", { class: "office-menu__item-label" }, entry.label),
          entry.swatchColor
            ? h("span", {
                class: "office-menu__item-swatch",
                style: { backgroundColor: entry.swatchColor },
                "aria-hidden": "true",
              })
            : null,
          entry.chevronIcon
            ? h(OfficeIcon, {
                hugeicon: entry.chevronIcon,
                class: "office-menu__item-chevron",
              })
            : null,
        ],
      ),
      h(
        parts.SubContent,
        {
          class: `office-ui office-menu__content${entry.contentClass ? ` ${entry.contentClass}` : ""}`,
          "data-slot": "menu-sub-content",
          "data-testid": entry.contentTestId,
          side: entry.side,
          align: entry.align,
          sideOffset: 4,
        },
        () => entry.content
          ? entry.content()
          : h("div", { class: "office-menu__viewport" }, renderOfficeMenuItems({
              ...options,
              items: entry.items,
            })),
      ),
    ])
  }

  if (entry.type === "checkbox") {
    return h(
      parts.CheckboxItem,
      {
        key,
        modelValue: entry.checked,
        class: "office-menu__item",
        "data-slot": "menu-checkbox-item",
        "data-testid": entry.testId,
        disabled: entry.disabled,
        onSelect: (event: Event) => {
          if (entry.keepOpen) event.preventDefault()
          options.onSelect(entry, event)
        },
      },
      () => [
        h(
          "span",
          {
            class: "office-menu__item-indicator",
            "data-checked": entry.checked ? "true" : "false",
          },
          entry.checked ? [h(OfficeIcon, { name: "check" })] : undefined,
        ),
        renderIcon(entry),
        entry.swatchColor
          ? h("span", {
              class: "office-menu__item-swatch",
              style: { backgroundColor: entry.swatchColor },
              "aria-hidden": "true",
            })
          : null,
        h("span", { class: "office-menu__item-label" }, entry.label),
        entry.shortcut
          ? h("span", { class: "office-menu__item-shortcut" }, entry.shortcut)
          : null,
      ],
    )
  }

  return h(
    parts.Item,
    {
      key,
      class: "office-menu__item",
      "data-slot": "menu-item",
      "data-variant": entry.variant ?? "default",
      "data-testid": entry.testId,
      disabled: entry.disabled,
      onSelect: (event: Event) => {
        if (entry.keepOpen) event.preventDefault()
        options.onSelect(entry, event)
      },
    },
    () => [
      renderIcon(entry),
      h("span", { class: "office-menu__item-label" }, entry.label),
      entry.shortcut
        ? h("span", { class: "office-menu__item-shortcut" }, entry.shortcut)
        : null,
    ],
  )
}
