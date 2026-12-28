<template>
  <OfficeThemeProvider :theme="isDark ? 'dark' : 'light'" app="xlsx">
    <div
      ref="ribbonRootRef"
      :class="ribbonClasses"
      data-testid="xlsx-format-toolbar"
      role="toolbar"
      :aria-label="m.common.chrome.ribbonToolbar"
    >
      <OfficeRibbon
        :tabs="ribbonTabs"
        :active-tab="currentTab"
        :variant="officeRibbonVariant"
        :collapsed="collapsed"
        :is-mobile="isMobile"
        :file-name="displayFileName"
        :app-badge="APP_BADGE"
        :show-nav-toggle="false"
        :show-inspector-toggle="showInspectorToggle"
        :inspector-open="inspectorOpen"
        :quick-actions="mobileQuickActions"
        :can-undo="Boolean(controller.canUndo)"
        :can-redo="Boolean(controller.canRedo)"
        undo-test-id="xlsx-undo"
        redo-test-id="xlsx-redo"
        :read-only="false"
        @update:active-tab="setActiveTab"
        @update:collapsed="collapsed = $event"
        @toggle-inspector="emit('toggleInspector')"
        @command="onMobileCommand"
      >
        <template #quick-access>
          <template v-if="officeRibbonVariant === 'viewer'">
            <span class="office-ribbon__app-badge">{{ APP_BADGE }}</span>
            <span
              v-if="displayFileName"
              class="office-ribbon__file-name office-ribbon__viewer-file"
              :title="displayFileName"
            >{{ displayFileName }}</span>
            <span
              v-if="isReadOnly"
              class="xlsx-ribbon__readonly-badge"
            >{{ m.common.readOnly }}</span>
          </template>
          <template v-else>
            <OfficeIconButton
              class="office-ribbon__qa-btn xlsx-ribbon__icon-button"
              data-testid="xlsx-ribbon-save"
              :label="saveActionLabel"
              size="icon-sm"
              :disabled="!canSaveOrExport"
              @click="saveOrExport"
            >
              <OfficeIcon name="save" :size="14" class="xlsx-ribbon__icon" />
            </OfficeIconButton>
            <OfficeIconButton
              class="office-ribbon__qa-btn xlsx-ribbon__icon-button"
              data-testid="xlsx-undo"
              :label="m.xlsx.ribbon.undo"
              size="icon-sm"
              :disabled="controlsDisabled || !controller.canUndo"
              @click="controller.undo?.()"
            >
              <OfficeIcon name="undo-2" :size="14" class="xlsx-ribbon__icon" />
            </OfficeIconButton>
            <OfficeIconButton
              class="office-ribbon__qa-btn xlsx-ribbon__icon-button"
              data-testid="xlsx-redo"
              :label="m.xlsx.ribbon.redo"
              size="icon-sm"
              :disabled="controlsDisabled || !controller.canRedo"
              @click="controller.redo?.()"
            >
              <OfficeIcon name="redo-2" :size="14" class="xlsx-ribbon__icon" />
            </OfficeIconButton>
            <span v-if="showReadOnlyControl" class="office-ribbon__qa-sep" aria-hidden="true" />
            <label
              v-if="showReadOnlyControl"
              class="xlsx-ribbon__readonly"
              :title="m.xlsx.ribbon.readOnlyTitle"
            >
              <input
                data-testid="xlsx-ribbon-read-only"
                type="checkbox"
                :checked="isReadOnly"
                @change="emit('update:readOnly', ($event.target as HTMLInputElement).checked)"
              />
              <span>{{ m.common.readOnly }}</span>
            </label>
          </template>
        </template>

        <template #meta>
          <!-- Editor / Ribbon mode: strictly clean GenOffice top-right -->
          <template v-if="officeRibbonVariant !== 'viewer'">
            <span class="office-ribbon__app-badge">{{ APP_BADGE }}</span>
            <span
              v-if="displayFileName"
              class="office-ribbon__file-name"
              :title="displayFileName"
            >{{ displayFileName }}</span>
            <button
              v-if="showInspectorToggle"
              type="button"
              class="office-ribbon__qa-labeled"
              :class="{ 'office-ribbon__qa-labeled--active': inspectorOpen }"
              :aria-label="m.common.chrome.inspector"
              :aria-pressed="inspectorOpen"
              :title="m.common.chrome.inspector"
              data-testid="office-ribbon-inspector-toggle"
              @click="emit('toggleInspector')"
            >
              <OfficeIcon name="sliders" :size="14" />
              <span>{{ m.common.chrome.inspector }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__qa-btn"
              :aria-label="collapsed ? m.common.chrome.expandRibbon : m.common.chrome.collapseRibbon"
              :aria-expanded="!collapsed"
              :title="collapsed ? m.common.chrome.expandRibbon : m.common.chrome.collapseRibbon"
              data-testid="office-ribbon-collapse-toggle"
              @click="collapsed = !collapsed"
            >
              <OfficeIcon :name="collapsed ? 'chevron-down' : 'chevron-up'" :size="14" />
            </button>
          </template>

          <!-- Viewer mode: clean single-row reading header -->
          <template v-else>
            <div class="xlsx-ribbon__search-wrap">
              <OfficeIconButton
                class="xlsx-ribbon__meta-btn"
                :label="m.xlsx.toolbar.search"
                size="icon-sm"
                data-testid="xlsx-search-toggle"
                :active="searchOpen"
                :aria-expanded="searchOpen"
                :disabled="searchDisabled"
                @click="toggleSearch"
              >
                <OfficeIcon name="search" :size="14" class="xlsx-ribbon__icon" />
              </OfficeIconButton>
            </div>

            <XlsxZoomCluster :controller="controller" preset="viewer" />

            <OfficeIconButton
              class="xlsx-ribbon__meta-btn"
              :label="themeToggleLabel"
              size="icon-sm"
              data-testid="xlsx-workbook-theme"
              :aria-pressed="isDark ? 'true' : 'false'"
              @click="emit('toggleTheme')"
            >
              <OfficeIcon :name="isDark ? 'sun' : 'moon'" :size="14" class="xlsx-ribbon__icon" />
            </OfficeIconButton>

            <div ref="actionsRoot" class="xlsx-ribbon__actions-wrap">
              <OfficeIconButton
                class="xlsx-ribbon__meta-btn"
                :label="m.xlsx.toolbar.moreActions"
                size="icon-sm"
                data-testid="xlsx-toolbar-actions"
                aria-haspopup="menu"
                :aria-expanded="actionsOpen || hostActionsOpen"
                :active="actionsOpen || hostActionsOpen"
                @click="toggleActions"
              >
                <OfficeIcon name="more-horizontal" :size="14" class="xlsx-ribbon__icon" />
              </OfficeIconButton>
              <div
                v-show="actionsOpen || hostActionsOpen"
                class="xlsx-ribbon__menu"
                role="menu"
                :aria-label="m.xlsx.toolbar.moreActions"
                data-testid="xlsx-toolbar-menu"
                @keydown="onMenuKeydown"
              >
                <div class="xlsx-ribbon__menu-label" role="presentation">
                  <span>{{ m.common.chrome.fileName }}</span>
                  <span class="xlsx-ribbon__menu-file">{{ displayFileName }}</span>
                </div>
                <div class="xlsx-ribbon__menu-separator" role="separator" />
                <div v-show="!hostActionsOpen" class="xlsx-ribbon__menu-section" role="presentation" data-testid="xlsx-toolbar-menu-primary">
                  <button
                    v-for="action in menuActions"
                    :key="action.testId ?? action.label"
                    v-show="!action.separator"
                    type="button"
                    class="xlsx-ribbon__menu-item"
                    :role="action.checked === undefined ? 'menuitem' : 'menuitemcheckbox'"
                    :aria-checked="action.checked === undefined ? undefined : action.checked"
                    :data-testid="action.testId"
                    :disabled="action.disabled"
                    @click="runAction(action)"
                  >
                    <OfficeIcon v-if="action.icon" :name="action.icon" :size="14" class="xlsx-ribbon__icon" />
                    <span>{{ action.label }}</span>
                  </button>
                </div>
                <div v-show="hostActionsOpen" class="xlsx-ribbon__menu-section" role="presentation" data-testid="xlsx-toolbar-host-menu">
                  <button
                    v-for="action in hostMenuActions"
                    :key="action.testId ?? action.label"
                    v-show="!action.separator"
                    type="button"
                    class="xlsx-ribbon__menu-item"
                    :role="action.checked === undefined ? 'menuitem' : 'menuitemcheckbox'"
                    :aria-checked="action.checked === undefined ? undefined : action.checked"
                    :data-testid="action.testId"
                    :disabled="action.disabled"
                    @click="runAction(action)"
                  >
                    <OfficeIcon v-if="action.icon" :name="action.icon" :size="14" class="xlsx-ribbon__icon" />
                    <span>{{ action.label }}</span>
                  </button>
                </div>
                <p
                  v-if="controller.lastExportWarning"
                  class="xlsx-ribbon__export-warning"
                  data-testid="xlsx-export-warning"
                  role="status"
                >{{ controller.lastExportWarning }}</p>
              </div>
            </div>

            <button
              v-if="showInspectorToggle"
              type="button"
              class="office-ribbon__qa-labeled"
              :class="{ 'office-ribbon__qa-labeled--active': inspectorOpen }"
              :aria-label="m.common.chrome.inspector"
              :aria-pressed="inspectorOpen"
              :title="m.common.chrome.inspector"
              data-testid="office-ribbon-inspector-toggle"
              @click="emit('toggleInspector')"
            >
              <OfficeIcon name="sliders" :size="14" />
              <span>{{ m.common.chrome.inspector }}</span>
            </button>
          </template>
        </template>

        <!-- ── Tab: Home (STRICTLY 5 airy GenOffice groups, ZERO <select>!) ── -->
        <template #group-clipboard>
          <div class="xlsx-ribbon__group-cluster">
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg xlsx-ribbon__icon-button"
              data-testid="xlsx-ribbon-paste"
              :disabled="controlsDisabled || !hasActiveCell"
              :aria-label="m.xlsx.ribbon.paste"
              :title="m.xlsx.ribbon.paste"
              @click="controller.pasteFromClipboard?.()"
            >
              <OfficeIcon name="clipboard-paste" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.paste }}</span>
            </button>
            <div class="office-ribbon__rows xlsx-ribbon__rows-1">
              <button
                type="button"
                class="office-ribbon__btn office-ribbon__btn--row xlsx-ribbon__icon-button"
                data-testid="xlsx-ribbon-copy"
                :disabled="controlsDisabled || !hasSelection"
                :aria-label="m.xlsx.ribbon.copy"
                :title="m.xlsx.ribbon.copy"
                @click="copySelection"
              >
                <OfficeIcon name="copy" :size="13" class="xlsx-ribbon__icon" />
                <span class="office-ribbon__btn-label">{{ shortLabels.copy }}</span>
              </button>
              <button
                type="button"
                class="office-ribbon__btn office-ribbon__btn--row xlsx-ribbon__icon-button"
                data-testid="xlsx-ribbon-cut"
                :disabled="controlsDisabled || !hasSelection"
                :aria-label="m.xlsx.ribbon.cut"
                :title="m.xlsx.ribbon.cut"
                @click="cutSelection"
              >
                <OfficeIcon name="scissors" :size="13" class="xlsx-ribbon__icon" />
                <span class="office-ribbon__btn-label">{{ shortLabels.cut }}</span>
              </button>
            </div>
          </div>
        </template>

        <template #group-cells>
          <div class="office-ribbon__rows xlsx-ribbon__rows-3">
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--row"
              :class="{ 'office-ribbon__btn--active': borderPopoverOpen }"
              data-testid="xlsx-ribbon-border-popover-toggle"
              :aria-expanded="borderPopoverOpen"
              :aria-label="m.xlsx.ribbon.borders"
              :title="m.xlsx.ribbon.cellBorders"
              :disabled="controlsDisabled"
              @click="toggleBorderPopover"
            >
              <OfficeIcon name="border-all" :size="13" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.borders }}</span>
              <OfficeIcon name="chevron-down" :size="10" class="office-ribbon__btn-caret" />
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--row"
              :class="{ 'office-ribbon__btn--active': mergeMenuOpen }"
              data-testid="xlsx-ribbon-merge-center"
              :disabled="controlsDisabled || !hasSelection"
              :aria-label="m.xlsx.ribbon.mergeAndCenter"
              :title="m.xlsx.ribbon.mergeAndCenter"
              :aria-haspopup="isEditorChrome ? 'menu' : undefined"
              :aria-expanded="isEditorChrome ? mergeMenuOpen : undefined"
              @click="onMergeClick"
            >
              <OfficeIcon name="merge-cells" :size="13" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.merge }}</span>
              <OfficeIcon v-if="isEditorChrome" name="chevron-down" :size="10" class="office-ribbon__btn-caret" />
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--row"
              data-testid="xlsx-ribbon-unmerge"
              :disabled="controlsDisabled || !hasSelection"
              :aria-label="m.xlsx.ribbon.unmerge"
              :title="m.xlsx.ribbon.unmerge"
              @click="controller.unmergeSelection?.()"
            >
              <OfficeIcon name="split-cells" :size="13" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.split }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--row"
              data-testid="xlsx-ribbon-insert-row-below"
              :disabled="controlsDisabled || !hasActiveCell"
              :aria-label="m.xlsx.ribbon.insertRowBelow"
              :title="m.xlsx.ribbon.insertRowBelow"
              @click="insertRow('below')"
            >
              <OfficeIcon name="row-insert-below" :size="13" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.insertRow }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--row"
              data-testid="xlsx-ribbon-insert-column-right"
              :disabled="controlsDisabled || !hasActiveCell"
              :aria-label="m.xlsx.ribbon.insertColumnRight"
              :title="m.xlsx.ribbon.insertColumnRight"
              @click="insertColumn('right')"
            >
              <OfficeIcon name="column-insert" :size="13" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.insertCol }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--row"
              data-testid="xlsx-ribbon-delete-row"
              :disabled="controlsDisabled || !hasActiveCell"
              :aria-label="m.xlsx.ribbon.deleteRow"
              :title="m.xlsx.ribbon.deleteRow"
              @click="deleteRow"
            >
              <OfficeIcon name="row-delete" :size="13" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.deleteRow }}</span>
            </button>
          </div>
        </template>

        <template #group-number>
          <div class="office-ribbon__rows xlsx-ribbon__rows-2">
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--row"
              :class="{ 'office-ribbon__btn--active': numberFormatValue === 'currency' }"
              data-testid="xlsx-ribbon-currency"
              :aria-pressed="numberFormatValue === 'currency'"
              :disabled="controlsDisabled"
              :aria-label="m.xlsx.ribbon.currency"
              :title="m.xlsx.ribbon.currency"
              @click="applyStyle(numberFormats.currency)"
            >
              <OfficeIcon name="currency-dollar" :size="13" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ m.xlsx.ribbon.currency }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--row"
              :class="{ 'office-ribbon__btn--active': numberFormatValue === 'percent' }"
              data-testid="xlsx-ribbon-percent"
              :aria-pressed="numberFormatValue === 'percent'"
              :disabled="controlsDisabled"
              :aria-label="m.xlsx.ribbon.percent"
              :title="m.xlsx.ribbon.percent"
              @click="applyStyle(numberFormats.percent)"
            >
              <OfficeIcon name="percent" :size="13" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ m.xlsx.ribbon.percent }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--row"
              :class="{ 'office-ribbon__btn--active': alignmentState.wrapText }"
              data-testid="xlsx-ribbon-wrap-text"
              :aria-pressed="alignmentState.wrapText"
              :disabled="controlsDisabled"
              :aria-label="m.xlsx.ribbon.wrapText"
              :title="m.xlsx.ribbon.wrapText"
              @click="applyAlignment({ wrapText: !alignmentState.wrapText })"
            >
              <OfficeIcon name="wrap-text" :size="13" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.wrap }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--row"
              :class="{ 'office-ribbon__btn--active': isInsideAutoFilter }"
              data-testid="xlsx-ribbon-filter-quick"
              :aria-pressed="isInsideAutoFilter"
              :disabled="controlsDisabled || !hasSelection"
              :aria-label="shortLabels.filter"
              :title="shortLabels.filter"
              @click="triggerFilterAction"
            >
              <OfficeIcon name="filter" :size="13" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.filter }}</span>
            </button>
          </div>
        </template>

        <template #group-charts-formulas>
          <div class="xlsx-ribbon__group-cluster">
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-chart-col"
              :disabled="controlsDisabled"
              :aria-label="shortLabels.colChart"
              :title="shortLabels.colChart"
              @click="emit('authoring', 'chart', { chartFamily: 'bar', mode: 'insert' })"
            >
              <OfficeIcon name="chart-column-increasing" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.colChart }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-chart-pie"
              :disabled="controlsDisabled"
              :aria-label="shortLabels.pieChart"
              :title="shortLabels.pieChart"
              @click="emit('authoring', 'chart', { chartFamily: 'pie', mode: 'insert' })"
            >
              <OfficeIcon name="chart-pie" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.pieChart }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              :class="{ 'office-ribbon__btn--active': fxPopoverOpen }"
              data-testid="xlsx-ribbon-functions"
              :disabled="controlsDisabled || !hasActiveCell"
              :aria-expanded="fxPopoverOpen"
              :aria-label="shortLabels.functions"
              :title="shortLabels.functions"
              @click="toggleFxPopover"
            >
              <OfficeIcon name="function" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.functions }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-autosum"
              :disabled="controlsDisabled || !hasActiveCell"
              :aria-label="shortLabels.autoSum"
              :title="shortLabels.autoSum"
              @click="insertAutoSum"
            >
              <OfficeIcon name="sigma" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.autoSum }}</span>
            </button>
          </div>
        </template>

        <template #group-view-panel>
          <div class="xlsx-ribbon__group-cluster">
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              :class="{ 'office-ribbon__btn--active': isFrozen }"
              data-testid="xlsx-ribbon-freeze-quick"
              :aria-pressed="isFrozen"
              :disabled="controlsDisabled || !hasActiveCell"
              :aria-label="shortLabels.freeze"
              :title="isFrozen ? m.xlsx.authoring.freeze.unfreeze : m.xlsx.authoring.freeze.freezeHere"
              @click="toggleFreeze"
            >
              <OfficeIcon name="snowflake" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.freeze }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              :class="{ 'office-ribbon__btn--active': !showGridLines }"
              data-testid="xlsx-ribbon-gridlines-quick"
              :aria-pressed="showGridLines"
              :aria-label="shortLabels.gridlines"
              :title="m.xlsx.authoring.pageSetup.printGridLines"
              @click="emit('toggleGridlines')"
            >
              <OfficeIcon name="grid-off" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.gridlines }}</span>
            </button>
            <button
              v-if="showInspectorToggle"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              :class="{ 'office-ribbon__btn--active': inspectorOpen }"
              data-testid="xlsx-ribbon-inspector-quick"
              :aria-pressed="inspectorOpen"
              :aria-label="m.common.chrome.inspector"
              :title="m.common.chrome.inspector"
              @click="emit('toggleInspector')"
            >
              <OfficeIcon name="sliders" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ m.common.chrome.inspector }}</span>
            </button>
          </div>
        </template>

        <!-- ── Tab: Insert ────────────────────────────────────────────── -->
        <template #group-insert>
          <div class="xlsx-ribbon__group-cluster" data-testid="xlsx-ribbon-authoring">
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-chart"
              :disabled="controlsDisabled"
              :aria-label="m.xlsx.authoring.chart.title"
              :title="m.xlsx.authoring.chart.title"
              @click="emit('authoring', 'chart', { chartFamily: 'bar', mode: 'insert' })"
            >
              <OfficeIcon name="chart-column-increasing" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.colChart }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-chart-line"
              :disabled="controlsDisabled"
              :aria-label="shortLabels.lineChart"
              :title="shortLabels.lineChart"
              @click="emit('authoring', 'chart', { chartFamily: 'line', mode: 'insert' })"
            >
              <OfficeIcon name="chart-line" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.lineChart }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-chart-pie-insert"
              :disabled="controlsDisabled"
              :aria-label="shortLabels.pieChart"
              :title="shortLabels.pieChart"
              @click="emit('authoring', 'chart', { chartFamily: 'pie', mode: 'insert' })"
            >
              <OfficeIcon name="chart-pie" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.pieChart }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-table"
              :disabled="controlsDisabled || !hasSelection"
              :aria-label="m.xlsx.authoring.table.title"
              :title="m.xlsx.authoring.table.title"
              @click="emit('authoring', 'table')"
            >
              <OfficeIcon name="table" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ m.xlsx.authoring.table.title }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-insert-pivot"
              :disabled="controlsDisabled || !hasWorkbook"
              :aria-label="m.xlsx.ribbon.insertPivotTable"
              :title="m.xlsx.ribbon.insertPivotTable"
              @click="emit('pivot', 'insert')"
            >
              <OfficeIcon name="cells" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ m.xlsx.ribbon.insertPivotTable }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              :class="{ 'office-ribbon__btn--active': pivotFieldsOpen }"
              data-testid="xlsx-ribbon-pivot-fields"
              :aria-pressed="pivotFieldsOpen"
              :disabled="!hasWorkbook"
              :aria-label="m.xlsx.ribbon.pivotFields"
              :title="m.xlsx.ribbon.pivotFields"
              @click="togglePivotFields"
            >
              <OfficeIcon name="columns" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ m.xlsx.ribbon.pivotFields }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-hyperlink"
              :disabled="controlsDisabled || !hasActiveCell"
              :aria-label="m.xlsx.authoring.hyperlink.title"
              :title="m.xlsx.authoring.hyperlink.title"
              @click="emit('authoring', 'hyperlink')"
            >
              <OfficeIcon name="link-2" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ m.xlsx.authoring.hyperlink.title }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-comment"
              :disabled="controlsDisabled || !hasActiveCell"
              :aria-label="m.xlsx.authoring.comment.title"
              :title="m.xlsx.authoring.comment.title"
              @click="emit('authoring', 'comment')"
            >
              <OfficeIcon name="message-square-plus" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ m.xlsx.authoring.comment.title }}</span>
            </button>
          </div>
        </template>

        <template #group-insert-structure>
          <div class="xlsx-ribbon__group-cluster">
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-insert-row-above"
              :disabled="controlsDisabled || !hasActiveCell"
              :aria-label="m.xlsx.ribbon.insertRowAbove"
              :title="m.xlsx.ribbon.insertRowAbove"
              @click="insertRow('above')"
            >
              <OfficeIcon name="row-insert-above" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.insertRowAbove }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-insert-column-left"
              :disabled="controlsDisabled || !hasActiveCell"
              :aria-label="m.xlsx.ribbon.insertColumnLeft"
              :title="m.xlsx.ribbon.insertColumnLeft"
              @click="insertColumn('left')"
            >
              <OfficeIcon name="column-insert" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.insertColLeft }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-delete-column"
              :disabled="controlsDisabled || !hasActiveCell"
              :aria-label="m.xlsx.ribbon.deleteColumn"
              :title="m.xlsx.ribbon.deleteColumn"
              @click="deleteColumn"
            >
              <OfficeIcon name="column-delete" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.deleteCol }}</span>
            </button>
          </div>
        </template>

        <!-- ── Tab: Formulas ──────────────────────────────────────────── -->
        <template #group-formulas>
          <div class="xlsx-ribbon__group-cluster">
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              :class="{ 'office-ribbon__btn--active': fxPopoverOpen }"
              data-testid="xlsx-ribbon-fx"
              :disabled="controlsDisabled || !hasActiveCell"
              :aria-expanded="fxPopoverOpen"
              :aria-label="shortLabels.insertFunction"
              :title="shortLabels.insertFunction"
              @click="toggleFxPopover"
            >
              <OfficeIcon name="function" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.insertFunction }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-sum"
              :disabled="controlsDisabled || !hasActiveCell"
              :aria-label="shortLabels.autoSum"
              :title="shortLabels.autoSum"
              @click="insertAutoSum"
            >
              <OfficeIcon name="sigma" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.autoSum }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-paste-special"
              :disabled="controlsDisabled || !hasSelection"
              :aria-label="m.xlsx.ribbon.pasteSpecial"
              :title="m.xlsx.ribbon.pasteSpecial"
              @click="emit('authoring', 'pasteSpecial')"
            >
              <OfficeIcon name="clipboard" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ m.xlsx.ribbon.pasteSpecial }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-number-format"
              :disabled="controlsDisabled"
              :aria-label="m.xlsx.ribbon.numberFormatDialog"
              :title="m.xlsx.ribbon.numberFormatDialog"
              @click="emit('authoring', 'numberFormat')"
            >
              <OfficeIcon name="hash" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ m.xlsx.ribbon.numberFormat }}</span>
            </button>
          </div>
        </template>

        <!-- ── Tab: Data ──────────────────────────────────────────────── -->
        <template #group-data>
          <div class="xlsx-ribbon__group-cluster">
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-sort"
              :disabled="controlsDisabled || !hasActiveCell"
              :aria-label="shortLabels.sort"
              :title="shortLabels.sort"
              @click="triggerSort()"
            >
              <OfficeIcon name="arrow-up-down" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.sort }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-sort-asc"
              :disabled="controlsDisabled || !hasActiveCell"
              :aria-label="m.xlsx.contextMenu.sortAscending"
              :title="m.xlsx.contextMenu.sortAscending"
              @click="triggerSort('ascending')"
            >
              <OfficeIcon name="arrow-up" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">A→Z</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-sort-desc"
              :disabled="controlsDisabled || !hasActiveCell"
              :aria-label="m.xlsx.contextMenu.sortDescending"
              :title="m.xlsx.contextMenu.sortDescending"
              @click="triggerSort('descending')"
            >
              <OfficeIcon name="arrow-down" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">Z→A</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              :class="{ 'office-ribbon__btn--active': isInsideAutoFilter }"
              data-testid="xlsx-ribbon-filter"
              :aria-pressed="isInsideAutoFilter"
              :disabled="controlsDisabled || !hasSelection"
              :aria-label="shortLabels.filter"
              :title="shortLabels.filter"
              @click="triggerFilterAction"
            >
              <OfficeIcon name="filter" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.filter }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-conditional"
              :disabled="controlsDisabled || !hasSelection"
              :aria-label="m.xlsx.authoring.conditional.title"
              :title="m.xlsx.authoring.conditional.title"
              @click="emit('authoring', 'conditional')"
            >
              <OfficeIcon name="layout-grid" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ m.xlsx.authoring.conditional.title }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-validation"
              :disabled="controlsDisabled || !hasSelection"
              :aria-label="m.xlsx.authoring.validation.title"
              :title="m.xlsx.authoring.validation.title"
              @click="emit('authoring', 'validation')"
            >
              <OfficeIcon name="circle-check" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ m.xlsx.authoring.validation.title }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-names"
              :disabled="controlsDisabled"
              :aria-label="m.xlsx.ribbon.nameManager"
              :title="m.xlsx.ribbon.nameManager"
              @click="emit('authoring', 'names')"
            >
              <OfficeIcon name="list" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ m.xlsx.ribbon.nameManager }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              :class="{ 'office-ribbon__btn--active': isFrozen }"
              data-testid="xlsx-ribbon-freeze"
              :aria-pressed="isFrozen"
              :disabled="controlsDisabled || !hasActiveCell"
              :aria-label="isFrozen ? m.xlsx.authoring.freeze.unfreeze : m.xlsx.authoring.freeze.freezeHere"
              :title="isFrozen ? m.xlsx.authoring.freeze.unfreeze : m.xlsx.authoring.freeze.freezeHere"
              @click="toggleFreeze"
            >
              <OfficeIcon name="snowflake" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.freeze }}</span>
            </button>
          </div>
        </template>

        <!-- ── Tab: View ──────────────────────────────────────────────── -->
        <template #group-view>
          <div class="xlsx-ribbon__group-cluster" data-testid="xlsx-ribbon-sheets">
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-page-setup"
              :disabled="controlsDisabled"
              :aria-label="m.xlsx.authoring.pageSetup.title"
              :title="m.xlsx.authoring.pageSetup.title"
              @click="emit('authoring', 'pageSetup')"
            >
              <OfficeIcon name="file-text" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ m.xlsx.authoring.pageSetup.title }}</span>
            </button>
            <button
              v-if="controller.activeSheet"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-print-preview"
              :aria-label="m.xlsx.toolbar.printPreview"
              :title="m.xlsx.toolbar.printPreview"
              @click="controller.openPrintPreview?.()"
            >
              <OfficeIcon name="printer" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ m.xlsx.toolbar.printPreview }}</span>
            </button>
            <button
              v-if="controller.activeSheet"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              :class="{ 'office-ribbon__btn--active': controller.isPageBreakPreview }"
              data-testid="xlsx-ribbon-page-breaks"
              :aria-pressed="Boolean(controller.isPageBreakPreview)"
              :aria-label="m.xlsx.toolbar.pageBreaks"
              :title="m.xlsx.toolbar.pageBreaks"
              @click="controller.setPageBreakPreview?.(!controller.isPageBreakPreview)"
            >
              <OfficeIcon name="columns-2" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ m.xlsx.toolbar.pageBreaks }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              :class="{ 'office-ribbon__btn--active': !showGridLines }"
              data-testid="xlsx-ribbon-gridlines"
              :aria-pressed="showGridLines"
              :aria-label="m.xlsx.authoring.pageSetup.printGridLines"
              :title="m.xlsx.authoring.pageSetup.printGridLines"
              @click="emit('toggleGridlines')"
            >
              <OfficeIcon name="grid-off" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.gridlines }}</span>
            </button>
            <button
              v-if="showInspectorToggle"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              :class="{ 'office-ribbon__btn--active': inspectorOpen }"
              data-testid="xlsx-ribbon-inspector"
              :aria-pressed="inspectorOpen"
              :aria-label="m.common.chrome.inspector"
              :title="m.common.chrome.inspector"
              @click="emit('toggleInspector')"
            >
              <OfficeIcon name="sliders" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ m.common.chrome.inspector }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              :class="{ 'office-ribbon__btn--active': searchOpen }"
              data-testid="xlsx-search-toggle"
              :disabled="searchDisabled"
              :aria-label="m.xlsx.toolbar.search"
              :title="m.xlsx.toolbar.search"
              @click="toggleSearch"
            >
              <OfficeIcon name="search" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ m.xlsx.toolbar.search }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              :class="{ 'office-ribbon__btn--active': isDark }"
              data-testid="xlsx-workbook-theme"
              :aria-pressed="isDark ? 'true' : 'false'"
              :aria-label="themeToggleLabel"
              :title="themeToggleLabel"
              @click="emit('toggleTheme')"
            >
              <OfficeIcon :name="isDark ? 'sun' : 'moon'" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ shortLabels.theme }}</span>
            </button>
          </div>
        </template>

        <template #group-view-file>
          <div class="xlsx-ribbon__group-cluster">
            <button
              v-if="showUpload"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-upload"
              :aria-label="m.xlsx.toolbar.upload"
              :title="m.xlsx.toolbar.upload"
              @click="emit('upload')"
            >
              <OfficeIcon name="upload" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ m.xlsx.toolbar.upload }}</span>
            </button>
            <button
              v-if="controller.canDownload"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-download"
              :aria-label="m.xlsx.toolbar.download"
              :title="m.xlsx.toolbar.download"
              @click="controller.download?.()"
            >
              <OfficeIcon name="download" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ m.xlsx.toolbar.download }}</span>
            </button>
            <button
              v-if="controller.canExport"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg"
              data-testid="xlsx-ribbon-export"
              :aria-label="m.xlsx.toolbar.export"
              :title="m.xlsx.toolbar.export"
              @click="controller.exportXlsx?.()"
            >
              <OfficeIcon name="save" :size="18" class="xlsx-ribbon__icon" />
              <span class="office-ribbon__btn-label">{{ m.xlsx.toolbar.export }}</span>
            </button>
            <OfficeIconButton
              data-testid="xlsx-ribbon-add-sheet"
              class="xlsx-ribbon__icon-button"
              :label="m.xlsx.toolbar.addSheet"
              size="icon-sm"
              :disabled="controlsDisabled"
              @click="controller.addSheet?.()"
            >
              <OfficeIcon name="plus" :size="14" class="xlsx-ribbon__icon" />
            </OfficeIconButton>
            <OfficeIconButton
              data-testid="xlsx-ribbon-remove-sheet"
              class="xlsx-ribbon__icon-button"
              :label="m.xlsx.toolbar.removeSheet"
              size="icon-sm"
              :disabled="controlsDisabled || sheetTabs.length <= 1"
              @click="controller.removeActiveSheet?.()"
            >
              <OfficeIcon name="trash" :size="14" class="xlsx-ribbon__icon" />
            </OfficeIconButton>
            <select
              class="office-ui office-ribbon__select xlsx-ribbon__sheet-select"
              data-testid="xlsx-ribbon-sheet-select"
              :aria-label="m.xlsx.toolbar.activeSheet"
              :value="String(controller.activeTabIndex ?? 0)"
              :disabled="!hasWorkbook"
              @change="selectSheetTab"
            >
              <option
                v-for="(tab, index) in sheetTabs"
                :key="`${tab.kind}:${tab.name}:${index}`"
                :value="String(index)"
              >{{ tab.name }}</option>
            </select>
            <XlsxZoomCluster :controller="controller" :preset="isEditorChrome ? 'editor' : 'viewer'" />
          </div>
        </template>

        <template v-if="$slots.subbar" #subbar>
          <slot name="subbar" />
        </template>
      </OfficeRibbon>

      <!-- Floating Borders Popover (outside card overflow so never clipped) -->
      <div
        v-if="borderPopoverOpen"
        ref="borderPopoverRef"
        class="xlsx-ribbon__border-popover"
        :style="popoverAnchorStyle"
        data-testid="xlsx-ribbon-border-popover"
      >
        <div class="xlsx-ribbon__border-grid">
          <button
            v-for="item in borderPopoverIcons"
            :key="item.preset"
            type="button"
            class="xlsx-ribbon__border-tile"
            :title="borderLabels[item.preset]"
            :data-testid="item.preset === 'all' ? 'xlsx-ribbon-borders-all' : `xlsx-border-tile-${item.preset}`"
            @click="applyBorders(item.preset); borderPopoverOpen = false"
          >
            <OfficeIcon :name="item.icon" :size="18" />
            <span>{{ borderLabels[item.preset] }}</span>
          </button>
        </div>
        <div class="xlsx-ribbon__border-controls">
          <select
            data-testid="xlsx-ribbon-border-preset"
            class="office-ui office-ribbon__select xlsx-ribbon__borders"
            :value="''"
            :aria-label="m.xlsx.ribbon.borders"
            :title="m.xlsx.ribbon.borders"
            :disabled="controlsDisabled"
            @change="applyBorderPreset"
          >
            <option value="">{{ m.xlsx.ribbon.borders }}</option>
            <option v-for="preset in borderPresets" :key="preset" :value="preset">{{ borderLabels[preset] }}</option>
          </select>
          <label class="office-ribbon__color-btn xlsx-ribbon__color" :title="m.xlsx.ribbon.borderColor">
            <OfficeIcon name="baseline" :size="14" class="xlsx-ribbon__icon" />
            <i class="office-ribbon__color-swatch" :style="{ backgroundColor: borderColor }" />
            <input
              v-model="borderColor"
              data-testid="xlsx-ribbon-border-color"
              type="color"
              :aria-label="m.xlsx.ribbon.borderColor"
              :disabled="controlsDisabled"
              @change="applyBorderColor"
            />
          </label>
        </div>
        <XlsxBorderColorPanel
          :color="borderColor"
          @change="onBorderColorPanelChange"
        />
      </div>

      <!-- Floating Merge Menu (editor mode) -->
      <div
        v-if="mergeMenuOpen && isEditorChrome"
        ref="mergeMenuRef"
        class="xlsx-ribbon__menu xlsx-ribbon__merge-menu"
        :style="popoverAnchorStyle"
        role="menu"
        data-testid="xlsx-ribbon-merge-menu"
        :aria-label="m.xlsx.ribbon.mergeAndCenter"
      >
        <button
          v-for="item in mergeMenuItems"
          :key="item.id"
          type="button"
          role="menuitem"
          class="xlsx-ribbon__menu-item"
          :data-testid="item.testId"
          :disabled="item.disabled"
          @click="item.onSelect(); mergeMenuOpen = false"
        >
          <OfficeIcon :name="item.icon" :size="14" class="xlsx-ribbon__icon" />
          <span>{{ item.label }}</span>
        </button>
      </div>

      <!-- Floating Quick Functions Popover -->
      <div
        v-if="fxPopoverOpen"
        ref="fxPopoverRef"
        class="xlsx-ribbon__fx-popover"
        :style="popoverAnchorStyle"
        data-testid="xlsx-ribbon-fx-popover"
      >
        <button
          v-for="fn in quickFunctions"
          :key="fn"
          type="button"
          class="xlsx-ribbon__fx-pill"
          :data-testid="`xlsx-fx-${fn.toLowerCase()}`"
          @click="insertFunction(fn)"
        >
          <code>{{ fn }}</code>
        </button>
      </div>

      <!-- Floating Search & Replace Panel (Ctrl+F / View Search / Viewer Search) -->
      <div
        v-if="searchOpen"
        class="xlsx-ribbon__search-panel"
        data-testid="xlsx-search-panel"
      >
        <OfficeFindBar
          ref="findBarRef"
          :query="searchQuery"
          :status="searchState.status"
          :active-index="searchState.activeIndex"
          :result-count="results.length"
          input-test-id="xlsx-search-input"
          :placeholder="m.xlsx.toolbar.searchPlaceholder"
          :case-sensitive="searchCaseSensitive ?? false"
          :whole-word="searchWholeWord ?? false"
          :regex="searchRegex ?? false"
          :show-replace="!isReadOnly"
          :replacement="replaceText"
          :replace-disabled="!canReplace"
          :replace-all-disabled="!canReplaceAll"
          :replace-status="replaceStatus"
          @update:query="onSearchQuery"
          @update:case-sensitive="onSearchOption('caseSensitive', $event)"
          @update:whole-word="onSearchOption('wholeWord', $event)"
          @update:regex="onSearchOption('regex', $event)"
          @update:replacement="replaceText = $event"
          @previous="selectRelativeResult(-1)"
          @next="selectRelativeResult(1)"
          @close="closeSearch"
          @replace="replaceActiveMatch"
          @replace-all="replaceAllMatches"
        />
        <div v-if="!isReadOnly" class="xlsx-ribbon__replace-options">
          <label class="xlsx-ribbon__replace-option">
            <input
              type="checkbox"
              data-testid="xlsx-replace-whole-cell"
              :checked="replaceWholeCell"
              @change="replaceWholeCell = ($event.target as HTMLInputElement).checked"
            />
            <span>{{ m.common.search.wholeCell }}</span>
          </label>
          <label class="xlsx-ribbon__replace-option">
            <input
              type="checkbox"
              data-testid="xlsx-replace-formulas"
              :checked="replaceFormulas"
              @change="replaceFormulas = ($event.target as HTMLInputElement).checked"
            />
            <span>{{ m.common.search.formulas }}</span>
          </label>
        </div>
        <div v-if="results.length" class="xlsx-ribbon__search-results">
          <button
            v-for="(result, index) in results"
            :key="`${result.workbookSheetIndex}:${result.address}:${result.start}:${index}`"
            type="button"
            class="xlsx-ribbon__search-result"
            :class="{ 'xlsx-ribbon__search-result--active': index === searchState.activeIndex }"
            @click="selectResult(index)"
          >
            <strong>{{ result.sheetName }}!{{ result.address }}</strong>
            <span>
              {{ result.text.slice(0, result.start) }}<mark>{{ result.text.slice(result.start, result.end) }}</mark>{{ result.text.slice(result.end) }}
            </span>
          </button>
        </div>
      </div>
    </div>
  </OfficeThemeProvider>
</template>

<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, ref, watch, type CSSProperties } from "vue";
import { formatOfficeMessage } from "@arcships/office-interaction";
import {
  type XlsxBorderPreset,
  type XlsxCellAddress,
  type XlsxCellAlignmentInput,
  type XlsxCellStyleInput,
  type XlsxResolvedCellStyle,
  type XlsxViewerController,
} from "@arcships/xlsx-core";
import {
  OfficeFindBar,
  OfficeIcon,
  OfficeIconButton,
  OfficeRibbon,
  OfficeThemeProvider,
  type OfficeIconName,
  type OfficeRibbonItem,
  type OfficeRibbonTab,
  type OfficeRibbonVariant,
} from "@arcships/vue-ui";
import { classifyNumberFormat } from "../composables/cell-input";
import { DEFAULT_BORDER_COLOR_HEX, XLSX_BORDER_PRESETS } from "../composables/border-presets";
import { columnLabel } from "../composables/selection";
import { useXlsxSearch, type XlsxSearchOptions, type XlsxSurfaceSearch } from "../composables/useXlsxSearch";
import { useXlsxMessages } from "../i18n";
import type { XlsxAuthoringDialogKind, XlsxAuthoringDialogOptions } from "./authoring-dialog";
import XlsxBorderColorPanel from "./XlsxBorderColorPanel.vue";
import XlsxZoomCluster from "./XlsxZoomCluster.vue";

type XlsxControllerExtensions = XlsxViewerController & {
  sortActiveColumn?: (direction: "ascending" | "descending") => boolean;
  toggleSelectionAutoFilter?: () => boolean;
  createPivotSummarySheet?: () => boolean;
  requestCellEdit?: (cell: XlsxCellAddress, initialValue?: string) => boolean;
};

const props = withDefaults(defineProps<{
  controller: XlsxViewerController;
  isDark?: boolean;
  readOnly?: boolean;
  /**
   * `ribbon` (default) renders the 5-tab Design System v2 `OfficeRibbon`.
   * `viewer` renders the single-row `OfficeRibbon` reading header.
   * `editor` renders the 5-tab ribbon in editor mode (clean `#meta`, merge
   * split dropdown, airy 5-group Home card with zero `<select>` boxes).
   */
  variant?: "viewer" | "editor" | "ribbon";
  chromeVariant?: "viewer" | "editor";
  search?: XlsxSurfaceSearch;
  showUpload?: boolean;
  showInspectorToggle?: boolean;
  inspectorOpen?: boolean;
  showGridLines?: boolean;
  showReadOnlyToggle?: boolean;
  isMobile?: boolean;
  activeTab?: string;
}>(), {
  isDark: false,
  readOnly: undefined,
  variant: "ribbon",
  chromeVariant: undefined,
  search: undefined,
  showUpload: false,
  showInspectorToggle: false,
  inspectorOpen: false,
  showGridLines: true,
  showReadOnlyToggle: undefined,
  isMobile: false,
  activeTab: undefined,
});

const emit = defineEmits<{
  authoring: [kind: XlsxAuthoringDialogKind, options?: XlsxAuthoringDialogOptions];
  startFormulaEdit: [cell: XlsxCellAddress, initialValue: string];
  pivot: [action: "insert" | "fields"];
  "update:readOnly": [value: boolean];
  "update:activeTab": [tab: string];
  toggleTheme: [];
  toggleInspector: [];
  toggleGridlines: [];
  upload: [];
  searchClose: [];
}>();

const m = useXlsxMessages();
const APP_BADGE = "XLSX";

const shortLabels = computed(() => m.value.xlsx.refine);

const quickFunctions = ["SUM", "AVERAGE", "XLOOKUP", "SUMIFS", "IFERROR"] as const;

const isEditorChrome = computed(
  () => props.chromeVariant === "editor" || props.variant === "editor",
);
const officeRibbonVariant = computed<OfficeRibbonVariant>(
  () => (props.variant === "viewer" ? "viewer" : "ribbon"),
);
const showReadOnlyControl = computed(
  () => props.showReadOnlyToggle ?? !isEditorChrome.value,
);

const ribbonRootRef = ref<HTMLElement | null>(null);
const borderPopoverRef = ref<HTMLElement | null>(null);
const mergeMenuRef = ref<HTMLElement | null>(null);
const fxPopoverRef = ref<HTMLElement | null>(null);
const internalActiveTab = ref(props.activeTab ?? "home");
const currentTab = computed(() => props.activeTab ?? internalActiveTab.value);
const collapsed = ref(false);
const borderPopoverOpen = ref(false);
const mergeMenuOpen = ref(false);
const fxPopoverOpen = ref(false);
const popoverAnchor = ref<{ left: number; top: number }>({ left: 12, top: 102 });
const pivotFieldsOpen = ref(false);
const lastSortDirection = ref<"ascending" | "descending">("descending");

const popoverAnchorStyle = computed<CSSProperties>(() => ({
  left: `${popoverAnchor.value.left}px`,
  top: `${popoverAnchor.value.top}px`,
}));

function clampPopoverLeft(rawLeft: number, width: number, rootWidth: number): number {
  if (!(rootWidth > 0)) return Math.max(8, Math.round(rawLeft));
  const maxLeft = Math.max(8, Math.round(rootWidth - width - 8));
  return Math.min(Math.max(8, Math.round(rawLeft)), maxLeft);
}

function captureAnchor(event?: Event, estimatedWidth = 260, popoverRef?: { value: HTMLElement | null }): void {
  const trigger = event?.currentTarget as HTMLElement | null | undefined;
  const root = ribbonRootRef.value;
  if (!trigger || !root || typeof trigger.getBoundingClientRect !== "function" || typeof root.getBoundingClientRect !== "function") {
    popoverAnchor.value = { left: 12, top: 102 };
    return;
  }
  const tRect = trigger.getBoundingClientRect();
  const rRect = root.getBoundingClientRect();
  const rawLeft = tRect.left - rRect.left;
  popoverAnchor.value = {
    left: clampPopoverLeft(rawLeft, estimatedWidth, rRect.width),
    top: Math.max(40, Math.round(tRect.bottom - rRect.top + 6)),
  };
  if (popoverRef) {
    void nextTick(() => {
      const pop = popoverRef.value;
      if (!pop || typeof pop.getBoundingClientRect !== "function") return;
      const pRect = pop.getBoundingClientRect();
      if (!(pRect.width > 0)) return;
      popoverAnchor.value = {
        left: clampPopoverLeft(rawLeft, pRect.width, rRect.width),
        top: popoverAnchor.value.top,
      };
    });
  }
}

function closePopovers(): void {
  borderPopoverOpen.value = false;
  mergeMenuOpen.value = false;
  fxPopoverOpen.value = false;
}

function setActiveTab(tab: string): void {
  internalActiveTab.value = tab;
  closePopovers();
  emit("update:activeTab", tab);
}

function toggleBorderPopover(event?: Event): void {
  const next = !borderPopoverOpen.value;
  closePopovers();
  if (next) {
    captureAnchor(event, 280, borderPopoverRef);
    borderPopoverOpen.value = true;
  }
}

function toggleFxPopover(event?: Event): void {
  const next = !fxPopoverOpen.value;
  closePopovers();
  if (next) {
    captureAnchor(event, 300, fxPopoverRef);
    fxPopoverOpen.value = true;
  }
}

function onMergeClick(event?: Event): void {
  if (isEditorChrome.value) {
    const next = !mergeMenuOpen.value;
    closePopovers();
    if (next) {
      captureAnchor(event, 200, mergeMenuRef);
      mergeMenuOpen.value = true;
    }
    return;
  }
  mergeAndCenter();
}

const mobileQuickActions = computed<OfficeRibbonItem[]>(() => [
  { id: "paste", label: shortLabels.value.paste, icon: "clipboard-paste", testId: "xlsx-ribbon-paste", disabled: controlsDisabled.value || !hasActiveCell.value },
  { id: "copy", label: shortLabels.value.copy, icon: "copy", testId: "xlsx-ribbon-copy", disabled: controlsDisabled.value || !hasSelection.value },
  { id: "cut", label: shortLabels.value.cut, icon: "scissors", testId: "xlsx-ribbon-cut", disabled: controlsDisabled.value || !hasSelection.value },
  { id: "wrap", label: shortLabels.value.wrap, icon: "wrap-text", active: alignmentState.value.wrapText, pressed: alignmentState.value.wrapText, disabled: controlsDisabled.value },
  { id: "merge", label: shortLabels.value.merge, icon: "merge-cells", disabled: controlsDisabled.value || !hasSelection.value },
  { id: "borders", label: shortLabels.value.borders, icon: "border-all", disabled: controlsDisabled.value },
  { id: "chart", label: shortLabels.value.colChart, icon: "chart-column-increasing", disabled: controlsDisabled.value },
  { id: "autosum", label: shortLabels.value.autoSum, icon: "sigma", disabled: controlsDisabled.value || !hasActiveCell.value },
  { id: "comment", label: m.value.xlsx.authoring.comment.title, icon: "message-square-plus", disabled: controlsDisabled.value || !hasActiveCell.value },
  { id: "freeze", label: shortLabels.value.freeze, icon: "snowflake", active: isFrozen.value, pressed: isFrozen.value, disabled: controlsDisabled.value || !hasActiveCell.value },
  { id: "gridlines", label: shortLabels.value.gridlines, icon: "grid-off", active: !props.showGridLines, pressed: props.showGridLines },
  { id: "search", label: m.value.xlsx.toolbar.search, icon: "search", disabled: searchDisabled.value },
]);

function onMobileCommand(id: string): void {
  switch (id) {
    case "undo": props.controller.undo?.(); break;
    case "redo": props.controller.redo?.(); break;
    case "paste": props.controller.pasteFromClipboard?.(); break;
    case "cut": cutSelection(); break;
    case "copy": copySelection(); break;
    case "wrap": applyAlignment({ wrapText: !alignmentState.value.wrapText }); break;
    case "merge": mergeAndCenter(); break;
    case "borders": applyBorders("all"); break;
    case "chart": emit("authoring", "chart", { chartFamily: "bar", mode: "insert" }); break;
    case "autosum": insertAutoSum(); break;
    case "comment": emit("authoring", "comment"); break;
    case "freeze": toggleFreeze(); break;
    case "gridlines": emit("toggleGridlines"); break;
    case "search": toggleSearch(); break;
    default: break;
  }
}

const ribbonTabs = computed<OfficeRibbonTab[]>(() => [
  {
    id: "home",
    label: m.value.common.chrome.tabHome,
    groups: [
      { id: "clipboard", label: m.value.common.chrome.groupClipboard },
      { id: "cells", label: shortLabels.value.groupCellsBorders },
      { id: "number", label: shortLabels.value.groupNumberLayout },
      { id: "charts-formulas", label: shortLabels.value.groupChartsFormulas },
      { id: "view-panel", label: shortLabels.value.groupViewPanel },
    ],
  },
  {
    id: "insert",
    label: m.value.common.chrome.tabInsert,
    groups: [
      { id: "insert", label: m.value.common.chrome.groupInsert },
      { id: "insert-structure", label: shortLabels.value.groupStructure },
    ],
  },
  {
    id: "formulas",
    label: shortLabels.value.tabFormulas,
    groups: [
      { id: "formulas", label: shortLabels.value.tabFormulas },
    ],
  },
  {
    id: "data",
    label: m.value.common.chrome.tabData,
    groups: [
      { id: "data", label: m.value.common.chrome.groupData },
    ],
  },
  {
    id: "view",
    label: m.value.common.chrome.tabView,
    groups: [
      { id: "view", label: m.value.common.chrome.groupView },
      { id: "view-file", label: shortLabels.value.groupFile },
    ],
  },
]);

const ribbonClasses = computed(() => {
  const classes = ["xlsx-ribbon"];
  if (props.isDark) classes.push("xlsx-ribbon--dark");
  if (isEditorChrome.value) classes.push("xlsx-ribbon--editor");
  if (officeRibbonVariant.value === "viewer") classes.push("xlsx-ribbon--viewer");
  return classes.join(" ");
});

const borderColor = ref(`#${DEFAULT_BORDER_COLOR_HEX.toLowerCase()}`);
const lastBorderPreset = ref<XlsxBorderPreset>("all");
const borderPresets = XLSX_BORDER_PRESETS;
const borderLabels = computed<Record<XlsxBorderPreset, string>>(() => ({
  all: m.value.xlsx.ribbon.allBorders,
  bottom: m.value.xlsx.ribbon.bottomBorder,
  left: m.value.xlsx.ribbon.leftBorder,
  none: m.value.xlsx.ribbon.noBorders,
  outside: m.value.xlsx.ribbon.outsideBorders,
  right: m.value.xlsx.ribbon.rightBorder,
  top: m.value.xlsx.ribbon.topBorder,
}));
const borderPopoverIcons: Array<{ preset: XlsxBorderPreset; icon: OfficeIconName }> = [
  { preset: "all", icon: "border-all" },
  { preset: "top", icon: "border-top" },
  { preset: "bottom", icon: "border-bottom" },
  { preset: "left", icon: "border-left" },
  { preset: "right", icon: "border-right" },
  { preset: "none", icon: "border-none" },
];

const displayFileName = computed(() => props.controller.displayFileName ?? "");
const hasWorkbook = computed(() => (props.controller.tabs?.length ?? 0) > 0);
const hasSelection = computed(() => Boolean(props.controller.selection));
const hasActiveCell = computed(() => Boolean(props.controller.activeCell));
const isFrozen = computed(() => Boolean(props.controller.freezePanes));
const isInsideAutoFilter = computed(() => {
  void props.controller.revision;
  const cell = props.controller.activeCell;
  if (!cell) return false;
  return Boolean(
    props.controller.autoFilterRanges?.some(
      (r) =>
        cell.row >= r.start.row &&
        cell.row <= r.end.row &&
        cell.col >= r.start.col &&
        cell.col <= r.end.col,
    ),
  );
});
const isReadOnly = computed(
  () =>
    props.readOnly === true ||
    props.controller.isEditingLocked === true ||
    (props.readOnly === undefined && props.controller.readOnly === true),
);
const controlsDisabled = computed(() => isReadOnly.value || !hasWorkbook.value);
const canSaveOrExport = computed(
  () => Boolean(props.controller.canExport || props.controller.canDownload),
);
const saveActionLabel = computed(() =>
  props.controller.canExport ? m.value.xlsx.toolbar.export : m.value.xlsx.toolbar.download,
);
const searchDisabled = computed(
  () =>
    Boolean(props.controller.isLoading) ||
    Boolean(props.controller.error) ||
    !hasWorkbook.value,
);
const themeToggleLabel = computed(() =>
  props.isDark ? m.value.xlsx.toolbar.useLightWorkbook : m.value.xlsx.toolbar.useDarkWorkbook,
);

function saveOrExport(): void {
  if (props.controller.canExport) props.controller.exportXlsx?.();
  else if (props.controller.canDownload) props.controller.download?.();
}

function asRecord(value: unknown): Record<string, unknown> {
  return value && typeof value === "object" ? (value as Record<string, unknown>) : {};
}

const activeCellStyle = computed<XlsxResolvedCellStyle>(() => {
  void props.controller.revision;
  const cell = props.controller.activeCell;
  const sheet = props.controller.activeSheet;
  if (!cell || !sheet) return {};

  if (!props.controller.isWorkerBacked) {
    const worksheet = props.controller.getActiveWorksheet?.();
    if (worksheet) {
      try {
        const style = worksheet.getCellStyleAt(cell.row, cell.col) as XlsxResolvedCellStyle | null | undefined;
        if (style) return style;
      } catch {
        // Fallback below.
      } finally {
        worksheet.free?.();
      }
    }
  }

  const rowStyleId = sheet.rowStyleIds[cell.row];
  const columnStyleId = sheet.colStyleIds[cell.col];
  return sheet.styleById[rowStyleId ?? columnStyleId ?? -1] ?? {};
});

const activeAlignment = computed(() => asRecord(activeCellStyle.value.alignment));
const alignmentState = computed(() => ({
  horizontal: typeof activeAlignment.value.horizontal === "string" ? activeAlignment.value.horizontal : "general",
  vertical: typeof activeAlignment.value.vertical === "string" ? activeAlignment.value.vertical : "bottom",
  wrapText: activeAlignment.value.wrapText === true,
}));
const numberFormatValue = computed(() => {
  switch (classifyNumberFormat(asRecord(activeCellStyle.value.numberFormat))) {
    case "percent": return "percent";
    case "currency": return "currency";
    case "date":
    case "time": return "date";
    case "text": return "text";
    case "general": return "general";
    default: return "number";
  }
});

const numberFormats = {
  general: { numberFormat: { formatType: "general" as const } },
  number: { numberFormat: { formatType: "custom" as const, formatString: "#,##0.00" } },
  currency: { numberFormat: { formatType: "custom" as const, formatString: "$#,##0.00" } },
  percent: { numberFormat: { formatType: "custom" as const, formatString: "0.00%" } },
  date: { numberFormat: { formatType: "custom" as const, formatString: "m/d/yyyy" } },
  text: { numberFormat: { formatType: "custom" as const, formatString: "@" } },
};

function applyStyle(style: XlsxCellStyleInput): void {
  if (isReadOnly.value || !props.controller.activeCell) return;
  if (props.controller.selection) props.controller.setRangeStyle(props.controller.selection, style);
  else props.controller.setSelectedCellStyle(style);
}

function toggleFreeze(): void {
  if (isReadOnly.value) return;
  props.controller.toggleFreezePanesAtActiveCell?.();
}

function togglePivotFields(): void {
  pivotFieldsOpen.value = !pivotFieldsOpen.value;
  emit("pivot", "fields");
}

function applyAlignment(alignment: XlsxCellAlignmentInput): void {
  applyStyle({ alignment });
}

function applyBorders(preset: XlsxBorderPreset = "all"): void {
  if (isReadOnly.value) return;
  lastBorderPreset.value = preset;
  const color = { colorType: "rgb" as const, hex: borderColor.value.slice(1).toUpperCase() };
  if (typeof props.controller.setSelectionBorders === "function") {
    props.controller.setSelectionBorders({ preset, color });
    return;
  }
  if (preset !== "all") return;
  const edge = { style: "thin" as const, color };
  applyStyle({ border: { top: edge, right: edge, bottom: edge, left: edge } });
}

function applyBorderPreset(event: Event): void {
  const select = event.target as HTMLSelectElement | null;
  const preset = (select?.value ?? "") as XlsxBorderPreset | "";
  if (!preset) return;
  applyBorders(preset);
  if (select) select.value = "";
}

function applyBorderColor(): void {
  applyBorders(lastBorderPreset.value);
}

function onBorderColorPanelChange(value: string): void {
  borderColor.value = value;
  applyBorders(lastBorderPreset.value);
}

function mergeAndCenter(): void {
  if (isReadOnly.value) return;
  props.controller.mergeAndCenterSelection?.();
}

function readCellText(cell: XlsxCellAddress): string {
  const value = props.controller.getCellDisplayValue?.(cell);
  return typeof value === "string" ? value.trim() : "";
}

function isCellEmpty(cell: XlsxCellAddress): boolean {
  const formula = props.controller.getCellFormula?.(cell);
  if (typeof formula === "string" && formula.trim().length > 0) return false;
  return readCellText(cell) === "";
}

function isNumericCell(cell: XlsxCellAddress): boolean {
  const text = readCellText(cell);
  if (!text) return false;
  const normalized = text
    .replace(/^\((.+)\)$/, "-$1")
    .replace(/[$€£¥,\s%]/g, "");
  if (!normalized || !/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(normalized)) {
    return false;
  }
  return Number.isFinite(Number(normalized));
}

function formatRangeRef(start: XlsxCellAddress, end: XlsxCellAddress): string {
  const startAddr = `${columnLabel(start.col)}${start.row + 1}`;
  const endAddr = `${columnLabel(end.col)}${end.row + 1}`;
  return startAddr === endAddr ? startAddr : `${startAddr}:${endAddr}`;
}

function findAdjacentNumericRange(cell: XlsxCellAddress): { start: XlsxCellAddress; end: XlsxCellAddress } | null {
  let top = cell.row - 1;
  while (top >= 0 && isNumericCell({ row: top, col: cell.col })) {
    top -= 1;
  }
  const firstAbove = top + 1;
  if (firstAbove <= cell.row - 1) {
    return {
      start: { row: firstAbove, col: cell.col },
      end: { row: cell.row - 1, col: cell.col },
    };
  }

  let left = cell.col - 1;
  while (left >= 0 && isNumericCell({ row: cell.row, col: left })) {
    left -= 1;
  }
  const firstLeft = left + 1;
  if (firstLeft <= cell.col - 1) {
    return {
      start: { row: cell.row, col: firstLeft },
      end: { row: cell.row, col: cell.col - 1 },
    };
  }

  return null;
}

function writeCellFormula(cell: XlsxCellAddress, formula: string): void {
  if (typeof props.controller.setCellFormula === "function") {
    props.controller.setCellFormula(cell, formula);
    return;
  }
  props.controller.setSelectedFormula?.(formula);
}

function beginFormulaEdit(cell: XlsxCellAddress, initialValue: string): void {
  const ext = props.controller as XlsxControllerExtensions;
  if (typeof ext.requestCellEdit === "function") {
    ext.requestCellEdit(cell, initialValue);
    return;
  }
  emit("startFormulaEdit", cell, initialValue);
}

function insertFunction(name: string): void {
  fxPopoverOpen.value = false;
  if (controlsDisabled.value || !props.controller.activeCell) return;
  const cell = props.controller.activeCell;
  if ((name === "SUM" || name === "AVERAGE") && isCellEmpty(cell)) {
    const adjacent = findAdjacentNumericRange(cell);
    if (adjacent) {
      writeCellFormula(cell, `=${name}(${formatRangeRef(adjacent.start, adjacent.end)})`);
      return;
    }
  }
  beginFormulaEdit(cell, `=${name}(`);
}

function insertAutoSum(): void {
  if (controlsDisabled.value || !props.controller.activeCell) return;
  const cell = props.controller.activeCell;
  const sel = props.controller.selection;
  if (sel && (sel.start.row !== sel.end.row || sel.start.col !== sel.end.col)) {
    const startRow = Math.min(sel.start.row, sel.end.row);
    const endRow = Math.max(sel.start.row, sel.end.row);
    const startCol = Math.min(sel.start.col, sel.end.col);
    const endCol = Math.max(sel.start.col, sel.end.col);

    let bottomRowEmpty = endRow > startRow;
    if (bottomRowEmpty) {
      for (let col = startCol; col <= endCol; col += 1) {
        if (!isCellEmpty({ row: endRow, col })) {
          bottomRowEmpty = false;
          break;
        }
      }
    }

    const targetRow = bottomRowEmpty ? endRow : endRow + 1;
    const dataEndRow = bottomRowEmpty ? endRow - 1 : endRow;
    let firstWrittenCol: number | null = null;

    for (let col = startCol; col <= endCol; col += 1) {
      let hasNumeric = false;
      for (let row = startRow; row <= dataEndRow; row += 1) {
        if (isNumericCell({ row, col })) {
          hasNumeric = true;
          break;
        }
      }
      if (!hasNumeric) continue;
      const formula = `=SUM(${formatRangeRef({ row: startRow, col }, { row: dataEndRow, col })})`;
      writeCellFormula({ row: targetRow, col }, formula);
      if (firstWrittenCol === null) firstWrittenCol = col;
    }

    if (firstWrittenCol !== null) {
      props.controller.selectCell?.({ row: targetRow, col: firstWrittenCol });
      return;
    }
    beginFormulaEdit(cell, "=SUM(");
    return;
  }

  const adjacent = findAdjacentNumericRange(cell);
  if (adjacent) {
    writeCellFormula(cell, `=SUM(${formatRangeRef(adjacent.start, adjacent.end)})`);
    return;
  }
  beginFormulaEdit(cell, "=SUM(");
}

function triggerSort(explicitDirection?: "ascending" | "descending"): void {
  if (controlsDisabled.value || !props.controller.activeCell) return;
  const direction = explicitDirection ?? (lastSortDirection.value === "ascending" ? "descending" : "ascending");
  lastSortDirection.value = direction;
  const ext = props.controller as XlsxControllerExtensions;
  if (typeof ext.sortActiveColumn === "function") {
    ext.sortActiveColumn(direction);
    return;
  }
  const cell = props.controller.activeCell;
  const range = props.controller.autoFilterRanges?.find(
    (r) =>
      cell.row >= r.start.row &&
      cell.row <= r.end.row &&
      cell.col >= r.start.col &&
      cell.col <= r.end.col,
  );
  if (range) {
    props.controller.sortAutoFilter?.(range.reference, cell.col, direction);
    return;
  }
  const table = props.controller.getTableAtCell?.(cell);
  if (table) {
    props.controller.sortTable?.(table.name, cell.col, direction);
  }
}

function triggerFilterAction(): void {
  if (controlsDisabled.value) return;
  const ext = props.controller as XlsxControllerExtensions;
  if (typeof ext.toggleSelectionAutoFilter === "function") {
    ext.toggleSelectionAutoFilter();
  }
}

interface MergeMenuItem {
  id: string;
  label: string;
  icon: OfficeIconName;
  testId: string;
  disabled: boolean;
  onSelect: () => void;
}

const mergeMenuItems = computed<MergeMenuItem[]>(() => {
  const disabled = controlsDisabled.value || !hasSelection.value;
  return [
    {
      id: "merge-and-center",
      label: m.value.xlsx.ribbon.mergeAndCenter,
      icon: "merge-cells",
      testId: "xlsx-ribbon-merge-and-center",
      disabled,
      onSelect: () => mergeAndCenter(),
    },
    {
      id: "merge-across",
      label: m.value.xlsx.ribbon.mergeAcross,
      icon: "split-cells",
      testId: "xlsx-ribbon-merge-across",
      disabled,
      onSelect: () => {
        if (isReadOnly.value) return;
        props.controller.mergeAcrossSelection?.();
      },
    },
    {
      id: "unmerge",
      label: m.value.xlsx.ribbon.unmerge,
      icon: "grid-off",
      testId: "xlsx-ribbon-unmerge",
      disabled,
      onSelect: () => {
        if (isReadOnly.value) return;
        props.controller.unmergeSelection?.();
      },
    },
  ];
});

const sheetTabs = computed(() => props.controller.tabs ?? []);

function selectSheetTab(event: Event): void {
  const value = Number((event.target as HTMLSelectElement).value);
  if (Number.isFinite(value)) props.controller.setActiveTabIndex?.(value);
}

function copySelection(): void {
  if (isReadOnly.value) return;
  void props.controller.copySelectionToClipboard?.();
}

function cutSelection(): void {
  if (isReadOnly.value) return;
  props.controller.cutSelection?.();
}

function selectionBounds() {
  const cell = props.controller.activeCell;
  const sel = props.controller.selection;
  if (sel) {
    const startRow = Math.min(sel.start.row, sel.end.row);
    const endRow = Math.max(sel.start.row, sel.end.row);
    const startCol = Math.min(sel.start.col, sel.end.col);
    const endCol = Math.max(sel.start.col, sel.end.col);
    return {
      startRow,
      endRow,
      startCol,
      endCol,
      rowCount: endRow - startRow + 1,
      colCount: endCol - startCol + 1,
    };
  }
  if (!cell) return null;
  return {
    startRow: cell.row,
    endRow: cell.row,
    startCol: cell.col,
    endCol: cell.col,
    rowCount: 1,
    colCount: 1,
  };
}

function insertRow(position: "above" | "below"): void {
  if (isReadOnly.value) return;
  const bounds = selectionBounds();
  if (!bounds) return;
  props.controller.insertRows?.(position === "below" ? bounds.endRow + 1 : bounds.startRow, bounds.rowCount);
}

function deleteRow(): void {
  if (isReadOnly.value) return;
  const bounds = selectionBounds();
  if (!bounds) return;
  props.controller.deleteRows?.(bounds.startRow, bounds.rowCount);
}

function insertColumn(position: "left" | "right"): void {
  if (isReadOnly.value) return;
  const bounds = selectionBounds();
  if (!bounds) return;
  props.controller.insertColumns?.(position === "right" ? bounds.endCol + 1 : bounds.startCol, bounds.colCount);
}

function deleteColumn(): void {
  if (isReadOnly.value) return;
  const bounds = selectionBounds();
  if (!bounds) return;
  props.controller.deleteColumns?.(bounds.startCol, bounds.colCount);
}

// ── Search & Replace popover ────────────────────────────────────────────
const searchOpen = ref(false);
const findBarRef = ref<InstanceType<typeof OfficeFindBar> | null>(null);
const searchQuery = ref("");
const searchCaseSensitive = ref<boolean | undefined>();
const searchWholeWord = ref<boolean | undefined>();
const searchRegex = ref<boolean | undefined>();
const searchOptions = computed<XlsxSearchOptions>(() => ({
  ...(searchCaseSensitive.value === undefined ? {} : { caseSensitive: searchCaseSensitive.value }),
  ...(searchWholeWord.value === undefined ? {} : { wholeWord: searchWholeWord.value }),
  ...(searchRegex.value === undefined ? {} : { regex: searchRegex.value }),
}));
const ownedSearch = useXlsxSearch(() => props.controller);
const effectiveSearch = computed(() => props.search ?? ownedSearch);
const searchState = computed(() => effectiveSearch.value.searchState.value);
const results = computed(() => searchState.value.matches);
const replaceText = ref("");
const replaceWholeCell = ref(false);
const replaceFormulas = ref(true);
const replaceStatus = ref("");
const activeMatch = computed(() => searchState.value.matches[searchState.value.activeIndex]);
const canReplace = computed(() => !isReadOnly.value && Boolean(activeMatch.value));
const canReplaceAll = computed(() => !isReadOnly.value && results.value.length > 0);

function replaceMessage(count: number): string {
  if (count <= 0) return m.value.common.search.noResults;
  return formatOfficeMessage(m.value.common.search.replaced, { count });
}

async function refreshAfterReplace(): Promise<void> {
  await nextTick();
  if (!searchQuery.value.trim()) return;
  await effectiveSearch.value.search(searchQuery.value, searchOptions.value).catch(() => undefined);
}

async function replaceActiveMatch(): Promise<void> {
  const match = activeMatch.value;
  if (!match || isReadOnly.value) return;
  const result = props.controller.replaceInSheet(searchQuery.value, replaceText.value, {
    matchCase: searchCaseSensitive.value === true,
    wholeCell: replaceWholeCell.value,
    formula: replaceFormulas.value,
    sheetIndex: match.sheetIndex,
    occurrence: { cell: match.cell, start: match.start, end: match.end },
  });
  replaceStatus.value = replaceMessage(result.replacedOccurrences);
  await refreshAfterReplace();
}

async function replaceAllMatches(): Promise<void> {
  if (isReadOnly.value || !searchQuery.value.trim()) return;
  const result = props.controller.replaceInSheet(searchQuery.value, replaceText.value, {
    matchCase: searchCaseSensitive.value === true,
    wholeCell: replaceWholeCell.value,
    formula: replaceFormulas.value,
  });
  replaceStatus.value = replaceMessage(result.replacedOccurrences);
  await refreshAfterReplace();
}

function toggleSearch(): void {
  if (searchOpen.value) closeSearch();
  else openSearch();
}

function openSearch(): void {
  closeActions();
  closePopovers();
  searchOpen.value = true;
  void nextTick(() => findBarRef.value?.focus());
}

function closeSearch(): void {
  searchOpen.value = false;
  searchQuery.value = "";
  replaceText.value = "";
  replaceStatus.value = "";
  effectiveSearch.value.clearSearch();
  emit("searchClose");
}

function onSearchQuery(query: string): void {
  searchQuery.value = query;
  replaceStatus.value = "";
  void effectiveSearch.value.search(query, searchOptions.value).catch(() => undefined);
}

function onSearchOption(key: "caseSensitive" | "wholeWord" | "regex", value: boolean): void {
  if (key === "caseSensitive") searchCaseSensitive.value = value;
  else if (key === "wholeWord") searchWholeWord.value = value;
  else searchRegex.value = value;
  if (searchQuery.value.trim()) onSearchQuery(searchQuery.value);
}

function selectRelativeResult(direction: 1 | -1): void {
  if (direction === 1) void effectiveSearch.value.searchNext().catch(() => undefined);
  else void effectiveSearch.value.searchPrevious().catch(() => undefined);
}

function selectResult(index: number): void {
  void effectiveSearch.value.activateSearchMatch(index).catch(() => undefined);
}

watch(() => searchState.value.query, (query) => {
  if (query !== searchQuery.value.trim()) searchQuery.value = query;
});

// ── Actions menu (Viewer mode) ──────────────────────────────────────────
interface RibbonMenuAction {
  testId?: string;
  label?: string;
  icon?: OfficeIconName;
  checked?: boolean;
  disabled?: boolean;
  separator?: boolean;
  run?: () => void;
}

const actionsOpen = ref(false);
const hostActionsOpen = ref(false);
const actionsRoot = ref<HTMLElement | null>(null);

const menuActions = computed<RibbonMenuAction[]>(() => {
  const controller = props.controller;
  const actions: RibbonMenuAction[] = [];
  actions.push({
    testId: "xlsx-toolbar-dark-mode",
    label: m.value.xlsx.toolbar.darkMode,
    icon: "moon",
    checked: props.isDark,
    run: () => emit("toggleTheme"),
  });
  if (controller.canDownload) {
    actions.push({
      testId: "xlsx-toolbar-download",
      label: m.value.xlsx.toolbar.download,
      icon: "download",
      run: () => controller.download(),
    });
  }
  if (controller.canExport) {
    actions.push({
      testId: "xlsx-toolbar-export",
      label: m.value.xlsx.toolbar.export,
      icon: "save",
      run: () => controller.exportXlsx(),
    });
  }
  if (props.showUpload) {
    actions.push({
      testId: "xlsx-toolbar-upload",
      label: m.value.xlsx.toolbar.upload,
      icon: "upload",
      run: () => emit("upload"),
    });
  }
  if (controller.activeSheet) {
    actions.push({
      testId: "xlsx-toolbar-print-preview",
      label: m.value.xlsx.toolbar.printPreview,
      icon: "printer",
      run: () => controller.openPrintPreview(),
    });
    actions.push({
      testId: "xlsx-toolbar-page-breaks",
      label: m.value.xlsx.toolbar.pageBreaks,
      icon: "layout-grid",
      checked: controller.isPageBreakPreview,
      run: () => controller.setPageBreakPreview(!controller.isPageBreakPreview),
    });
  }
  return actions;
});

const hostMenuActions = computed<RibbonMenuAction[]>(() => {
  const controller = props.controller;
  const actions: RibbonMenuAction[] = [
    { testId: "xlsx-toolbar-search", label: m.value.xlsx.toolbar.search, icon: "search", disabled: searchDisabled.value, run: () => openSearch() },
    { testId: "xlsx-toolbar-page-setup", label: m.value.xlsx.toolbar.pageSetup, icon: "layout-grid", disabled: Boolean(controller.isEditingLocked), run: () => emit("authoring", "pageSetup") },
    { testId: "xlsx-toolbar-names", label: m.value.xlsx.toolbar.nameManager, icon: "list", disabled: Boolean(controller.isEditingLocked), run: () => emit("authoring", "names") },
    { testId: "xlsx-toolbar-number-format", label: m.value.xlsx.toolbar.numberFormatDialog, icon: "hash", disabled: Boolean(controller.isEditingLocked) || !controller.activeCell, run: () => emit("authoring", "numberFormat") },
  ];
  if (controller.activeSheet) {
    actions.push(
      { testId: "xlsx-toolbar-print-preview", label: m.value.xlsx.toolbar.printPreview, icon: "printer", run: () => controller.openPrintPreview() },
      { testId: "xlsx-toolbar-page-breaks", label: m.value.xlsx.toolbar.pageBreaks, icon: "layout-grid", checked: controller.isPageBreakPreview, run: () => controller.setPageBreakPreview(!controller.isPageBreakPreview) },
    );
  }
  return actions;
});

function openActions(): void {
  closeSearch();
  closePopovers();
  hostActionsOpen.value = false;
  actionsOpen.value = true;
}

function closeActions(): void {
  const wasOpen = actionsOpen.value || hostActionsOpen.value;
  actionsOpen.value = false;
  hostActionsOpen.value = false;
  if (wasOpen) void nextTick(() => focusActionsTrigger());
}

function openHostActions(): void {
  closeSearch();
  closePopovers();
  actionsOpen.value = false;
  hostActionsOpen.value = true;
}

function closeHostActions(): void {
  closeActions();
}

function toggleActions(): void {
  if (actionsOpen.value) closeActions();
  else openActions();
}

function focusActionsTrigger(): void {
  const root = actionsRoot.value;
  if (!root || typeof root.querySelector !== "function") return;
  root.querySelector<HTMLButtonElement>("[data-testid='xlsx-toolbar-actions']")?.focus();
}

function runAction(action: RibbonMenuAction): void {
  if (action.disabled || action.separator) return;
  actionsOpen.value = false;
  hostActionsOpen.value = false;
  action.run?.();
  void nextTick(() => focusActionsTrigger());
}

function menuItems(): HTMLButtonElement[] {
  const root = actionsRoot.value;
  if (!root || typeof root.querySelectorAll !== "function") return [];
  return Array.from(
    root.querySelectorAll<HTMLButtonElement>(".xlsx-ribbon__menu-item:not(:disabled)"),
  ).filter((element) => element.getClientRects().length > 0 || element.offsetParent !== null);
}

function onMenuKeydown(event: KeyboardEvent): void {
  const items = menuItems();
  if (!items.length) return;
  const current = items.indexOf(event.target as HTMLButtonElement);
  switch (event.key) {
    case "Escape":
      event.preventDefault();
      closeActions();
      break;
    case "Tab":
      closeActions();
      break;
    case "ArrowDown":
      event.preventDefault();
      items[(current + 1 + items.length) % items.length]?.focus();
      break;
    case "ArrowUp":
      event.preventDefault();
      items[(current - 1 + items.length) % items.length]?.focus();
      break;
    case "Home":
      event.preventDefault();
      items[0]?.focus();
      break;
    case "End":
      event.preventDefault();
      items[items.length - 1]?.focus();
      break;
    default:
      break;
  }
}

function isInsidePopoverOrTrigger(target: Node): boolean {
  const el = target as Element | null;
  if (borderPopoverRef.value?.contains(target)) return true;
  if (mergeMenuRef.value?.contains(target)) return true;
  if (fxPopoverRef.value?.contains(target)) return true;
  if (el && typeof el.closest === "function") {
    if (
      el.closest(
        '[data-testid="xlsx-ribbon-border-popover-toggle"], [data-testid="xlsx-ribbon-merge-center"], [data-testid="xlsx-ribbon-functions"], [data-testid="xlsx-ribbon-fx"]',
      )
    ) {
      return true;
    }
  }
  return false;
}

function onDocumentPointerDown(event: PointerEvent): void {
  const target = event.target as Node | null;
  if (!target) return;
  if (actionsOpen.value || hostActionsOpen.value) {
    const root = actionsRoot.value;
    if (root && !root.contains(target)) {
      actionsOpen.value = false;
      hostActionsOpen.value = false;
    }
  }
  if (borderPopoverOpen.value || mergeMenuOpen.value || fxPopoverOpen.value) {
    if (!isInsidePopoverOrTrigger(target)) {
      closePopovers();
    }
  }
}

function onDocumentKeydown(event: KeyboardEvent): void {
  if (event.key !== "Escape") return;
  const hadOpen =
    borderPopoverOpen.value ||
    mergeMenuOpen.value ||
    fxPopoverOpen.value ||
    actionsOpen.value ||
    hostActionsOpen.value;
  if (!hadOpen) return;
  event.preventDefault();
  closePopovers();
  if (actionsOpen.value || hostActionsOpen.value) {
    closeActions();
  }
}

watch([actionsOpen, hostActionsOpen, borderPopoverOpen, mergeMenuOpen, fxPopoverOpen], (states) => {
  if (typeof document === "undefined") return;
  const anyOpen = states.some(Boolean);
  const method = anyOpen ? "addEventListener" : "removeEventListener";
  if (typeof document[method] !== "function") return;
  document[method]("pointerdown", onDocumentPointerDown as EventListener);
  document[method]("keydown", onDocumentKeydown as EventListener);
});

onBeforeUnmount(() => {
  if (typeof document !== "undefined" && typeof document.removeEventListener === "function") {
    document.removeEventListener("pointerdown", onDocumentPointerDown as EventListener);
    document.removeEventListener("keydown", onDocumentKeydown as EventListener);
  }
});

defineExpose({
  activeTab: currentTab,
  setActiveTab,
  openSearch,
  closeSearch,
  openActions,
  closeActions,
  openHostActions,
  closeHostActions,
});
</script>

<style scoped>
.xlsx-ribbon {
  position: relative;
  flex: 0 0 auto;
}

/* Flush edge-to-edge subbar so XlsxFormulaBar sits cleanly without extra box padding */
.xlsx-ribbon :deep(.office-ribbon__subbar) {
  padding: 0;
  border-block-start: 0;
  background: transparent;
}

.xlsx-ribbon__group-cluster {
  display: flex;
  align-items: center;
  gap: 4px;
}

.xlsx-ribbon__rows-1 {
  grid-template-columns: auto;
}

.xlsx-ribbon__rows-2 {
  grid-template-columns: repeat(2, auto);
}

.xlsx-ribbon__rows-3 {
  grid-template-columns: repeat(3, auto);
}

.xlsx-ribbon__icon {
  display: block;
  flex-shrink: 0;
}

.xlsx-ribbon__borders {
  inline-size: 120px;
}

.xlsx-ribbon__sheet-select {
  inline-size: 136px;
}

.xlsx-ribbon__color {
  position: relative;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 4px;
  block-size: 24px;
  padding-inline: 6px;
  cursor: pointer;
}

.xlsx-ribbon__color input {
  position: absolute;
  inset: 0;
  opacity: 0;
  cursor: pointer;
}

.xlsx-ribbon__border-popover {
  position: absolute;
  z-index: 45;
  display: flex;
  flex-direction: column;
  gap: 8px;
  padding: 10px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-lg);
  background: var(--office-panel-surface);
  box-shadow: var(--office-shadow-pop);
}

.xlsx-ribbon__border-grid {
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  gap: 4px;
}

.xlsx-ribbon__border-controls {
  display: flex;
  align-items: center;
  gap: 6px;
}

.xlsx-ribbon__border-tile {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 3px;
  padding: 6px 8px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-field-bg);
  color: var(--office-foreground);
  cursor: pointer;
  font-size: var(--office-text-micro);
}

.xlsx-ribbon__border-tile:hover {
  border-color: var(--office-app-accent-ring);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
}

.xlsx-ribbon__fx-popover {
  position: absolute;
  z-index: 45;
  display: flex;
  flex-wrap: wrap;
  gap: 4px;
  padding: 6px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-md);
  background: var(--office-panel-surface);
  box-shadow: var(--office-shadow-pop);
}

.xlsx-ribbon__fx-pill {
  padding: 4px 8px;
  border: 0;
  border-radius: var(--office-radius-xs);
  background: var(--office-field-bg);
  color: var(--office-app-accent);
  cursor: pointer;
  font-family: var(--office-font-mono);
  font-size: var(--office-text-2xs);
  font-weight: 600;
}

.xlsx-ribbon__fx-pill:hover {
  background: var(--office-app-accent-soft);
}

.xlsx-ribbon__readonly {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-2xs);
  white-space: nowrap;
}

.xlsx-ribbon__readonly input {
  accent-color: var(--office-app-accent);
}

.xlsx-ribbon__readonly-badge {
  padding: 1px 6px;
  border-radius: var(--office-radius-full);
  background: var(--office-field-bg);
  color: var(--office-muted-foreground);
  font-size: var(--office-text-micro);
  font-weight: 600;
}

.xlsx-ribbon__search-wrap,
.xlsx-ribbon__actions-wrap {
  position: relative;
  display: inline-flex;
}

.xlsx-ribbon__search-panel {
  position: absolute;
  inset-block-start: calc(100% + 4px);
  inset-inline-end: 10px;
  z-index: 45;
  inline-size: 296px;
  padding: 10px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-lg);
  background: var(--office-popover);
  box-shadow: var(--office-shadow-pop);
  color: var(--office-popover-foreground);
}

.xlsx-ribbon__replace-options {
  display: flex;
  flex-wrap: wrap;
  gap: 10px;
  padding-block-start: 8px;
}

.xlsx-ribbon__replace-option {
  display: flex;
  align-items: center;
  gap: 5px;
  font-size: var(--office-text-xs);
}

.xlsx-ribbon__search-results {
  max-block-size: 220px;
  margin-block-start: 6px;
  overflow: auto;
}

.xlsx-ribbon__search-result {
  display: flex;
  align-items: center;
  gap: 8px;
  inline-size: 100%;
  padding: 6px 8px;
  border: 0;
  border-radius: var(--office-radius-sm);
  background: transparent;
  color: inherit;
  cursor: pointer;
  font-size: var(--office-text-xs);
  text-align: start;
}

.xlsx-ribbon__search-result:hover,
.xlsx-ribbon__search-result--active {
  background: var(--office-app-accent-soft);
}

.xlsx-ribbon__search-result strong {
  flex: 0 0 92px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.xlsx-ribbon__search-result span {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.xlsx-ribbon__search-result mark {
  padding: 0;
  background: color-mix(in oklab, var(--office-warning) 60%, transparent);
  color: inherit;
}

.xlsx-ribbon__menu {
  position: absolute;
  inset-block-start: calc(100% + 6px);
  inset-inline-end: 0;
  z-index: 45;
  display: flex;
  flex-direction: column;
  min-inline-size: 188px;
  padding: 4px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-lg);
  background: var(--office-popover);
  box-shadow: var(--office-shadow-pop);
  color: var(--office-popover-foreground);
}

.xlsx-ribbon__merge-menu {
  inset-inline-end: auto;
}

.xlsx-ribbon__menu-label {
  display: flex;
  flex-direction: column;
  gap: 2px;
  padding: 6px 8px;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-micro);
}

.xlsx-ribbon__menu-file {
  overflow: hidden;
  color: var(--office-foreground);
  font-size: var(--office-text-xs);
  font-weight: 600;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.xlsx-ribbon__menu-separator {
  block-size: var(--office-hairline);
  margin: 4px -4px;
  background: var(--office-border);
}

.xlsx-ribbon__menu-section {
  display: flex;
  flex-direction: column;
}

.xlsx-ribbon__menu-item {
  display: flex;
  align-items: center;
  gap: 8px;
  inline-size: 100%;
  min-block-size: 28px;
  padding: 4px 8px;
  border: 0;
  border-radius: var(--office-radius-sm);
  background: transparent;
  color: inherit;
  cursor: pointer;
  font-size: var(--office-text-xs);
  text-align: start;
}

.xlsx-ribbon__menu-item:hover:not(:disabled),
.xlsx-ribbon__menu-item:focus-visible {
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
  outline: none;
}

.xlsx-ribbon__menu-item:disabled {
  cursor: not-allowed;
  opacity: 0.45;
}

.xlsx-ribbon__export-warning {
  margin: 0;
  padding: 6px 8px;
  color: var(--office-warning-foreground);
  font-size: var(--office-text-xs);
}

@container xlsx-viewer (max-width: 720px) {
  .xlsx-ribbon__search-panel {
    inline-size: min(288px, calc(100vw - 24px));
  }
}

@container xlsx-viewer (max-width: 560px) {
  .xlsx-ribbon__readonly span {
    display: none;
  }
}

@media (pointer: coarse) {
  .xlsx-ribbon :deep(.office-button),
  .xlsx-ribbon select,
  .xlsx-ribbon .xlsx-ribbon__color {
    min-block-size: 44px;
  }

  .xlsx-ribbon :deep(.office-button--size-icon-sm),
  .xlsx-ribbon .xlsx-ribbon__color {
    min-inline-size: 44px;
  }
}
</style>
