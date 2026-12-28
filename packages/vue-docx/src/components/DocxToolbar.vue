<template>
  <div
    class="docx-toolbar-shell"
    :class="{ 'docx-toolbar-shell--dark': toolbarTheme === 'dark' }"
    data-testid="docx-editor-toolbar"
    data-office-app="docx"
  >
    <OfficeThemeProvider :theme="toolbarTheme" app="docx">
      <OfficeRibbon
        variant="ribbon"
        :tabs="ribbonTabs"
        :active-tab="activeRibbonTab"
        :collapsed="ribbonCollapsed"
        :is-mobile="props.isMobile"
        :quick-actions="mobileQuickActions"
        :nav-open="showThumbnails"
        :inspector-open="inspectorOpen"
        :read-only="ribbonReadOnly"
        :show-nav-toggle="props.isMobile"
        :show-inspector-toggle="props.isMobile && showInspectorToggle"
        :show-quick-access="props.isMobile"
        :can-undo="controller.canUndo"
        :can-redo="controller.canRedo"
        undo-test-id="editor-undo"
        redo-test-id="editor-redo"
        nav-test-id="editor-toggle-thumbnails"
        inspector-test-id="office-ribbon-inspector-toggle"
        :app-badge="APP_BADGE"
        :file-name="controller.fileName"
        @update:active-tab="setActiveTab"
        @update:collapsed="ribbonCollapsed = $event"
        @toggle-nav="emit('toggleThumbnails')"
        @toggle-inspector="emit('toggleInspector')"
        @command="onRibbonCommand"
      >
        <template #quick-access>
          <button
            type="button"
            class="office-ribbon__qa-labeled"
            :class="{ 'office-ribbon__qa-labeled--active': showThumbnails, active: showThumbnails }"
            data-testid="editor-toggle-thumbnails"
            :aria-label="m.docx.editor.togglePages"
            :aria-pressed="showThumbnails"
            :title="m.docx.editor.togglePages"
            @click="emit('toggleThumbnails')"
          >
            <OfficeIcon :name="showThumbnails ? 'panel-left-close' : 'panel-left-open'" :size="14" />
            <span>{{ m.common.chrome.navigation }}</span>
          </button>
          <span class="office-ribbon__qa-sep" aria-hidden="true" />
          <!-- Export stays a native action: it never gets a disabled attribute,
               even while the document is read-only. -->
          <button
            data-testid="editor-export"
            type="button"
            class="office-ribbon__qa-btn"
            :aria-label="m.docx.editor.downloadDocx"
            :title="m.docx.editor.exportTitle"
            :disabled="controller.isImporting ? true : undefined"
            @click="controller.exportDocx()"
          >
            <OfficeIcon name="save" :size="14" />
          </button>
          <button
            type="button"
            class="office-ribbon__qa-btn"
            data-testid="editor-import"
            :aria-label="m.docx.editor.importDocx"
            :title="m.docx.editor.importTitle"
            :disabled="controller.isImporting"
            @click="onImport"
          >
            <OfficeIcon name="upload" :size="13" />
          </button>
          <button
            data-testid="editor-undo"
            type="button"
            class="office-ribbon__qa-btn"
            :disabled="readOnly || !controller.canUndo"
            :title="m.docx.editor.undo"
            :aria-label="m.docx.editor.undo"
            @click="controller.undo()"
          >
            <OfficeIcon name="undo-2" :size="14" />
          </button>
          <button
            data-testid="editor-redo"
            type="button"
            class="office-ribbon__qa-btn"
            :disabled="readOnly || !controller.canRedo"
            :title="m.docx.editor.redo"
            :aria-label="m.docx.editor.redo"
            @click="controller.redo()"
          >
            <OfficeIcon name="redo-2" :size="14" />
          </button>
        </template>

        <template #meta>
          <span class="office-ribbon__app-badge">{{ APP_BADGE }}</span>
          <span
            v-if="controller.fileName"
            class="office-ribbon__file-name"
            :title="controller.fileName"
          >{{ controller.fileName }}</span>
          <button
            v-if="showInspectorToggle"
            type="button"
            class="office-ribbon__qa-labeled"
            :class="{ 'office-ribbon__qa-labeled--active': inspectorOpen }"
            data-testid="office-ribbon-inspector-toggle"
            :aria-label="m.common.chrome.inspector"
            :aria-pressed="inspectorOpen"
            :title="m.common.chrome.inspector"
            @click="emit('toggleInspector')"
          >
            <OfficeIcon name="sliders" :size="14" />
            <span>{{ m.common.chrome.inspector }}</span>
          </button>
          <button
            type="button"
            class="office-ribbon__qa-btn"
            data-testid="office-ribbon-collapse-toggle"
            :aria-label="ribbonCollapsed ? m.common.chrome.expandRibbon : m.common.chrome.collapseRibbon"
            :aria-expanded="!ribbonCollapsed"
            :title="ribbonCollapsed ? m.common.chrome.expandRibbon : m.common.chrome.collapseRibbon"
            @click="ribbonCollapsed = !ribbonCollapsed"
          >
            <OfficeIcon :name="ribbonCollapsed ? 'chevron-down' : 'chevron-up'" :size="14" />
          </button>
        </template>

        <template v-if="findOpen" #subbar>
          <slot name="find" />
        </template>

        <!-- Tab: Home · 1. Clipboard -->
        <template #group-clipboard>
          <div class="docx-ribbon-clipboard">
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              data-testid="editor-paste"
              :title="m.docx.contextMenu.paste"
              :aria-label="m.docx.contextMenu.paste"
              @click="void controller.paste()"
            >
              <OfficeIcon name="clipboard-paste" :size="18" />
              <span class="office-ribbon__btn-label">{{ m.docx.contextMenu.paste }}</span>
            </button>
            <div class="office-ribbon__rows docx-ribbon-rows--1">
              <button
                type="button"
                class="office-ribbon__btn office-ribbon__btn--row docx-toolbar-btn"
                data-testid="editor-copy"
                :title="m.docx.contextMenu.copy"
                :aria-label="m.docx.contextMenu.copy"
                @click="void controller.copy()"
              >
                <OfficeIcon name="copy" :size="14" />
                <span class="office-ribbon__btn-label">{{ m.docx.contextMenu.copy }}</span>
              </button>
              <button
                type="button"
                class="office-ribbon__btn office-ribbon__btn--row docx-toolbar-btn"
                data-testid="editor-cut"
                :title="m.docx.contextMenu.cut"
                :aria-label="m.docx.contextMenu.cut"
                @click="onCut"
              >
                <OfficeIcon name="scissors" :size="14" />
                <span class="office-ribbon__btn-label">{{ m.docx.contextMenu.cut }}</span>
              </button>
            </div>
          </div>
        </template>

        <!-- Tab: Home · 2. Font (2x3 labeled rows, ZERO selects) -->
        <template #group-font>
          <div class="office-ribbon__rows docx-ribbon-rows--3">
            <button
              data-testid="editor-bold"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--row docx-toolbar-btn"
              :class="selectedRunStyle?.bold ? 'office-ribbon__btn--active active' : undefined"
              :title="m.docx.editor.bold"
              :aria-label="m.docx.editor.bold"
              :aria-pressed="Boolean(selectedRunStyle?.bold)"
              @click="controller.toggleBold()"
            >
              <OfficeIcon name="bold" :size="14" />
              <span class="office-ribbon__btn-label">{{ m.docx.editor.bold }}</span>
            </button>
            <button
              data-testid="editor-italic"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--row docx-toolbar-btn"
              :class="selectedRunStyle?.italic ? 'office-ribbon__btn--active active' : undefined"
              :title="m.docx.editor.italic"
              :aria-label="m.docx.editor.italic"
              :aria-pressed="Boolean(selectedRunStyle?.italic)"
              @click="controller.toggleItalic()"
            >
              <OfficeIcon name="italic" :size="14" />
              <span class="office-ribbon__btn-label">{{ m.docx.editor.italic }}</span>
            </button>
            <button
              data-testid="editor-underline"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--row docx-toolbar-btn"
              :class="selectedRunStyle?.underline ? 'office-ribbon__btn--active active' : undefined"
              :title="m.docx.editor.underline"
              :aria-label="m.docx.editor.underline"
              :aria-pressed="Boolean(selectedRunStyle?.underline)"
              @click="controller.toggleUnderline()"
            >
              <OfficeIcon name="underline" :size="14" />
              <span class="office-ribbon__btn-label">{{ m.docx.editor.underline }}</span>
            </button>

            <template v-if="hasDocument">
              <OfficePopover
                side="bottom"
                align="start"
                :side-offset="8"
                content-class="docx-text-color-popover"
                content-test-id="docx-highlight-color-picker"
                :content-data="{ 'data-docx-popup': 'highlight-color', 'data-office-theme': toolbarTheme }"
              >
                <template #trigger>
                  <button
                    type="button"
                    class="office-ribbon__btn office-ribbon__btn--row docx-toolbar-btn"
                    data-testid="editor-highlight-color"
                    :aria-label="m.docx.editor.highlightColor"
                    :title="m.docx.editor.highlightColor"
                    :disabled="readOnly"
                  >
                    <OfficeIcon name="highlighter" :size="14" />
                    <span class="office-ribbon__btn-label">{{ labels.highlight }}</span>
                    <OfficeIcon name="chevron-down" :size="10" class="office-ribbon__btn-caret" />
                  </button>
                </template>
                <div class="docx-highlight-popover-body">
                  <div class="docx-highlight-swatches">
                    <button
                      v-for="swatch in highlightPresetSwatches"
                      :key="swatch.value"
                      type="button"
                      class="docx-highlight-swatch-btn"
                      :class="{ 'docx-highlight-swatch-btn--active': selectedRunStyle?.highlight === swatch.value }"
                      :title="swatch.label"
                      :aria-label="swatch.label"
                      @click="controller.setHighlight(swatch.value)"
                    >
                      <span class="docx-highlight-swatch-dot" :style="{ backgroundColor: swatch.color }" />
                    </button>
                    <button
                      type="button"
                      class="docx-highlight-clear-btn"
                      :title="m.docx.contextMenu.noHighlight"
                      :aria-label="m.docx.contextMenu.noHighlight"
                      @click="controller.setHighlight(undefined)"
                    >
                      {{ m.docx.contextMenu.noHighlight }}
                    </button>
                  </div>
                  <DocxTextColorPicker :color="highlightColorValue" :on-change="onHighlightColorPicked" />
                </div>
              </OfficePopover>

              <OfficePopover
                side="bottom"
                align="end"
                :side-offset="8"
                content-class="docx-text-color-popover"
                content-test-id="docx-text-color-picker"
                :content-data="{ 'data-docx-popup': 'text-color', 'data-office-theme': toolbarTheme }"
              >
                <template #trigger>
                  <button
                    type="button"
                    class="office-ribbon__btn office-ribbon__btn--row docx-toolbar-btn"
                    data-testid="editor-text-color"
                    :aria-label="m.docx.editor.textColor"
                    :title="m.docx.editor.textColor"
                    :disabled="readOnly"
                  >
                    <OfficeIcon name="baseline" :size="14" />
                    <span class="office-ribbon__btn-label">{{ labels.textColor }}</span>
                    <OfficeIcon name="chevron-down" :size="10" class="office-ribbon__btn-caret" />
                  </button>
                </template>
                <DocxTextColorPicker :color="textColorValue" :on-change="onTextColorPicked" />
              </OfficePopover>
            </template>
            <template v-else>
              <div class="office-ribbon__btn office-ribbon__btn--row docx-toolbar-color-row" :title="m.docx.editor.highlightColor">
                <input
                  type="color"
                  class="docx-toolbar-color-input"
                  data-testid="editor-highlight-color"
                  :value="highlightColorValue"
                  :aria-label="m.docx.editor.highlightColor"
                  @input="onHighlightNative"
                />
                <OfficeIcon name="highlighter" :size="14" />
                <span class="office-ribbon__btn-label">{{ labels.highlight }}</span>
                <OfficeIcon name="chevron-down" :size="10" class="office-ribbon__btn-caret" />
              </div>
              <div class="office-ribbon__btn office-ribbon__btn--row docx-toolbar-color-row" :title="m.docx.editor.textColor">
                <input
                  type="color"
                  class="docx-toolbar-color-input"
                  data-testid="editor-text-color"
                  :value="textColorValue"
                  :aria-label="m.docx.editor.textColor"
                  @input="onTextColorNative"
                />
                <OfficeIcon name="baseline" :size="14" />
                <span class="office-ribbon__btn-label">{{ labels.textColor }}</span>
                <OfficeIcon name="chevron-down" :size="10" class="office-ribbon__btn-caret" />
              </div>
            </template>

            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--row docx-toolbar-btn"
              data-testid="editor-clear-formatting"
              :title="m.common.chrome.clearFormatting"
              :aria-label="m.common.chrome.clearFormatting"
              @click="onClearFormatting"
            >
              <OfficeIcon name="eraser" :size="14" />
              <span class="office-ribbon__btn-label">{{ labels.clear }}</span>
            </button>
          </div>
        </template>

        <!-- Tab: Home · 3. Paragraph (2x3 labeled rows, ZERO selects) -->
        <template #group-paragraph>
          <div class="office-ribbon__rows docx-ribbon-rows--3">
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--row docx-toolbar-btn"
              :class="controller.hasUnorderedList ? 'office-ribbon__btn--active active' : undefined"
              :title="m.docx.editor.bulletList"
              :aria-label="m.docx.editor.bulletList"
              :aria-pressed="controller.hasUnorderedList"
              @click="controller.toggleList('unordered')"
            >
              <OfficeIcon name="list" :size="14" />
              <span class="office-ribbon__btn-label">{{ labels.bullets }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--row docx-toolbar-btn"
              :class="controller.hasOrderedList ? 'office-ribbon__btn--active active' : undefined"
              :title="m.docx.editor.numberedList"
              :aria-label="m.docx.editor.numberedList"
              :aria-pressed="controller.hasOrderedList"
              @click="controller.toggleList('ordered')"
            >
              <OfficeIcon name="list-ordered" :size="14" />
              <span class="office-ribbon__btn-label">{{ labels.numbered }}</span>
            </button>
            <button
              data-testid="editor-align-left"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--row docx-toolbar-btn"
              :class="paragraphAlignment === 'left' ? 'office-ribbon__btn--active active' : undefined"
              :title="m.docx.editor.alignLeft"
              :aria-label="m.docx.editor.alignLeft"
              :aria-pressed="paragraphAlignment === 'left'"
              @click="controller.setAlignment('left')"
            >
              <OfficeIcon name="align-left" :size="14" />
              <span class="office-ribbon__btn-label">{{ labels.alignLeft }}</span>
            </button>
            <button
              data-testid="editor-align-center"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--row docx-toolbar-btn"
              :class="paragraphAlignment === 'center' ? 'office-ribbon__btn--active active' : undefined"
              :title="m.docx.editor.alignCenter"
              :aria-label="m.docx.editor.alignCenter"
              :aria-pressed="paragraphAlignment === 'center'"
              @click="controller.setAlignment('center')"
            >
              <OfficeIcon name="align-center" :size="14" />
              <span class="office-ribbon__btn-label">{{ labels.alignCenter }}</span>
            </button>
            <button
              data-testid="editor-align-right"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--row docx-toolbar-btn"
              :class="paragraphAlignment === 'right' ? 'office-ribbon__btn--active active' : undefined"
              :title="m.docx.editor.alignRight"
              :aria-label="m.docx.editor.alignRight"
              :aria-pressed="paragraphAlignment === 'right'"
              @click="controller.setAlignment('right')"
            >
              <OfficeIcon name="align-right" :size="14" />
              <span class="office-ribbon__btn-label">{{ labels.alignRight }}</span>
            </button>
            <button
              data-testid="editor-align-justify"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--row docx-toolbar-btn"
              :class="paragraphAlignment === 'justify' ? 'office-ribbon__btn--active active' : undefined"
              :title="m.docx.editor.justify"
              :aria-label="m.docx.editor.justify"
              :aria-pressed="paragraphAlignment === 'justify'"
              @click="controller.setAlignment('justify')"
            >
              <OfficeIcon name="align-justify" :size="14" />
              <span class="office-ribbon__btn-label">{{ labels.alignJustify }}</span>
            </button>
          </div>
        </template>

        <!-- Tab: Home · 4. Styles (3 big 48px stacked tiles, ZERO selects) -->
        <template #group-styles>
          <div class="docx-ribbon-style-tiles">
            <button
              type="button"
              class="office-ribbon__style-tile"
              :class="{ 'office-ribbon__style-tile--active': !isHeadingActive(1) && !isHeadingActive(2) }"
              :aria-pressed="!isHeadingActive(1) && !isHeadingActive(2)"
              :aria-label="m.docx.editor.normal"
              :title="m.docx.editor.normal"
              @click="applyStyleId(undefined)"
            >
              <OfficeIcon name="type" :size="18" />
              <span>{{ m.docx.editor.normal }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__style-tile"
              :class="{ 'office-ribbon__style-tile--active': isHeadingActive(1) }"
              :aria-pressed="isHeadingActive(1)"
              :aria-label="labels.heading1"
              :title="labels.heading1"
              @click="controller.setHeading(1)"
            >
              <OfficeIcon name="heading-1" :size="18" />
              <span>{{ labels.heading1 }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__style-tile"
              :class="{ 'office-ribbon__style-tile--active': isHeadingActive(2) }"
              :aria-pressed="isHeadingActive(2)"
              :aria-label="labels.heading2"
              :title="labels.heading2"
              @click="controller.setHeading(2)"
            >
              <OfficeIcon name="heading-2" :size="18" />
              <span>{{ labels.heading2 }}</span>
            </button>
          </div>
        </template>

        <!-- Tab: Home · 5. Review (3 big 48px buttons) -->
        <template #group-review-quick>
          <div class="docx-ribbon-lg-row">
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              :class="controller.commentComposer ? 'office-ribbon__btn--active active' : undefined"
              :title="m.docx.editor.addComment"
              :aria-label="m.docx.editor.addComment"
              @click="onQuickComment"
            >
              <OfficeIcon name="message-square-plus" :size="18" />
              <span class="office-ribbon__btn-label">{{ labels.comment }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              :class="controller.showTrackedChanges ? 'office-ribbon__btn--active active' : undefined"
              :title="labels.revisions"
              :aria-label="labels.revisions"
              @click="onQuickRevisions"
            >
              <OfficeIcon name="message-square-diff" :size="18" />
              <span class="office-ribbon__btn-label">{{ labels.revisions }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              :class="findOpen ? 'office-ribbon__btn--active active' : undefined"
              :title="m.docx.editor.find"
              :aria-label="m.docx.editor.find"
              @click="emit('toggleFind')"
            >
              <OfficeIcon name="search" :size="18" />
              <span class="office-ribbon__btn-label">{{ m.docx.editor.find }}</span>
            </button>
          </div>
        </template>

        <!-- Tab: Insert · Objects -->
        <template #group-insert>
          <div class="docx-ribbon-lg-row">
            <button
              data-testid="editor-insert-table"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              :title="m.docx.editor.insertTable"
              :aria-label="m.docx.editor.insertTable"
              @click="controller.insertTable()"
            >
              <OfficeIcon name="table" :size="18" />
              <span class="office-ribbon__btn-label">{{ labels.table }}</span>
            </button>
            <button
              data-testid="editor-insert-image"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              :title="m.docx.editor.insertImage"
              :aria-label="m.docx.editor.insertImage"
              @click="onInsertImage"
            >
              <OfficeIcon name="image-plus" :size="18" />
              <span class="office-ribbon__btn-label">{{ labels.image }}</span>
            </button>
            <button
              data-testid="editor-link"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              :class="controller.selectedLink ? 'office-ribbon__btn--active active' : undefined"
              :title="m.docx.editor.link"
              :aria-label="m.docx.editor.link"
              :aria-pressed="Boolean(controller.selectedLink)"
              @click="onLinkClick"
            >
              <OfficeIcon name="link-2" :size="18" />
              <span class="office-ribbon__btn-label">{{ m.docx.editor.link }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              :title="labels.bookmark"
              :aria-label="labels.bookmark"
              @click="onInsertBookmark"
            >
              <OfficeIcon name="bookmark" :size="18" />
              <span class="office-ribbon__btn-label">{{ labels.bookmark }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              :class="controller.commentComposer ? 'office-ribbon__btn--active active' : undefined"
              :disabled="readOnly || !canAddComment"
              :title="m.docx.editor.addCommentTitle"
              :aria-label="m.docx.editor.addComment"
              @click="onAddComment"
            >
              <OfficeIcon name="message-square-plus" :size="18" />
              <span class="office-ribbon__btn-label">{{ labels.comment }}</span>
            </button>
          </div>
        </template>

        <!-- Tab: Insert · Contextual Table Tools -->
        <template #group-table>
          <div
            v-if="selectedTableCell"
            class="docx-ribbon-table-grid"
            data-testid="editor-table-actions"
          >
            <div class="docx-ribbon-row">
              <OfficeButton data-testid="editor-table-row-above" variant="ghost" size="xs" class="docx-toolbar-btn" :title="m.docx.contextMenu.insertRowAbove" :aria-label="m.docx.contextMenu.insertRowAbove" @click="insertSelectedTableRow('above')">
                <OfficeIcon name="arrow-up" :size="13" />
                <span>{{ m.docx.contextMenu.insertRowAbove }}</span>
              </OfficeButton>
              <OfficeButton data-testid="editor-table-row-below" variant="ghost" size="xs" class="docx-toolbar-btn" :title="m.docx.contextMenu.insertRowBelow" :aria-label="m.docx.contextMenu.insertRowBelow" @click="insertSelectedTableRow('below')">
                <OfficeIcon name="arrow-down" :size="13" />
                <span>{{ m.docx.contextMenu.insertRowBelow }}</span>
              </OfficeButton>
              <OfficeButton data-testid="editor-table-column-left" variant="ghost" size="xs" class="docx-toolbar-btn" :title="m.docx.contextMenu.insertColumnLeft" :aria-label="m.docx.contextMenu.insertColumnLeft" @click="insertSelectedTableColumn('left')">
                <OfficeIcon name="arrow-left" :size="13" />
                <span>{{ m.docx.contextMenu.insertColumnLeft }}</span>
              </OfficeButton>
              <OfficeButton data-testid="editor-table-column-right" variant="ghost" size="xs" class="docx-toolbar-btn" :title="m.docx.contextMenu.insertColumnRight" :aria-label="m.docx.contextMenu.insertColumnRight" @click="insertSelectedTableColumn('right')">
                <OfficeIcon name="arrow-right" :size="13" />
                <span>{{ m.docx.contextMenu.insertColumnRight }}</span>
              </OfficeButton>
              <OfficeButton data-testid="editor-table-delete-row" variant="ghost" size="xs" class="docx-toolbar-btn" :title="m.docx.contextMenu.deleteRow" :aria-label="m.docx.contextMenu.deleteRow" @click="deleteSelectedTableRow()">
                <OfficeIcon name="trash" :size="13" />
                <span>{{ m.docx.contextMenu.deleteRow }}</span>
              </OfficeButton>
              <OfficeButton data-testid="editor-table-delete-column" variant="ghost" size="xs" class="docx-toolbar-btn" :title="m.docx.contextMenu.deleteColumn" :aria-label="m.docx.contextMenu.deleteColumn" @click="deleteSelectedTableColumn()">
                <OfficeIcon name="column-delete" :size="13" />
                <span>{{ m.docx.contextMenu.deleteColumn }}</span>
              </OfficeButton>
            </div>
            <div class="docx-ribbon-row">
              <OfficeButton
                data-testid="editor-table-merge"
                variant="ghost"
                size="xs"
                class="docx-toolbar-btn"
                :title="m.docx.contextMenu.mergeCells"
                :aria-label="m.docx.contextMenu.mergeCells"
                :disabled="!canMergeSelectedTableCells"
                @click="mergeSelectedTableCells()"
              >
                <OfficeIcon name="cells" :size="13" />
                <span>{{ m.docx.contextMenu.mergeCells }}</span>
              </OfficeButton>
              <OfficeButton
                data-testid="editor-table-split"
                variant="ghost"
                size="xs"
                class="docx-toolbar-btn"
                :title="m.docx.contextMenu.splitCell"
                :aria-label="m.docx.contextMenu.splitCell"
                :disabled="!canSplitSelectedTableCell"
                @click="splitSelectedTableCell()"
              >
                <OfficeIcon name="columns-2" :size="13" />
                <span>{{ m.docx.contextMenu.splitCell }}</span>
              </OfficeButton>
              <OfficeButton
                data-testid="editor-table-clear"
                variant="ghost"
                size="xs"
                class="docx-toolbar-btn"
                :title="m.docx.contextMenu.clearContents"
                :aria-label="m.docx.contextMenu.clearContents"
                :disabled="!canClearSelectedTableCells"
                @click="clearSelectedTableCells()"
              >
                <OfficeIcon name="eraser" :size="13" />
                <span>{{ m.docx.contextMenu.clearContents }}</span>
              </OfficeButton>
              <OfficeButton
                data-testid="editor-table-select-all"
                variant="ghost"
                size="xs"
                class="docx-toolbar-btn"
                :title="m.docx.contextMenu.selectTable"
                :aria-label="m.docx.contextMenu.selectTable"
                @click="selectWholeTable()"
              >
                <OfficeIcon name="table" :size="13" />
                <span>{{ m.docx.contextMenu.selectTable }}</span>
              </OfficeButton>
              <OfficeButton
                data-testid="editor-table-delete"
                variant="ghost"
                size="xs"
                class="docx-toolbar-btn docx-toolbar-btn--danger"
                :title="m.docx.contextMenu.deleteTable"
                :aria-label="m.docx.contextMenu.deleteTable"
                @click="deleteSelectedTable()"
              >
                <OfficeIcon name="trash" :size="13" />
                <span>{{ m.docx.contextMenu.deleteTable }}</span>
              </OfficeButton>
            </div>
          </div>
        </template>

        <!-- Tab: Layout · Page setup -->
        <template #group-page-setup>
          <div class="docx-ribbon-lg-row">
            <button
              v-if="showPageSetup"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              :class="{ 'office-ribbon__btn--active active': pageSetupOpen }"
              data-testid="editor-page-setup"
              :title="m.docx.pageSetup.open"
              :aria-label="m.docx.pageSetup.open"
              :aria-expanded="pageSetupOpen"
              @click="pageSetupOpen = true"
            >
              <OfficeIcon name="ruler" :size="18" />
              <span class="office-ribbon__btn-label">{{ m.docx.pageSetup.title }}</span>
            </button>
            <button
              v-else
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              :class="{ 'office-ribbon__btn--active active': pageSetupOpen }"
              :title="m.docx.pageSetup.open"
              :aria-label="m.docx.pageSetup.open"
              :aria-expanded="pageSetupOpen"
              @click="pageSetupOpen = true"
            >
              <OfficeIcon name="ruler" :size="18" />
              <span class="office-ribbon__btn-label">{{ m.docx.pageSetup.title }}</span>
            </button>

            <label v-if="showColumnControls" class="docx-ribbon-field">
              <OfficeIcon name="columns" :size="15" />
              <select
                data-testid="editor-columns"
                class="office-ui office-ribbon__select"
                :value="pageSetup.columns.value.count"
                :title="m.docx.editor.columns"
                :aria-label="m.docx.editor.columns"
                @change="onColumnsNative"
              >
                <option v-for="option of columnOptions" :key="option.count" :value="option.count">
                  {{ option.label }}
                </option>
              </select>
            </label>
            <OfficeDropdownMenu
              v-else-if="hasDocument"
              :items="columnsMenuItems"
              :disabled="readOnly"
              side="bottom"
              align="start"
              :content-data="{ 'data-office-theme': toolbarTheme }"
              :menu-label="m.docx.editor.columns"
            >
              <template #trigger>
                <button
                  type="button"
                  class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
                  :aria-label="m.docx.editor.columns"
                  :title="m.docx.editor.columns"
                  :disabled="readOnly"
                >
                  <OfficeIcon name="columns" :size="18" />
                  <span class="office-ribbon__btn-label-row">
                    <span class="office-ribbon__btn-label">{{ m.docx.editor.columns }}</span>
                    <OfficeIcon name="chevron-down" :size="10" class="office-ribbon__btn-caret" />
                  </span>
                </button>
              </template>
            </OfficeDropdownMenu>

            <template v-if="hasDocument">
              <OfficeDropdownMenu
                :items="borderMenuItems"
                :disabled="readOnly"
                side="bottom"
                align="start"
                content-class="docx-border-menu"
                :content-data="{ 'data-office-theme': toolbarTheme }"
                :menu-label="m.docx.editor.borders"
              >
                <template #trigger>
                  <button
                    type="button"
                    class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
                    data-testid="editor-borders"
                    :aria-label="borderTriggerLabel && borderTriggerLabel !== m.docx.editor.borders ? `${m.docx.editor.borders}: ${borderTriggerLabel}` : m.docx.editor.borders"
                    :title="m.docx.editor.borders"
                    :disabled="readOnly"
                  >
                    <OfficeIcon :name="borderTriggerIcon" :size="18" />
                    <span class="office-ribbon__btn-label-row">
                      <span class="office-ribbon__btn-label">{{ borderTriggerLabel }}</span>
                      <OfficeIcon name="chevron-down" :size="10" class="office-ribbon__btn-caret" />
                    </span>
                  </button>
                </template>
              </OfficeDropdownMenu>
            </template>
            <select
              v-else
              class="office-ui office-ribbon__select"
              data-testid="editor-borders"
              :value="activeBorderPresetValue"
              :title="m.docx.editor.borders"
              :aria-label="m.docx.editor.borders"
              @change="onBorderNative"
            >
              <option value="">{{ m.docx.editor.borders }}</option>
              <option v-for="preset of borderPresets" :key="preset.value" :value="preset.value">
                {{ preset.label }}
              </option>
            </select>
          </div>
        </template>

        <!-- Tab: Review -->
        <template #group-review>
          <div class="docx-ribbon-lg-row">
            <button
              v-if="showCommentTools"
              data-testid="editor-add-comment"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              :class="controller.commentComposer ? 'office-ribbon__btn--active active' : undefined"
              :disabled="readOnly || !canAddComment"
              :title="m.docx.editor.addCommentTitle"
              :aria-label="m.docx.editor.addComment"
              @click="onAddComment"
            >
              <OfficeIcon name="message-square-plus" :size="18" />
              <span class="office-ribbon__btn-label">{{ labels.comment }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              :class="controller.showTrackedChanges ? 'office-ribbon__btn--active active' : undefined"
              data-testid="editor-toggle-tracked-changes"
              :aria-pressed="controller.showTrackedChanges"
              :aria-label="m.docx.editor.showTrackedChanges"
              :title="m.docx.editor.showTrackedChanges"
              @click="controller.toggleShowTrackedChanges()"
            >
              <OfficeIcon name="message-square-diff" :size="18" />
              <span class="office-ribbon__btn-label">{{ labels.revisions }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              :disabled="controller.trackedChanges.length === 0"
              :title="m.docx.editor.acceptAllTitle"
              :aria-label="m.docx.editor.acceptAll"
              @click="controller.acceptAllTrackedChanges()"
            >
              <OfficeIcon name="circle-check" :size="18" />
              <span class="office-ribbon__btn-label">{{ m.docx.editor.acceptAll }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              :disabled="controller.trackedChanges.length === 0"
              :title="m.docx.editor.rejectAllTitle"
              :aria-label="m.docx.editor.rejectAll"
              @click="controller.rejectAllTrackedChanges()"
            >
              <OfficeIcon name="circle-x" :size="18" />
              <span class="office-ribbon__btn-label">{{ m.docx.editor.rejectAll }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              :class="controller.showComments ? 'office-ribbon__btn--active active' : undefined"
              data-testid="editor-toggle-comments"
              :aria-pressed="controller.showComments"
              :aria-label="m.docx.gutter.showComments"
              :title="m.docx.gutter.showComments"
              @click="controller.toggleShowComments()"
            >
              <OfficeIcon name="message-square" :size="18" />
              <span class="office-ribbon__btn-label">{{ m.docx.gutter.comments }}</span>
            </button>
            <button
              v-if="canToggleReadOnly"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              :class="readOnly ? 'office-ribbon__btn--active active' : undefined"
              data-testid="editor-toggle-readonly"
              :aria-pressed="readOnly"
              :aria-label="readOnly ? m.docx.editor.switchToEditMode : m.docx.editor.switchToReadOnly"
              :title="readOnly ? m.docx.editor.switchToEditMode : m.docx.editor.switchToReadOnly"
              @click="emit('update:readOnly', !readOnly)"
            >
              <OfficeIcon :name="readOnly ? 'pen-off' : 'pencil'" :size="18" />
              <span class="office-ribbon__btn-label">{{ m.common.readOnly }}</span>
            </button>
          </div>
        </template>

        <!-- Tab: View -->
        <template #group-view>
          <div class="docx-ribbon-lg-row">
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              :class="showThumbnails ? 'office-ribbon__btn--active active' : undefined"
              :aria-pressed="showThumbnails"
              :aria-label="m.common.chrome.navigation"
              :title="m.common.chrome.navigation"
              @click="emit('toggleThumbnails')"
            >
              <OfficeIcon name="sidebar" :size="18" />
              <span class="office-ribbon__btn-label">{{ m.common.chrome.navigation }}</span>
            </button>
            <button
              v-if="showInspectorToggle"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              :class="inspectorOpen ? 'office-ribbon__btn--active active' : undefined"
              :aria-pressed="inspectorOpen"
              :aria-label="m.common.chrome.inspector"
              :title="m.common.chrome.inspector"
              @click="emit('toggleInspector')"
            >
              <OfficeIcon name="sliders" :size="18" />
              <span class="office-ribbon__btn-label">{{ m.common.chrome.inspector }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              :class="showRuler ? 'office-ribbon__btn--active active' : undefined"
              data-testid="editor-toggle-ruler"
              :aria-pressed="showRuler"
              :aria-label="m.common.chrome.ruler"
              :title="m.common.chrome.ruler"
              @click="emit('toggleRuler')"
            >
              <OfficeIcon name="ruler" :size="18" />
              <span class="office-ribbon__btn-label">{{ m.common.chrome.ruler }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              data-testid="editor-toggle-theme"
              :aria-label="toolbarTheme === 'light' ? m.docx.editor.useDarkDocument : m.docx.editor.useLightDocument"
              :title="toolbarTheme === 'light' ? m.docx.editor.useDarkDocument : m.docx.editor.useLightDocument"
              @click="controller.setDocumentTheme(toolbarTheme === 'light' ? 'dark' : 'light')"
            >
              <OfficeIcon :name="toolbarTheme === 'light' ? 'moon' : 'sun'" :size="18" />
              <span class="office-ribbon__btn-label">{{ m.docx.editor.toggleTheme }}</span>
            </button>
          </div>
        </template>

        <!-- Tab: View · Zoom -->
        <template #group-zoom>
          <div class="docx-ribbon-zoom">
            <OfficeZoomControl
              :model-value="zoomPercent"
              :options="zoomSelectOptions.map((option) => Number(option.value))"
              :show-fit="false"
              :native-select="true"
              select-test-id="editor-zoom"
              :select-title="m.common.zoom.level"
              :label="m.common.zoom.level"
              @update:model-value="onZoomValue"
            />
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--lg docx-toolbar-btn"
              data-testid="editor-fit-width"
              :aria-label="m.common.chrome.fitWidth"
              :title="m.common.chrome.fitWidth"
              @click="emit('fitWidth')"
            >
              <OfficeIcon name="move-horizontal" :size="18" />
              <span class="office-ribbon__btn-label">{{ m.common.chrome.fitWidth }}</span>
            </button>
          </div>
        </template>
      </OfficeRibbon>

      <DocxPageSetupDialog
        v-if="pageSetupOpen"
        :section-index="pageSetup.activeSectionIndex.value"
        :sections="pageSetupSectionOptions"
        :page-size="pageSetup.pageSize.value"
        :margins="pageSetup.margins.value"
        :read-only="readOnly"
        :is-dark="toolbarTheme === 'dark'"
        @apply="onPageSetupApply"
        @update:section-index="pageSetup.selectSection($event)"
        @close="pageSetupOpen = false"
      />
    </OfficeThemeProvider>
  </div>
</template>

<script setup lang="ts">
import { computed, ref, watch } from "vue"
import { sanitizeOfficeLink } from "@arcships/office-runtime/link-policy"
import { compareTextRangeBoundaries } from "@arcships/docx-core"
import type { DocxEditorController, DocxBorderPreset } from "@arcships/docx-core"
import {
  OfficeButton,
  OfficeDropdownMenu,
  OfficeIcon,
  OfficePopover,
  OfficeRibbon,
  OfficeThemeProvider,
  OfficeZoomControl,
} from "@arcships/vue-ui"
import type {
  OfficeIconName,
  OfficeMenuEntry,
  OfficeRibbonItem,
  OfficeRibbonTab,
  OfficeSelectOption,
} from "@arcships/vue-ui"
import { DOCX_FILE_ACCEPT } from "../composables/docx-file-types"
import { formatOfficeMessage } from "@arcships/office-interaction"
import { useDocxMessages } from "../i18n"
import DocxPageSetupDialog from "./DocxPageSetupDialog.vue"
import { useDocxPageSetup } from "../composables/useDocxPageSetup"
import type { DocxPageSetupApplyPatch } from "./page-setup-dialog-types"
import DocxTextColorPicker from "./DocxTextColorPicker.vue"

const props = withDefaults(
  defineProps<{
    controller: DocxEditorController
    zoom?: number
    readOnly?: boolean
    /** Host opted into switching read-only from the toolbar. */
    canToggleReadOnly?: boolean
    showThumbnails?: boolean
    showRuler?: boolean
    isMobile?: boolean
    inspectorOpen?: boolean
    showInspectorToggle?: boolean
    activeTab?: string
    currentPage?: number
    totalPages?: number
    /** Toolbar appearance. Defaults to the controller document theme. */
    theme?: "light" | "dark"
    /** Kept for host compatibility; paragraph style picker now lives in Inspector. */
    showStylePreview?: boolean
    /** True while the host renders the find & replace bar in the `find` slot. */
    findOpen?: boolean
    /** Host-owned find surface; off by default. */
    showFind?: boolean
    /** Host-owned page setup command; off by default. */
    showPageSetup?: boolean
    /** Host-owned comment authoring command; off by default. */
    showCommentTools?: boolean
    /** Host-owned list indentation commands; off by default. */
    showListDepth?: boolean
    /** Host-owned section-columns select; off by default. */
    showColumnControls?: boolean
  }>(),
  {
    showRuler: true,
    isMobile: false,
    inspectorOpen: false,
    showInspectorToggle: false,
    activeTab: undefined,
    showStylePreview: false,
    showFind: false,
    showPageSetup: false,
    showCommentTools: false,
    showListDepth: false,
    showColumnControls: false,
  }
)

const emit = defineEmits<{
  (e: "update:zoom", value: number): void
  (e: "toggleThumbnails"): void
  (e: "toggleRuler"): void
  (e: "toggleInspector"): void
  (e: "openReviewTab"): void
  (e: "fitWidth"): void
  (e: "selectPage", page: number): void
  (e: "toggleFind"): void
  (e: "update:readOnly", value: boolean): void
  (e: "update:activeTab", value: string): void
}>()

const m = useDocxMessages()
const APP_BADGE = "DOCX"
const toolbarTheme = computed(() => props.theme ?? props.controller.documentTheme)

const labels = computed(() => m.value.docx.refine)

// The DOM-free component renderer cannot mount Reka portals; keep native
// fallbacks there while the browser always gets the page-rendered controls.
const hasDocument = typeof document !== "undefined"
  && document.documentElement != null
  && typeof document.querySelectorAll === "function"
  && typeof document.body?.querySelectorAll === "function"

// ── Ribbon tabs ─────────────────────────────────────────────────────
const internalRibbonTab = ref(props.activeTab ?? "home")
watch(() => props.activeTab, (tab) => {
  if (tab) internalRibbonTab.value = tab
})
const activeRibbonTab = computed(() => props.activeTab ?? internalRibbonTab.value)
const ribbonCollapsed = ref(false)

function setActiveTab(tab: string): void {
  internalRibbonTab.value = tab
  emit("update:activeTab", tab)
}

// View and Review tabs keep read-safe controls enabled in read-only mode;
// editable actions (like editor-add-comment) guard themselves explicitly.
const ribbonReadOnly = computed(
  () => Boolean(props.readOnly) && activeRibbonTab.value !== "view" && activeRibbonTab.value !== "review",
)

const mobileQuickActions = computed<OfficeRibbonItem[]>(() => {
  const items: OfficeRibbonItem[] = [
    { id: "paste", label: m.value.docx.contextMenu.paste, icon: "clipboard-paste", disabled: Boolean(props.readOnly) },
    { id: "bold", label: m.value.docx.editor.bold, icon: "bold", active: Boolean(selectedRunStyle.value?.bold), pressed: Boolean(selectedRunStyle.value?.bold) },
    { id: "italic", label: m.value.docx.editor.italic, icon: "italic", active: Boolean(selectedRunStyle.value?.italic), pressed: Boolean(selectedRunStyle.value?.italic) },
    { id: "underline", label: m.value.docx.editor.underline, icon: "underline", active: Boolean(selectedRunStyle.value?.underline), pressed: Boolean(selectedRunStyle.value?.underline) },
    { id: "heading", label: labels.value.heading1, icon: "heading-1", active: isHeadingActive(1) },
    { id: "list", label: labels.value.bullets, icon: "list", active: props.controller.hasUnorderedList },
    { id: "comment", label: labels.value.comment, icon: "message-square-plus", disabled: Boolean(props.readOnly) || !canAddComment.value },
    { id: "find", label: m.value.docx.editor.find, icon: "search", disabled: false },
  ]
  return items
})

function onRibbonCommand(id: string): void {
  if (id === "undo") props.controller.undo()
  else if (id === "redo") props.controller.redo()
  else if (id === "paste") void props.controller.paste()
  else if (id === "bold") props.controller.toggleBold()
  else if (id === "italic") props.controller.toggleItalic()
  else if (id === "underline") props.controller.toggleUnderline()
  else if (id === "heading") {
    if (isHeadingActive(1)) applyStyleId(undefined)
    else props.controller.setHeading(1)
  } else if (id === "list") props.controller.toggleList("unordered")
  else if (id === "comment") onQuickComment()
  else if (id === "find") emit("toggleFind")
}

function isHeadingActive(level: number): boolean {
  const para = props.controller.selectedParagraph
  if (para?.style?.headingLevel === level) return true
  const styleId = props.controller.selectedParagraphStyleId ?? ""
  return styleId === `Heading${level}` || styleId === `Heading ${level}`
}

const selectedTableCell = computed(() => {
  const selection = props.controller.selection
  if (selection.kind !== "table-cell" || selection.tableRuntimeKey) {
    return undefined
  }
  return selection
})

const ribbonTabs = computed<OfficeRibbonTab[]>(() => [
  {
    id: "home",
    label: m.value.common.chrome.tabHome,
    groups: [
      { id: "clipboard", label: m.value.common.chrome.groupClipboard },
      { id: "font", label: m.value.common.chrome.groupFont },
      { id: "paragraph", label: m.value.common.chrome.groupParagraph },
      { id: "styles", label: m.value.common.chrome.groupStyles },
      { id: "review-quick", label: m.value.common.chrome.groupReview },
    ],
  },
  {
    id: "insert",
    label: m.value.common.chrome.tabInsert,
    groups: selectedTableCell.value
      ? [
          { id: "insert", label: m.value.common.chrome.groupInsert },
          { id: "table", label: m.value.common.chrome.groupTable },
        ]
      : [
          { id: "insert", label: m.value.common.chrome.groupInsert },
        ],
  },
  {
    id: "layout",
    label: m.value.common.chrome.tabLayout,
    groups: [
      { id: "page-setup", label: m.value.common.chrome.groupPageSetup },
    ],
  },
  {
    id: "review",
    label: m.value.common.chrome.tabReview,
    groups: [
      { id: "review", label: m.value.common.chrome.groupReview },
    ],
  },
  {
    id: "view",
    label: m.value.common.chrome.tabView,
    groups: [
      { id: "view", label: m.value.common.chrome.groupView },
      { id: "zoom", label: m.value.common.chrome.groupZoom },
    ],
  },
])

function applyStyleId(value: string | undefined): void {
  props.controller.setParagraphStyle(value)
}

async function onCut(): Promise<void> {
  const range = props.controller.activeTextRange
  if (range && compareTextRangeBoundaries(range.start, range.end) < 0) {
    await props.controller.copy()
    props.controller.deleteExpandedSelection(range)
  } else if (selectedTableCell.value?.cellRange) {
    await props.controller.copy()
    props.controller.clearTableSelection()
  }
}

// ── Clear formatting ────────────────────────────────────────────────
function onClearFormatting(): void {
  const style = props.controller.selectedRunStyle
  if (style?.bold) props.controller.toggleBold()
  if (style?.italic) props.controller.toggleItalic()
  if (style?.underline) props.controller.toggleUnderline()
  if (style?.strike) props.controller.toggleStrike()
  if (style?.verticalAlign === "superscript") props.controller.toggleSuperscript()
  if (style?.verticalAlign === "subscript") props.controller.toggleSubscript()
  if (style?.color !== undefined) props.controller.setTextColor(undefined)
  if (style?.highlight !== undefined) props.controller.setHighlight(undefined)
}

// ── Comment authoring ───────────────────────────────────────────────
const canAddComment = computed(() => Boolean(props.controller.activeTextRange))

function onAddComment(): void {
  props.controller.beginComment(props.controller.activeTextRange)
}

function onQuickComment(): void {
  emit("openReviewTab")
  if (!props.readOnly && props.controller.activeTextRange) {
    props.controller.beginComment(props.controller.activeTextRange)
  }
}

function onQuickRevisions(): void {
  emit("openReviewTab")
  if (!props.controller.showTrackedChanges) {
    props.controller.toggleShowTrackedChanges()
  }
}

function onInsertBookmark(): void {
  const name = typeof window !== "undefined"
    ? window.prompt(labels.value.bookmark, "")
    : null
  if (!name?.trim()) return
  const safeId = `#${name.trim().replace(/\s+/g, "-")}`
  props.controller.setLink(safeId)
}

// ── Page setup ─────────────────────────────────────────────────────
const pageSetupOpen = ref(false)
const pageSetup = useDocxPageSetup(props.controller)
const pageSetupSectionOptions = computed(() =>
  pageSetup.sections.value.map((section) => ({
    index: section.index,
    sectionNumber: section.sectionNumber,
  }))
)

function columnsLabel(count: number): string {
  if (count === 1) return m.value.docx.editor.columnsOne
  if (count === 2) return m.value.docx.editor.columnsTwo
  if (count === 3) return m.value.docx.editor.columnsThree
  return formatOfficeMessage(m.value.docx.editor.columnsMore, { count })
}

const columnOptions = computed(() => {
  const current = Math.max(1, Math.round(pageSetup.columns.value.count))
  const counts = [1, 2, 3]
  if (!counts.includes(current)) counts.push(current)
  return counts
    .sort((left, right) => left - right)
    .map((count) => ({ count, label: columnsLabel(count) }))
})

const columnsMenuItems = computed<OfficeMenuEntry[]>(() =>
  columnOptions.value.map((option) => ({
    type: "checkbox" as const,
    id: `columns-${option.count}`,
    label: option.label,
    checked: pageSetup.columns.value.count === option.count,
    onSelect: () => pageSetup.applyColumns(option.count),
  })),
)

function onColumnsNative(event: Event): void {
  const value = Number((event.target as HTMLSelectElement | null)?.value)
  if (!Number.isFinite(value)) return
  pageSetup.applyColumns(value)
}

function onPageSetupApply(patch: DocxPageSetupApplyPatch): void {
  pageSetup.applyPageSetup(patch)
  pageSetupOpen.value = false
}

// ── Zoom ────────────────────────────────────────────────────────────
const zoomLevels = [50, 75, 90, 100, 110, 125, 150, 175, 200]
const zoomPercent = ref(props.zoom ?? 100)
const zoomSelectOptions = computed<OfficeSelectOption[]>(() => {
  const current = Math.round(zoomPercent.value)
  const values = Number.isFinite(current) && !zoomLevels.includes(current)
    ? [...zoomLevels, current].sort((a, b) => a - b)
    : zoomLevels
  return values.map((value) => ({ value: String(value), label: `${value}%` }))
})

watch(() => props.zoom, (v) => { zoomPercent.value = v ?? 100 })

function onZoomValue(value: number): void {
  if (!Number.isFinite(value)) return
  zoomPercent.value = value
  emit("update:zoom", value)
}

// ── Derived values ──────────────────────────────────────────────────
const selectedRunStyle = computed(() => props.controller.selectedRunStyle)
const paragraphAlignment = computed(() => props.controller.selectedParagraph?.style?.align ?? "left")

const textColorValue = computed(() => {
  const color = selectedRunStyle.value?.color
  if (color && /^#[0-9a-fA-F]{6}$/.test(color)) return color
  return "#000000"
})

const highlightColorValue = computed(() => {
  const highlight = selectedRunStyle.value?.highlight
  if (highlight && /^#[0-9a-fA-F]{6}$/.test(highlight)) return highlight
  return "#ffff00"
})

const highlightPresetSwatches = computed(() => [
  { value: "yellow", label: m.value.docx.colors.yellow, color: "#fff59d" },
  { value: "green", label: m.value.docx.colors.green, color: "#bbf7d0" },
  { value: "cyan", label: m.value.docx.colors.cyan, color: "#a5f3fc" },
  { value: "magenta", label: m.value.docx.colors.magenta, color: "#f5d0fe" },
  { value: "red", label: m.value.docx.colors.red, color: "#fecaca" },
  { value: "blue", label: m.value.docx.colors.blue, color: "#bfdbfe" },
])

// ── Table commands ──────────────────────────────────────────────────
const selectedTableRange = computed(() => selectedTableCell.value?.cellRange)

const canMergeSelectedTableCells = computed(() => {
  const range = selectedTableRange.value
  return Boolean(
    range &&
      (range.anchorRowIndex !== range.focusRowIndex ||
        range.anchorCellIndex !== range.focusCellIndex)
  )
})

const canClearSelectedTableCells = computed(() => {
  const range = selectedTableRange.value
  return Boolean(
    range &&
      (range.anchorRowIndex !== range.focusRowIndex ||
        range.anchorCellIndex !== range.focusCellIndex)
  )
})

const canSplitSelectedTableCell = computed(() => {
  const selection = selectedTableCell.value
  if (!selection) return false
  const table = props.controller.model.nodes[selection.tableIndex]
  if (!table || table.type !== "table") return false
  const cell = table.rows[selection.rowIndex]?.cells[selection.cellIndex]
  return Boolean(
    cell &&
      ((cell.style?.gridSpan ?? 1) > 1 ||
        (cell.style?.rowSpan ?? 1) > 1 ||
        cell.style?.vMergeContinuation)
  )
})

function insertSelectedTableRow(direction: "above" | "below"): void {
  const selection = selectedTableCell.value
  if (!selection) return
  props.controller.insertTableRow(selection.tableIndex, selection.rowIndex, direction)
}

function insertSelectedTableColumn(direction: "left" | "right"): void {
  const selection = selectedTableCell.value
  if (!selection) return
  props.controller.insertTableColumn(
    selection.tableIndex,
    selection.cellIndex,
    direction,
    selection.rowIndex
  )
}

function deleteSelectedTableRow(): void {
  const selection = selectedTableCell.value
  if (!selection) return
  props.controller.deleteTableRow(selection.tableIndex, selection.rowIndex)
}

function deleteSelectedTableColumn(): void {
  const selection = selectedTableCell.value
  if (!selection) return
  props.controller.deleteTableColumn(
    selection.tableIndex,
    selection.cellIndex,
    selection.rowIndex
  )
}

function mergeSelectedTableCells(): void {
  const selection = selectedTableCell.value
  if (!selection) return
  props.controller.mergeTableCells(
    selection.tableIndex,
    selectedTableRange.value ?? {
      tableIndex: selection.tableIndex,
      anchorRowIndex: selection.rowIndex,
      anchorCellIndex: selection.cellIndex,
      focusRowIndex: selection.rowIndex,
      focusCellIndex: selection.cellIndex,
    }
  )
}

function splitSelectedTableCell(): void {
  const selection = selectedTableCell.value
  if (!selection) return
  props.controller.splitTableCell(
    selection.tableIndex,
    selection.rowIndex,
    selection.cellIndex
  )
}

function deleteSelectedTable(): void {
  const selection = selectedTableCell.value
  if (!selection) return
  props.controller.deleteTable(selection.tableIndex)
}

function selectWholeTable(): void {
  const selection = selectedTableCell.value
  if (!selection) return
  props.controller.selectWholeTable(selection.tableIndex)
}

function clearSelectedTableCells(): void {
  props.controller.clearTableSelection()
}

// ── Border presets ──────────────────────────────────────────────────
const borderPresets = computed<{ value: DocxBorderPreset; label: string }[]>(() => [
  { value: "bottom", label: m.value.docx.editor.borderPresets.bottom },
  { value: "top", label: m.value.docx.editor.borderPresets.top },
  { value: "left", label: m.value.docx.editor.borderPresets.left },
  { value: "right", label: m.value.docx.editor.borderPresets.right },
  { value: "none", label: m.value.docx.editor.borderPresets.none },
  { value: "all", label: m.value.docx.editor.borderPresets.all },
  { value: "outside", label: m.value.docx.editor.borderPresets.outside },
  { value: "inside", label: m.value.docx.editor.borderPresets.inside },
  { value: "inside-horizontal", label: m.value.docx.editor.borderPresets.insideHorizontal },
  { value: "inside-vertical", label: m.value.docx.editor.borderPresets.insideVertical },
  { value: "diagonal-down", label: m.value.docx.editor.borderPresets.diagonalDown },
  { value: "diagonal-up", label: m.value.docx.editor.borderPresets.diagonalUp },
  { value: "horizontal-line", label: m.value.docx.editor.borderPresets.horizontalLine },
])

const activeBorderPresetValue = computed(() => {
  const presets = props.controller.activeBorderPresets
  for (const p of borderPresets.value) {
    if (presets[p.value]) return p.value
  }
  return ""
})

const borderIcons: Record<DocxBorderPreset, OfficeIconName> = {
  bottom: "border-bottom",
  top: "border-top",
  left: "border-left",
  right: "border-right",
  none: "border-none",
  all: "border-all",
  outside: "border-all",
  inside: "plus-square",
  "inside-horizontal": "minus",
  "inside-vertical": "columns",
  "diagonal-down": "move-diagonal-2",
  "diagonal-up": "maximize",
  "horizontal-line": "minus",
}
const borderTableOnly = new Set<DocxBorderPreset>([
  "inside", "inside-horizontal", "inside-vertical", "diagonal-down", "diagonal-up",
])
const borderMenuItems = computed<OfficeMenuEntry[]>(() => {
  const items: OfficeMenuEntry[] = []
  for (const preset of borderPresets.value) {
    if (preset.value === "none" || preset.value === "diagonal-down" || preset.value === "horizontal-line") {
      items.push({ type: "separator" })
    }
    items.push({
      type: "checkbox",
      id: `border-${preset.value}`,
      label: preset.label,
      icon: borderIcons[preset.value],
      checked: Boolean(props.controller.activeBorderPresets[preset.value]),
      disabled: borderTableOnly.has(preset.value) && props.controller.selectedBorderContext !== "table",
      onSelect: () => props.controller.applyBorderPreset(preset.value),
    })
  }
  return items
})

const activeBorderPresets = computed(() =>
  borderPresets.value.filter((preset) => props.controller.activeBorderPresets[preset.value]),
)
const borderTriggerLabel = computed(() =>
  activeBorderPresets.value.length === 1 ? activeBorderPresets.value[0].label : m.value.docx.editor.borders,
)
const borderTriggerIcon = computed<OfficeIconName>(() =>
  activeBorderPresets.value.length === 1
    ? borderIcons[activeBorderPresets.value[0].value]
    : "border-all",
)

// ── Event handlers ──────────────────────────────────────────────────
function onTextColorNative(event: Event): void {
  onTextColorPicked((event.target as HTMLInputElement | null)?.value ?? "")
}

function onHighlightNative(event: Event): void {
  const value = (event.target as HTMLInputElement | null)?.value
  if (value) props.controller.setHighlight(value)
}

function onBorderNative(event: Event): void {
  const value = (event.target as HTMLSelectElement | null)?.value
  if (value) props.controller.applyBorderPreset(value as DocxBorderPreset)
}

function onTextColorPicked(value: string): void {
  props.controller.setTextColor(value || undefined)
}

function onHighlightColorPicked(value: string): void {
  props.controller.setHighlight(value || undefined)
}

function onLinkClick(): void {
  const existing = props.controller.selectedLink
  if (existing) {
    if (confirm(formatOfficeMessage(m.value.docx.editor.removeLink, { url: existing }))) {
      props.controller.setLink(undefined)
    }
    return
  }
  const url = window.prompt(m.value.docx.editor.enterUrl, "https://")
  if (!url) return
  const safeUrl = sanitizeOfficeLink(url)
  if (!safeUrl) {
    window.alert(m.value.docx.editor.unsupportedLink)
    return
  }
  props.controller.setLink(safeUrl)
}

function onInsertImage(): void {
  const input = document.createElement("input")
  input.type = "file"
  input.accept = "image/*"
  input.onchange = async () => {
    const file = input.files?.[0]
    if (file) {
      await props.controller.insertImageFile(file)
    }
  }
  input.click()
}

function onImport(): void {
  const input = document.createElement("input")
  input.type = "file"
  input.accept = DOCX_FILE_ACCEPT
  input.onchange = async () => {
    const file = input.files?.[0]
    if (file) {
      await props.controller.importDocxFile(file)
    }
  }
  input.click()
}

defineExpose({
  activeTab: activeRibbonTab,
  setActiveTab,
  openPageSetup(): void {
    pageSetupOpen.value = true
  },
})
</script>

<style scoped>
.docx-toolbar-shell {
  background: var(--office-chrome-bg, var(--office-background));
  border-bottom: 0;
  color: var(--office-foreground);
  flex: 0 0 auto;
  min-width: 0;
}

.docx-toolbar-shell--dark {
  background: var(--office-chrome-bg, var(--office-background));
  color: var(--office-foreground);
}

.docx-toolbar-shell :deep(button),
.docx-toolbar-shell :deep(input),
.docx-toolbar-shell :deep(select) {
  min-height: 0;
  min-block-size: 0;
}

.docx-ribbon-clipboard {
  display: flex;
  align-items: center;
  gap: 4px;
  min-block-size: 48px;
}

.docx-ribbon-rows--1 {
  grid-template-columns: auto;
}

.docx-ribbon-rows--3 {
  grid-template-columns: repeat(3, auto);
}

.docx-ribbon-style-tiles {
  display: flex;
  align-items: center;
  gap: 4px;
  min-block-size: 48px;
}

.docx-ribbon-row {
  display: flex;
  align-items: center;
  gap: 3px;
}

.docx-ribbon-lg-row {
  display: flex;
  align-items: center;
  gap: 4px;
  min-block-size: 48px;
}

.docx-ribbon-table-grid {
  display: flex;
  flex-direction: column;
  justify-content: center;
  gap: 4px;
  min-block-size: 48px;
}

.docx-ribbon-zoom {
  display: flex;
  align-items: center;
  gap: 6px;
  min-block-size: 48px;
}

.docx-ribbon-field {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-2xs);
  padding-inline: 4px;
}

.docx-toolbar-btn {
  color: var(--office-icon-ink, var(--office-muted-foreground));
}

.docx-toolbar-btn:hover:not(:disabled) {
  color: var(--office-foreground);
}

.docx-toolbar-btn.active,
.docx-toolbar-btn[aria-pressed="true"] {
  background: var(--office-app-accent-soft, var(--office-accent));
  color: var(--office-app-accent, var(--office-foreground));
}

.docx-toolbar-btn--danger {
  color: var(--office-destructive-foreground);
}

.docx-toolbar-color-row {
  position: relative;
  overflow: hidden;
}

.docx-toolbar-color-input {
  position: absolute;
  inset: 0;
  inline-size: 100%;
  block-size: 100%;
  opacity: 0;
  cursor: pointer;
}

.docx-highlight-popover-body {
  display: flex;
  flex-direction: column;
  gap: 8px;
}

.docx-highlight-swatches {
  display: flex;
  align-items: center;
  gap: 4px;
  padding-block-end: 8px;
  border-block-end: var(--office-hairline) solid var(--office-border-subtle);
}

.docx-highlight-swatch-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  inline-size: 22px;
  block-size: 22px;
  padding: 2px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-xs);
  background: var(--office-panel-surface);
  cursor: pointer;
}

.docx-highlight-swatch-btn--active {
  border-color: var(--office-app-accent);
  background: var(--office-app-accent-soft);
}

.docx-highlight-swatch-dot {
  inline-size: 14px;
  block-size: 14px;
  border-radius: var(--office-radius-xs);
}

.docx-highlight-clear-btn {
  margin-inline-start: auto;
  block-size: 22px;
  padding-inline: 8px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-xs);
  background: var(--office-chrome-card);
  color: var(--office-foreground);
  font-size: var(--office-text-2xs);
  cursor: pointer;
}

@container docx-shell (max-width: 639px) {
  .docx-toolbar-shell :deep(.office-ribbon__card) {
    overflow-x: auto;
    scrollbar-width: none;
  }

  .docx-toolbar-shell :deep(.office-ribbon__file-name) {
    display: none;
  }
}

@media (pointer: coarse) {
  .docx-toolbar-shell :deep(button),
  .docx-toolbar-shell :deep(input),
  .docx-toolbar-shell :deep(select) {
    position: relative;
  }

  .docx-toolbar-shell :deep(button)::after,
  .docx-toolbar-shell :deep(input)::after,
  .docx-toolbar-shell :deep(select)::after {
    content: "";
    position: absolute;
    inset-block-start: 50%;
    inset-inline-start: 50%;
    inline-size: max(100%, 44px);
    block-size: max(100%, 44px);
    translate: -50% -50%;
  }
}
</style>

<style>
.docx-border-menu {
  inline-size: 14rem;
  min-inline-size: 14rem;
}

.docx-text-color-popover {
  max-inline-size: none;
  padding: 12px;
}

@media (pointer: coarse) {
  .docx-toolbar-shell :deep(.office-ribbon__qa-btn),
  .docx-toolbar-shell :deep(.office-ribbon__btn),
  .docx-toolbar-shell :deep(button) {
    min-block-size: 44px;
    min-inline-size: 44px;
  }
}
</style>
