<template>
  <div class="docx-toolbar-shell" :class="{ 'docx-toolbar-shell--dark': toolbarTheme === 'dark' }" data-testid="docx-editor-toolbar">
    <OfficeThemeProvider :theme="toolbarTheme">
    <OfficeToolbar class="docx-toolbar-topbar">
      <template #leading>
        <OfficeToolbarGroup gap="sm" class="docx-toolbar-topbar__leading">
          <OfficeButton
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            :class="showThumbnails ? 'active' : undefined"
            data-testid="editor-toggle-thumbnails"
            :aria-label="m.docx.editor.togglePages"
            :aria-pressed="showThumbnails"
            :title="m.docx.editor.togglePages"
            @click="emit('toggleThumbnails')"
          >
            <OfficeIcon name="columns-2" />
          </OfficeButton>
          <span class="docx-toolbar-page-label" data-testid="docx-editor-page-current">
            Page {{ currentPage ?? 1 }} of {{ totalPages || "-" }}
          </span>
        </OfficeToolbarGroup>
      </template>

      <template #trailing>
        <OfficeToolbarGroup gap="md" class="docx-toolbar-topbar__actions">
          <!-- Host-owned find surface; off by default. -->
          <slot v-if="showFind || findOpen" name="find" />
          <OfficeIconButton
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            data-testid="editor-toggle-theme"
            :label="toolbarTheme === 'light' ? m.docx.editor.useDarkDocument : m.docx.editor.useLightDocument"
            :title="toolbarTheme === 'light' ? m.docx.editor.useDarkDocument : m.docx.editor.useLightDocument"
            @click="controller.setDocumentTheme(toolbarTheme === 'light' ? 'dark' : 'light')"
          >
            <OfficeIcon :hugeicon="toolbarTheme === 'light' ? Moon02Icon : Sun03Icon" />
          </OfficeIconButton>

          <OfficeToolbarSeparator />
          <OfficeIconButton
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            data-testid="editor-toggle-tracked-changes"
            :class="controller.showTrackedChanges ? 'active' : undefined"
            :aria-pressed="controller.showTrackedChanges"
            :label="m.docx.editor.showTrackedChanges"
            :title="m.docx.editor.showTrackedChanges"
            @click="controller.toggleShowTrackedChanges()"
          >
            <OfficeIcon :hugeicon="FileDiffIcon" />
          </OfficeIconButton>
          <OfficeIconButton
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            data-testid="editor-toggle-comments"
            :class="controller.showComments ? 'active' : undefined"
            :aria-pressed="controller.showComments"
            :label="m.docx.gutter.showComments"
            :title="m.docx.gutter.showComments"
            @click="controller.toggleShowComments()"
          >
            <OfficeIcon :hugeicon="Comment01Icon" />
          </OfficeIconButton>
          <OfficeIconButton
            v-if="canToggleReadOnly"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            data-testid="editor-toggle-readonly"
            :class="readOnly ? 'active' : undefined"
            :aria-pressed="readOnly"
            :label="readOnly ? m.docx.editor.switchToEditMode : m.docx.editor.switchToReadOnly"
            :title="readOnly ? m.docx.editor.switchToEditMode : m.docx.editor.switchToReadOnly"
            @click="emit('update:readOnly', !readOnly)"
          >
            <OfficeIcon :hugeicon="EditOffIcon" />
          </OfficeIconButton>
          <OfficeToolbarSeparator />
          <OfficeIconButton
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            data-testid="editor-import"
            :label="m.docx.editor.importDocx"
            :title="m.docx.editor.importTitle"
            :disabled="controller.isImporting"
            @click="onImport"
          >
            <OfficeIcon :hugeicon="Upload01Icon" />
          </OfficeIconButton>
          <!-- Export stays a native action: it never gets a disabled attribute,
               even while the document is read-only. -->
          <button
            data-testid="editor-export"
            type="button"
            class="office-ui office-button office-button--ghost office-button--size-icon-sm docx-toolbar-btn"
            :aria-label="m.docx.editor.downloadDocx"
            :title="m.docx.editor.exportTitle"
            :disabled="controller.isImporting ? true : undefined"
            @click="controller.exportDocx()"
          >
            <span class="office-button__content">
              <OfficeIcon :hugeicon="Download01Icon" />
            </span>
          </button>
        </OfficeToolbarGroup>
      </template>
    </OfficeToolbar>

    <div class="docx-toolbar-shell__formatting">
      <OfficeToolbar class="docx-toolbar">
        <!-- Formatting controls disable as a group in read-only; the zoom
             cluster stays outside so the reader can still scale the page. -->
        <fieldset class="docx-toolbar-fields" :disabled="readOnly">
        <!-- Undo/Redo -->
        <OfficeToolbarGroup gap="sm">
          <OfficeButton
            data-testid="editor-undo"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            :disabled="!controller.canUndo"
            :title="m.docx.editor.undo"
            :aria-label="m.docx.editor.undo"
            @click="controller.undo()"
          >
            <OfficeIcon name="undo-2" />
          </OfficeButton>
          <OfficeButton
            data-testid="editor-redo"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            :disabled="!controller.canRedo"
            :title="m.docx.editor.redo"
            :aria-label="m.docx.editor.redo"
            @click="controller.redo()"
          >
            <OfficeIcon name="redo-2" />
          </OfficeButton>
        </OfficeToolbarGroup>

        <OfficeToolbarSeparator />

        <!-- Paragraph style -->
        <template v-if="hasDocument">
          <OfficeSelect
            :model-value="styleSelectValue"
            :display-value="styleDisplayValue"
            :options="pageParagraphStyleOptions"
            :aria-label="m.docx.editor.paragraphStyle"
            :disabled="readOnly"
            size="sm"
            class="docx-toolbar-select-control docx-toolbar-style-select"
            content-class="docx-select-content docx-style-select-content"
            :content-theme="toolbarTheme"
            @update:model-value="onStyleSelect"
            @update:open="onStyleSelectOpen"
          />
        </template>
        <OfficeToolbarGroup
          v-else
          ref="stylePickerEl"
          gap="sm"
          class="docx-toolbar-style-picker"
          data-testid="editor-paragraph-style-picker"
          @pointerenter="onStylePickerEnter"
          @pointerleave="onStylePickerLeave"
        >
          <select
            class="office-ui docx-toolbar-select"
            data-testid="editor-paragraph-style"
            :value="styleSelectValue"
            @change="onStyleNativeChange"
            :title="m.docx.editor.paragraphStyle"
            :aria-label="m.docx.editor.paragraphStyle"
          >
            <option v-for="option of paragraphStyleOptions" :key="option.value" :value="option.value">
              {{ option.label }}
            </option>
          </select>
        </OfficeToolbarGroup>
        <DocxStylePreviewPopover
          v-if="showStylePreview && stylePreviewOpen"
          :open="stylePreviewOpen"
          :card-only="hasDocument"
          :styles="controller.availableParagraphStyles"
          :preview-style-id="stylePreviewStyleId"
          :document-theme="toolbarTheme"
          :x="stylePreviewPosition.x"
          :y="stylePreviewPosition.y"
          @hover="stylePreviewStyleId = $event"
          @select="onStylePreviewSelect"
          @pointerenter="cancelStylePreviewClose"
          @pointerleave="scheduleStylePreviewClose"
        />

        <!-- Font family / size / spacing -->
        <template v-if="hasDocument">
          <OfficeSelect
            :model-value="fontFamilySelectValue"
            :options="fontFamilyOptions"
            :aria-label="m.docx.editor.fontFamily"
            :disabled="readOnly"
            size="sm"
            class="docx-toolbar-select-control docx-toolbar-font-select"
            content-class="docx-select-content docx-font-select-content"
            :content-theme="toolbarTheme"
            @update:model-value="onFontFamilySelect"
          />
          <OfficeSelect
            :model-value="fontSizeSelectValue"
            :display-value="fontSizeSelectValue"
            :options="fontSizeOptions"
            :aria-label="m.docx.editor.fontSize"
            :disabled="readOnly"
            size="sm"
            class="docx-toolbar-select-control docx-toolbar-size-select"
            content-class="docx-select-content docx-size-select-content"
            :content-theme="toolbarTheme"
            @update:model-value="onFontSizeSelect"
          />
          <OfficeSelect
            :model-value="lineSpacingValue"
            :display-value="lineSpacingValue"
            :options="lineSpacingOptions"
            :aria-label="m.docx.editor.lineSpacing"
            :disabled="readOnly"
            size="sm"
            class="docx-toolbar-select-control docx-toolbar-spacing-select"
            content-class="docx-select-content docx-spacing-select-content"
            :content-theme="toolbarTheme"
            @update:model-value="onLineSpacingSelect"
          />
        </template>
        <OfficeToolbarGroup v-else gap="sm">
          <select
            class="office-ui docx-toolbar-select"
            data-testid="editor-font-family"
            :value="fontFamilySelectValue"
            @change="onFontFamilyNative"
            :title="m.docx.editor.fontFamily"
            :aria-label="m.docx.editor.fontFamily"
          >
            <option v-for="option of fontFamilyOptions" :key="option.value" :value="option.value">{{ option.label }}</option>
          </select>
          <select
            class="office-ui docx-toolbar-select docx-toolbar-select-sm"
            data-testid="editor-font-size"
            :value="fontSizeSelectValue"
            @change="onFontSizeNative"
            :title="m.docx.editor.fontSize"
            :aria-label="m.docx.editor.fontSize"
          >
            <option v-for="size of fontSizes" :key="size" :value="size">{{ size }}</option>
          </select>
          <select
            class="office-ui docx-toolbar-select docx-toolbar-select-sm"
            data-testid="editor-line-spacing"
            :value="lineSpacingValue"
            @change="onLineSpacingNative"
            :title="m.docx.editor.lineSpacing"
            :aria-label="m.docx.editor.lineSpacing"
          >
            <option v-for="spacing of LINE_SPACING_OPTIONS" :key="spacing" :value="spacing">{{ spacing }}</option>
          </select>
        </OfficeToolbarGroup>

        <OfficeToolbarSeparator />

        <!-- Text style toggles -->
        <OfficeToolbarGroup gap="sm">
          <OfficeButton
            data-testid="editor-bold"
            type="button"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn docx-toolbar-btn--text"
            :class="selectedRunStyle?.bold ? 'active' : undefined"
            :title="m.docx.editor.bold"
            :aria-label="m.docx.editor.bold"
            :aria-pressed="Boolean(selectedRunStyle?.bold)"
            :data-tooltip="m.docx.editor.bold"
            @click="controller.toggleBold()"
          >
            <OfficeIcon :hugeicon="TextBoldIcon" />
          </OfficeButton>
          <OfficeButton
            data-testid="editor-italic"
            type="button"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn docx-toolbar-btn--text"
            :class="selectedRunStyle?.italic ? 'active' : undefined"
            :title="m.docx.editor.italic"
            :aria-label="m.docx.editor.italic"
            :aria-pressed="Boolean(selectedRunStyle?.italic)"
            @click="controller.toggleItalic()"
          >
            <OfficeIcon :hugeicon="TextItalicIcon" />
          </OfficeButton>
          <OfficeButton
            data-testid="editor-underline"
            type="button"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn docx-toolbar-btn--text"
            :class="selectedRunStyle?.underline ? 'active' : undefined"
            :title="m.docx.editor.underline"
            :aria-label="m.docx.editor.underline"
            :aria-pressed="Boolean(selectedRunStyle?.underline)"
            @click="controller.toggleUnderline()"
          >
            <OfficeIcon :hugeicon="TextUnderlineIcon" />
          </OfficeButton>
          <OfficeButton
            data-testid="editor-strike"
            type="button"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn docx-toolbar-btn--text"
            :class="selectedRunStyle?.strike ? 'active' : undefined"
            :title="m.docx.editor.strikethrough"
            :aria-label="m.docx.editor.strikethrough"
            :aria-pressed="Boolean(selectedRunStyle?.strike)"
            @click="controller.toggleStrike()"
          >
            <OfficeIcon :hugeicon="TextStrikethroughIcon" />
          </OfficeButton>
          <OfficeButton
            type="button"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            :class="selectedRunStyle?.verticalAlign === 'superscript' ? 'active' : undefined"
            :title="m.docx.editor.superscript"
            :aria-label="m.docx.editor.superscript"
            :aria-pressed="selectedRunStyle?.verticalAlign === 'superscript'"
            @click="controller.toggleSuperscript()"
          >
            <OfficeIcon :hugeicon="TextSuperscriptIcon" />
          </OfficeButton>
          <OfficeButton
            type="button"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            :class="selectedRunStyle?.verticalAlign === 'subscript' ? 'active' : undefined"
            :title="m.docx.editor.subscript"
            :aria-label="m.docx.editor.subscript"
            :aria-pressed="selectedRunStyle?.verticalAlign === 'subscript'"
            @click="controller.toggleSubscript()"
          >
            <OfficeIcon :hugeicon="TextSubscriptIcon" />
          </OfficeButton>
        </OfficeToolbarGroup>

        <OfficeToolbarSeparator />

        <!-- Text color + Highlight color -->
        <OfficeToolbarGroup gap="sm">
          <template v-if="hasDocument">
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
                  class="office-ui office-button office-button--ghost office-button--size-icon-sm docx-toolbar-btn docx-toolbar-color-trigger"
                  data-testid="editor-text-color"
                  :aria-label="m.docx.editor.textColor"
                  :title="m.docx.editor.textColor"
                  :disabled="readOnly"
                >
                  <OfficeIcon :hugeicon="TextColorIcon" />
                  <span class="docx-toolbar-color-bar" :style="{ backgroundColor: textColorValue }" />
                </button>
              </template>
              <DocxTextColorPicker :color="textColorValue" :on-change="onTextColorPicked" />
            </OfficePopover>
            <OfficeDropdownMenu
              :items="highlightItems"
              :disabled="readOnly"
              side="bottom"
              align="start"
              content-class="docx-highlight-menu"
              :content-data="{ 'data-office-theme': toolbarTheme }"
              :menu-label="m.docx.editor.highlightColor"
            >
              <template #trigger>
                <button
                  type="button"
                  class="office-ui office-button office-button--ghost office-button--size-icon-sm docx-toolbar-btn docx-toolbar-color-trigger"
                  data-testid="editor-highlight-color"
                  :aria-label="m.docx.editor.highlightColor"
                  :title="m.docx.editor.highlightColor"
                  :disabled="readOnly"
                >
                  <OfficeIcon :hugeicon="HighlighterIcon" />
                  <span class="docx-toolbar-color-bar" :style="{ backgroundColor: highlightColorValue }" />
                </button>
              </template>
            </OfficeDropdownMenu>
          </template>
          <template v-else>
            <div class="docx-toolbar-color-picker" :title="m.docx.editor.textColor">
              <input
                type="color"
                class="docx-toolbar-color-input"
                data-testid="editor-text-color"
                :value="textColorValue"
                :aria-label="m.docx.editor.textColor"
                @input="onTextColorNative"
              />
              <span class="docx-toolbar-color-label">A</span>
            </div>
            <div class="docx-toolbar-color-picker" :title="m.docx.editor.highlightColor">
              <input
                type="color"
                class="docx-toolbar-color-input"
                data-testid="editor-highlight-color"
                :value="highlightColorValue"
                :aria-label="m.docx.editor.highlightColor"
                @input="onHighlightNative"
              />
              <span class="docx-toolbar-color-label docx-toolbar-highlight-label">H</span>
            </div>
          </template>
          <OfficeButton
            data-testid="editor-link"
            type="button"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            :class="controller.selectedLink ? 'active' : undefined"
            :title="m.docx.editor.link"
            :aria-label="m.docx.editor.link"
            :aria-pressed="Boolean(controller.selectedLink)"
            @click="onLinkClick"
          >
            <OfficeIcon :hugeicon="Link02Icon" />
          </OfficeButton>
        </OfficeToolbarGroup>

        <OfficeToolbarSeparator />

        <!-- Alignment -->
        <OfficeToolbarGroup gap="sm">
          <OfficeButton
            data-testid="editor-align-left"
            type="button"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            :class="paragraphAlignment === 'left' ? 'active' : undefined"
            :title="m.docx.editor.alignLeft"
            :aria-label="m.docx.editor.alignLeft"
            :aria-pressed="paragraphAlignment === 'left'"
            @click="controller.setAlignment('left')"
          >
            <OfficeIcon :hugeicon="TextAlignLeft01Icon" />
          </OfficeButton>
          <OfficeButton
            data-testid="editor-align-center"
            type="button"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            :class="paragraphAlignment === 'center' ? 'active' : undefined"
            :title="m.docx.editor.alignCenter"
            :aria-label="m.docx.editor.alignCenter"
            :aria-pressed="paragraphAlignment === 'center'"
            @click="controller.setAlignment('center')"
          >
            <OfficeIcon :hugeicon="TextAlignCenterIcon" />
          </OfficeButton>
          <OfficeButton
            data-testid="editor-align-right"
            type="button"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            :class="paragraphAlignment === 'right' ? 'active' : undefined"
            :title="m.docx.editor.alignRight"
            :aria-label="m.docx.editor.alignRight"
            :aria-pressed="paragraphAlignment === 'right'"
            @click="controller.setAlignment('right')"
          >
            <OfficeIcon :hugeicon="TextAlignRight01Icon" />
          </OfficeButton>
          <OfficeButton
            data-testid="editor-align-justify"
            type="button"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            :class="paragraphAlignment === 'justify' ? 'active' : undefined"
            :title="m.docx.editor.justify"
            :aria-label="m.docx.editor.justify"
            :aria-pressed="paragraphAlignment === 'justify'"
            @click="controller.setAlignment('justify')"
          >
            <OfficeIcon :hugeicon="TextAlignJustifyLeftIcon" />
          </OfficeButton>
        </OfficeToolbarGroup>

        <OfficeToolbarSeparator />

        <!-- Lists -->
        <OfficeToolbarGroup gap="sm">
          <OfficeButton
            type="button"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            :class="controller.hasUnorderedList ? 'active' : undefined"
            :title="m.docx.editor.bulletList"
            :aria-label="m.docx.editor.bulletList"
            :aria-pressed="controller.hasUnorderedList"
            @click="controller.toggleList('unordered')"
          >
            <OfficeIcon :hugeicon="LeftToRightListBulletIcon" />
          </OfficeButton>
          <OfficeButton
            type="button"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            :class="controller.hasOrderedList ? 'active' : undefined"
            :title="m.docx.editor.numberedList"
            :aria-label="m.docx.editor.numberedList"
            :aria-pressed="controller.hasOrderedList"
            @click="controller.toggleList('ordered')"
          >
            <OfficeIcon :hugeicon="LeftToRightListNumberIcon" />
          </OfficeButton>
          <OfficeButton
            v-if="showListDepth"
            data-testid="editor-indent"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            :title="m.docx.editor.increaseIndentTitle"
            :aria-label="m.docx.editor.increaseIndent"
            :disabled="!canIncreaseListDepth"
            @click="controller.adjustSelectedListDepth(1)"
          >
            <OfficeIcon name="arrow-right" />
          </OfficeButton>
          <OfficeButton
            v-if="showListDepth"
            data-testid="editor-outdent"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            :title="m.docx.editor.decreaseIndentTitle"
            :aria-label="m.docx.editor.decreaseIndent"
            :disabled="!canDecreaseListDepth"
            @click="controller.adjustSelectedListDepth(-1)"
          >
            <OfficeIcon name="arrow-left" />
          </OfficeButton>
        </OfficeToolbarGroup>

        <OfficeToolbarSeparator />

        <!-- Borders -->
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
                class="office-ui office-button office-button--ghost office-button--size-sm docx-toolbar-btn docx-toolbar-border-trigger"
                data-testid="editor-borders"
                :aria-label="borderTriggerLabel && borderTriggerLabel !== m.docx.editor.borders ? `${m.docx.editor.borders}: ${borderTriggerLabel}` : m.docx.editor.borders"
                :disabled="readOnly"
              >
                <OfficeIcon :hugeicon="borderTriggerIcon" />
                <span>{{ borderTriggerLabel }}</span>
              </button>
            </template>
          </OfficeDropdownMenu>
        </template>
        <select
          v-else
          class="office-ui docx-toolbar-select"
          data-testid="editor-borders"
          :value="activeBorderPresetValue"
          @change="onBorderNative"
          :title="m.docx.editor.borders"
          :aria-label="m.docx.editor.borders"
        >
          <option value="">{{ m.docx.editor.borders }}</option>
          <option v-for="preset of borderPresets" :key="preset.value" :value="preset.value">
            {{ preset.label }}
          </option>
        </select>

        <OfficeToolbarSeparator />

        <!-- Insert image + Insert table + New comment -->
        <OfficeToolbarGroup gap="sm">
          <OfficeButton
            data-testid="editor-insert-image"
            type="button"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            :title="m.docx.editor.insertImage"
            :aria-label="m.docx.editor.insertImage"
            @click="onInsertImage"
          >
            <OfficeIcon :hugeicon="ImageAdd01Icon" />
          </OfficeButton>
          <OfficeButton
            data-testid="editor-insert-table"
            type="button"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            :title="m.docx.editor.insertTable"
            :aria-label="m.docx.editor.insertTable"
            @click="controller.insertTable()"
          >
            <OfficeIcon :hugeicon="Table01Icon" />
          </OfficeButton>
          <select
            v-if="showColumnControls"
            data-testid="editor-columns"
            class="office-ui docx-toolbar-select docx-toolbar-select-sm"
            :value="pageSetup.columns.value.count"
            @change="onColumnsNative"
            :title="m.docx.editor.columns"
            :aria-label="m.docx.editor.columns"
          >
            <option v-for="option of columnOptions" :key="option.count" :value="option.count">
              {{ option.label }}
            </option>
          </select>
          <span v-else class="docx-toolbar-columns-label">
            <OfficeIcon :hugeicon="ColumnsThreeCogIcon" />
            <span>{{ m.docx.editor.columnsShortOne }}</span>
          </span>
          <OfficeButton
            v-if="showCommentTools"
            data-testid="editor-add-comment"
            type="button"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            :class="controller.commentComposer ? 'active' : undefined"
            :disabled="readOnly || !canAddComment"
            :title="m.docx.editor.addCommentTitle"
            :aria-label="m.docx.editor.addComment"
            @click="onAddComment"
          >
            <OfficeIcon :hugeicon="Comment01Icon" />
          </OfficeButton>
        </OfficeToolbarGroup>

        <OfficeToolbarSeparator />

        <!-- Page setup (host opt-in; absent from the reference toolbar) -->
        <OfficeToolbarGroup v-if="showPageSetup" gap="sm">
          <OfficeButton
            type="button"
            variant="ghost"
            size="icon-sm"
            class="docx-toolbar-btn"
            :class="pageSetupOpen ? 'active' : undefined"
            data-testid="editor-page-setup"
            :title="m.docx.pageSetup.open"
            :aria-label="m.docx.pageSetup.open"
            :aria-expanded="pageSetupOpen"
            @click="pageSetupOpen = true"
          >
            <OfficeIcon name="settings" />
          </OfficeButton>
        </OfficeToolbarGroup>

        <!-- Table structure commands for the selected cell/range -->
        <OfficeToolbarGroup
          v-if="selectedTableCell"
          gap="sm"
          class="docx-toolbar-group--table"
          data-testid="editor-table-actions"
        >
          <OfficeButton data-testid="editor-table-row-above" variant="ghost" size="xs" class="docx-toolbar-btn" :title="m.docx.contextMenu.insertRowAbove" @click="insertSelectedTableRow('above')">R↑</OfficeButton>
          <OfficeButton data-testid="editor-table-row-below" variant="ghost" size="xs" class="docx-toolbar-btn" :title="m.docx.contextMenu.insertRowBelow" @click="insertSelectedTableRow('below')">R↓</OfficeButton>
          <OfficeButton data-testid="editor-table-column-left" variant="ghost" size="xs" class="docx-toolbar-btn" :title="m.docx.contextMenu.insertColumnLeft" @click="insertSelectedTableColumn('left')">C←</OfficeButton>
          <OfficeButton data-testid="editor-table-column-right" variant="ghost" size="xs" class="docx-toolbar-btn" :title="m.docx.contextMenu.insertColumnRight" @click="insertSelectedTableColumn('right')">C→</OfficeButton>
          <OfficeButton data-testid="editor-table-delete-row" variant="ghost" size="xs" class="docx-toolbar-btn" :title="m.docx.contextMenu.deleteRow" @click="deleteSelectedTableRow()">R×</OfficeButton>
          <OfficeButton data-testid="editor-table-delete-column" variant="ghost" size="xs" class="docx-toolbar-btn" :title="m.docx.contextMenu.deleteColumn" @click="deleteSelectedTableColumn()">C×</OfficeButton>
          <OfficeButton
            data-testid="editor-table-merge"
            variant="ghost"
            size="xs"
            class="docx-toolbar-btn"
            :title="m.docx.contextMenu.mergeCells"
            :disabled="!canMergeSelectedTableCells"
            @click="mergeSelectedTableCells()"
          >⧉</OfficeButton>
          <OfficeButton
            data-testid="editor-table-split"
            variant="ghost"
            size="xs"
            class="docx-toolbar-btn"
            :title="m.docx.contextMenu.splitCell"
            :disabled="!canSplitSelectedTableCell"
            @click="splitSelectedTableCell()"
          >⧅</OfficeButton>
          <OfficeButton
            data-testid="editor-table-select-all"
            variant="ghost"
            size="xs"
            class="docx-toolbar-btn"
            :title="m.docx.contextMenu.selectTable"
            @click="selectWholeTable()"
          >▦</OfficeButton>
          <OfficeButton
            data-testid="editor-table-clear"
            variant="ghost"
            size="xs"
            class="docx-toolbar-btn"
            :title="m.docx.contextMenu.clearContents"
            :disabled="!canClearSelectedTableCells"
            @click="clearSelectedTableCells()"
          >⌫</OfficeButton>
          <OfficeButton data-testid="editor-table-delete" variant="ghost" size="xs" class="docx-toolbar-btn" :title="m.docx.contextMenu.deleteTable" @click="deleteSelectedTable()">T×</OfficeButton>
        </OfficeToolbarGroup>
        </fieldset>

        <OfficeToolbarGroup gap="sm" class="docx-toolbar-zoom">
          <template v-if="hasDocument">
            <OfficeButton
              type="button"
              variant="ghost"
              size="icon-sm"
              class="docx-toolbar-btn"
              :aria-label="m.common.zoom.out"
              :title="m.common.zoom.out"
              :disabled="zoomPercent <= zoomLevels[0]"
              @click="stepZoom(-1)"
            >
              <OfficeIcon :hugeicon="MinusSignCircleIcon" />
            </OfficeButton>
            <OfficeSelect
              :model-value="String(Math.round(zoomPercent))"
              :display-value="`${Math.round(zoomPercent)}%`"
              :options="zoomSelectOptions"
              :aria-label="m.common.zoom.level"
              align="end"
              size="sm"
              class="docx-toolbar-select-control docx-toolbar-zoom-select"
              content-class="docx-select-content docx-zoom-select-content"
              :content-theme="toolbarTheme"
              @update:model-value="onZoomSelect"
            />
            <OfficeButton
              type="button"
              variant="ghost"
              size="icon-sm"
              class="docx-toolbar-btn"
              :aria-label="m.common.zoom.in"
              :title="m.common.zoom.in"
              :disabled="zoomPercent >= zoomLevels[zoomLevels.length - 1]"
              @click="stepZoom(1)"
            >
              <OfficeIcon :hugeicon="PlusSignCircleIcon" />
            </OfficeButton>
          </template>
          <OfficeZoomControl
            v-else
            :model-value="zoomPercent"
            :options="zoomSelectOptions.map((option) => Number(option.value))"
            :show-fit="false"
            :native-select="true"
            select-test-id="editor-zoom"
            :select-title="m.common.zoom.level"
            :label="m.common.zoom.level"
            @update:model-value="onZoomValue"
          />
        </OfficeToolbarGroup>
      </OfficeToolbar>
    </div>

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
import { computed, nextTick, onUnmounted, ref, watch } from "vue"
import { sanitizeOfficeLink } from "@arcships/office-runtime/link-policy"
import type { DocxEditorController, DocxBorderPreset, HeadingLevel } from "@arcships/docx-core"
import {
  OfficeBadge,
  OfficeButton,
  OfficeDropdownMenu,
  OfficeIcon,
  OfficeIconButton,
  OfficePageControl,
  OfficePopover,
  OfficeSelect,
  OfficeToolbar,
  OfficeToolbarGroup,
  OfficeToolbarSeparator,
  OfficeThemeProvider,
  OfficeZoomControl,
} from "@arcships/vue-ui"
import {
  ArrowExpandDiagonal01Icon,
  ArrowExpandDiagonal02Icon,
  BorderAll01Icon,
  BorderBottom01Icon,
  BorderLeft01Icon,
  BorderNone01Icon,
  BorderRight01Icon,
  BorderTop01Icon,
  ColumnsThreeCogIcon,
  Comment01Icon,
  Download01Icon,
  EditOffIcon,
  FileDiffIcon,
  HighlighterIcon,
  ImageAdd01Icon,
  LeftToRightListBulletIcon,
  LeftToRightListNumberIcon,
  Link02Icon,
  MinusSignCircleIcon,
  MinusSignIcon,
  Moon02Icon,
  PlusSignCircleIcon,
  PlusSignIcon,
  SquarePlusIcon,
  Sun03Icon,
  Table01Icon,
  TextAlignCenterIcon,
  TextAlignJustifyLeftIcon,
  TextAlignLeft01Icon,
  TextAlignRight01Icon,
  TextBoldIcon,
  TextColorIcon,
  TextItalicIcon,
  TextStrikethroughIcon,
  TextSubscriptIcon,
  TextSuperscriptIcon,
  TextUnderlineIcon,
  Upload01Icon,
} from "@hugeicons/core-free-icons"
import type { OfficeMenuEntry, OfficeSelectOption } from "@arcships/vue-ui"
import { DOCX_FILE_ACCEPT } from "../composables/docx-file-types"
import { formatOfficeMessage } from "@arcships/office-interaction"
import { useDocxMessages } from "../i18n"
import DocxPageSetupDialog from "./DocxPageSetupDialog.vue"
import { useDocxPageSetup } from "../composables/useDocxPageSetup"
import type { DocxPageSetupApplyPatch } from "./page-setup-dialog-types"
import DocxStylePreviewPopover from "./DocxStylePreviewPopover.vue"
import DocxTextColorPicker from "./DocxTextColorPicker.vue"

const props = withDefaults(
  defineProps<{
    controller: DocxEditorController
    zoom?: number
    readOnly?: boolean
    /** Host opted into switching read-only from the toolbar. */
    canToggleReadOnly?: boolean
    showThumbnails?: boolean
    currentPage?: number
    totalPages?: number
    /** Toolbar appearance. Defaults to the controller document theme. */
    theme?: "light" | "dark"
    /** Hovering the paragraph-style picker previews each style. */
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
    /** Host-owned section-columns select; off by default (reference shows a label). */
    showColumnControls?: boolean
  }>(),
  {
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
  (e: "selectPage", page: number): void
  (e: "toggleFind"): void
  (e: "update:readOnly", value: boolean): void
}>()

const toolbarTheme = computed(() => props.theme ?? props.controller.documentTheme)
// The DOM-free component renderer cannot mount Reka portals; keep native
// fallbacks there while the browser always gets the page-rendered controls.
const hasDocument = typeof document !== "undefined"
  && document.documentElement != null
  && typeof document.querySelectorAll === "function"
  && typeof document.body?.querySelectorAll === "function"

// ── Paragraph style picker + preview card ───────────────────────────
const stylePickerEl = ref<InstanceType<typeof OfficeToolbarGroup> | undefined>()

function stylePickerElement(): HTMLElement | undefined {
  const instance = stylePickerEl.value as unknown
  if (!instance) return undefined
  const root = (instance as { $el?: unknown }).$el ?? instance
  return typeof (root as HTMLElement).getBoundingClientRect === "function"
    ? (root as HTMLElement)
    : undefined
}

function onStylePickerEnter(): void {
  if (props.showStylePreview === false) return
  const rect = stylePickerElement()?.getBoundingClientRect?.()
  stylePreviewStyleId.value = props.controller.selectedParagraphStyleId
  stylePreviewPosition.value = rect
    ? { x: Math.round(rect.left), y: Math.round(rect.bottom + 6) }
    : { x: 0, y: 0 }
  stylePreviewOpen.value = true
  cancelStylePreviewClose()
}

function onStylePickerLeave(): void {
  scheduleStylePreviewClose()
}

function onStyleNativeChange(event: Event): void {
  onStyleSelect((event.target as HTMLSelectElement | null)?.value ?? "")
}

const stylePreviewOpen = ref(false)
const stylePreviewStyleId = ref<string | undefined>()
const stylePreviewPosition = ref({ x: 0, y: 0 })
let stylePreviewHideTimer: ReturnType<typeof setTimeout> | undefined

function cancelStylePreviewClose(): void {
  if (stylePreviewHideTimer !== undefined) clearTimeout(stylePreviewHideTimer)
  stylePreviewHideTimer = undefined
}

function closeStylePreview(): void {
  cancelStylePreviewClose()
  stylePreviewOpen.value = false
  stylePreviewStyleId.value = undefined
}

function scheduleStylePreviewClose(): void {
  cancelStylePreviewClose()
  stylePreviewHideTimer = setTimeout(closeStylePreview, 120)
}

function styleSelectContent(): HTMLElement | null {
  return document.querySelector<HTMLElement>(".docx-style-select-content")
}

function openStylePreviewFor(styleId: string | undefined, item?: Element | null): void {
  if (!props.showStylePreview) return
  const content = styleSelectContent()
  if (!content) return
  const contentRect = content.getBoundingClientRect()
  const itemRect = item?.getBoundingClientRect?.()
  stylePreviewStyleId.value = styleId
  // Upstream flips the card below the item when the 262 px card no longer has
  // room to the right (390 px capture); desktop aligns it to the item top.
  stylePreviewPosition.value = window.innerWidth < 640
    ? {
        x: Math.round(contentRect.left - 67),
        y: Math.round(itemRect ? itemRect.bottom + 6 : contentRect.top + 40),
      }
    : {
        x: Math.round(contentRect.right - 11),
        y: Math.round(itemRect ? itemRect.top : contentRect.top + 34),
      }
  stylePreviewOpen.value = true
  cancelStylePreviewClose()
}

function bindStyleOptionHover(content: HTMLElement): void {
  if (content.dataset.docxStyleHover === "true") return
  content.dataset.docxStyleHover = "true"
  content.addEventListener("pointerover", (event) => {
    const target = event.target
    if (!(target instanceof Element)) return
    const item = target.closest('[data-slot="select-item"]')
    if (!item) return
    const label = item.textContent?.trim() ?? ""
    const option = paragraphStyleOptions.value.find((entry) => entry.label === label)
    openStylePreviewFor(option?.value || undefined, item)
  })
}

async function onStyleSelectOpen(open: boolean): Promise<void> {
  if (!open) {
    closeStylePreview()
    return
  }
  if (!props.showStylePreview) return
  await nextTick()
  requestAnimationFrame(() => {
    const content = styleSelectContent()
    if (content) bindStyleOptionHover(content)
    const selected = content?.querySelector('[data-slot="select-item"][data-state="checked"]')
      ?? content?.querySelector('[data-slot="select-item"]')
    openStylePreviewFor(props.controller.selectedParagraphStyleId, selected ?? null)
    if (window.innerWidth >= 640) {
      stylePreviewPosition.value = {
        x: stylePreviewPosition.value.x + 2,
        y: stylePreviewPosition.value.y - 2,
      }
    }
  })
}

const paragraphStyleOptions = computed<OfficeSelectOption[]>(() => [
  { value: "", label: m.value.docx.editor.normal },
  ...props.controller.availableParagraphStyles.map((style) => ({ value: style.id, label: style.name })),
])
// Reka's SelectItem rejects an empty string. The page-rendered select starts
// at "No Spacing" like the reference; the native fallback keeps the "Normal"
// empty option for its HTML select.
const pageParagraphStyleOptions = computed(() =>
  paragraphStyleOptions.value.filter((option) => option.value !== ""),
)
const styleSelectValue = computed(() => props.controller.selectedParagraphStyleId ?? "")
const styleDisplayValue = computed(() =>
  props.controller.availableParagraphStyles.find((style) => style.id === styleSelectValue.value)?.name
    ?? m.value.docx.editor.normal
)

function applyStyleId(value: string | undefined): void {
  if (value && value.startsWith("Heading")) {
    const level = Number.parseInt(value.replace("Heading ", ""))
    if (level >= 1 && level <= 6) {
      props.controller.setHeading(level as HeadingLevel)
      return
    }
  }
  props.controller.setParagraphStyle(value)
}

function onStyleSelect(value: string): void {
  applyStyleId(value || undefined)
  closeStylePreview()
}

function onStylePreviewSelect(styleId: string | undefined): void {
  applyStyleId(styleId)
  closeStylePreview()
}

// ── Comment authoring ───────────────────────────────────────────────
// A new comment needs a selection (or a caret) in the document; the composer
// itself is rendered in the annotation pane beside the anchored page.
const canAddComment = computed(() => Boolean(props.controller.activeTextRange))

function onAddComment(): void {
  props.controller.beginComment(props.controller.activeTextRange)
}

// ── Select options ──────────────────────────────────────────────────
const FONT_FAMILIES = ["Calibri", "Arial", "Times New Roman", "Georgia", "Helvetica", "Courier New"] as const
const fontSizes = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48]
const LINE_SPACING_OPTIONS = [1, 1.15, 1.2, 1.5, 2, 2.5, 3] as const
const m = useDocxMessages()

const baseFontFamilyOptions: OfficeSelectOption[] = FONT_FAMILIES.map((value) => ({
  value,
  label: value,
  fontFamily: value === "Calibri" ? undefined : value,
}))
const fontFamilySelectValue = computed(() => {
  const raw = props.controller.selectedRunStyle?.fontFamily?.trim()
  return raw && raw.length > 0 ? raw : "Calibri"
})
const fontFamilyOptions = computed<OfficeSelectOption[]>(() => {
  const current = fontFamilySelectValue.value
  if (baseFontFamilyOptions.some((option) => option.value.toLowerCase() === current.toLowerCase())) {
    return baseFontFamilyOptions.find((option) => option.value.toLowerCase() === current.toLowerCase())?.value === current
      ? baseFontFamilyOptions
      : [{ value: current, label: current, fontFamily: current }, ...baseFontFamilyOptions]
  }
  return [{ value: current, label: current, fontFamily: current }, ...baseFontFamilyOptions]
})
const fontSizeOptions: OfficeSelectOption[] = fontSizes.map((size) => ({
  value: String(size),
  label: `${size} pt`,
}))
const fontSizeSelectValue = computed(() => {
  const value = Number(props.controller.selectedRunStyle?.fontSizePt ?? 12)
  return Number.isFinite(value) ? String(Math.round(value)) : "12"
})
const lineSpacingOptions: OfficeSelectOption[] = LINE_SPACING_OPTIONS.map((value) => ({
  value: String(value),
  label: `${value}x`,
}))

// ── Page setup ─────────────────────────────────────────────────────
// Margins/paper size/orientation live on the section that holds the caret. The
// dialog edits that section and offers a picker when the document has more
// than one.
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

function stepZoom(direction: -1 | 1): void {
  const current = Math.round(zoomPercent.value)
  const index = zoomLevels.indexOf(current as (typeof zoomLevels)[number])
  let nextIndex = index
  if (index < 0) {
    nextIndex = -1
    if (direction < 0) {
      for (let i = zoomLevels.length - 1; i >= 0; i -= 1) {
        if (zoomLevels[i] < current) { nextIndex = i; break }
      }
    } else {
      nextIndex = zoomLevels.findIndex((value) => value > current)
    }
  } else {
    nextIndex = Math.min(zoomLevels.length - 1, Math.max(0, index + direction))
  }
  if (nextIndex >= 0) onZoomValue(zoomLevels[nextIndex])
}

function onZoomSelect(value: string): void {
  const next = Number(value)
  if (Number.isFinite(next)) onZoomValue(next)
}

function onRevisionDisplayChange(event: Event): void {
  const value = (event.target as HTMLSelectElement).value
  if (value === "inline" || value === "balloons" || value === "none") {
    props.controller.setRevisionDisplay(value)
  }
}

// ── Derived values ──────────────────────────────────────────────────
const selectedRunStyle = computed(() => props.controller.selectedRunStyle)
const paragraphAlignment = computed(() => props.controller.selectedParagraph?.style?.align ?? "left")

// Revisions are only counted while they are visible, so `null` means "unknown"
// rather than "none": the buttons stay enabled so a document whose edits are
// currently hidden can still be cleaned up.
const hasTrackedChanges = computed(() => props.controller.trackedChangeCount !== 0)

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

const lineSpacingValue = computed(() => {
  const ls = props.controller.selectedLineSpacing
  const multiple = ls.multiple
  const presets = [1, 1.15, 1.2, 1.5, 2, 2.5, 3]
  const closest = presets.reduce((prev, curr) =>
    Math.abs(curr - multiple) < Math.abs(prev - multiple) ? curr : prev
  )
  return String(closest)
})

const selectedListLevel = computed<number | undefined>(() => {
  const numbering = props.controller.selectedParagraph?.style?.numbering
  if (!numbering || numbering.numId <= 0) return undefined
  return Math.max(0, numbering.ilvl ?? 0)
})
const canIncreaseListDepth = computed(
  () => selectedListLevel.value !== undefined && selectedListLevel.value < 8
)
const canDecreaseListDepth = computed(() => (selectedListLevel.value ?? 0) > 0)

// ── Table commands ──────────────────────────────────────────────────
const selectedTableCell = computed(() => {
  const selection = props.controller.selection
  if (selection.kind !== "table-cell" || selection.tableRuntimeKey) {
    return undefined
  }
  return selection
})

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

const borderIcons: Record<DocxBorderPreset, typeof BorderAll01Icon> = {
  bottom: BorderBottom01Icon,
  top: BorderTop01Icon,
  left: BorderLeft01Icon,
  right: BorderRight01Icon,
  none: BorderNone01Icon,
  all: BorderAll01Icon,
  outside: BorderAll01Icon,
  inside: SquarePlusIcon,
  "inside-horizontal": MinusSignIcon,
  "inside-vertical": ColumnsThreeCogIcon,
  "diagonal-down": ArrowExpandDiagonal01Icon,
  "diagonal-up": ArrowExpandDiagonal02Icon,
  "horizontal-line": MinusSignIcon,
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
      hugeicon: borderIcons[preset.value],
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
const borderTriggerIcon = computed(() =>
  activeBorderPresets.value.length === 1
    ? borderIcons[activeBorderPresets.value[0].value]
    : BorderAll01Icon,
)

// ── Event handlers ──────────────────────────────────────────────────
function onFontFamilySelect(value: string): void {
  if (value) props.controller.setFontFamily(value)
}

function onFontSizeSelect(value: string): void {
  const size = Number(value)
  if (Number.isFinite(size) && size > 0) props.controller.setFontSize(size)
}

function onLineSpacingSelect(value: string): void {
  const spacing = Number(value)
  if (Number.isFinite(spacing)) props.controller.setLineSpacing(spacing)
}

function onFontFamilyNative(event: Event): void {
  onFontFamilySelect((event.target as HTMLSelectElement | null)?.value ?? "")
}

function onFontSizeNative(event: Event): void {
  onFontSizeSelect((event.target as HTMLSelectElement | null)?.value ?? "")
}

function onLineSpacingNative(event: Event): void {
  onLineSpacingSelect((event.target as HTMLSelectElement | null)?.value ?? "")
}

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

const highlightItems = computed<OfficeMenuEntry[]>(() => [
  ...([
    ["yellow", m.value.docx.colors.yellow, "#fff59d"],
    ["green", m.value.docx.colors.green, "#bbf7d0"],
    ["cyan", m.value.docx.colors.cyan, "#a5f3fc"],
    ["magenta", m.value.docx.colors.magenta, "#f5d0fe"],
    ["red", m.value.docx.colors.red, "#fecaca"],
    ["blue", m.value.docx.colors.blue, "#bfdbfe"],
  ] as const).map(([value, label, color]) => ({
    type: "checkbox" as const,
    id: `highlight-${value}`,
    label,
    swatchColor: color,
    checked: props.controller.selectedRunStyle?.highlight === value,
    onSelect: () => props.controller.setHighlight(value),
  })),
  { type: "separator" as const },
  {
    type: "checkbox" as const,
    id: "highlight-none",
    label: m.value.docx.contextMenu.noHighlight,
    checked: !props.controller.selectedRunStyle?.highlight,
    onSelect: () => props.controller.setHighlight(undefined),
  },
])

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
</script>

<style scoped>
.docx-toolbar-shell {
  background: var(--office-background, #fff);
  border-bottom: 0;
  color: var(--office-foreground, #18181b);
  flex: 0 0 auto;
  min-width: 0;
}

/* Host pages may impose a global min-height on buttons/inputs. The editor
 * toolbar owns the 28/32px control contract and opts into 44px only for
 * coarse pointers. */
.docx-toolbar-shell :deep(button),
.docx-toolbar-shell :deep(input),
.docx-toolbar-shell :deep(select) {
  min-height: 0;
  min-block-size: 0;
}
.docx-toolbar-shell--dark {
  background: var(--office-background, #18181b);
  border-bottom-color: var(--office-border, #3f3f46);
  color: var(--office-foreground, #f4f4f5);
}
.docx-toolbar-topbar {
  --office-ui-toolbar-min-height: 2.75rem;
  --office-ui-toolbar-padding-block: 0;
  --office-ui-toolbar-padding-inline: var(--office-ui-space-3);
  block-size: 2.75rem;
  border-bottom: 1px solid var(--office-border, #e4e4e7);
}
.docx-toolbar-topbar :deep(.office-toolbar__leading),
.docx-toolbar-topbar :deep(.office-toolbar__trailing) {
  min-inline-size: 0;
}
.docx-toolbar-topbar :deep(.office-toolbar__trailing) {
  flex: 0 1 auto;
}
.docx-toolbar-page-label {
  display: flex;
  align-items: center;
  /* Upstream `min-w-28` and `text-sm/5`: 112 x 20 CSS px. */
  min-inline-size: 7rem;
  block-size: 1.25rem;
  white-space: nowrap;
  font-size: var(--office-text-sm);
  line-height: 1.25rem;
  color: var(--office-foreground);
}

.docx-toolbar-topbar__leading {
  flex: 0 0 auto;
  min-inline-size: 0;
  gap: var(--office-ui-space-2);
}
.docx-toolbar-topbar {
  flex-wrap: nowrap;
  overflow: hidden;
}
.docx-toolbar-topbar__actions {
  flex: 0 1 auto;
  flex-wrap: nowrap;
  justify-content: flex-end;
  max-inline-size: 100%;
  gap: var(--office-ui-space-2);
  overflow: hidden;
}
.docx-toolbar-filename {
  font-size: 13px;
  font-weight: 600;
  max-width: 220px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.docx-toolbar-page-control {
  flex: 0 0 auto;
}
.docx-toolbar-shell__formatting {
  border: 0;
  margin: 0;
  min-inline-size: 0;
  padding: 0;
}

/* `display: contents` keeps the disabled fieldset a DOM-only wrapper: its
   controls stay flex items of the row, while the zoom cluster sits outside it
   and keeps working in read-only. */
.docx-toolbar-fields {
  display: contents;
  border: 0;
  margin: 0;
  min-inline-size: 0;
  padding: 0;
}
.docx-toolbar :deep(.office-toolbar__leading) {
  gap: var(--office-ui-space-2);
}
.docx-toolbar {
  /* Reference formatting row: min-h-12 + py-2, wrapping at the same 8 px gap. */
  --office-ui-toolbar-min-height: 5.0625rem;
  --office-ui-toolbar-padding-block: var(--office-ui-space-2);
  --office-ui-toolbar-padding-inline: var(--office-ui-space-3);
  --office-ui-toolbar-gap: var(--office-ui-space-2);
  border-block-end: 1px solid var(--office-border, #e4e4e7);
  background: var(--office-background, #fff);
  row-gap: var(--office-ui-space-2);
}
.docx-toolbar-btn {
  color: var(--office-muted-foreground, #374151);
}
.docx-toolbar-btn:hover:not(:disabled) {
  color: var(--office-foreground, #18181b);
}
.docx-toolbar-btn[data-tooltip] {
  position: relative;
}
.docx-toolbar-btn[data-tooltip]:focus-visible::after {
  content: attr(data-tooltip);
  position: absolute;
  inset-block-start: calc(100% + 6px);
  inset-inline-start: 50%;
  translate: -50% 0;
  z-index: 5;
  padding: 4px 8px;
  border: 1px solid var(--office-border);
  border-radius: var(--office-radius-md);
  background: var(--office-popover);
  color: var(--office-popover-foreground);
  font-size: var(--office-text-xs);
  line-height: var(--office-leading-xs);
  white-space: nowrap;
  box-shadow: var(--office-shadow-sm);
}
.docx-toolbar-btn.active,
.docx-toolbar-btn[aria-pressed="true"] {
  background: var(--office-accent, #e5e7eb);
  color: var(--office-foreground, #2563eb);
}
.docx-toolbar-btn--text {
  font-size: 13px;
}
.docx-toolbar-action {
  gap: var(--office-ui-space-1);
  white-space: nowrap;
}
.docx-toolbar-action--primary {
  background: var(--office-primary, #18181b);
  border-color: var(--office-primary, #18181b);
  color: var(--office-primary-foreground, #fff);
}
.docx-toolbar-action--primary:hover {
  background: color-mix(in oklab, var(--office-primary, #18181b) 90%, transparent);
}
.docx-toolbar-readonly {
  flex: 0 0 auto;
}
.docx-toolbar-select {
  height: var(--office-ui-height-sm, 2rem);
  padding: 0 var(--office-ui-space-2, 0.5rem);
  border: 1px solid var(--office-input, #e5e7eb);
  border-radius: var(--office-radius-md, 4px);
  background: var(--office-background, #fff);
  color: var(--office-foreground, #18181b);
  font: inherit;
  font-size: var(--office-text-sm, 13px);
  cursor: pointer;
}
.docx-toolbar-select-sm {
  width: 60px;
  padding: 0 var(--office-ui-space-1, 0.25rem);
}
.docx-toolbar-select:focus-visible {
  outline: var(--office-ring-width, 2px) solid var(--office-ring, #2563eb);
  outline-offset: var(--office-ring-offset-width, 2px);
}
.docx-toolbar-revision {
  align-items: center;
  display: inline-flex;
  min-inline-size: 0;
}
.docx-toolbar-color-picker {
  position: relative;
  width: var(--office-ui-height-sm, 2rem);
  height: var(--office-ui-height-sm, 2rem);
  display: flex;
  align-items: center;
  justify-content: center;
  border-radius: var(--office-radius-md, 4px);
  cursor: pointer;
}
.docx-toolbar-color-picker:hover {
  background: var(--office-accent, #f3f4f6);
}
.docx-toolbar-color-input {
  position: absolute;
  inset: 0;
  width: 100%;
  height: 100%;
  opacity: 0;
  cursor: pointer;
}
.docx-toolbar-color-label {
  font-size: 14px;
  font-weight: 700;
  color: var(--office-foreground, #374151);
  pointer-events: none;
}
.docx-toolbar-highlight-label {
  font-size: 12px;
}
.docx-toolbar-style-picker {
  position: relative;
}
.docx-toolbar-select-control {
  flex: none;
  block-size: var(--office-ui-height-sm, 2rem);
}
.docx-toolbar-select-control :deep(.office-select__trigger) {
  block-size: 100%;
  border-radius: var(--office-radius-lg);
  font-size: var(--office-text-sm);
}
.docx-toolbar .docx-toolbar-select-control.docx-toolbar-style-select {
  inline-size: 8.5rem;
  min-inline-size: 8.5rem;
}
.docx-toolbar .docx-toolbar-select-control.docx-toolbar-font-select {
  inline-size: 9.75rem;
  min-inline-size: 9.75rem;
}
.docx-toolbar .docx-toolbar-select-control.docx-toolbar-size-select {
  inline-size: 5.375rem;
  min-inline-size: 5.375rem;
}
.docx-toolbar .docx-toolbar-select-control.docx-toolbar-spacing-select {
  inline-size: 5.875rem;
  min-inline-size: 5.875rem;
}
.docx-toolbar .docx-toolbar-select-control.docx-toolbar-zoom-select {
  inline-size: 5.25rem;
  min-inline-size: 5.25rem;
}
.docx-toolbar-zoom {
  margin-inline-start: auto;
}
.docx-toolbar-border-trigger {
  block-size: var(--office-ui-height-sm, 2rem);
  inline-size: 5.4375rem;
  padding: 0 var(--office-ui-space-2);
  gap: var(--office-ui-space-1);
  font-size: var(--office-text-sm);
  justify-content: flex-start;
  flex: none;
}
.docx-toolbar-columns-label {
  display: inline-flex;
  align-items: center;
  block-size: var(--office-ui-height-sm, 2rem);
  gap: var(--office-ui-space-1);
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
  white-space: nowrap;
}
.docx-toolbar-color-trigger {
  position: relative;
  inline-size: var(--office-ui-height-sm, 2rem);
  block-size: var(--office-ui-height-sm, 2rem);
  padding: 0;
}
.docx-toolbar-color-bar {
  position: absolute;
  inset-inline: 6px;
  inset-block-end: 3px;
  block-size: 2px;
  border-radius: var(--office-radius-full);
}

@container docx-shell (max-width: 639px) {
  .docx-toolbar-topbar__actions {
    justify-content: flex-start;
    margin-inline-start: 3.6875rem;
  }
  .docx-toolbar-select-control,
  .docx-toolbar-border-trigger,
  .docx-toolbar-columns-label {
    block-size: var(--office-ui-height, 2rem);
  }
  .docx-toolbar-select-control :deep(.office-select__trigger) {
    font-size: var(--office-text-base);
  }
  .docx-toolbar-border-trigger {
    font-size: var(--office-text-base);
  }
  .docx-toolbar-columns-label {
    font-size: var(--office-text-sm);
  }
  .docx-toolbar-color-trigger {
    inline-size: var(--office-ui-height, 2rem);
    block-size: var(--office-ui-height, 2rem);
  }
}

/* Upstream expands only the hit rectangle for coarse pointers; the visual
   28/32 px control must not grow with it. */
@media (pointer: coarse) {
  .docx-toolbar-shell :deep(button),
  .docx-toolbar-shell :deep(input),
  .docx-toolbar-shell :deep(select),
  .docx-toolbar-select-control {
    position: relative;
  }
  .docx-toolbar-shell :deep(button)::after,
  .docx-toolbar-shell :deep(input)::after,
  .docx-toolbar-shell :deep(select)::after,
  .docx-toolbar-select-control :deep(.office-select__trigger)::after {
    content: "";
    position: absolute;
    inset-block-start: 50%;
    inset-inline-start: 50%;
    inline-size: max(100%, 2.75rem);
    block-size: max(100%, 2.75rem);
    translate: -50% -50%;
  }
}
</style>

<style>
.docx-toolbar .docx-toolbar-select-control {
  block-size: var(--office-ui-height-sm);
}

.docx-toolbar .docx-toolbar-select-control.docx-toolbar-style-select {
  inline-size: 8.5rem;
  min-inline-size: 8.5rem;
}

.docx-toolbar .docx-toolbar-select-control.docx-toolbar-font-select {
  inline-size: 9.75rem;
  min-inline-size: 9.75rem;
}

.docx-toolbar .docx-toolbar-select-control.docx-toolbar-size-select {
  inline-size: 5.375rem;
  min-inline-size: 5.375rem;
}

.docx-toolbar .docx-toolbar-select-control.docx-toolbar-spacing-select {
  inline-size: 5.875rem;
  min-inline-size: 5.875rem;
}

.docx-toolbar .docx-toolbar-select-control.docx-toolbar-zoom-select {
  inline-size: 5.25rem;
  min-inline-size: 5.25rem;
}

.docx-toolbar-topbar.office-toolbar {
  flex-wrap: nowrap;
  overflow: hidden;
}

.docx-toolbar-topbar .office-toolbar__leading,
.docx-toolbar-topbar .office-toolbar__trailing,
.docx-toolbar-topbar .office-toolbar__group {
  flex-wrap: nowrap;
}

.office-menu__item-swatch {
  flex: none;
  inline-size: var(--office-ui-space-3);
  block-size: var(--office-ui-space-3);
  border: var(--office-border-width) solid var(--office-border);
  border-radius: var(--office-radius-full);
}

.docx-select-content .office-select__item {
  min-block-size: 1.75rem;
  padding-block: 2px;
}

.docx-style-select-content {
  inline-size: 13.25rem;
  min-inline-size: 13.25rem;
  max-block-size: 49.3125rem;
}

.docx-font-select-content {
  inline-size: 10.375rem;
  min-inline-size: 10.375rem;
}

.docx-font-select-content .office-select__viewport {
  padding-block: 8px;
}

.docx-size-select-content {
  inline-size: 5.8125rem;
  min-inline-size: 5.8125rem;
}

.docx-spacing-select-content {
  inline-size: 5.875rem;
  min-inline-size: 5.875rem;
}

.docx-zoom-select-content {
  inline-size: 6rem;
  min-inline-size: 6rem;
}

.docx-highlight-menu {
  inline-size: 11rem;
  min-inline-size: 11rem;
}

.docx-border-menu {
  inline-size: 14rem;
  min-inline-size: 14rem;
  max-block-size: 26.3125rem;
}

.docx-border-menu .office-menu__item {
  min-block-size: 1.875rem;
  padding-block: 3px;
}

.docx-text-color-popover {
  max-inline-size: none;
  padding: 12px;
}

@media (max-width: 639px) {
  .docx-select-content .office-select__item {
    min-block-size: 2rem;
  }

  .docx-style-select-content {
    max-block-size: 45.5625rem;
  }

  .docx-font-select-content {
    inline-size: 11.375rem;
    min-inline-size: 11.375rem;
  }

  .docx-font-select-content .office-select__viewport {
    padding-block: 7px;
  }

  .docx-size-select-content {
    inline-size: 6.1875rem;
    min-inline-size: 6.1875rem;
  }

  .docx-zoom-select-content {
    inline-size: 6.4375rem;
    min-inline-size: 6.4375rem;
  }

  .docx-border-menu {
    block-size: 32.8125rem;
    max-block-size: 32.8125rem;
    translate: 0 -2px;
  }

  .docx-border-menu .office-menu__item {
    min-block-size: 2.34375rem;
    font-size: var(--office-text-base);
  }

  .docx-text-color-popover {
    inline-size: 23.75rem;
    max-inline-size: 23.75rem;
    overflow: hidden;
    translate: 5px 0;
  }
}

@media (pointer: coarse) {
  .docx-highlight-menu .office-menu__item {
    min-block-size: 2rem;
  }

  .docx-border-menu .office-menu__item {
    min-block-size: 2.34375rem;
  }
}
</style>
