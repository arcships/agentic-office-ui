<template>
  <div
    ref="editorRootRef"
    class="docx-editor-viewer"
    :class="[className, { 'docx-editor-viewer--dark': isDarkTheme }]"
    :style="minHeightStyle"
    data-testid="docx-editor"
    :data-office-theme="isDarkTheme ? 'dark' : 'light'"
    data-office-app="docx"
    data-office-density="comfortable"
    @keydown="onKeydown"
    @dblclick="onEditorDoubleClick"
    @pointerover="onEditorPointerOver"
    @pointerout="onEditorPointerOut"
    @pointermove="onEditorPointerMove"
    @pointerleave="onEditorPointerLeave"
  >
    <!-- Toolbar -->
    <DocxToolbar
      v-if="showToolbar"
      ref="toolbarRef"
      :controller="controller"
      :theme="isDarkTheme ? 'dark' : 'light'"
      :zoom="zoomPercent"
      :read-only="interactionLocked"
      :can-toggle-read-only="canToggleReadOnly"
      :show-thumbnails="thumbnailPanelVisible"
      :show-ruler="showRulerState"
      :is-mobile="isNarrowContainer"
      :inspector-open="inspectorOpen"
      :show-inspector-toggle="true"
      :active-tab="activeRibbonTab"
      :show-style-preview="showStylePreview"
      :show-find="showFind"
      :show-page-setup="showPageSetup"
      :show-comment-tools="showCommentTools"
      :show-list-depth="showListDepth"
      :show-column-controls="showColumnControls"
      :current-page="currentPage"
      :total-pages="totalPages"
      :find-open="findState.open"
      @update:zoom="onToolbarZoom"
      @update:active-tab="activeRibbonTab = $event"
      @toggle-thumbnails="onToggleNavPane"
      @toggle-ruler="showRulerState = !showRulerState"
      @toggle-inspector="toggleInspector"
      @open-review-tab="onOpenReviewTab"
      @fit-width="onFitWidth"
      @select-page="onSelectPage($event - 1)"
      @toggle-find="find.toggleFind()"
      @update:read-only="emit('update:editable', !$event)"
    >
      <template #find>
        <OfficeFindBar
          v-if="findState.open"
          ref="findBarRef"
          :query="findState.query"
          :status="findState.status"
          :active-index="findState.activeIndex"
          :result-count="findState.matches.length"
          :placeholder="m.docx.toolbar.searchPlaceholder"
          input-test-id="docx-editor-search-input"
          :case-sensitive="findState.caseSensitive"
          :whole-word="findState.wholeWord"
          :regex="findState.regex"
          :show-replace="!interactionLocked"
          :replacement="findState.replacement"
          :replace-disabled="!find.canReplace.value"
          :replace-all-disabled="!find.canReplaceAll.value"
          :replace-status="findReplaceStatus"
          @update:query="find.setQuery"
          @update:replacement="find.setReplacement"
          @update:case-sensitive="find.setOption('caseSensitive', $event)"
          @update:whole-word="find.setOption('wholeWord', $event)"
          @update:regex="find.setOption('regex', $event)"
          @previous="find.searchPrevious()"
          @next="find.searchNext()"
          @close="find.closeFind()"
          @replace="find.replaceActive()"
          @replace-all="find.replaceAll()"
        />
      </template>
    </DocxToolbar>

    <div
      v-if="controller.viewOnlyReason"
      class="docx-editor-view-only"
      data-testid="docx-editor-view-only-reason"
      role="note"
    >
      {{ controller.viewOnlyReason }}
    </div>

    <!-- Editor body (nav pane + center canvas + inspector pane) -->
    <div class="docx-editor-body">
      <OfficeNavPane
        :open="thumbnailPanelVisible && !pageLimitError"
        :presentation="navPresentation"
        :tabs="navTabs"
        :active-tab="navTab"
        :title="m.common.chrome.navigation"
        :close-label="m.common.chrome.closeNavigation"
        @update:active-tab="onNavTabChange"
        @close="thumbnailPanelVisible = false"
      >
        <div v-if="navTab === 'outline'" class="docx-nav-outline" data-testid="docx-nav-outline">
          <button
            v-for="heading in documentHeadings"
            :key="heading.index"
            type="button"
            class="docx-nav-outline__item"
            :style="{ paddingInlineStart: `${8 + (heading.level - 1) * 12}px` }"
            :title="heading.text"
            @click="onSelectHeading(heading.index)"
          >
            <span class="docx-nav-outline__text">{{ heading.text }}</span>
          </button>
          <p v-if="documentHeadings.length === 0" class="docx-nav-empty">
            {{ m.common.chrome.noOutline }}
          </p>
        </div>
        <DocxThumbnailPanel
          v-else-if="navTab === 'pages'"
          :controller="controller"
          :is-dark="isDarkTheme"
          :current-page="currentPage"
          :total-pages="totalPages"
          :show-toggle="false"
          mode="inline"
          @select-page="onSelectPage"
        />
        <div v-else class="docx-nav-search" data-testid="docx-nav-search">
          <div class="docx-nav-search__field">
            <OfficeIcon name="search" :size="13" />
            <input
              type="search"
              class="docx-nav-search__input"
              :value="findState.query"
              :placeholder="m.docx.toolbar.searchPlaceholder"
              :aria-label="m.docx.toolbar.searchPlaceholder"
              @input="find.setQuery(($event.target as HTMLInputElement).value)"
              @keydown.enter.prevent="find.searchNext()"
            />
          </div>
          <div v-if="!interactionLocked" class="docx-nav-search__field">
            <OfficeIcon name="replace" :size="13" />
            <input
              type="text"
              class="docx-nav-search__input"
              :value="findState.replacement"
              :placeholder="m.common.search.replacePlaceholder"
              :aria-label="m.common.search.replacePlaceholder"
              @input="find.setReplacement(($event.target as HTMLInputElement).value)"
            />
          </div>
          <div class="docx-nav-search__options">
            <button
              type="button"
              class="docx-nav-search__chip"
              :class="{ 'docx-nav-search__chip--active': findState.caseSensitive }"
              :aria-pressed="findState.caseSensitive"
              @click="find.setOption('caseSensitive', !findState.caseSensitive)"
            >{{ m.common.search.caseSensitive }}</button>
            <button
              type="button"
              class="docx-nav-search__chip"
              :class="{ 'docx-nav-search__chip--active': findState.wholeWord }"
              :aria-pressed="findState.wholeWord"
              @click="find.setOption('wholeWord', !findState.wholeWord)"
            >{{ m.common.search.wholeWord }}</button>
            <button
              type="button"
              class="docx-nav-search__chip"
              :class="{ 'docx-nav-search__chip--active': findState.regex }"
              :aria-pressed="findState.regex"
              @click="find.setOption('regex', !findState.regex)"
            >{{ m.common.search.regex }}</button>
          </div>
          <div class="docx-nav-search__actions">
            <span class="docx-nav-search__count">{{ navSearchCountLabel }}</span>
            <button
              type="button"
              class="docx-nav-search__btn"
              :aria-label="m.common.search.previous"
              :disabled="findState.matches.length === 0"
              @click="find.searchPrevious()"
            >
              <OfficeIcon name="chevron-up" :size="13" />
            </button>
            <button
              type="button"
              class="docx-nav-search__btn"
              :aria-label="m.common.search.next"
              :disabled="findState.matches.length === 0"
              @click="find.searchNext()"
            >
              <OfficeIcon name="chevron-down" :size="13" />
            </button>
          </div>
          <div v-if="!interactionLocked" class="docx-nav-search__replace-row">
            <button
              type="button"
              class="docx-nav-search__btn docx-nav-search__btn--label"
              :disabled="!find.canReplace.value"
              @click="find.replaceActive()"
            >{{ m.common.search.replace }}</button>
            <button
              type="button"
              class="docx-nav-search__btn docx-nav-search__btn--label"
              :disabled="!find.canReplaceAll.value"
              @click="find.replaceAll()"
            >{{ m.common.search.replaceAll }}</button>
          </div>
          <p v-if="findReplaceStatus" class="docx-nav-empty">{{ findReplaceStatus }}</p>
        </div>
      </OfficeNavPane>

      <!-- Viewer root (main scrollable area with page surfaces) -->
      <div
        v-if="!pageLimitError"
        ref="editorStageRef"
        class="docx-editor-stage"
      >
        <DocxHorizontalRuler
          v-if="showRulerState"
          :surface-el="editorStageRef"
        />
        <DocxDocumentSurface
          ref="viewerRootRef"
          :model="renderedModel"
          :controller="controller"
          :editable="editable && !controller.viewOnlyReason"
          :input-surface="props.inputSurface"
          :theme="isDarkTheme ? 'dark' : 'light'"
          :fit-mode="effectiveFitMode"
          :zoom-scale="zoomPercent"
          :view-mode="viewMode"
          :surface-padding-block-px="16"
          :locale="locale"
          :messages="messages"
          :render-comment-card="renderCommentCard"
          :render-tracked-change-card="renderTrackedChangeCard"
          @page-count-change="onPageCountChange"
          @visible-page-range="onVisiblePageRange"
          @context-menu="onDocumentContextMenu"
          @search-state-change="find.syncSearchState"
          @request-page-reveal="emit('requestPageReveal', $event)"
          @bookmark-missing="emit('bookmarkMissing', $event)"
          @update:zoom="onSurfaceZoom"
        />
        <div
          v-if="showSelectionOverlay"
          class="docx-selection-anchor"
          :class="{ 'docx-selection-anchor--mobile': isNarrowContainer }"
        >
          <OfficeSelectionOverlay
            kind="text"
            :compact="isNarrowContainer"
            :active-ids="selectionActiveIds"
            :disabled="interactionLocked"
            @action="onSelectionOverlayAction"
          />
        </div>
      </div>
      <div
        v-else
        class="docx-editor-limit-error"
        data-testid="editor-load-error"
        :data-error-code="pageLimitError.code"
        :data-error-phase="pageLimitError.phase"
        :data-error-limit="pageLimitError.limit"
        :data-error-actual="pageLimitError.actual"
        :data-error-allowed="pageLimitError.allowed"
      >
        <OfficeErrorState
          compact
          :title="m.docx.viewer.errorTitle"
          :description="pageLimitError.message"
          :show-retry="false"
        />
      </div>

      <OfficeInspectorPane
        v-if="inspectorOpen && !pageLimitError"
        :presentation="inspectorPresentation"
        :tabs="inspectorTabs"
        :active-tab="inspectorTab"
        :title="m.common.chrome.inspector"
        :scope-label="inspectorScopeLabel"
        :close-label="m.common.chrome.closeInspector"
        @update:active-tab="inspectorTab = $event as 'properties' | 'review'"
        @close="closeInspector"
      >
        <div v-if="inspectorTab === 'properties'" class="docx-inspector-props">
          <section class="docx-inspector-section">
            <div class="docx-inspector-section__title">{{ inspectorLabels.fontAndParagraph }}</div>
            <label class="docx-inspector-field">
              <span>{{ m.docx.editor.fontFamily }}</span>
              <select
                class="office-ribbon__select docx-inspector-select"
                :value="inspectorFontFamilyValue"
                :disabled="interactionLocked"
                :aria-label="m.docx.editor.fontFamily"
                @change="controller.setFontFamily(($event.target as HTMLSelectElement).value)"
              >
                <option v-for="font in inspectorFontFamilyOptions" :key="font" :value="font">{{ font }}</option>
              </select>
            </label>
            <label class="docx-inspector-field">
              <span>{{ m.docx.editor.fontSize }}</span>
              <select
                class="office-ribbon__select docx-inspector-select"
                :value="inspectorFontSizeValue"
                :disabled="interactionLocked"
                :aria-label="m.docx.editor.fontSize"
                @change="controller.setFontSize(Number(($event.target as HTMLSelectElement).value))"
              >
                <option v-for="sz in inspectorFontSizeOptions" :key="sz" :value="sz">{{ sz }} pt</option>
              </select>
            </label>
            <label class="docx-inspector-field">
              <span>{{ m.docx.editor.lineSpacing }}</span>
              <select
                class="office-ribbon__select docx-inspector-select"
                :value="inspectorLineSpacing"
                :disabled="interactionLocked"
                :aria-label="m.docx.editor.lineSpacing"
                @change="controller.setLineSpacing(Number(($event.target as HTMLSelectElement).value))"
              >
                <option v-for="ls in INSPECTOR_LINE_SPACINGS" :key="ls" :value="ls">{{ ls }}</option>
              </select>
            </label>
            <label
              ref="stylePickerEl"
              class="docx-inspector-field"
              data-testid="editor-paragraph-style-picker"
              @pointerenter="onStylePickerEnter"
              @pointerleave="scheduleStylePreviewClose"
            >
              <span>{{ m.docx.editor.paragraphStyle }}</span>
              <select
                class="office-ribbon__select docx-inspector-select"
                data-testid="editor-paragraph-style"
                :value="controller.selectedParagraphStyleId ?? ''"
                :disabled="interactionLocked"
                :aria-label="m.docx.editor.paragraphStyle"
                @change="onInspectorStyleChange"
              >
                <option value="">{{ m.docx.editor.normal }}</option>
                <option
                  v-for="style in controller.availableParagraphStyles"
                  :key="style.id"
                  :value="style.id"
                >{{ style.name }}</option>
              </select>
            </label>
            <div class="docx-inspector-pills">
              <button
                type="button"
                class="docx-inspector-pill"
                :class="{ 'docx-inspector-pill--active': Boolean(controller.selectedRunStyle?.strike) }"
                data-testid="editor-strike"
                :title="m.docx.editor.strikethrough"
                :aria-label="m.docx.editor.strikethrough"
                :aria-pressed="Boolean(controller.selectedRunStyle?.strike)"
                :disabled="interactionLocked"
                @click="controller.toggleStrike()"
              >
                <OfficeIcon name="strikethrough" :size="13" />
              </button>
              <button
                type="button"
                class="docx-inspector-pill"
                :class="{ 'docx-inspector-pill--active': controller.selectedRunStyle?.verticalAlign === 'subscript' }"
                :title="m.docx.editor.subscript"
                :aria-label="m.docx.editor.subscript"
                :aria-pressed="controller.selectedRunStyle?.verticalAlign === 'subscript'"
                :disabled="interactionLocked"
                @click="controller.toggleSubscript()"
              >
                <OfficeIcon name="subscript" :size="13" />
              </button>
              <button
                type="button"
                class="docx-inspector-pill"
                :class="{ 'docx-inspector-pill--active': controller.selectedRunStyle?.verticalAlign === 'superscript' }"
                :title="m.docx.editor.superscript"
                :aria-label="m.docx.editor.superscript"
                :aria-pressed="controller.selectedRunStyle?.verticalAlign === 'superscript'"
                :disabled="interactionLocked"
                @click="controller.toggleSuperscript()"
              >
                <OfficeIcon name="superscript" :size="13" />
              </button>
              <button
                type="button"
                class="docx-inspector-pill"
                data-testid="editor-outdent"
                :title="m.docx.editor.decreaseIndentTitle"
                :aria-label="m.docx.editor.decreaseIndent"
                :disabled="interactionLocked || !canDecreaseListDepth"
                @click="controller.adjustSelectedListDepth(-1)"
              >
                <OfficeIcon name="arrow-left" :size="13" />
              </button>
              <button
                type="button"
                class="docx-inspector-pill"
                data-testid="editor-indent"
                :title="m.docx.editor.increaseIndentTitle"
                :aria-label="m.docx.editor.increaseIndent"
                :disabled="interactionLocked || !canIncreaseListDepth"
                @click="controller.adjustSelectedListDepth(1)"
              >
                <OfficeIcon name="arrow-right" :size="13" />
              </button>
            </div>
          </section>

          <section class="docx-inspector-section">
            <div class="docx-inspector-section__title">{{ inspectorLabels.quickStyles }}</div>
            <div class="docx-style-chips">
              <button
                v-for="chip in quickStyleChips"
                :key="chip.id"
                type="button"
                class="docx-style-chip"
                :class="{ 'docx-style-chip--active': chip.active }"
                :disabled="interactionLocked"
                @click="applyQuickStyle(chip.id)"
              >{{ chip.label }}</button>
            </div>
          </section>

          <section class="docx-inspector-section">
            <div class="docx-inspector-section__title">{{ m.common.chrome.groupPageSetup }}</div>
            <button
              type="button"
              class="docx-inspector-action-btn"
              @click="onOpenPageSetup"
            >
              <OfficeIcon name="ruler" :size="13" />
              <span>{{ m.docx.pageSetup.title }}</span>
            </button>
          </section>
        </div>

        <div v-else class="docx-inspector-review">
          <div class="docx-inspector-review__bar">
            <button
              type="button"
              class="docx-inspector-action-btn"
              :disabled="interactionLocked || !controller.activeTextRange"
              @click="controller.beginComment(controller.activeTextRange)"
            >
              <OfficeIcon name="message-square-plus" :size="13" />
              <span>{{ m.docx.editor.addComment }}</span>
            </button>
            <button
              v-if="controller.trackedChanges.length > 0"
              type="button"
              class="docx-inspector-action-btn"
              @click="controller.acceptAllTrackedChanges()"
            >
              <OfficeIcon name="check" :size="13" />
              <span>{{ m.docx.editor.acceptAll }}</span>
            </button>
            <button
              v-if="controller.trackedChanges.length > 0"
              type="button"
              class="docx-inspector-action-btn"
              @click="controller.rejectAllTrackedChanges()"
            >
              <OfficeIcon name="x" :size="13" />
              <span>{{ m.docx.editor.rejectAll }}</span>
            </button>
          </div>

          <section class="docx-inspector-section">
            <div class="docx-inspector-section__title">{{ m.docx.gutter.comments }}</div>
            <div v-for="comment in controller.comments" :key="comment.id" class="docx-inspector-card">
              <div class="docx-inspector-card__head">
                <span class="docx-inspector-card__author">{{ comment.author || m.docx.gutter.unknownAuthor }}</span>
                <span class="docx-inspector-card__tag">{{ comment.resolved ? m.docx.trackedChange.resolved : m.docx.trackedChange.comment }}</span>
              </div>
              <p class="docx-inspector-card__body">{{ comment.text }}</p>
              <div class="docx-inspector-card__actions">
                <button
                  type="button"
                  class="docx-inspector-card__btn"
                  @click="controller.resolveComment(comment.commentId, !comment.resolved)"
                >{{ comment.resolved ? m.docx.gutter.reopen : m.docx.gutter.resolve }}</button>
                <button
                  type="button"
                  class="docx-inspector-card__btn docx-inspector-card__btn--danger"
                  @click="controller.deleteComment(comment.commentId)"
                >{{ m.docx.gutter.delete }}</button>
              </div>
            </div>
            <p v-if="controller.comments.length === 0" class="docx-nav-empty">
              {{ m.docx.toolbar.commentsNone }}
            </p>
          </section>

          <section class="docx-inspector-section">
            <div class="docx-inspector-section__title">{{ m.docx.toolbar.trackedChanges }}</div>
            <div v-for="change in controller.trackedChanges" :key="change.id" class="docx-inspector-card">
              <div class="docx-inspector-card__head">
                <span class="docx-inspector-card__author">{{ change.author || m.docx.gutter.unknownAuthor }}</span>
                <span class="docx-inspector-card__tag">{{ trackedChangeLabel(change.kind) }}</span>
              </div>
              <p class="docx-inspector-card__body">{{ change.text }}</p>
              <div class="docx-inspector-card__actions">
                <button
                  type="button"
                  class="docx-inspector-card__btn docx-inspector-card__btn--ok"
                  @click="controller.acceptTrackedChange(change.id)"
                >{{ m.docx.gutter.accept }}</button>
                <button
                  type="button"
                  class="docx-inspector-card__btn docx-inspector-card__btn--danger"
                  @click="controller.rejectTrackedChange(change.id)"
                >{{ m.docx.gutter.reject }}</button>
              </div>
            </div>
            <p v-if="controller.trackedChanges.length === 0" class="docx-nav-empty">
              {{ m.docx.toolbar.trackedChangesNone }}
            </p>
          </section>
        </div>
      </OfficeInspectorPane>
    </div>

    <!-- Context menu -->
    <DocxContextMenu
      v-if="contextMenu.visible.value"
      :context="contextMenu.context.value"
      :controller="controller"
      :x="contextMenu.x.value"
      :y="contextMenu.y.value"
      :text="contextMenu.text.value"
      :caret-offset="contextMenu.caretOffset.value"
      :read-only="interactionLocked"
      :is-dark="isDarkTheme"
      :render-context-menu="renderContextMenu"
      :render-table-context-menu="renderTableContextMenu"
      @close="onContextMenuClose"
    />

    <!-- Drag overlay -->
    <DocxDragOverlay
      v-if="!interactionLocked && dragOverlay.visible.value"
      :controller="controller"
    />

    <!-- Node reorder handle and drop indicator -->
    <button
      v-if="reorderHandleVisible"
      type="button"
      class="docx-node-reorder-handle"
      data-testid="docx-node-reorder-handle"
      :data-docx-node-index="reorder.hover.value?.nodeIndex"
      :aria-label="m.docx.nodeDrag.handle"
      :title="m.docx.nodeDrag.handleTitle"
      :style="reorderHandleStyle"
      @mousedown.prevent.stop="onReorderHandlePointerDown"
      @keydown.up.prevent.stop="onReorderHandleKey(-1)"
      @keydown.down.prevent.stop="onReorderHandleKey(1)"
    >
      <span aria-hidden="true">⠿</span>
    </button>
    <div
      v-if="reorder.dragging.value && reorder.dropTop.value !== undefined"
      class="docx-node-drop-indicator"
      data-testid="docx-node-drop-indicator"
      :style="reorderDropIndicatorStyle"
    />

    <!-- Link hover card -->
    <DocxLinkHoverCard
      v-if="linkCard.visible.value && linkCard.state.value"
      :href="linkCard.state.value.href"
      :x="linkCard.state.value.x"
      :y="linkCard.state.value.y"
      :editable="linkCard.state.value.editable"
      :document-theme="controller.documentTheme"
      @open="onLinkCardOpen"
      @edit="onLinkCardEdit"
      @remove="onLinkCardRemove"
      @close="hideLinkCard()"
      @pointerenter="cancelLinkCardHide"
      @pointerleave="scheduleLinkCardHide"
    />

    <!-- Form field properties dialog -->
    <DocxFormFieldDialog
      v-if="formFieldDialogLocation && formFieldDialogField"
      :field="formFieldDialogField"
      :location="formFieldDialogLocation"
      :controller="controller"
      @close="closeFormFieldDialog"
    />

    <!-- Paragraph style preview popover (Inspector style picker) -->
    <DocxStylePreviewPopover
      v-if="showStylePreview && stylePreviewOpen"
      :open="stylePreviewOpen"
      :styles="controller.availableParagraphStyles"
      :preview-style-id="stylePreviewStyleId"
      :document-theme="isDarkTheme ? 'dark' : 'light'"
      :x="stylePreviewPosition.x"
      :y="stylePreviewPosition.y"
      @hover="stylePreviewStyleId = $event"
      @select="onStylePreviewSelect"
      @pointerenter="cancelStylePreviewClose"
      @pointerleave="scheduleStylePreviewClose"
    />

    <!-- Status bar -->
    <OfficeLiveStatus test-id="editor-live-status" :message="liveStatusMessage" />
    <OfficeStatusBar
      class="docx-editor-statusbar"
      :page="currentPage"
      :total-pages="totalPages"
      :left-items="statusLeftItems"
      :status-badge="inspectorLabels.deterministicLayout"
      :status-ok="true"
      :view-modes="statusViewModes"
      :active-view-mode="viewMode"
      :zoom="zoomPercent"
      :zoom-label="effectiveFitMode === 'width' ? m.common.chrome.fitWidth : undefined"
      :min-zoom="50"
      :max-zoom="200"
      :zoom-step="5"
      :fit-label="m.common.chrome.fitWidth"
      :is-mobile="isNarrowContainer"
      :show-nav-toggle="true"
      :show-inspector-toggle="true"
      @update:active-view-mode="onViewModeChange"
      @update:zoom="onToolbarZoom"
      @fit="onFitWidth"
      @toggle-nav="thumbnailPanelVisible = !thumbnailPanelVisible"
      @toggle-inspector="toggleInspector"
    >
      <template v-if="!isNarrowContainer" #start>
        <span class="office-status-bar__page docx-editor-statusbar-page">
          {{ pageIndicator }}
        </span>
        <span class="office-status-bar__item docx-editor-statusbar-meta">
          {{ wordCountLabel }}
        </span>
        <span class="office-status-bar__item docx-editor-statusbar-meta">
          {{ blockCountLabel }}
        </span>
        <span
          class="office-status-bar__status"
          role="status"
          aria-live="polite"
          data-testid="editor-status"
        >
          {{ localizedStatus }}
        </span>
        <span
          class="office-status-bar__badge office-status-bar__badge--ok"
          data-slot="status-badge"
        >
          <OfficeIcon name="circle-check" :size="12" />
          <span>{{ inspectorLabels.deterministicLayout }}</span>
        </span>
      </template>
    </OfficeStatusBar>
  </div>
</template>

<script setup lang="ts">
import { ref, computed, provide, watch, nextTick, onMounted, onUnmounted } from "vue"
import type { OfficeLocale, OfficeMessagesOverride } from "@arcships/office-interaction"
import {
  DOCX_INPUT_SURFACE_KEY,
  type DocxInputSurface,
} from "../composables/docx-input-surface"
import { formatOfficeMessage } from "@arcships/office-interaction"
import type {
  DocxEditorController,
  DocxContextMenuContext,
  DocxFormFieldLocation,
  DocxRuntime,
  DocxTextRangeLocation,
  FormFieldRunNode,
} from "@arcships/docx-core"
import { createDocxRuntime, DocxImportError } from "@arcships/docx-core"
import {
  getParagraphAtLocation,
  imageLocationToParagraphLocation,
  resolveDocxImageWrapState,
} from "@arcships/docx-core"
import { OfficeLiveStatus } from "@arcships/vue-ui"
import {
  OfficeErrorState,
  OfficeFindBar,
  OfficeIcon,
  OfficeInspectorPane,
  OfficeNavPane,
  OfficeSelectionOverlay,
  OfficeStatusBar,
} from "@arcships/vue-ui"
import type {
  OfficeInspectorPresentation,
  OfficeInspectorTab,
  OfficeNavPresentation,
  OfficeNavTab,
  OfficeStatusViewMode,
} from "@arcships/vue-ui"
import { sanitizeOfficeLink } from "@arcships/office-runtime/link-policy"
import { compareTextRangeBoundaries, normalizeTextRange } from "@arcships/docx-core"
import { useDocxEditor } from "../composables/useDocxEditor"
import { useDocxFindReplace } from "../composables/useDocxFindReplace"
import {
  createDomRangeFromTextRange,
  docxImageLocationFromNode,
  docxTableContextFromNode,
  docxTextHostFromNode,
  docxTextLocationForNode,
  effectiveControllerRevisionDisplay,
  readDocxTextHostText,
  restoreDomSelectionFromTextRange,
  sourceTextRangeToDisplayTextRange,
  syncDomSelectionToEditor,
  textOffsetAtDomPoint,
} from "../composables/editor-selection"
import {
  parseDocxFormFieldLocationKey,
  resolveFormFieldAt,
} from "../composables/docx-form-fields"
import { useDocxNodeReorder } from "../composables/useDocxNodeReorder"
import DocxDocumentSurface from "./DocxDocumentSurface.vue"
import DocxHorizontalRuler from "./DocxHorizontalRuler.vue"
import DocxToolbar from "./DocxToolbar.vue"
import DocxContextMenu from "./DocxContextMenu.vue"
import DocxThumbnailPanel from "./DocxThumbnailPanel.vue"
import DocxDragOverlay from "./DocxDragOverlay.vue"
import DocxLinkHoverCard from "./DocxLinkHoverCard.vue"
import DocxFormFieldDialog from "./DocxFormFieldDialog.vue"
import DocxStylePreviewPopover from "./DocxStylePreviewPopover.vue"
import { provideDocxMessages } from "../i18n"
import type { DocxBookmarkRevealResult } from "../composables/docx-bookmarks"

// ── Props ──────────────────────────────────────────────────────────
const props = withDefaults(
  defineProps<{
    editor?: DocxEditorController
    file?: ArrayBuffer
    model?: import("@arcships/docx-core").DocModel
    className?: string
    editable?: boolean
    /** Body-paragraph input surface; defaults to the reference mirror. */
    inputSurface?: DocxInputSurface
    /** Show the toolbar's read-only switch; requires a `v-model:editable` host. */
    canToggleReadOnly?: boolean
    showToolbar?: boolean
    /** Show the dynamic horizontal ruler above the paper canvas (desktop/tablet). */
    showRuler?: boolean
    showThumbnails?: boolean
    /**
     * Review display mode. Omitted follows the editor controller's own state.
     * Display only: export keeps every revision.
     */
    revisionDisplay?: import("@arcships/docx-core").DocxRevisionDisplay
    runtime?: DocxRuntime
    /** Optional minimum height; the editor itself does not impose one. */
    minHeight?: string | number
    /** Dark editor shell and document theme. Follows the controller theme when omitted. */
    isDark?: boolean
    locale?: OfficeLocale
    messages?: OfficeMessagesOverride
    /** Author name stored on comments created in this editor. */
    commentAuthor?: string
    /** Comment initials; derived from `commentAuthor` when omitted. */
    commentInitials?: string
    /** Link hover card with open/edit/remove actions. Default `true`. */
    showLinkCard?: boolean
    /** Double-clicking a form field opens its properties dialog. Default `true`. */
    showFormFieldDialog?: boolean
    /** Host opts into the paragraph-style preview card. Default `false`. */
    showStylePreview?: boolean
    /** Host-owned find bar and shortcut. Default `false`. */
    showFind?: boolean
    /** Host-owned page setup command. Default `false`. */
    showPageSetup?: boolean
    /** Host-owned comment authoring command. Default `false`. */
    showCommentTools?: boolean
    /** Host-owned list indentation commands. Default `false`. */
    showListDepth?: boolean
    /** Host-owned section-columns select. Default `false`. */
    showColumnControls?: boolean
    /** Drag handle that reorders body paragraphs/tables. Default `true`. */
    showNodeReorder?: boolean
    /**
     * Host renderer that replaces comment cards in the page gutter. Omit to
     * keep the built-in card.
     */
    renderCommentCard?: (
      props: import("@arcships/docx-core").DocxCommentCardRenderProps
    ) => unknown
    /**
     * Host renderer that replaces tracked-change cards in the page gutter.
     * Omit to keep the built-in card.
     */
    renderTrackedChangeCard?: (
      props: import("@arcships/docx-core").DocxTrackedChangeCardRenderProps
    ) => unknown
    /**
     * Host renderer that replaces the text, image and table context menus.
     * Omit to keep the built-in menu. Read-only editing sessions still open a
     * Copy-only default menu.
     */
    renderContextMenu?: (
      props: import("@arcships/docx-core").DocxContextMenuRenderProps
    ) => unknown
    /** Host renderer for table context menus; wins over `renderContextMenu`. */
    renderTableContextMenu?: (
      props: import("@arcships/docx-core").DocxTableContextMenuRenderProps
    ) => unknown
  }>(),
  { editable: true, showToolbar: true, showRuler: true, showThumbnails: false, minHeight: undefined, isDark: false, locale: "en", messages: undefined, commentAuthor: undefined, commentInitials: undefined, showLinkCard: true, showFormFieldDialog: true, showStylePreview: false, showFind: false, showPageSetup: false, showCommentTools: false, showListDepth: false, showColumnControls: false, showNodeReorder: true }
)

const emit = defineEmits<{
  (event: "load-error", error: Error): void
  (event: "update:isDark", isDark: boolean): void
  (event: "update:editable", editable: boolean): void
  /**
   * A link card action asked to open `href`. External URLs are opened by the
   * editor; internal `#bookmark` targets are host navigation, so the host can
   * scroll to the anchor it resolves.
   */
  (event: "link-open", href: string): void
  /** A bookmark reveal needs `pageIndex` mounted/visible in the host. */
  (event: "requestPageReveal", pageIndex: number): void
  /** An internal link named a bookmark this document does not contain. */
  (event: "bookmarkMissing", name: string): void
}>()

const m = provideDocxMessages(() => props.locale, () => props.messages)

// ── Controller ─────────────────────────────────────────────────────
const internalController = !props.editor
  ? useDocxEditor({
      starterModel: props.model,
      initialFileName: props.file ? m.value.docx.editor.importedDocument : m.value.docx.editor.newDocument,
      statusMessages: () => m.value.docx.editor.status,
      commentAuthor: props.commentAuthor ?? m.value.docx.editor.commentAuthor,
      commentInitials: props.commentInitials,
    })
  : null
const controller = props.editor ?? internalController!
const isDarkTheme = computed(() => props.isDark || controller.documentTheme === "dark")
watch(
  () => props.isDark,
  (dark) => controller.setDocumentTheme(dark ? "dark" : "light"),
  { immediate: true }
)
const minHeightStyle = computed(() => {
  const value = props.minHeight
  if (value === undefined) return undefined
  return { minHeight: typeof value === "number" ? `${value}px` : value }
})
watch(
  () => controller.documentTheme,
  (theme) => { emit("update:isDark", theme === "dark") },
)
watch(
  () => props.revisionDisplay,
  (display) => {
    if (display && display !== controller.revisionDisplay) {
      controller.setRevisionDisplay(display)
    }
  },
  { immediate: true },
)
const renderedModel = computed(() =>
  !props.editor && !props.editable && props.model
    ? props.model
    : controller.model
)
const ownedLimitRuntime = createDocxRuntime()
const effectiveRuntime = computed(() => props.runtime ?? ownedLimitRuntime)
const pageLimitError = ref<DocxImportError | undefined>()

watch(
  () => [renderedModel.value, props.runtime] as const,
  () => { pageLimitError.value = undefined },
)

// Body paragraphs edit through the overlay textarea (reference architecture);
// table cells keep their own contenteditable paragraphs. Hosts that drive the
// editor as a contenteditable element can pass `inputSurface="contenteditable"`.
// Resolved once at setup. The mirror surface is not the default yet: the
// browser pass for #337 shows the overlay never appears on a real click, so the
// editor keeps the contenteditable surface until that is fixed and the route
// can opt in with `:input-surface="'mirror'"`.
// Mirror stays opt-in: activation and Enter work in the browser, but plain
// typing and IME composition do not reach the model yet (#337).
provide(DOCX_INPUT_SURFACE_KEY, props.inputSurface ?? "mirror")

const interactionLocked = computed(
  () => !props.editable || controller.showTrackedChanges || Boolean(controller.viewOnlyReason)
)

// ── Import file ────────────────────────────────────────────────────
watch(
  () => props.file,
  async (newFile) => {
    if (!controller || props.editor) return
    if (newFile) {
      await controller.importDocxFile(
        new File([newFile], "document.docx", { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" })
      )
    } else {
      // Clearing the controlled file must invalidate a pending import. The
      // public newDocument() path owns that cancellation and restores a clean
      // editor state without exposing another controller method.
      controller.newDocument()
    }
  },
  { immediate: true }
)

// ── Viewer root ref ────────────────────────────────────────────────
const viewerRootRef = ref<InstanceType<typeof DocxDocumentSurface> | undefined>()

// ── Find & replace ─────────────────────────────────────────────────
// The surface owns the search session; the composable owns the bar's inputs and
// turns Replace / Replace All into the controller's one-undo-entry commands.
const findBarRef = ref<InstanceType<typeof OfficeFindBar> | undefined>()
const find = useDocxFindReplace({
  controller: () => controller,
  surface: () => viewerRootRef.value,
})
const findState = computed(() => find.state.value)
const findReplaceStatus = computed(() => {
  const feedback = findState.value.feedback
  if (!feedback) return ""
  if (feedback.kind === "unavailable") return m.value.common.search.noResults
  if (feedback.count === 0) return ""
  return formatOfficeMessage(m.value.common.search.replaced, { count: feedback.count })
})

watch(
  () => findState.value.open,
  (open) => { if (open) void nextTick(() => findBarRef.value?.focus()) },
)

// Root element ref keeps context-menu/selection scoping explicit.
const toolbarRef = ref<InstanceType<typeof DocxToolbar> | undefined>()
const editorRootRef = ref<HTMLElement | undefined>()
const editorStageRef = ref<HTMLElement | null>(null)
const containerWidth = ref(0)
const containerHeight = ref(0)
const isNarrowContainer = ref(false)
const userOverrodeZoom = ref(false)
const activeRibbonTab = ref("home")
const viewMode = ref<"continuous" | "single" | "spread">("continuous")
const showRulerState = ref(props.showRuler)
watch(() => props.showRuler, (value) => { showRulerState.value = value })

const inspectorLabels = computed(() => m.value.docx.refine)

const navTab = ref<"outline" | "pages" | "search">("outline")
const inspectorOpen = ref(false)
const inspectorTab = ref<"properties" | "review">("properties")
const userToggledInspector = ref(false)
const userToggledNav = ref(false)

function onToggleNavPane(): void {
  userToggledNav.value = true
  thumbnailPanelVisible.value = !thumbnailPanelVisible.value
}

function onOpenReviewTab(): void {
  userToggledInspector.value = true
  inspectorOpen.value = true
  inspectorTab.value = "review"
}

function onOpenPageSetup(): void {
  if (toolbarRef.value) {
    toolbarRef.value.openPageSetup()
  } else {
    activeRibbonTab.value = "layout"
  }
}

function onViewModeChange(mode: string): void {
  if (mode === "continuous" || mode === "single" || mode === "spread") {
    viewMode.value = mode
  }
}

const navPresentation = computed<OfficeNavPresentation>(() =>
  containerWidth.value > 0 && containerWidth.value <= 960 ? "overlay" : "docked",
)
const inspectorPresentation = computed<OfficeInspectorPresentation>(() => {
  if (containerWidth.value > 0 && containerWidth.value <= 640) return "bottom-sheet"
  if (containerWidth.value > 0 && containerWidth.value <= 960) return "overlay-right"
  return "docked"
})

function toggleInspector(): void {
  userToggledInspector.value = true
  inspectorOpen.value = !inspectorOpen.value
}

function closeInspector(): void {
  userToggledInspector.value = true
  inspectorOpen.value = false
}

const navTabs = computed<OfficeNavTab[]>(() => [
  { id: "outline", label: m.value.common.chrome.navOutline, icon: "list-tree" },
  { id: "pages", label: m.value.common.chrome.navPages, icon: "gallery-thumbnails" },
  { id: "search", label: m.value.common.chrome.navSearch, icon: "search" },
])

function onNavTabChange(tabId: string): void {
  if (tabId === "outline" || tabId === "pages" || tabId === "search") {
    navTab.value = tabId
    if (tabId === "search" && !findState.value.open) {
      find.openFind()
    }
  }
}

const documentHeadings = computed(() => {
  const headings: Array<{ index: number; level: number; text: string }> = []
  renderedModel.value.nodes.forEach((node, index) => {
    if (node.type !== "paragraph") return
    const match = /^Heading([1-9])$/.exec(node.style?.styleId ?? "")
    const level = node.style?.headingLevel ?? (match ? Number(match[1]) : undefined)
    if (!level) return
    const text = node.children
      .map((child) => (child.type === "text" ? child.text : ""))
      .join("")
      .trim()
    if (text) headings.push({ index, level, text })
  })
  return headings
})

function onSelectHeading(nodeIndex: number): void {
  controller.selectParagraph(nodeIndex)
  const approxPage = Math.min(
    Math.max(0, totalPages.value - 1),
    Math.floor((nodeIndex / Math.max(1, renderedModel.value.nodes.length)) * Math.max(1, totalPages.value)),
  )
  onSelectPage(approxPage)
}

const navSearchCountLabel = computed(() => {
  if (!findState.value.query) return ""
  if (findState.value.matches.length === 0) return "0/0"
  return `${Math.max(0, findState.value.activeIndex) + 1}/${findState.value.matches.length}`
})

const documentWordCount = computed(() => {
  let count = 0
  for (const node of renderedModel.value.nodes) {
    if (node.type !== "paragraph") continue
    const text = node.children
      .map((child) => (child.type === "text" ? child.text : ""))
      .join("")
      .trim()
    if (text) count += text.replace(/\s+/g, "").length
  }
  return count
})

const hasExpandedTextSelection = computed(() => {
  const range = controller.activeTextRange
  if (!range) return false
  const normalized = normalizeTextRange(range)
  return compareTextRangeBoundaries(normalized.start, normalized.end) < 0
})

const showSelectionOverlay = computed(
  () => props.editable && !interactionLocked.value && hasExpandedTextSelection.value,
)

const selectionActiveIds = computed<string[]>(() => {
  const ids: string[] = []
  const style = controller.selectedRunStyle
  if (style?.bold) ids.push("bold")
  if (style?.italic) ids.push("italic")
  if (style?.underline) ids.push("underline")
  if (style?.highlight) ids.push("hl")
  return ids
})

function onSelectionOverlayAction(id: string): void {
  if (id === "bold") controller.toggleBold()
  else if (id === "italic") controller.toggleItalic()
  else if (id === "underline") controller.toggleUnderline()
  else if (id === "hl") {
    controller.setHighlight(controller.selectedRunStyle?.highlight ? undefined : "yellow")
  } else if (id === "comment") {
    controller.beginComment(controller.activeTextRange)
    inspectorOpen.value = true
    inspectorTab.value = "review"
  } else if (id === "link") {
    const existing = controller.selectedLink
    if (existing) {
      if (confirm(formatOfficeMessage(m.value.docx.editor.removeLink, { url: existing }))) {
        controller.setLink(undefined)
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
    controller.setLink(safeUrl)
  }
}

const INSPECTOR_FONTS = ["Calibri", "Arial", "Times New Roman", "Georgia", "Helvetica", "Courier New"] as const
const INSPECTOR_FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48] as const
const INSPECTOR_LINE_SPACINGS = [1, 1.15, 1.2, 1.5, 2, 2.5, 3] as const

const inspectorFontFamilyValue = computed(() => {
  const raw = controller.selectedRunStyle?.fontFamily?.trim()
  return raw && raw.length > 0 ? raw : "Calibri"
})
const inspectorFontFamilyOptions = computed<string[]>(() => {
  const current = inspectorFontFamilyValue.value
  const list: string[] = [...INSPECTOR_FONTS]
  if (!list.some((font) => font.toLowerCase() === current.toLowerCase())) {
    list.unshift(current)
  }
  return list
})
const inspectorFontSizeValue = computed(() => {
  const raw = Number(controller.selectedRunStyle?.fontSizePt ?? 12)
  return Number.isFinite(raw) && raw > 0 ? Math.round(raw) : 12
})
const inspectorFontSizeOptions = computed<number[]>(() => {
  const current = inspectorFontSizeValue.value
  const list: number[] = [...INSPECTOR_FONT_SIZES]
  if (!list.includes(current)) {
    list.push(current)
    list.sort((a, b) => a - b)
  }
  return list
})

const wordCountLabel = computed(() => `${documentWordCount.value} ${inspectorLabels.value.wordsUnit}`)
const blockCountLabel = computed(() => `${renderedModel.value.nodes.length} ${inspectorLabels.value.blocksUnit}`)
const statusLeftItems = computed<string[] | undefined>(() =>
  isNarrowContainer.value
    ? undefined
    : [wordCountLabel.value, blockCountLabel.value, localizedStatus.value].filter(Boolean),
)
const statusViewModes = computed<OfficeStatusViewMode[]>(() => [
  { id: "continuous", label: m.value.docx.toolbar.viewModeContinuous, icon: "file-text" },
  { id: "single", label: m.value.docx.toolbar.viewModeSingle, icon: "square" },
  { id: "spread", label: m.value.docx.toolbar.viewModeSpread, icon: "columns-2" },
])

const selectedListLevel = computed<number | undefined>(() => {
  const numbering = controller.selectedParagraph?.style?.numbering
  if (!numbering || numbering.numId <= 0) return undefined
  return Math.max(0, numbering.ilvl ?? 0)
})
const canIncreaseListDepth = computed(
  () => selectedListLevel.value !== undefined && selectedListLevel.value < 8,
)
const canDecreaseListDepth = computed(() => (selectedListLevel.value ?? 0) > 0)

function isHeadingLevelActive(level: number): boolean {
  const para = controller.selectedParagraph
  if (para?.style?.headingLevel === level) return true
  const styleId = controller.selectedParagraphStyleId ?? ""
  return styleId === `Heading${level}` || styleId === `Heading ${level}`
}

const quickStyleChips = computed(() => {
  const styleId = (controller.selectedParagraphStyleId ?? "").toLowerCase()
  const isH1 = isHeadingLevelActive(1)
  const isH2 = isHeadingLevelActive(2)
  const isQuote = styleId === "quote" || styleId === "intensequote"
  return [
    { id: "normal" as const, label: m.value.docx.editor.normal, active: !isH1 && !isH2 && !isQuote },
    { id: "h1" as const, label: `${m.value.docx.stylePreview.heading} 1`, active: isH1 },
    { id: "h2" as const, label: `${m.value.docx.stylePreview.heading} 2`, active: isH2 },
    { id: "quote" as const, label: inspectorLabels.value.quote, active: isQuote },
  ]
})

function applyQuickStyle(id: "normal" | "h1" | "h2" | "quote"): void {
  if (id === "normal") controller.setParagraphStyle(undefined)
  else if (id === "h1") controller.setHeading(1)
  else if (id === "h2") controller.setHeading(2)
  else controller.setParagraphStyle("Quote")
}

const inspectorAlignment = computed(() => controller.selectedParagraph?.style?.align ?? "left")
const inspectorLineSpacing = computed(() => {
  const multiple = controller.selectedLineSpacing.multiple
  return INSPECTOR_LINE_SPACINGS.reduce((prev, curr) =>
    Math.abs(curr - multiple) < Math.abs(prev - multiple) ? curr : prev,
  )
})
const reviewBadgeCount = computed(() => {
  const unresolvedComments = controller.comments.filter((c) => !c.resolved).length
  return unresolvedComments + controller.trackedChanges.length
})
const inspectorTabs = computed<OfficeInspectorTab[]>(() => [
  { id: "properties", label: m.value.common.chrome.inspectorProperties, icon: "sliders" },
  {
    id: "review",
    label: m.value.common.chrome.inspectorReview,
    icon: "message-square-diff",
    badge: reviewBadgeCount.value > 0 ? reviewBadgeCount.value : undefined,
  },
])
const inspectorScopeLabel = computed(() =>
  [controller.fileName, pageIndicator.value].filter(Boolean).join(" · "),
)

const stylePickerEl = ref<HTMLElement | undefined>()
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

function onStylePickerEnter(): void {
  if (!props.showStylePreview) return
  const rect = stylePickerEl.value?.getBoundingClientRect?.()
  stylePreviewStyleId.value = controller.selectedParagraphStyleId
  stylePreviewPosition.value = rect
    ? { x: Math.max(8, Math.round(rect.left - 270)), y: Math.round(rect.top) }
    : { x: 0, y: 0 }
  stylePreviewOpen.value = true
  cancelStylePreviewClose()
}

function onStylePreviewSelect(styleId: string | undefined): void {
  controller.setParagraphStyle(styleId)
  closeStylePreview()
}

function onInspectorStyleChange(event: Event): void {
  const value = (event.target as HTMLSelectElement).value
  if (value && value.startsWith("Heading")) {
    const level = Number.parseInt(value.replace("Heading ", "").replace("Heading", ""), 10)
    if (level >= 1 && level <= 6) {
      controller.setHeading(level as import("@arcships/docx-core").HeadingLevel)
      return
    }
  }
  controller.setParagraphStyle(value || undefined)
}

function trackedChangeLabel(kind: string): string {
  if (kind === "insert") return m.value.docx.trackedChange.inserted
  if (kind === "delete") return m.value.docx.trackedChange.deleted
  return m.value.docx.trackedChange.format
}

const effectiveFitMode = computed<"width" | null>(() =>
  isNarrowContainer.value && !userOverrodeZoom.value ? "width" : null,
)
let narrowEditorObserver: ResizeObserver | undefined

function onFitWidth(): void {
  userOverrodeZoom.value = false
  isNarrowContainer.value = true
}

function updateEditorLayoutSize(width: number, height: number): void {
  if (Number.isFinite(width) && width > 0) {
    containerWidth.value = width
    isNarrowContainer.value = width <= 640
  }
  if (Number.isFinite(height) && height > 0) {
    containerHeight.value = height
  }
  const isDesktop = containerWidth.value > 960
  const isWideDesktop = containerWidth.value > 1220
  if (!userToggledNav.value) {
    thumbnailPanelVisible.value = isDesktop
  }
  if (!userToggledInspector.value) {
    inspectorOpen.value = isWideDesktop
  }
}

function onToolbarZoom(value: number): void {
  userOverrodeZoom.value = true
  zoomPercent.value = Math.min(200, Math.max(50, Math.round(value)))
}

function onSurfaceZoom(zoom: number): void {
  userOverrodeZoom.value = true
  zoomPercent.value = Math.min(200, Math.max(50, Math.round(zoom * 100)))
}

// ── Page tracking ──────────────────────────────────────────────────
const currentPage = ref(1)
const totalPages = ref(1)
const pageIndicator = computed(() => formatOfficeMessage(m.value.common.page.indicator, {
  current: currentPage.value,
  total: totalPages.value,
}))
const zoomPercent = ref(100)
const thumbnailPanelVisible = ref(props.showThumbnails)

watch(() => props.showThumbnails, (visible) => { thumbnailPanelVisible.value = visible })

// The editor status bar is visible but was never announced. Mirror it in a
// live region so page turns and controller state reach assistive technology.
const localizedStatus = computed(() => String(controller.status ?? "").trim())
const liveStatusMessage = computed(() => {
  if (pageLimitError.value) return formatOfficeMessage(m.value.docx.editor.liveError, { message: pageLimitError.value.message })
  const pages = totalPages.value > 0
    ? formatOfficeMessage(m.value.common.page.indicator, {
      current: Math.min(Math.max(currentPage.value, 1), totalPages.value),
      total: totalPages.value,
    })
    : ""
  const status = localizedStatus.value
  return [pages, status].filter(Boolean).join("，") || m.value.docx.editor.liveReady
})

function onPageCountChange(count: number): void {
  const allowed = effectiveRuntime.value.limits?.maxDocxPages
  if (allowed !== undefined && count > allowed) {
    if (!pageLimitError.value) {
      const normalized = new DocxImportError(
        "LIMIT_EXCEEDED",
        formatOfficeMessage(m.value.docx.viewer.pageLimitExceeded, { count, allowed }),
        {
          phase: "layout",
          limit: "maxDocxPages",
          actual: count,
          allowed,
        },
      )
      pageLimitError.value = normalized
      emit("load-error", normalized)
    }
    return
  }
  totalPages.value = count
  controller.syncPaginationInfo({ currentPage: currentPage.value, totalPages: count })
}

function onVisiblePageRange(range: { startPageIndex: number; endPageIndex: number }): void {
  const midPage = Math.floor((range.startPageIndex + range.endPageIndex) / 2) + 1
  if (midPage !== currentPage.value) {
    currentPage.value = midPage
    controller.syncPaginationInfo({ currentPage: midPage, totalPages: totalPages.value })
  }
}

function onSelectPage(pageIndex: number): void {
  viewerRootRef.value?.scrollToPage(pageIndex)
}

// ── Context menu ───────────────────────────────────────────────────
interface DocumentContextMenuEvent {
  pageIndex: number
  clientX: number
  clientY: number
  containerX: number
  containerY: number
  target?: EventTarget | null
}

const contextMenu = {
  visible: ref(false),
  context: ref<DocxContextMenuContext | undefined>(undefined),
  x: ref(0),
  y: ref(0),
  text: ref<string | undefined>(undefined),
  caretOffset: ref<number | undefined>(undefined),
  show(
    x: number,
    y: number,
    ctx: DocxContextMenuContext,
    text?: string,
    caretOffset?: number,
  ) {
    this.x.value = x
    this.y.value = y
    // The menu anchors on the context so custom renderers and standalone
    // consumers see the same pointer position as the built-in menu.
    this.context.value = { ...ctx, position: { x, y } }
    this.text.value = text
    this.caretOffset.value = caretOffset
    this.visible.value = true
  },
  hide() {
    this.visible.value = false
    this.context.value = undefined
    this.text.value = undefined
    this.caretOffset.value = undefined
  },
}

function onDocumentContextMenu(payload: DocumentContextMenuEvent): void {
  const root = viewerRootRef.value?.scrollContainer
  if (root) {
    syncDomSelectionToEditor(controller, root, undefined, {
      preserveExpandedSelection: true,
      revisionDisplay: effectiveControllerRevisionDisplay(controller),
    })
  }

  const target = typeof Node !== "undefined" && payload.target instanceof Node
    ? payload.target
    : null
  const tableContext = docxTableContextFromNode(target)
  const imageLocation = docxImageLocationFromNode(target)
  const textHost = docxTextHostFromNode(target)
  const range = controller.activeTextRange

  let context: DocxContextMenuContext = tableContext
    ? { kind: "table", tableContext }
    : { kind: "text" }
  if (!tableContext && imageLocation) {
    const { paragraph } = getParagraphAtLocation(
      controller.model,
      imageLocationToParagraphLocation(imageLocation),
    )
    const image = paragraph?.children[imageLocation.childIndex]
    if (image?.type === "image") {
      context = {
        kind: "image",
        image: {
          location: imageLocation,
          floating: image.floating,
          wrap: resolveDocxImageWrapState(image.floating),
        },
      }
    }
  }
  if (range) context.activeTextRange = range

  let text: string | undefined
  let caretOffset: number | undefined
  if (textHost) {
    text = readDocxTextHostText(textHost)
    caretOffset = textOffsetAtDomPoint(textHost, payload.clientX, payload.clientY)
    if (caretOffset === undefined && range) {
      // The context menu and its text are display-space; controller ranges are
      // source-space. Convert the fallback before comparing it to `text`.
      caretOffset = sourceTextRangeToDisplayTextRange(
        controller.model,
        effectiveControllerRevisionDisplay(controller),
        range
      ).start.offset
    }
    if (caretOffset === undefined) caretOffset = text.length
  }

  contextMenu.show(payload.clientX, payload.clientY, context, text, caretOffset)
}

function onContextMenuClose(): void {
  contextMenu.hide()
  if (props.editable && !interactionLocked.value && controller.activeTextRange) {
    const range = controller.activeTextRange
    void nextTick(() => {
      const root = viewerRootRef.value?.scrollContainer
      if (!root) return
      restoreDomSelectionFromTextRange(root, range, {
        focus: true,
        sourceModel: controller.model,
        revisionDisplay: effectiveControllerRevisionDisplay(controller),
      })
    })
  }
}

const INACTIVE_SELECTION_HIGHLIGHT_KEY = "docx-inactive-selection"

function clearInactiveSelectionHighlight(): void {
  if (typeof CSS === "undefined" || !("highlights" in CSS)) return
  CSS.highlights.delete(INACTIVE_SELECTION_HIGHLIGHT_KEY)
}

function syncInactiveSelectionHighlight(): void {
  if (typeof CSS === "undefined" || !("highlights" in CSS) || typeof Highlight !== "function") {
    return
  }
  const root = viewerRootRef.value?.scrollContainer
  const range = controller.activeTextRange
  if (
    !props.editable ||
    interactionLocked.value ||
    !hasExpandedTextSelection.value ||
    !range ||
    !root
  ) {
    CSS.highlights.delete(INACTIVE_SELECTION_HIGHLIGHT_KEY)
    return
  }
  const activeElement = root.ownerDocument?.activeElement as HTMLElement | null | undefined
  const editorHasNativeFocus = Boolean(
    activeElement &&
      root.contains?.(activeElement) &&
      (
        activeElement.matches?.("textarea.docx-paragraph-mirror") ||
        activeElement.getAttribute?.("contenteditable") === "true" ||
        Boolean(activeElement.closest?.("[contenteditable='true']"))
      )
  )
  if (!contextMenu.visible.value && editorHasNativeFocus) {
    CSS.highlights.delete(INACTIVE_SELECTION_HIGHLIGHT_KEY)
    return
  }
  const domSel = root.ownerDocument?.getSelection?.()
  const hasVisibleDomSelection = Boolean(domSel && !domSel.isCollapsed && domSel.rangeCount > 0)
  if (hasVisibleDomSelection) {
    CSS.highlights.delete(INACTIVE_SELECTION_HIGHLIGHT_KEY)
    return
  }
  const domRange = createDomRangeFromTextRange(root, range, {
    sourceModel: controller.model,
    revisionDisplay: effectiveControllerRevisionDisplay(controller),
  })
  if (domRange) {
    CSS.highlights.set(INACTIVE_SELECTION_HIGHLIGHT_KEY, new Highlight(domRange))
  } else {
    CSS.highlights.delete(INACTIVE_SELECTION_HIGHLIGHT_KEY)
  }
}

function onEditorFocusIn(): void {
  syncInactiveSelectionHighlight()
}

function onEditorFocusOut(): void {
  queueMicrotask(() => {
    if (!editorRootRef.value) return
    syncInactiveSelectionHighlight()
  })
}

// ── Drag overlay ───────────────────────────────────────────────────
const dragOverlay = {
  visible: ref(false),
  show() { this.visible.value = true },
  hide() { this.visible.value = false },
}
provide("docxDragOverlay", dragOverlay)

// ── Link hover card ────────────────────────────────────────────────
// Hovering a rendered link shows open/edit/remove without changing the
// selection. Editing and removing select the linked characters first, so the
// controller's `setLink()` rewrites exactly that link.
interface LinkCardState {
  href: string
  x: number
  y: number
  editable: boolean
  location?: DocxTextRangeLocation
  start?: number
  end?: number
}

const linkCard = {
  visible: ref(false),
  state: ref<LinkCardState | undefined>(undefined),
}
let linkCardHideTimer: ReturnType<typeof setTimeout> | undefined

function cancelLinkCardHide(): void {
  if (linkCardHideTimer !== undefined) clearTimeout(linkCardHideTimer)
  linkCardHideTimer = undefined
}

function hideLinkCard(): void {
  cancelLinkCardHide()
  linkCard.visible.value = false
  linkCard.state.value = undefined
}

function scheduleLinkCardHide(): void {
  cancelLinkCardHide()
  linkCardHideTimer = setTimeout(() => {
    linkCard.visible.value = false
    linkCard.state.value = undefined
    linkCardHideTimer = undefined
  }, 140)
}

function linkElementFromEvent(event: Event): Element | undefined {
  const target = event.target as (Element & { closest?: (selector: string) => Element | null }) | null
  if (!target?.closest) return undefined
  const anchor = target.closest("a[href]")
  if (!anchor) return undefined
  // A link inside the hover card itself is card chrome, not a document link.
  if (anchor.closest?.("[data-docx-link-card]")) return undefined
  return anchor
}

function onEditorPointerOver(event: PointerEvent | Event): void {
  if (props.showLinkCard === false || !props.editable || interactionLocked.value) return
  const anchor = linkElementFromEvent(event)
  if (!anchor) return
  const href = anchor.getAttribute?.("href")
  if (!href) return

  const start = Number(anchor.getAttribute?.("data-docx-link-start"))
  const end = Number(anchor.getAttribute?.("data-docx-link-end"))
  const hasRange = Number.isFinite(start) && Number.isFinite(end) && end > start
  const location = docxTextLocationForNode(anchor)
  const rect = (anchor as Element & {
    getBoundingClientRect?: () => { left: number; bottom: number }
  }).getBoundingClientRect?.()

  cancelLinkCardHide()
  linkCard.state.value = {
    href,
    x: rect ? Math.round(rect.left) : 0,
    y: rect ? Math.round(rect.bottom + 6) : 0,
    editable: hasRange && Boolean(location),
    location: hasRange ? location : undefined,
    start: hasRange ? start : undefined,
    end: hasRange ? end : undefined,
  }
  linkCard.visible.value = true
}

function onEditorPointerOut(event: PointerEvent | Event): void {
  if (!linkCard.visible.value) return
  if (!linkElementFromEvent(event)) return
  scheduleLinkCardHide()
}

function selectHoveredLink(): boolean {
  const state = linkCard.state.value
  if (!state?.editable || !state.location) return false
  if (state.start === undefined || state.end === undefined) return false
  controller.setActiveTextRange({
    start: { location: state.location, offset: state.start },
    end: { location: state.location, offset: state.end },
  })
  return true
}

function onLinkCardOpen(href: string): void {
  hideLinkCard()
  // Internal bookmarks are document navigation: reveal the target locally and
  // still expose the action to the host for its own routing.
  if (href.startsWith("#")) {
    void viewerRootRef.value?.revealBookmark(href)
    emit("link-open", href)
    return
  }
  const target = globalThis as { window?: { open?: (url: string, name?: string, features?: string) => unknown } }
  target.window?.open?.(href, "_blank", "noopener,noreferrer")
  emit("link-open", href)
}

function onLinkCardEdit(href: string): void {
  if (!selectHoveredLink()) {
    hideLinkCard()
    return
  }
  controller.setLink(href)
  hideLinkCard()
}

function onLinkCardRemove(): void {
  if (!selectHoveredLink()) {
    hideLinkCard()
    return
  }
  controller.setLink(undefined)
  hideLinkCard()
}

// ── Form field properties dialog ───────────────────────────────────
const formFieldDialogLocation = ref<DocxFormFieldLocation | undefined>()
const formFieldDialogField = computed<FormFieldRunNode | undefined>(() =>
  resolveFormFieldAt(controller.model, formFieldDialogLocation.value)
)

function onEditorDoubleClick(event: MouseEvent | Event): void {
  if (props.showFormFieldDialog === false || !props.editable || interactionLocked.value) return
  const target = event.target as (Element & { closest?: (selector: string) => Element | null }) | null
  const fieldElement = target?.closest?.("[data-docx-form-field-location]") as Element | null | undefined
  const location = parseDocxFormFieldLocationKey(
    fieldElement?.getAttribute?.("data-docx-form-field-location")
  )
  if (!location) return
  event.preventDefault?.()
  controller.selectFormField(location)
  formFieldDialogLocation.value = location
}

function closeFormFieldDialog(): void {
  const location = formFieldDialogLocation.value
  formFieldDialogLocation.value = undefined
  if (location) controller.endFormFieldEdit(location)
}

// ── Drag-to-reorder body nodes ─────────────────────────────────────
const reorder = useDocxNodeReorder(controller, {
  enabled: () => props.editable && !interactionLocked.value && props.showNodeReorder !== false,
})

const reorderHandleVisible = computed(
  () => reorder.enabled.value && !reorder.dragging.value && reorder.hover.value !== undefined
)

const reorderHandleStyle = computed(() => {
  const hover = reorder.hover.value
  if (!hover) return undefined
  return {
    position: "fixed" as const,
    left: `${Math.max(0, Math.round(hover.left - 22))}px`,
    top: `${Math.round(hover.top + 2)}px`,
    zIndex: 40,
  }
})

const reorderDropIndicatorStyle = computed(() => {
  const hover = reorder.hover.value
  return {
    position: "fixed" as const,
    left: `${Math.max(0, Math.round((hover?.left ?? 0) - 8))}px`,
    width: `${Math.max(24, Math.round((hover?.width ?? 280) + 8))}px`,
    top: `${Math.round(reorder.dropTop.value ?? 0)}px`,
    zIndex: 45,
  }
})

let reorderMouseMove: ((event: MouseEvent) => void) | undefined
let reorderMouseUp: (() => void) | undefined
let reorderKeyDown: ((event: KeyboardEvent) => void) | undefined

function detachReorderListeners(): void {
  const doc = (globalThis as { document?: Document }).document
  if (reorderMouseMove) doc?.removeEventListener("mousemove", reorderMouseMove)
  if (reorderMouseUp) doc?.removeEventListener("mouseup", reorderMouseUp)
  if (reorderKeyDown) doc?.removeEventListener("keydown", reorderKeyDown)
  reorderMouseMove = undefined
  reorderMouseUp = undefined
  reorderKeyDown = undefined
}

function finishReorderDrag(): void {
  reorder.finishDrag()
  detachReorderListeners()
}

function onReorderHandlePointerDown(event: PointerEvent | MouseEvent): void {
  const nodeIndex = reorder.hover.value?.nodeIndex
  if (nodeIndex === undefined || !reorder.enabled.value) return
  reorder.startDrag(nodeIndex)
  const doc = (globalThis as { document?: Document }).document
  if (!doc?.addEventListener) return
  detachReorderListeners()
  reorderMouseMove = (moveEvent: MouseEvent) => reorder.updateDrag(moveEvent)
  reorderMouseUp = () => finishReorderDrag()
  reorderKeyDown = (keyEvent: KeyboardEvent) => {
    if (keyEvent.key !== "Escape") return
    reorder.cancelDrag()
    detachReorderListeners()
  }
  doc.addEventListener("mousemove", reorderMouseMove)
  doc.addEventListener("mouseup", reorderMouseUp)
  doc.addEventListener("keydown", reorderKeyDown)
  event.preventDefault?.()
}

function onReorderHandleKey(delta: -1 | 1): void {
  const nodeIndex = reorder.hover.value?.nodeIndex
  if (nodeIndex === undefined) return
  if (reorder.moveBy(nodeIndex, delta)) reorder.clearHover()
}

function onEditorPointerMove(event: PointerEvent | MouseEvent): void {
  if (reorder.dragging.value) {
    reorder.updateDrag(event)
    return
  }
  const target = event.target as (Element & { closest?: (selector: string) => Element | null }) | null
  // The handle sits beside the node, outside the paragraph host: hovering it
  // must keep the handle (and therefore the node it moves) alive.
  if (target?.closest?.(".docx-node-reorder-handle")) return
  reorder.onHover(event)
}

function onEditorPointerLeave(): void {
  reorder.clearHover()
  scheduleLinkCardHide()
}

// ── Keyboard shortcuts ─────────────────────────────────────────────
// The listener lives on the editor root, so host-page inputs and other editor
// instances never see these shortcuts. Commands are also suppressed while the
// document is read-only or while tracked-changes review locks editing.
function onKeydown(event: KeyboardEvent): void {
  if (event.defaultPrevented || event.isComposing) return

  const target = event.target as HTMLElement | null
  const tagName = target?.tagName?.toLowerCase()
  // The mirror overlay is an editor surface, not a foreign form field: its
  // keystrokes must reach the editor shortcuts (undo/redo/bold/...).
  const inField =
    tagName === "input" ||
    tagName === "select" ||
    (tagName === "textarea" &&
      !target?.closest?.(".docx-paragraph-mirror, .docx-cursor-agent__input"))

  // Ctrl/Cmd + F opens the find bar even in a read-only editor: searching is
  // always allowed, only the replace half is disabled.
  const mod = event.metaKey || event.ctrlKey
  const key = event.key.toLowerCase()
  if (mod && key === "f" && props.showToolbar && props.showFind && !inField) {
    event.preventDefault()
    find.openFind()
    return
  }
  if (event.key === "Escape" && findState.value.open) {
    event.preventDefault()
    find.closeFind()
    return
  }

  if (!props.editable) return
  if (inField) return
  if (target?.closest?.(".docx-toolbar-shell")) return

  // A table range has no caret of its own. Escape returns to its anchor cell
  // (the cell the drag or Shift+click started from) and Delete/Backspace clears
  // every highlighted cell through `clearTableSelection()`.
  if (event.key === "Escape" && controller.collapseTableCellSelection()) {
    event.preventDefault()
    return
  }
  if (
    !mod &&
    !interactionLocked.value &&
    (key === "delete" || key === "backspace") &&
    controller.clearTableSelection()
  ) {
    event.preventDefault()
    return
  }

  if (!mod) return

  if (key === "s") {
    event.preventDefault()
    controller.exportDocx()
    return
  }
  if (interactionLocked.value) return

  if (key === "b") {
    event.preventDefault()
    controller.toggleBold()
  } else if (key === "i") {
    event.preventDefault()
    controller.toggleItalic()
  } else if (key === "u") {
    event.preventDefault()
    controller.toggleUnderline()
  } else if (key === "z" && !event.shiftKey) {
    event.preventDefault()
    controller.undo()
  } else if (key === "z" && event.shiftKey) {
    event.preventDefault()
    controller.redo()
  }
}

// ── Unsaved changes guard ──────────────────────────────────────────
function onBeforeUnload(event: BeforeUnloadEvent): void {
  if (!controller.isDirty) return
  event.preventDefault()
  event.returnValue = ""
}

let beforeUnloadAttached = false

function syncBeforeUnload(): void {
  const shouldAttach = typeof window !== "undefined" && props.editable && controller.isDirty
  if (shouldAttach && !beforeUnloadAttached) {
    window.addEventListener("beforeunload", onBeforeUnload)
    beforeUnloadAttached = true
  } else if (!shouldAttach && beforeUnloadAttached) {
    window.removeEventListener("beforeunload", onBeforeUnload)
    beforeUnloadAttached = false
  }
}

watch(
  [() => props.editable, () => controller.isDirty],
  syncBeforeUnload,
  { immediate: true },
)

watch(
  () => interactionLocked.value,
  (locked) => {
    if (!locked) return
    contextMenu.hide()
    dragOverlay.hide()
    hideLinkCard()
    cancelLinkCardHide()
    formFieldDialogLocation.value = undefined
    reorder.cancelDrag()
    detachReorderListeners()
    controller.clearSelectionSession()
  },
)

watch(
  [
    () => contextMenu.visible.value,
    () => controller.activeTextRange,
    () => controller.model,
    () => props.editable,
  ],
  () => syncInactiveSelectionHighlight(),
  { flush: "post" },
)

onMounted(() => {
  syncBeforeUnload()
  const rootEl = editorRootRef.value
  if (rootEl) {
    rootEl.addEventListener("focusin", onEditorFocusIn)
    rootEl.addEventListener("focusout", onEditorFocusOut)
    updateEditorLayoutSize(rootEl.clientWidth ?? 0, rootEl.clientHeight ?? 0)
    if (typeof globalThis.ResizeObserver === "function") {
      narrowEditorObserver = new globalThis.ResizeObserver((entries) => {
        const entry = entries[0]
        if (entry) {
          updateEditorLayoutSize(entry.contentRect.width, entry.contentRect.height)
        }
      })
      narrowEditorObserver.observe(rootEl)
    }
  }
  syncInactiveSelectionHighlight()
  // The surface exists now, so a query typed before mount (or a model restored
  // from a cache) can resolve its results.
  void find.refresh()
})

onUnmounted(() => {
  editorRootRef.value?.removeEventListener("focusin", onEditorFocusIn)
  editorRootRef.value?.removeEventListener("focusout", onEditorFocusOut)
  clearInactiveSelectionHighlight()
  narrowEditorObserver?.disconnect()
  narrowEditorObserver = undefined
  if (beforeUnloadAttached) {
    window.removeEventListener("beforeunload", onBeforeUnload)
    beforeUnloadAttached = false
  }
  cancelLinkCardHide()
  cancelStylePreviewClose()
  detachReorderListeners()
  ownedLimitRuntime.dispose()
})

defineExpose({
  /** Reveals an internal `#bookmark` target in this document. */
  revealBookmark(name: string): Promise<DocxBookmarkRevealResult> {
    return viewerRootRef.value?.revealBookmark(name) ??
      Promise.resolve({ status: "missing", name: name.replace(/^#/, "") })
  },
  /**
   * Host entry points for the actions the reference editor does not render in
   * its toolbar (find). The host owns the button, the editor owns the state.
   */
  openFind(): void {
    find.openFind()
  },
  closeFind(): void {
    find.closeFind()
  },
  toggleFind(): void {
    find.toggleFind()
  },
})
</script>

<style scoped>
.docx-editor-viewer {
  --docx-editor-bg: var(--office-canvas, var(--office-muted));
  --docx-editor-panel: var(--office-panel-bg, var(--office-background));
  --docx-editor-border: var(--office-chrome-rule, var(--office-border));
  --docx-editor-fg: var(--office-foreground);
  --docx-editor-muted: var(--office-muted-foreground);
  container: docx-shell / inline-size;
  display: flex;
  flex-direction: column;
  height: 100%;
  overflow: hidden;
  background: var(--docx-editor-bg);
  color: var(--docx-editor-fg);
}
.docx-editor-viewer--dark {
  --docx-editor-bg: var(--office-canvas, var(--office-background));
  --docx-editor-panel: var(--office-panel-bg, var(--office-card));
  --docx-editor-border: var(--office-chrome-rule, var(--office-border));
  --docx-editor-fg: var(--office-foreground);
  --docx-editor-muted: var(--office-muted-foreground);
}
.docx-editor-view-only {
  background: #fff7ed;
  border-bottom: 1px solid #fed7aa;
  color: #9a3412;
  flex-shrink: 0;
  font-size: 12px;
  line-height: 1.5;
  padding: 8px 14px;
}
.docx-editor-viewer--dark .docx-editor-view-only {
  background: #431407;
  border-bottom-color: #7c2d12;
  color: #fdba74;
}
.docx-editor-body {
  display: flex;
  flex: 1;
  min-width: 0;
  min-height: 0;
  overflow: hidden;
  position: relative;
}
.docx-editor-stage {
  position: relative;
  display: flex;
  flex: 1;
  flex-direction: column;
  min-width: 0;
  min-height: 0;
  overflow: hidden;
}
.docx-selection-anchor {
  position: absolute;
  inset-inline-start: 50%;
  inset-block-end: 20px;
  translate: -50% 0;
  z-index: 26;
  max-inline-size: calc(100% - 24px);
  pointer-events: none;
}
.docx-selection-anchor--mobile {
  inset-inline: 10px;
  inset-block-end: 12px;
  translate: 0 0;
  max-inline-size: none;
}
.docx-nav-outline {
  display: flex;
  flex-direction: column;
  gap: 2px;
}
.docx-nav-outline__item {
  display: flex;
  align-items: center;
  flex: 0 0 auto;
  flex-shrink: 0;
  block-size: auto;
  inline-size: 100%;
  min-block-size: 30px;
  padding: 5px 8px;
  border: 0;
  border-radius: var(--office-radius-sm);
  background: transparent;
  color: var(--office-foreground);
  cursor: pointer;
  font-size: var(--office-text-xs);
  line-height: 1.45;
  overflow: visible;
  text-align: start;
}
.docx-nav-outline__item:hover {
  background: var(--office-chrome-card-hover);
}
.docx-nav-outline__text {
  display: block;
  line-height: 1.45;
  padding-block: 1px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.docx-nav-empty {
  margin: 4px 6px;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-2xs);
  line-height: var(--office-leading-xs);
}
.docx-nav-search {
  display: flex;
  flex-direction: column;
  gap: 8px;
}
.docx-nav-search__field {
  display: flex;
  align-items: center;
  gap: 6px;
  block-size: 30px;
  padding-inline: 8px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-md);
  background: var(--office-field-bg);
  color: var(--office-muted-foreground);
}
.docx-nav-search__input {
  flex: 1 1 auto;
  min-inline-size: 0;
  border: 0;
  background: transparent;
  color: var(--office-foreground);
  font-size: var(--office-text-xs);
  outline: none;
}
.docx-nav-search__options {
  display: flex;
  flex-wrap: wrap;
  gap: 4px;
}
.docx-nav-search__chip {
  padding: 2px 7px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-chrome-card);
  color: var(--office-muted-foreground);
  cursor: pointer;
  font-size: var(--office-text-micro);
}
.docx-nav-search__chip--active {
  border-color: var(--office-app-accent);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
}
.docx-nav-search__actions,
.docx-nav-search__replace-row {
  display: flex;
  align-items: center;
  gap: 4px;
}
.docx-nav-search__count {
  flex: 1 1 auto;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-2xs);
  font-variant-numeric: tabular-nums;
}
.docx-nav-search__btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  min-inline-size: 26px;
  block-size: 26px;
  padding-inline: 6px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-chrome-card);
  color: var(--office-foreground);
  cursor: pointer;
  font-size: var(--office-text-2xs);
}
.docx-nav-search__btn:disabled {
  cursor: not-allowed;
  opacity: 0.45;
}
.docx-nav-search__btn--label {
  flex: 1 1 0;
}
.docx-inspector-props,
.docx-inspector-review {
  display: flex;
  flex-direction: column;
  gap: 10px;
}
.docx-inspector-section {
  display: flex;
  flex-direction: column;
  gap: 6px;
  padding: 8px;
  border: var(--office-hairline) solid var(--office-border-subtle);
  border-radius: var(--office-radius-md);
  background: var(--office-panel-surface);
}
.docx-inspector-section__title {
  color: var(--office-muted-foreground);
  font-size: var(--office-text-2xs);
  font-weight: 600;
}
.docx-inspector-field {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  color: var(--office-foreground);
  font-size: var(--office-text-xs);
}
.docx-inspector-select {
  flex: 0 0 132px;
  block-size: 26px;
  padding-inline: 6px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-field-bg);
  color: var(--office-foreground);
  font-size: var(--office-text-xs);
  transition:
    background-color var(--office-transition-fast),
    border-color var(--office-transition-fast);
}
.docx-inspector-select:hover:not(:disabled) {
  border-color: var(--office-border-strong);
  background: var(--office-field-bg-hover);
}
.docx-inspector-select:focus-visible {
  outline: var(--office-ring-width) solid var(--office-app-accent-ring);
  outline-offset: var(--office-ring-offset-width);
}
.docx-inspector-pills {
  display: flex;
  align-items: center;
  gap: 4px;
  padding-block-start: 2px;
}
.docx-inspector-pill {
  flex: 1 1 0;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  block-size: 26px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-chrome-card);
  color: var(--office-icon-ink);
  cursor: pointer;
}
.docx-inspector-pill:hover:not(:disabled) {
  background: var(--office-chrome-card-hover);
  color: var(--office-foreground);
}
.docx-inspector-pill--active {
  border-color: var(--office-app-accent);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
}
.docx-inspector-pill:disabled {
  cursor: not-allowed;
  opacity: 0.45;
}
.docx-style-chips {
  display: flex;
  flex-wrap: wrap;
  gap: 5px;
}
.docx-style-chip {
  padding: 4px 10px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-full);
  background: var(--office-chrome-card);
  color: var(--office-foreground);
  cursor: pointer;
  font-size: var(--office-text-2xs);
  font-weight: 500;
  transition:
    background-color var(--office-transition-fast),
    border-color var(--office-transition-fast),
    color var(--office-transition-fast);
}
.docx-style-chip:hover:not(:disabled) {
  border-color: var(--office-border-strong);
  background: var(--office-chrome-card-hover);
}
.docx-style-chip--active {
  border-color: var(--office-app-accent);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
  font-weight: 600;
}
.docx-style-chip:disabled {
  cursor: not-allowed;
  opacity: 0.45;
}
.docx-inspector-align {
  display: flex;
  gap: 4px;
}
.docx-inspector-align__btn {
  flex: 1 1 0;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  block-size: 26px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-chrome-card);
  color: var(--office-icon-ink);
  cursor: pointer;
}
.docx-inspector-align__btn--active {
  border-color: var(--office-app-accent);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
}
.docx-inspector-review__bar {
  display: flex;
  flex-wrap: wrap;
  gap: 4px;
}
.docx-inspector-action-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 4px;
  block-size: 26px;
  padding-inline: 8px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-chrome-card);
  color: var(--office-foreground);
  cursor: pointer;
  font-size: var(--office-text-2xs);
}
.docx-inspector-action-btn:disabled {
  cursor: not-allowed;
  opacity: 0.45;
}
.docx-inspector-card {
  display: flex;
  flex-direction: column;
  gap: 6px;
  padding: 8px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-md);
  background: var(--office-chrome-card);
}
.docx-inspector-card__head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 6px;
  font-size: var(--office-text-2xs);
}
.docx-inspector-card__author {
  font-weight: 600;
  color: var(--office-foreground);
}
.docx-inspector-card__tag {
  padding: 1px 6px;
  border-radius: var(--office-radius-full);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
  font-size: var(--office-text-micro);
}
.docx-inspector-card__body {
  margin: 0;
  color: var(--office-foreground);
  font-size: var(--office-text-xs);
  line-height: var(--office-leading-xs);
}
.docx-inspector-card__actions {
  display: flex;
  gap: 6px;
}
.docx-inspector-card__btn {
  flex: 1 1 0;
  block-size: 24px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-panel-surface);
  color: var(--office-foreground);
  cursor: pointer;
  font-size: var(--office-text-micro);
}
.docx-inspector-card__btn--ok {
  color: var(--office-success-foreground);
}
.docx-inspector-card__btn--danger {
  color: var(--office-destructive-foreground);
}
.docx-editor-statusbar-meta {
  color: var(--office-muted-foreground);
  font-variant-numeric: tabular-nums;
  white-space: nowrap;
}
.docx-editor-limit-error {
  align-items: center;
  color: #b91c1c;
  display: flex;
  flex: 1;
  justify-content: center;
  padding: 24px;
}
.docx-editor-statusbar {
  display: flex;
  align-items: center;
  gap: 16px;
  padding: 4px 12px;
  background: var(--office-status-bg, var(--docx-editor-panel));
  border-top: var(--office-hairline) solid var(--office-status-rule, var(--docx-editor-border));
  font-size: var(--office-text-xs);
  color: var(--docx-editor-muted);
  flex-shrink: 0;
  min-width: 0;
}
.docx-editor-statusbar-page {
  font-weight: 500;
}
.docx-editor-statusbar-status {
  color: var(--docx-editor-muted);
}
.docx-editor-statusbar-file {
  margin-left: auto;
  color: var(--docx-editor-fg);
  font-weight: 500;
}

.docx-node-reorder-handle {
  align-items: center;
  background: var(--docx-editor-panel);
  border: 1px solid var(--docx-editor-border);
  border-radius: 4px;
  color: var(--docx-editor-muted);
  cursor: grab;
  display: inline-flex;
  font-size: 12px;
  height: 20px;
  justify-content: center;
  line-height: 1;
  padding: 0;
  width: 16px;
}
.docx-node-reorder-handle:hover,
.docx-node-reorder-handle:focus-visible {
  border-color: #3b82f6;
  color: #2563eb;
  outline: none;
}
.docx-node-drop-indicator {
  background: #3b82f6;
  border-radius: 2px;
  height: 2px;
  pointer-events: none;
}

@media print {
  .docx-toolbar-shell { display: none !important; }
  .docx-editor-viewer {
    background: #fff !important;
    color: #000 !important;
    height: auto !important;
    min-height: 0 !important;
    overflow: visible !important;
  }
  .docx-toolbar-shell,
  .docx-thumbnail-panel,
  .docx-editor-statusbar,
  .docx-context-menu-backdrop,
  .docx-context-menu,
  .docx-drag-overlay,
  .docx-editor-view-only,
  .docx-editor-limit-error { display: none !important; }
  .docx-editor-body { display: block !important; overflow: visible !important; }
}
</style>

<style>
[data-office-theme] ::highlight(docx-inactive-selection) {
  background-color: var(--office-app-accent-ring);
}
[data-office-theme] .docx-viewer-root ::selection {
  background-color: var(--office-app-accent-ring);
  color: currentcolor;
}
</style>
