<template>
  <OfficeThemeProvider
    class="pptx-editor-theme"
    :theme="isDark || currentMode === 'present' ? 'dark' : 'light'"
  >
    <section
      ref="editorRootRef"
      class="pptx-editor"
      :class="{ 'pptx-editor--present': currentMode === 'present' }"
      :style="rootStyle"
      data-office-app="pptx"
      :data-office-theme="isDark || currentMode === 'present' ? 'dark' : 'light'"
      :data-editor-mode="currentMode"
      :data-dirty="editor.isDirty.value ? 'true' : undefined"
      data-testid="pptx-editor"
    >
      <!-- Presentation Mode: seamless handoff to full-fidelity PptxViewer playback -->
      <div v-if="currentMode === 'present'" class="pptx-editor__present-wrap" data-testid="pptx-editor-present">
        <div class="pptx-editor__present-stage">
          <PptxViewer
            v-if="presentSource"
            class="pptx-editor__present-viewer"
            :source="presentSource"
            mode="present"
            :initial-slide="editor.activeSlideIndex.value"
            :file-name="displayFileName"
            :is-dark="isDark"
            :show-toolbar="false"
            :show-sidebar="false"
            :show-playback-controls="true"
            :show-present-toggle="true"
            :session-factory="viewerSessionFactory"
            :document-session-factory="viewerDocumentSessionFactory"
            height="100%"
            @update:mode="onViewerModeUpdate"
          />
          <div v-else class="pptx-editor__present-loading">
            {{ m.pptx.editor.preparingPresentation }}
          </div>
        </div>
      </div>

      <!-- Edit Mode: GenOffice × Kubai v2 Slides Studio -->
      <template v-else>
        <input
          ref="imageInputRef"
          type="file"
          accept="image/*"
          class="pptx-editor__hidden-input"
          aria-hidden="true"
          tabindex="-1"
          @change="onImageFilePicked"
        />

        <OfficeRibbon
          class="pptx-editor__ribbon"
          variant="ribbon"
          :tabs="ribbonTabs"
          :active-tab="activeRibbonTab"
          :collapsed="ribbonCollapsed"
          :nav-open="navOpen"
          :inspector-open="inspectorOpen"
          :is-mobile="isMobileViewport"
          :file-name="displayFileName"
          :app-badge="m.pptx.presentHud.formatBadge"
          :can-undo="editor.canUndo.value"
          :can-redo="editor.canRedo.value"
          :can-save="!isSaving"
          :quick-actions="mobileQuickActions"
          undo-test-id="pptx-editor-undo"
          redo-test-id="pptx-editor-redo"
          save-test-id="pptx-editor-save"
          inspector-test-id="pptx-editor-inspector-toggle"
          :label="m.pptx.editor.toolbarAria"
          @update:active-tab="activeRibbonTab = $event"
          @update:collapsed="ribbonCollapsed = $event"
          @toggle-nav="toggleNav"
          @toggle-inspector="toggleInspector"
          @command="onRibbonCommand"
        >
          <template #quick-access>
            <button
              type="button"
              class="office-ribbon__qa-labeled"
              :class="{ 'office-ribbon__qa-labeled--active': navOpen }"
              :aria-label="m.common.chrome.navSlides"
              :aria-pressed="navOpen"
              :title="m.common.chrome.navSlides"
              data-testid="office-ribbon-nav-toggle"
              @click="toggleNav"
            >
              <OfficeIcon :name="navOpen ? 'panel-left-close' : 'panel-left-open'" :size="14" />
              <span>{{ m.common.chrome.navSlides }}</span>
            </button>
            <span class="office-ribbon__qa-sep" aria-hidden="true" />
            <button
              type="button"
              class="office-ribbon__qa-btn"
              :disabled="isSaving"
              :aria-label="m.common.chrome.save"
              :title="m.common.chrome.save"
              data-testid="pptx-editor-save"
              @click="void handleSave()"
            >
              <OfficeIcon name="save" :size="14" />
            </button>
            <button
              type="button"
              class="office-ribbon__qa-btn"
              :disabled="!editor.canUndo.value"
              :aria-label="m.pptx.editor.undo"
              :title="m.pptx.editor.undo"
              data-testid="pptx-editor-undo"
              @click="editor.undo()"
            >
              <OfficeIcon name="undo-2" :size="14" />
            </button>
            <button
              type="button"
              class="office-ribbon__qa-btn"
              :disabled="!editor.canRedo.value"
              :aria-label="m.pptx.editor.redo"
              :title="m.pptx.editor.redo"
              data-testid="pptx-editor-redo"
              @click="editor.redo()"
            >
              <OfficeIcon name="redo-2" :size="14" />
            </button>
          </template>

          <template #meta>
            <span class="office-ribbon__app-badge">{{ m.pptx.presentHud.formatBadge }}</span>
            <span class="office-ribbon__file-name" :title="displayFileName">{{ displayFileName }}</span>
            <button
              type="button"
              class="office-ribbon__qa-labeled"
              :class="{ 'office-ribbon__qa-labeled--active': inspectorOpen }"
              :aria-label="m.pptx.editor.toggleInspector"
              :aria-pressed="inspectorOpen"
              :title="m.pptx.editor.toggleInspector"
              data-testid="pptx-editor-inspector-toggle"
              @click="toggleInspector"
            >
              <OfficeIcon name="sliders" :size="14" />
              <span>{{ m.common.chrome.inspector }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__qa-btn"
              :aria-label="ribbonCollapsed ? m.common.chrome.expandRibbon : m.common.chrome.collapseRibbon"
              :aria-expanded="!ribbonCollapsed"
              :title="ribbonCollapsed ? m.common.chrome.expandRibbon : m.common.chrome.collapseRibbon"
              data-testid="office-ribbon-collapse-toggle"
              @click="ribbonCollapsed = !ribbonCollapsed"
            >
              <OfficeIcon :name="ribbonCollapsed ? 'chevron-down' : 'chevron-up'" :size="14" />
            </button>
          </template>

          <!-- Home Group 1: Slides (New Slide ▾, Layout ▾) -->
          <template #group-slides>
            <div class="pptx-editor__ribbon-row">
              <OfficeDropdownMenu
                :items="newSlideMenuItems"
                :menu-label="labels.newSlide"
                content-test-id="pptx-editor-new-slide-menu"
              >
                <template #trigger>
                  <button
                    type="button"
                    class="office-ribbon__btn office-ribbon__btn--lg"
                    :aria-label="labels.newSlide"
                    data-testid="pptx-editor-add-slide"
                  >
                    <OfficeIcon name="plus-square" :size="18" />
                    <span class="office-ribbon__btn-label-row">
                      <span class="office-ribbon__btn-label">{{ labels.newSlide }}</span>
                      <OfficeIcon name="chevron-down" :size="10" class="office-ribbon__btn-caret" />
                    </span>
                  </button>
                </template>
              </OfficeDropdownMenu>
              <OfficeDropdownMenu
                :items="layoutMenuItems"
                :menu-label="labels.layout"
                content-test-id="pptx-editor-layout-menu"
              >
                <template #trigger>
                  <button
                    type="button"
                    class="office-ribbon__btn office-ribbon__btn--lg"
                    :aria-label="labels.layout"
                    data-testid="pptx-editor-layout-trigger"
                  >
                    <OfficeIcon name="layout-grid" :size="18" />
                    <span class="office-ribbon__btn-label-row">
                      <span class="office-ribbon__btn-label">{{ labels.layout }}</span>
                      <OfficeIcon name="chevron-down" :size="10" class="office-ribbon__btn-caret" />
                    </span>
                  </button>
                </template>
              </OfficeDropdownMenu>
            </div>
          </template>

          <!-- Home Group 2: Draw & Align (Shape ▾, Text Box, Guides) -->
          <template #group-draw>
            <div class="pptx-editor__ribbon-row">
              <OfficeDropdownMenu
                :items="shapeMenuItems"
                :menu-label="m.pptx.editor.shape"
                content-test-id="pptx-editor-shape-menu"
              >
                <template #trigger>
                  <button
                    type="button"
                    class="office-ribbon__btn office-ribbon__btn--lg"
                    :aria-label="m.pptx.editor.shape"
                    data-testid="pptx-editor-shape-trigger"
                  >
                    <OfficeIcon name="square" :size="18" />
                    <span class="office-ribbon__btn-label-row">
                      <span class="office-ribbon__btn-label">{{ m.pptx.editor.shape }}</span>
                      <OfficeIcon name="chevron-down" :size="10" class="office-ribbon__btn-caret" />
                    </span>
                  </button>
                </template>
              </OfficeDropdownMenu>
              <button
                type="button"
                class="office-ribbon__btn office-ribbon__btn--lg"
                :aria-label="m.pptx.editor.insertTextbox"
                data-testid="pptx-editor-insert-textbox"
                @click="editor.addTextbox()"
              >
                <OfficeIcon name="type" :size="18" />
                <span class="office-ribbon__btn-label">{{ labels.textbox }}</span>
              </button>
              <button
                type="button"
                class="office-ribbon__btn office-ribbon__btn--lg"
                :class="{ 'office-ribbon__btn--active': editor.snapToGuides.value }"
                :aria-pressed="editor.snapToGuides.value"
                :aria-label="m.common.chrome.guides"
                data-testid="pptx-editor-guides-toggle"
                @click="editor.snapToGuides.value = !editor.snapToGuides.value"
              >
                <OfficeIcon
                  name="ruler"
                  :size="18"
                  :color="editor.snapToGuides.value ? 'var(--office-app-accent)' : undefined"
                />
                <span class="office-ribbon__btn-label">{{ m.common.chrome.guides }}</span>
              </button>
            </div>
          </template>

          <!-- Home Group 3: Insert & Design (Image, Chart, Table, Background) -->
          <template #group-media-q>
            <div class="pptx-editor__ribbon-row">
              <button
                type="button"
                class="office-ribbon__btn office-ribbon__btn--lg"
                :aria-label="m.pptx.editor.insertImage"
                data-testid="pptx-editor-insert-image"
                @click="triggerImagePicker"
              >
                <OfficeIcon name="image-plus" :size="18" />
                <span class="office-ribbon__btn-label">{{ m.common.descriptors.image }}</span>
              </button>
              <button
                type="button"
                class="office-ribbon__btn office-ribbon__btn--lg"
                :aria-label="labels.insertChart"
                data-testid="pptx-editor-insert-chart"
                @click="addDefaultChart"
              >
                <OfficeIcon name="chart-bar" :size="18" />
                <span class="office-ribbon__btn-label">{{ labels.chart }}</span>
              </button>
              <button
                type="button"
                class="office-ribbon__btn office-ribbon__btn--lg"
                :aria-label="m.pptx.editor.insertTable"
                data-testid="pptx-editor-insert-table"
                @click="editor.addTable()"
              >
                <OfficeIcon name="table" :size="18" />
                <span class="office-ribbon__btn-label">{{ m.common.chrome.groupTable }}</span>
              </button>
              <label
                class="office-ribbon__btn office-ribbon__btn--lg pptx-editor__ribbon-color-btn"
                :title="m.pptx.editor.slideBgColorAria"
              >
                <OfficeIcon name="paint-bucket" :size="18" />
                <span class="office-ribbon__btn-label">{{ labels.background }}</span>
                <input
                  class="pptx-editor__color-native"
                  type="color"
                  :value="activeSlideBgColor"
                  :aria-label="m.pptx.editor.slideBgColorAria"
                  @input="onSlideBgInput"
                />
              </label>
            </div>
          </template>

          <!-- Home Group 4: Presentation (Present, Notes, Inspector) -->
          <template #group-play-q>
            <div class="pptx-editor__ribbon-row">
              <button
                type="button"
                class="office-ribbon__btn office-ribbon__btn--lg"
                :disabled="isSwitchingMode"
                :aria-label="m.pptx.editor.present"
                title="F5"
                data-testid="pptx-editor-mode-toggle"
                @click="void setMode('present')"
              >
                <OfficeIcon name="play" :size="18" />
                <span class="office-ribbon__btn-label">{{ m.pptx.editor.present }}</span>
              </button>
              <button
                type="button"
                class="office-ribbon__btn office-ribbon__btn--lg"
                :class="{ 'office-ribbon__btn--active': notesOpen }"
                :aria-pressed="notesOpen"
                :aria-label="m.common.chrome.notes"
                data-testid="pptx-editor-notes-toggle"
                @click="notesOpen = !notesOpen"
              >
                <OfficeIcon
                  name="sticky-note"
                  :size="18"
                  :color="notesOpen ? 'var(--office-app-accent)' : undefined"
                />
                <span class="office-ribbon__btn-label">{{ m.common.chrome.notes }}</span>
              </button>
              <button
                type="button"
                class="office-ribbon__btn office-ribbon__btn--lg"
                :class="{ 'office-ribbon__btn--active': inspectorOpen }"
                :aria-pressed="inspectorOpen"
                :aria-label="m.pptx.editor.toggleInspector"
                @click="toggleInspector"
              >
                <OfficeIcon
                  name="sliders"
                  :size="18"
                  :color="inspectorOpen ? 'var(--office-app-accent)' : undefined"
                />
                <span class="office-ribbon__btn-label">{{ m.common.chrome.inspector }}</span>
              </button>
            </div>
          </template>

          <!-- Insert Tab: Objects & Shape dropdown -->
          <template #group-ins-objects>
            <div class="pptx-editor__ribbon-row">
              <button
                type="button"
                class="office-ribbon__btn office-ribbon__btn--lg"
                :aria-label="m.pptx.editor.insertTextbox"
                @click="editor.addTextbox()"
              >
                <OfficeIcon name="type" :size="18" />
                <span class="office-ribbon__btn-label">{{ labels.textbox }}</span>
              </button>
              <OfficeDropdownMenu
                :items="shapeMenuItems"
                :menu-label="m.pptx.editor.shape"
              >
                <template #trigger>
                  <button
                    type="button"
                    class="office-ribbon__btn office-ribbon__btn--lg"
                    :aria-label="m.pptx.editor.shape"
                  >
                    <OfficeIcon name="square" :size="18" />
                    <span class="office-ribbon__btn-label-row">
                      <span class="office-ribbon__btn-label">{{ m.pptx.editor.shape }}</span>
                      <OfficeIcon name="chevron-down" :size="10" class="office-ribbon__btn-caret" />
                    </span>
                  </button>
                </template>
              </OfficeDropdownMenu>
            </div>
          </template>

          <!-- Design Tab: Theme & Background -->
          <template #group-design-theme>
            <div class="pptx-editor__ribbon-row">
              <OfficeDropdownMenu
                :items="layoutMenuItems"
                :menu-label="labels.layout"
              >
                <template #trigger>
                  <button
                    type="button"
                    class="office-ribbon__btn office-ribbon__btn--lg"
                    :aria-label="labels.layout"
                  >
                    <OfficeIcon name="paintbrush" :size="18" />
                    <span class="office-ribbon__btn-label-row">
                      <span class="office-ribbon__btn-label">{{ labels.variants }}</span>
                      <OfficeIcon name="chevron-down" :size="10" class="office-ribbon__btn-caret" />
                    </span>
                  </button>
                </template>
              </OfficeDropdownMenu>
              <label
                class="office-ribbon__btn office-ribbon__btn--lg pptx-editor__ribbon-color-btn"
                :title="m.pptx.editor.slideBgColorAria"
              >
                <OfficeIcon name="paint-bucket" :size="18" />
                <span class="office-ribbon__btn-label">{{ labels.background }}</span>
                <input
                  class="pptx-editor__color-native"
                  type="color"
                  :value="activeSlideBgColor"
                  :aria-label="m.pptx.editor.slideBgColorAria"
                  @input="onSlideBgInput"
                />
              </label>
              <button
                type="button"
                class="office-ribbon__btn office-ribbon__btn--lg"
                :class="{ 'office-ribbon__btn--active': editor.snapToGrid.value }"
                :aria-pressed="editor.snapToGrid.value"
                @click="editor.snapToGrid.value = !editor.snapToGrid.value"
              >
                <OfficeIcon
                  name="layout-grid"
                  :size="18"
                  :color="editor.snapToGrid.value ? 'var(--office-app-accent)' : undefined"
                />
                <span class="office-ribbon__btn-label">{{ labels.grid }}</span>
              </button>
              <button
                type="button"
                class="office-ribbon__btn office-ribbon__btn--lg"
                :class="{ 'office-ribbon__btn--active': editor.snapToGuides.value }"
                :aria-pressed="editor.snapToGuides.value"
                @click="editor.snapToGuides.value = !editor.snapToGuides.value"
              >
                <OfficeIcon
                  name="ruler"
                  :size="18"
                  :color="editor.snapToGuides.value ? 'var(--office-app-accent)' : undefined"
                />
                <span class="office-ribbon__btn-label">{{ m.common.chrome.guides }}</span>
              </button>
            </div>
          </template>
        </OfficeRibbon>

        <!-- Main 3-Pane Workspace -->
        <div class="pptx-editor__body">
          <!-- Left Slide Filmstrip (single clean header — zero stacked double header!) -->
          <OfficeNavPane
            :open="navOpen"
            :presentation="navPresentation"
            :title="navPaneTitle"
            :width="184"
            @close="navOpen = false"
          >
            <div
              class="pptx-editor__rail-list"
              :aria-label="m.pptx.editor.slidesAria"
              data-testid="pptx-editor-rail"
            >
              <div
                v-for="(s, idx) in editor.slides.value"
                :key="s.id"
                class="pptx-editor__thumb-item"
                :class="{
                  'pptx-editor__thumb-item--active': idx === editor.activeSlideIndex.value,
                  'pptx-editor__thumb-item--drag-over': dragOverSlideIndex === idx,
                }"
                draggable="true"
                :data-slide-id="s.id"
                :data-slide-index="idx"
                :data-testid="`pptx-editor-thumb-${idx}`"
                @click="selectSlideFromRail(idx)"
                @dragstart="onThumbDragStart(idx, $event)"
                @dragover.prevent="dragOverSlideIndex = idx"
                @dragleave="onThumbDragLeave(idx)"
                @drop.prevent="onThumbDrop(idx)"
                @dragend="onThumbDragEnd"
              >
                <span class="pptx-editor__thumb-index">{{ idx + 1 }}</span>
                <div class="pptx-editor__thumb-frame" :style="thumbFrameStyle(s)">
                  <div
                    v-for="el in s.elements"
                    v-show="!el.hidden"
                    :key="el.id"
                    class="pptx-editor__thumb-el"
                    :style="thumbElementStyle(el)"
                  >
                    <span v-if="el.type === 'textbox' || (el.type === 'shape' && el.paragraphs?.length)" class="pptx-editor__thumb-text">
                      {{ elementPlainText(el).slice(0, 28) }}
                    </span>
                  </div>
                  <div class="pptx-editor__thumb-indicators">
                    <span
                      v-if="slideHasPendingProposal(s.id)"
                      class="pptx-editor__dot pptx-editor__dot--proposal"
                      :title="m.pptx.editor.pendingProposal"
                      :data-testid="`pptx-editor-thumb-proposal-dot-${idx}`"
                    />
                    <span
                      v-if="slideAuditCount(s.id) > 0"
                      class="pptx-editor__dot pptx-editor__dot--audit"
                      :title="formatOfficeMessage(m.pptx.editor.auditIssuesTitle, { count: slideAuditCount(s.id) })"
                      :data-testid="`pptx-editor-thumb-audit-dot-${idx}`"
                    />
                  </div>
                  <div class="pptx-editor__thumb-actions" @click.stop>
                    <button
                      type="button"
                      class="pptx-editor__thumb-btn"
                      :title="m.pptx.editor.duplicateSlide"
                      :aria-label="m.pptx.editor.duplicateSlide"
                      @click="editor.duplicateSlide(s.id)"
                    >
                      <OfficeIcon name="copy" :size="11" />
                    </button>
                    <button
                      type="button"
                      class="pptx-editor__thumb-btn"
                      :title="m.pptx.editor.deleteSlide"
                      :aria-label="m.pptx.editor.deleteSlide"
                      :disabled="editor.slideCount.value <= 1"
                      @click="editor.deleteSlide(s.id)"
                    >
                      <OfficeIcon name="trash-2" :size="11" />
                    </button>
                  </div>
                </div>
              </div>
            </div>

            <template #footer>
              <button
                type="button"
                class="pptx-editor__rail-add-btn"
                :aria-label="m.pptx.editor.addSlide"
                @click="editor.addSlide()"
              >
                <OfficeIcon name="plus" :size="13" />
                <span>{{ labels.newSlide }}</span>
              </button>
            </template>
          </OfficeNavPane>

          <!-- Center Stage + Selection Floating Bar + Collapsible Speaker Notes Drawer -->
          <div class="pptx-editor__center">
            <div class="pptx-editor__stage-outer">
              <div v-if="primarySelected && viewMode === 'normal'" class="pptx-editor__selection-hud">
                <OfficeSelectionOverlay
                  kind="object"
                  :inline="true"
                  :compact="isMobileViewport"
                  :actions="selectionActions"
                  :meta="selectionMeta"
                  accent="var(--office-app-accent)"
                  @action="onSelectionAction"
                />
                <span class="pptx-editor__selection-meta">{{ selectionMeta }}</span>
              </div>

              <!-- Slide Sorter View -->
              <div
                v-if="viewMode === 'sorter'"
                class="pptx-editor__sorter"
                :aria-label="labels.viewSorter"
                data-testid="pptx-editor-sorter"
              >
                <div class="pptx-editor__sorter-grid">
                  <button
                    v-for="(s, idx) in editor.slides.value"
                    :key="s.id"
                    type="button"
                    class="pptx-editor__sorter-card"
                    :class="{ 'pptx-editor__sorter-card--active': idx === editor.activeSlideIndex.value }"
                    @click="editor.setActiveSlide(idx); viewMode = 'normal'"
                  >
                    <div class="pptx-editor__sorter-thumb" :style="thumbFrameStyle(s)">
                      <div
                        v-for="el in s.elements"
                        v-show="!el.hidden"
                        :key="el.id"
                        class="pptx-editor__thumb-el"
                        :style="thumbElementStyle(el)"
                      >
                        <span v-if="el.type === 'textbox' || (el.type === 'shape' && el.paragraphs?.length)" class="pptx-editor__thumb-text">
                          {{ elementPlainText(el).slice(0, 28) }}
                        </span>
                      </div>
                    </div>
                    <span class="pptx-editor__sorter-meta">
                      <span class="pptx-editor__sorter-num">{{ idx + 1 }}</span>
                      <span class="pptx-editor__sorter-count">{{ s.elements.length }}</span>
                    </span>
                  </button>
                  <button
                    type="button"
                    class="pptx-editor__sorter-card pptx-editor__sorter-card--add"
                    :aria-label="m.pptx.editor.addSlide"
                    @click="editor.addSlide()"
                  >
                    <OfficeIcon name="plus" :size="20" />
                    <span>{{ labels.newSlide }}</span>
                  </button>
                </div>
              </div>

              <main v-show="viewMode === 'normal'" ref="stageWrapRef" class="pptx-editor__stage-wrap">
                <PptxEditorStage
                  :editor="editor"
                  :pending-by-element-id="agentSession.pendingByElementId.value"
                  :pending-by-slide-id="agentSession.pendingBySlideId.value"
                  :show-grid="showGrid"
                  @accept-proposal="agentSession.acceptProposal($event)"
                  @reject-proposal="agentSession.rejectProposal($event)"
                  @audit-issue-click="onAuditIssueClick"
                />
              </main>
            </div>

            <div class="pptx-editor__notes-drawer">
              <button
                type="button"
                class="pptx-editor__notes-head"
                :aria-expanded="notesOpen"
                @click="notesOpen = !notesOpen"
              >
                <OfficeIcon name="sticky-note" :size="13" />
                <span>
                  {{ m.common.chrome.notes }} · {{ formatOfficeMessage(m.common.descriptors.slide, { number: editor.activeSlideIndex.value + 1 }) }}
                </span>
                <OfficeIcon
                  :name="notesOpen ? 'chevron-down' : 'chevron-up'"
                  :size="12"
                  class="pptx-editor__notes-chevron"
                />
              </button>
              <div v-if="notesOpen" class="pptx-editor__notes-body">
                <OfficeTextarea
                  :model-value="editor.activeSlide.value?.speakerNotes ?? ''"
                  :rows="2"
                  :placeholder="m.pptx.editor.notesPlaceholder"
                  data-testid="pptx-editor-notes-input"
                  @update:model-value="onNotesInput"
                />
              </div>
            </div>
          </div>

          <!-- Right Inspector Pane: Exact 2-Tab GenOffice Design -->
          <OfficeInspectorPane
            v-if="inspectorOpen"
            :tabs="inspectorTabs"
            :active-tab="inspectorTab"
            :presentation="inspectorPresentation"
            :title="m.pptx.editor.inspectorAria"
            :scope-label="inspectorScopeLabel"
            @update:active-tab="inspectorTab = $event"
            @close="inspectorOpen = false"
          >
            <div class="pptx-editor__inspector-inner" data-testid="pptx-editor-inspector">
              <!-- Tab 1: Layout & Style -->
              <template v-if="inspectorTab === 'layout'">
                <!-- Card 1: Slide Background -->
                <div class="pptx-editor__prop-card">
                  <div class="pptx-editor__prop-title">{{ labels.slideBackground }}</div>
                  <div class="pptx-editor__swatches">
                    <button
                      v-for="hex in SLIDE_BG_SWATCHES"
                      :key="hex"
                      type="button"
                      class="pptx-editor__swatch"
                      :class="{ 'pptx-editor__swatch--active': activeSlideBgColor.toUpperCase() === `#${hex}` }"
                      :style="{ background: `#${hex}` }"
                      :aria-label="`${m.pptx.editor.slideBgColorAria} #${hex}`"
                      @click="setSlideBgHex(hex)"
                    />
                    <label
                      class="pptx-editor__swatch-custom"
                      :title="m.pptx.editor.slideBgColorAria"
                    >
                      <span
                        class="pptx-editor__swatch-custom-dot"
                        :style="{ background: activeSlideBgColor }"
                      />
                      <input
                        class="pptx-editor__color-native"
                        type="color"
                        :value="activeSlideBgColor"
                        :aria-label="m.pptx.editor.slideBgColorAria"
                        @input="onSlideBgInput"
                      />
                    </label>
                  </div>
                </div>

                <!-- Card 2: Text Style (when text-capable object selected) -->
                <div v-if="primarySelected && isTextCapable(primarySelected)" class="pptx-editor__prop-card">
                  <div class="pptx-editor__prop-title">{{ labels.textStyle }}</div>
                  <div class="pptx-editor__text-style-row">
                    <select
                      class="office-ribbon__select pptx-editor__font-select"
                      :value="activeFontFamily"
                      :aria-label="m.pptx.editor.fontFamily"
                      @change="onFontFamilySelect"
                    >
                      <option v-for="opt in fontFamilyOptions" :key="opt.value" :value="opt.value">
                        {{ opt.label }}
                      </option>
                    </select>
                    <input
                      class="office-ribbon__input pptx-editor__size-input"
                      type="number"
                      min="6"
                      max="240"
                      :value="activeFontSize"
                      :aria-label="m.pptx.editor.fontSizePt"
                      @input="onFontSizeInput"
                    />
                  </div>
                  <div class="pptx-editor__format-row">
                    <button
                      type="button"
                      class="pptx-editor__icon-chip"
                      :class="{ 'pptx-editor__icon-chip--active': activeBold }"
                      :aria-label="m.pptx.editor.bold"
                      :title="m.pptx.editor.bold"
                      :aria-pressed="activeBold"
                      @click="toggleTextFlag('bold')"
                    >
                      <OfficeIcon name="bold" :size="14" />
                    </button>
                    <button
                      type="button"
                      class="pptx-editor__icon-chip"
                      :class="{ 'pptx-editor__icon-chip--active': activeItalic }"
                      :aria-label="m.pptx.editor.italic"
                      :title="m.pptx.editor.italic"
                      :aria-pressed="activeItalic"
                      @click="toggleTextFlag('italic')"
                    >
                      <OfficeIcon name="italic" :size="14" />
                    </button>
                    <button
                      type="button"
                      class="pptx-editor__icon-chip"
                      :class="{ 'pptx-editor__icon-chip--active': activeUnderline }"
                      :aria-label="m.pptx.editor.underline"
                      :title="m.pptx.editor.underline"
                      :aria-pressed="activeUnderline"
                      @click="toggleTextFlag('underline')"
                    >
                      <OfficeIcon name="underline" :size="14" />
                    </button>
                    <span class="pptx-editor__chip-sep" aria-hidden="true" />
                    <button
                      type="button"
                      class="pptx-editor__icon-chip"
                      :class="{ 'pptx-editor__icon-chip--active': activeAlign === 'left' }"
                      :aria-label="m.pptx.editor.alignLeft"
                      :title="m.pptx.editor.alignLeft"
                      :aria-pressed="activeAlign === 'left'"
                      @click="applyAlign('left')"
                    >
                      <OfficeIcon name="align-left" :size="14" />
                    </button>
                    <button
                      type="button"
                      class="pptx-editor__icon-chip"
                      :class="{ 'pptx-editor__icon-chip--active': activeAlign === 'center' }"
                      :aria-label="m.pptx.editor.alignCenter"
                      :title="m.pptx.editor.alignCenter"
                      :aria-pressed="activeAlign === 'center'"
                      @click="applyAlign('center')"
                    >
                      <OfficeIcon name="align-center" :size="14" />
                    </button>
                    <button
                      type="button"
                      class="pptx-editor__icon-chip"
                      :class="{ 'pptx-editor__icon-chip--active': activeAlign === 'right' }"
                      :aria-label="m.pptx.editor.alignRight"
                      :title="m.pptx.editor.alignRight"
                      :aria-pressed="activeAlign === 'right'"
                      @click="applyAlign('right')"
                    >
                      <OfficeIcon name="align-right" :size="14" />
                    </button>
                  </div>
                  <div class="pptx-editor__color-chips">
                    <label class="office-ribbon__color-btn pptx-editor__color-label" :title="m.pptx.editor.textColor">
                      <span class="pptx-editor__color-chip-label">A</span>
                      <span class="office-ribbon__color-swatch" :style="{ background: activeTextColor }" />
                      <input
                        class="pptx-editor__color-native"
                        type="color"
                        :value="activeTextColor"
                        :aria-label="m.pptx.editor.textColor"
                        @input="onTextColorInput"
                      />
                    </label>
                    <label class="office-ribbon__color-btn pptx-editor__color-label" :title="m.pptx.editor.fillColor">
                      <span class="office-ribbon__color-swatch" :style="{ background: activeFillColor }" />
                      <span>{{ m.pptx.editor.fillColor }}</span>
                      <input
                        class="pptx-editor__color-native"
                        type="color"
                        :value="activeFillColor"
                        :aria-label="m.pptx.editor.fillColor"
                        @input="onFillColorInput"
                      />
                    </label>
                    <label class="office-ribbon__color-btn pptx-editor__color-label" :title="m.pptx.editor.strokeColor">
                      <span class="office-ribbon__color-swatch pptx-editor__color-swatch--ring" :style="{ borderColor: activeStrokeColor }" />
                      <input
                        class="pptx-editor__color-native"
                        type="color"
                        :value="activeStrokeColor"
                        :aria-label="m.pptx.editor.strokeColor"
                        @input="onStrokeColorInput"
                      />
                    </label>
                  </div>
                </div>

                <!-- Card 3: Align & Distribute (6-icon horizontal row) -->
                <div class="pptx-editor__prop-card">
                  <div class="pptx-editor__prop-title">{{ labels.alignDistribute }}</div>
                  <div class="pptx-editor__align-row">
                    <button
                      type="button"
                      class="pptx-editor__align-btn"
                      :disabled="!primarySelected"
                      :title="m.pptx.editor.alignLeft"
                      :aria-label="m.pptx.editor.alignLeft"
                      @click="alignSelected('left')"
                    >
                      <OfficeIcon name="align-left" :size="15" />
                    </button>
                    <button
                      type="button"
                      class="pptx-editor__align-btn"
                      :disabled="!primarySelected"
                      :title="m.pptx.editor.alignCenter"
                      :aria-label="m.pptx.editor.alignCenter"
                      @click="alignSelected('center')"
                    >
                      <OfficeIcon name="align-center" :size="15" />
                    </button>
                    <button
                      type="button"
                      class="pptx-editor__align-btn"
                      :disabled="!primarySelected"
                      :title="m.pptx.editor.alignRight"
                      :aria-label="m.pptx.editor.alignRight"
                      @click="alignSelected('right')"
                    >
                      <OfficeIcon name="align-right" :size="15" />
                    </button>
                    <button
                      type="button"
                      class="pptx-editor__align-btn"
                      :disabled="!primarySelected"
                      :title="labels.alignTop"
                      :aria-label="labels.alignTop"
                      @click="alignSelected('top')"
                    >
                      <OfficeIcon name="align-start-vertical" :size="15" />
                    </button>
                    <button
                      type="button"
                      class="pptx-editor__align-btn"
                      :disabled="!primarySelected"
                      :title="labels.alignMiddle"
                      :aria-label="labels.alignMiddle"
                      @click="alignSelected('middle')"
                    >
                      <OfficeIcon name="align-center-vertical" :size="15" />
                    </button>
                    <button
                      type="button"
                      class="pptx-editor__align-btn"
                      :disabled="!primarySelected"
                      :title="labels.alignBottom"
                      :aria-label="labels.alignBottom"
                      @click="alignSelected('bottom')"
                    >
                      <OfficeIcon name="align-end-vertical" :size="15" />
                    </button>
                  </div>
                </div>

                <!-- Card 4: Geometry & Rotation -->
                <div class="pptx-editor__prop-card">
                  <div class="pptx-editor__prop-title">{{ labels.geometryRotation }}</div>
                  <template v-if="primarySelected">
                    <div class="pptx-editor__prop-row">
                      <span>{{ labels.widthHeight }}</span>
                      <code class="pptx-editor__prop-code">
                        {{ Math.round(emuToPxValue(primarySelected.box.width)) }} × {{ Math.round(emuToPxValue(primarySelected.box.height)) }} px
                      </code>
                    </div>
                    <div class="pptx-editor__prop-row">
                      <span>{{ labels.rotation }}</span>
                      <code class="pptx-editor__prop-code">{{ Math.round(primarySelected.box.rotation ?? 0) }}°</code>
                    </div>
                    <div class="pptx-editor__grid-2">
                      <label class="pptx-editor__field">
                        <span>X</span>
                        <OfficeInput
                          type="number"
                          size="sm"
                          :model-value="Math.round(emuToPxValue(primarySelected.box.x))"
                          @update:model-value="updateBoxPx('x', $event)"
                        />
                      </label>
                      <label class="pptx-editor__field">
                        <span>Y</span>
                        <OfficeInput
                          type="number"
                          size="sm"
                          :model-value="Math.round(emuToPxValue(primarySelected.box.y))"
                          @update:model-value="updateBoxPx('y', $event)"
                        />
                      </label>
                      <label class="pptx-editor__field">
                        <span>W</span>
                        <OfficeInput
                          type="number"
                          size="sm"
                          :model-value="Math.round(emuToPxValue(primarySelected.box.width))"
                          @update:model-value="updateBoxPx('width', $event)"
                        />
                      </label>
                      <label class="pptx-editor__field">
                        <span>H</span>
                        <OfficeInput
                          type="number"
                          size="sm"
                          :model-value="Math.round(emuToPxValue(primarySelected.box.height))"
                          @update:model-value="updateBoxPx('height', $event)"
                        />
                      </label>
                    </div>
                    <label class="pptx-editor__field">
                      <span>{{ m.pptx.editor.rotateElement }}</span>
                      <OfficeInput
                        type="number"
                        size="sm"
                        :model-value="Math.round(primarySelected.box.rotation ?? 0)"
                        @update:model-value="updateRotation($event)"
                      />
                    </label>
                  </template>
                  <template v-else>
                    <div class="pptx-editor__prop-row">
                      <span>{{ labels.widthHeight }}</span>
                      <code class="pptx-editor__prop-code">
                        {{ Math.round(emuToPxValue(editor.deck.value.widthEmu)) }} × {{ Math.round(emuToPxValue(editor.deck.value.heightEmu)) }} px
                      </code>
                    </div>
                    <div class="pptx-editor__prop-row">
                      <span>{{ labels.rotation }}</span>
                      <code class="pptx-editor__prop-code">0°</code>
                    </div>
                  </template>
                </div>
              </template>

              <!-- Tab 2: Objects & Layers (+ expandable Proposals & Audit sections) -->
              <template v-else>
                <div v-if="layerElements.length === 0" class="pptx-editor__empty-hint">
                  {{ labels.noObjects }}
                </div>
                <div
                  v-for="(item, idx) in layerElements"
                  :key="item.id"
                  class="pptx-editor__layer-card"
                  :class="{ 'pptx-editor__layer-card--active': editor.selectedElementIds.value.includes(item.id) }"
                  @click="editor.selectElements([item.id])"
                >
                  <div class="pptx-editor__layer-head">
                    <span class="pptx-editor__layer-name">{{ item.name }}</span>
                    <span class="pptx-editor__layer-tag">{{ labels.layerBadge(layerElements.length - idx) }}</span>
                  </div>
                  <div class="pptx-editor__layer-meta">
                    <span>{{ layerStatusText(item) }}</span>
                    <div class="pptx-editor__layer-actions" @click.stop>
                      <button
                        type="button"
                        class="pptx-editor__thumb-btn"
                        :title="m.common.chrome.selBringToFront"
                        @click="editor.reorderElementZ(item.id, 'front')"
                      >
                        <OfficeIcon name="arrow-up" :size="11" />
                      </button>
                      <button
                        type="button"
                        class="pptx-editor__thumb-btn"
                        :title="labels.sendBack"
                        @click="editor.reorderElementZ(item.id, 'back')"
                      >
                        <OfficeIcon name="arrow-down" :size="11" />
                      </button>
                      <button
                        type="button"
                        class="pptx-editor__thumb-btn"
                        :title="m.common.chrome.selDelete"
                        @click="editor.deleteElements([item.id])"
                      >
                        <OfficeIcon name="trash-2" :size="11" />
                      </button>
                    </div>
                  </div>
                </div>

                <!-- Folded Audit Section -->
                <div class="pptx-editor__disclosure">
                  <button
                    type="button"
                    class="pptx-editor__disclosure-head"
                    :aria-expanded="auditSectionOpen"
                    data-testid="pptx-editor-audit-trigger"
                    @click="auditSectionOpen = !auditSectionOpen"
                  >
                    <OfficeIcon name="triangle-alert" :size="13" />
                    <span>{{ m.pptx.editor.audit }}</span>
                    <span
                      class="pptx-editor__disclosure-badge"
                      :class="{ 'pptx-editor__disclosure-badge--warn': auditErrorCount > 0 }"
                      data-testid="pptx-editor-audit-count"
                    >{{ editor.auditIssues.value.length }}</span>
                    <OfficeIcon
                      :name="auditSectionOpen ? 'chevron-down' : 'chevron-right'"
                      :size="12"
                      class="pptx-editor__notes-chevron"
                    />
                  </button>
                  <div v-if="auditSectionOpen" class="pptx-editor__disclosure-body">
                    <div class="pptx-editor__popover-head">
                      <span class="pptx-editor__section-label">
                        {{ formatOfficeMessage(m.pptx.editor.auditCount, { count: editor.auditIssues.value.length }) }}
                      </span>
                      <OfficeButton size="xs" variant="outline" @click="editor.runAudit()">{{ m.common.chrome.retry }}</OfficeButton>
                    </div>
                    <div v-if="editor.auditIssues.value.length === 0" class="pptx-editor__empty-hint">
                      {{ m.pptx.viewer.status.ready }}
                    </div>
                    <div
                      v-for="issue in editor.auditIssues.value"
                      :key="issue.id"
                      class="pptx-editor__audit-row"
                    >
                      <div class="pptx-editor__audit-row-text">
                        <button type="button" class="pptx-editor__link-btn" @click="jumpToIssue(issue)">
                          {{ formatOfficeMessage(m.common.descriptors.slide, { number: issue.slideIndex + 1 }) }} · {{ issue.code }}
                        </button>
                        <span>{{ issue.message }}</span>
                      </div>
                      <OfficeButton
                        v-if="issue.suggestedBox"
                        size="xs"
                        variant="outline"
                        @click="editor.applyAuditFix(issue)"
                      >{{ m.pptx.editor.accept }}</OfficeButton>
                    </div>
                  </div>
                </div>

                <!-- Folded Proposals Section -->
                <div class="pptx-editor__disclosure">
                  <button
                    type="button"
                    class="pptx-editor__disclosure-head"
                    :aria-expanded="proposalsSectionOpen"
                    data-testid="pptx-editor-proposals-trigger"
                    @click="proposalsSectionOpen = !proposalsSectionOpen"
                  >
                    <OfficeIcon name="layers" :size="13" />
                    <span>{{ m.pptx.editor.proposals }}</span>
                    <span class="pptx-editor__disclosure-badge">{{ agentSession.pendingProposals.value.length }}</span>
                    <OfficeIcon
                      :name="proposalsSectionOpen ? 'chevron-down' : 'chevron-right'"
                      :size="12"
                      class="pptx-editor__notes-chevron"
                    />
                  </button>
                  <div v-if="proposalsSectionOpen" class="pptx-editor__disclosure-body">
                    <div class="pptx-editor__popover-head">
                      <span class="pptx-editor__section-label">
                        {{ formatOfficeMessage(m.pptx.editor.proposalsCount, { count: agentSession.pendingProposals.value.length }) }}
                      </span>
                      <div v-if="agentSession.pendingProposals.value.length > 0" class="pptx-editor__popover-actions">
                        <OfficeButton size="xs" variant="default" @click="agentSession.acceptAllProposals()">{{ m.pptx.editor.accept }}</OfficeButton>
                        <OfficeButton size="xs" variant="outline" @click="agentSession.rejectAllProposals()">{{ m.pptx.editor.reject }}</OfficeButton>
                      </div>
                    </div>
                    <div v-if="agentSession.pendingProposals.value.length === 0" class="pptx-editor__empty-hint">
                      {{ m.pptx.editor.proposals }} (0)
                    </div>
                    <div
                      v-for="prop in agentSession.pendingProposals.value"
                      :key="prop.id"
                      class="pptx-editor__proposal-card"
                    >
                      <div class="pptx-editor__proposal-row-summary">{{ prop.summary }}</div>
                      <div v-if="prop.beforePreview || prop.afterPreview" class="pptx-editor__proposal-row-diff">
                        {{ prop.beforePreview ?? "—" }} → {{ prop.afterPreview ?? "—" }}
                      </div>
                      <div class="pptx-editor__btn-row">
                        <OfficeButton size="xs" variant="default" @click="agentSession.acceptProposal(prop.id)">{{ m.pptx.editor.accept }}</OfficeButton>
                        <OfficeButton size="xs" variant="outline" @click="agentSession.rejectProposal(prop.id)">{{ m.pptx.editor.reject }}</OfficeButton>
                      </div>
                    </div>
                  </div>
                </div>
              </template>
            </div>
          </OfficeInspectorPane>
        </div>

        <!-- Bottom Status Bar (clean GenOffice v2 layout, no scary audit warning!) -->
        <OfficeStatusBar
          :left-items="statusLeftItems"
          status-badge="Slides Vermilion"
          :status-ok="true"
          :view-modes="statusViewModes"
          :active-view-mode="viewMode"
          :zoom="Math.round(editor.zoom.value * 100)"
          :zoom-label="fitMode ? m.pptx.editor.fitShort : undefined"
          :min-zoom="25"
          :max-zoom="200"
          :zoom-step="5"
          :fit-label="m.pptx.editor.zoomCycleTitle"
          :is-mobile="isMobileViewport"
          :show-nav-toggle="true"
          :show-inspector-toggle="true"
          :nav-label="m.common.chrome.navSlides"
          :inspector-label="m.common.chrome.inspector"
          @update:active-view-mode="onViewModeChange"
          @update:zoom="onStatusZoomUpdate"
          @fit="cycleEditorZoom"
          @toggle-nav="toggleNav"
          @toggle-inspector="toggleInspector"
        />
      </template>
    </section>
  </OfficeThemeProvider>
</template>

<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref, shallowRef, watch } from "vue"
import type {
  OfficeEditApplyMode,
  OfficeExportBytesOptions,
  OfficeSaveLocalOptions,
  OfficeSaveLocalResult,
} from "@arcships/office-interaction"
import { formatOfficeMessage } from "@arcships/office-interaction"
import type {
  PptxDocumentSessionFactory,
  PptxPreviewSessionFactory,
} from "@arcships/pptx-core/browser"
import {
  createChartElement,
  emuToPx,
  getElementPlainText,
  pxToEmu,
  type CreateBlankPptxDeckOptions,
  type EditablePptxDeck,
  type EditablePptxElement,
  type EditablePptxSlide,
  type PptxLayoutIssue,
  type PptxShapePreset,
  type PptxTextAlign,
} from "@arcships/pptx-core/editor"
import {
  OfficeButton,
  OfficeDropdownMenu,
  OfficeIcon,
  OfficeInput,
  OfficeInspectorPane,
  OfficeNavPane,
  OfficeRibbon,
  OfficeSelectionOverlay,
  OfficeStatusBar,
  OfficeTextarea,
  OfficeThemeProvider,
  type OfficeInspectorPresentation,
  type OfficeInspectorTab,
  type OfficeMenuEntry,
  type OfficeNavPresentation,
  type OfficeRibbonItem,
  type OfficeRibbonTab,
  type OfficeSelectionActionItem,
  type OfficeStatusViewMode,
} from "@arcships/vue-ui"
import PptxViewer from "./PptxViewer.vue"
import PptxEditorStage from "./PptxEditorStage.vue"
import {
  usePptxEditor,
  type PptxEditorSource,
  type UsePptxEditorReturn,
} from "./composables/usePptxEditor"
import { usePptxAgentSession, type PptxAgentSession } from "./composables/usePptxAgentSession"
import {
  PPTX_FONT_FAMILIES,
  PPTX_SHAPE_PRESETS,
  pptxFillToCss,
  pptxHexToCss,
} from "./editor-geometry"
import { usePptxMessages } from "./i18n"

export type PptxEditorMode = "edit" | "present"

const SLIDE_BG_SWATCHES = ["FFFFFF", "F8FAFC", "FEF2F2", "1E293B"] as const

const props = withDefaults(defineProps<{
  /** Optional initial `.pptx` binary/File source loaded into the editor. */
  source?: PptxEditorSource | null
  /** Optional pre-built `EditablePptxDeck`. */
  initialDeck?: EditablePptxDeck
  /** Options when creating a blank deck. */
  deckOptions?: CreateBlankPptxDeckOptions
  /** External editor composable (optional; created internally if omitted). */
  editor?: UsePptxEditorReturn
  /** External agent session (optional; created internally if omitted). */
  agentSession?: PptxAgentSession
  /** Default mode (`"edit"` or `"present"`). */
  mode?: PptxEditorMode
  /** Suggested filename for local save/export. */
  fileName?: string
  /** Dark theme flag. */
  isDark?: boolean
  /** CSS height of the editor shell. */
  height?: string
  /** Initial zoom factor. */
  initialZoom?: number
  /** Show slide alignment grid overlay on the canvas. */
  showGrid?: boolean
  /** Default inspector open state. */
  defaultInspectorOpen?: boolean
  /** Default mode for `agentSession.applyAgentTransaction`. */
  agentMode?: OfficeEditApplyMode
  /** Optional `PptxViewer` factories passed through during Present playback. */
  viewerSessionFactory?: PptxPreviewSessionFactory
  viewerDocumentSessionFactory?: PptxDocumentSessionFactory
}>(), {
  source: null,
  initialDeck: undefined,
  deckOptions: undefined,
  editor: undefined,
  agentSession: undefined,
  mode: "edit",
  fileName: undefined,
  isDark: false,
  height: "100%",
  initialZoom: 0.75,
  showGrid: false,
  defaultInspectorOpen: true,
  agentMode: "review",
  viewerSessionFactory: undefined,
  viewerDocumentSessionFactory: undefined,
})

const emit = defineEmits<{
  "update:mode": [mode: PptxEditorMode]
  save: [result: OfficeSaveLocalResult]
  error: [error: Error]
}>()

const editor = props.editor ?? usePptxEditor({
  initialDeck: props.initialDeck,
  deckOptions: props.deckOptions,
  fileName: props.fileName,
  initialZoom: props.initialZoom,
})

const agentSession = props.agentSession ?? usePptxAgentSession(editor, {
  defaultMode: props.agentMode,
})

const m = usePptxMessages()

const labels = computed(() => ({
  ...m.value.pptx.refine,
  layerBadge: (n: number) => formatOfficeMessage(m.value.pptx.refine.layerBadge, { n }),
}))

const editorRootRef = ref<HTMLElement | null>(null)
const containerWidth = ref(0)
const isMobileViewport = computed(() => containerWidth.value > 0 && containerWidth.value <= 640)
const isTabletViewport = computed(() => containerWidth.value > 640 && containerWidth.value <= 960)
const navPresentation = computed<OfficeNavPresentation>(() =>
  isMobileViewport.value || isTabletViewport.value ? "overlay" : "docked",
)
const inspectorPresentation = computed<OfficeInspectorPresentation>(() => {
  if (isMobileViewport.value) return "bottom-sheet"
  if (isTabletViewport.value) return "overlay-right"
  return "docked"
})

const initialMobile = typeof window !== "undefined"
  && typeof window.innerWidth === "number"
  && window.innerWidth > 0
  && window.innerWidth <= 640

const currentMode = ref<PptxEditorMode>(props.mode)
const viewMode = ref<"normal" | "sorter" | "present">("normal")
const isSwitchingMode = ref(false)
const isSaving = ref(false)
const presentSource = shallowRef<Uint8Array | null>(null)
const activeRibbonTab = ref("home")
const ribbonCollapsed = ref(false)
const navOpen = ref(!initialMobile)
const inspectorOpen = ref(initialMobile ? false : props.defaultInspectorOpen)
const inspectorTab = ref("layout")
const auditSectionOpen = ref(false)
const proposalsSectionOpen = ref(false)
const notesOpen = ref(!initialMobile)
const imageInputRef = ref<HTMLInputElement | null>(null)
const dragSlideIndex = ref<number | null>(null)
const dragOverSlideIndex = ref<number | null>(null)

const displayFileName = computed(() => props.fileName?.trim() || editor.fileName.value?.trim() || "presentation.pptx")
const navPaneTitle = computed(() => `${m.value.common.chrome.navSlides} (${editor.slideCount.value})`)

const rootStyle = computed(() => ({
  height: props.height,
}))

const ribbonTabs = computed<OfficeRibbonTab[]>(() => [
  {
    id: "home",
    label: m.value.common.chrome.tabHome,
    groups: [
      { id: "slides", label: m.value.common.chrome.groupSlides, slotName: "group-slides" },
      { id: "draw", label: labels.value.groupDrawAlign, slotName: "group-draw" },
      { id: "media-q", label: labels.value.groupInsertDesign, slotName: "group-media-q" },
      { id: "play-q", label: labels.value.groupPresentation, slotName: "group-play-q" },
    ],
  },
  {
    id: "insert",
    label: m.value.common.chrome.tabInsert,
    groups: [
      {
        id: "media",
        label: labels.value.groupMedia,
        items: [
          { id: "image", label: m.value.common.descriptors.image, icon: "image-plus", size: "lg" },
          { id: "chart", label: labels.value.chart, icon: "chart-bar", size: "lg" },
          { id: "table", label: m.value.common.chrome.groupTable, icon: "table", size: "lg" },
        ],
      },
      { id: "ins-objects", label: labels.value.groupObjects, slotName: "group-ins-objects" },
      {
        id: "ins-slides",
        label: m.value.common.chrome.groupSlides,
        items: [
          {
            id: "duplicate-slide",
            label: m.value.pptx.editor.duplicateSlide,
            icon: "copy",
            size: "lg",
            disabled: !editor.activeSlide.value,
          },
          {
            id: "delete-slide",
            label: m.value.pptx.editor.deleteSlide,
            icon: "trash-2",
            size: "lg",
            variant: "danger",
            disabled: !editor.activeSlide.value || editor.slideCount.value <= 1,
          },
        ],
      },
    ],
  },
  {
    id: "design",
    label: m.value.common.chrome.tabDesign,
    groups: [
      { id: "design-theme", label: labels.value.groupTheme, slotName: "group-design-theme" },
      {
        id: "design-arrange",
        label: m.value.common.chrome.groupArrange,
        items: [
          {
            id: "bring-front",
            label: m.value.common.chrome.selBringToFront,
            icon: "layers",
            size: "lg",
            disabled: !primarySelected.value,
          },
          {
            id: "send-back",
            label: labels.value.sendBack,
            icon: "arrow-down",
            size: "lg",
            disabled: !primarySelected.value,
          },
          {
            id: "align-center",
            label: m.value.common.chrome.selAlign,
            icon: "align-center",
            size: "lg",
            disabled: !primarySelected.value,
          },
          {
            id: "duplicate-el",
            label: m.value.common.chrome.selDuplicate,
            icon: "copy",
            size: "lg",
            disabled: !primarySelected.value,
          },
          {
            id: "delete-el",
            label: m.value.common.chrome.selDelete,
            icon: "trash-2",
            size: "lg",
            variant: "danger",
            disabled: !primarySelected.value,
          },
        ],
      },
    ],
  },
  {
    id: "show",
    label: m.value.common.chrome.tabSlideShow,
    groups: [
      {
        id: "play",
        label: labels.value.groupPresentation,
        items: [
          { id: "play-start", label: labels.value.playFromStart, icon: "play", size: "lg", shortcut: "F5" },
          { id: "present", label: m.value.pptx.editor.present, icon: "presentation", size: "lg" },
          { id: "notes", label: m.value.common.chrome.notes, icon: "sticky-note", size: "lg", active: notesOpen.value },
        ],
      },
    ],
  },
])

const mobileQuickActions = computed<OfficeRibbonItem[]>(() => [
  { id: "add-slide", label: labels.value.newSlide, icon: "plus-square", testId: "pptx-editor-add-slide" },
  { id: "textbox", label: labels.value.textbox, icon: "type", testId: "pptx-editor-insert-textbox" },
  { id: "chart", label: labels.value.chart, icon: "chart-bar", testId: "pptx-editor-insert-chart" },
  { id: "table", label: m.value.common.chrome.groupTable, icon: "table", testId: "pptx-editor-insert-table" },
  { id: "image", label: m.value.common.descriptors.image, icon: "image-plus", testId: "pptx-editor-insert-image" },
  { id: "notes", label: m.value.common.chrome.notes, icon: "sticky-note", active: notesOpen.value },
  { id: "present", label: m.value.pptx.editor.present, icon: "play", variant: "accent", testId: "pptx-editor-mode-toggle" },
])

const newSlideMenuItems = computed<OfficeMenuEntry[]>(() => [
  {
    type: "item",
    id: "new-slide-blank",
    label: labels.value.layoutBlank,
    onSelect: () => { editor.addSlide() },
  },
  {
    type: "item",
    id: "new-slide-title",
    label: labels.value.layoutTitle,
    onSelect: () => {
      editor.addSlide()
      applyLayoutPreset("title")
    },
  },
  {
    type: "item",
    id: "new-slide-two-col",
    label: labels.value.layoutTwoCol,
    onSelect: () => {
      editor.addSlide()
      applyLayoutPreset("two-column")
    },
  },
  { type: "separator" },
  {
    type: "item",
    id: "new-slide-duplicate",
    label: m.value.pptx.editor.duplicateSlide,
    disabled: !editor.activeSlide.value,
    onSelect: () => duplicateActiveSlide(),
  },
  {
    type: "item",
    id: "new-slide-delete",
    label: m.value.pptx.editor.deleteSlide,
    disabled: !editor.activeSlide.value || editor.slideCount.value <= 1,
    onSelect: () => deleteActiveSlide(),
  },
])

const layoutMenuItems = computed<OfficeMenuEntry[]>(() => [
  {
    type: "item",
    id: "layout-title",
    label: labels.value.layoutTitle,
    onSelect: () => applyLayoutPreset("title"),
  },
  {
    type: "item",
    id: "layout-two-column",
    label: labels.value.layoutTwoCol,
    onSelect: () => applyLayoutPreset("two-column"),
  },
])

function toggleNav(): void {
  const next = !navOpen.value
  navOpen.value = next
  if (next && isMobileViewport.value) inspectorOpen.value = false
}

function toggleInspector(): void {
  const next = !inspectorOpen.value
  inspectorOpen.value = next
  if (next && isMobileViewport.value) navOpen.value = false
}

function selectSlideFromRail(idx: number): void {
  editor.setActiveSlide(idx)
  if (viewMode.value === "sorter") viewMode.value = "normal"
  if (isMobileViewport.value || isTabletViewport.value) navOpen.value = false
}

function onRibbonCommand(id: string): void {
  if (id === "undo") editor.undo()
  else if (id === "redo") editor.redo()
  else if (id === "save") void handleSave()
  else if (id === "add-slide") editor.addSlide()
  else if (id === "duplicate-slide") duplicateActiveSlide()
  else if (id === "delete-slide") deleteActiveSlide()
  else if (id === "textbox") editor.addTextbox()
  else if (id === "chart") addDefaultChart()
  else if (id === "table") editor.addTable()
  else if (id === "image") triggerImagePicker()
  else if (id === "bring-front" && primarySelected.value) editor.reorderElementZ(primarySelected.value.id, "front")
  else if (id === "send-back" && primarySelected.value) editor.reorderElementZ(primarySelected.value.id, "back")
  else if (id === "align-center") alignSelected("center")
  else if (id === "duplicate-el") editor.duplicateElements()
  else if (id === "delete-el") editor.deleteElements()
  else if (id === "notes") notesOpen.value = !notesOpen.value
  else if (id === "inspector") toggleInspector()
  else if (id === "play-start") {
    editor.setActiveSlide(0)
    void setMode("present")
  }
  else if (id === "present") void setMode("present")
}

function onViewModeChange(next: string): void {
  if (next === "present") {
    viewMode.value = "present"
    void setMode("present")
  } else if (next === "sorter") {
    viewMode.value = "sorter"
  } else {
    viewMode.value = "normal"
  }
}

const layerElements = computed<readonly EditablePptxElement[]>(() => {
  void editor.revision.value
  return [...(editor.activeSlide.value?.elements ?? [])].reverse()
})

const inspectorTabs = computed<OfficeInspectorTab[]>(() => [
  { id: "layout", label: labels.value.layout, icon: "sliders" },
  {
    id: "objects",
    label: labels.value.groupObjects,
    icon: "layers",
    badge: layerElements.value.length,
  },
])

const inspectorScopeLabel = computed(() => {
  const slideLabel = formatOfficeMessage(m.value.common.descriptors.slide, {
    number: editor.activeSlideIndex.value + 1,
  })
  return primarySelected.value
    ? `${slideLabel} · ${primarySelected.value.name}`
    : slideLabel
})

const statusViewModes = computed<OfficeStatusViewMode[]>(() => [
  { id: "normal", label: labels.value.viewNormal, icon: "presentation" },
  { id: "sorter", label: labels.value.viewSorter, icon: "layout-grid" },
  { id: "present", label: labels.value.viewPresent, icon: "play" },
])

const aspectLabel = computed(() => {
  const ratio = editor.deck.value.widthEmu / Math.max(1, editor.deck.value.heightEmu)
  if (Math.abs(ratio - 16 / 9) < 0.05) return labels.value.widescreenRatio
  if (Math.abs(ratio - 4 / 3) < 0.05) return "4:3"
  return `${Math.round(emuToPxValue(editor.deck.value.widthEmu))}×${Math.round(emuToPxValue(editor.deck.value.heightEmu))}`
})

const statusLeftItems = computed<string[]>(() => [
  `${m.value.pptx.viewer.slideLabel} ${editor.activeSlideIndex.value + 1} / ${editor.slideCount.value}`,
  aspectLabel.value,
  editor.snapToGuides.value ? labels.value.guidesOn : labels.value.guidesOff,
  statusText.value,
])

const selectionActions = computed<OfficeSelectionActionItem[]>(() => [
  { id: "front", label: m.value.common.chrome.selBringToFront, icon: "layers" },
  { id: "align", label: m.value.common.chrome.selAlign, icon: "align-center" },
  { id: "duplicate", label: m.value.common.chrome.selDuplicate, icon: "copy" },
  { id: "delete", label: m.value.common.chrome.selDelete, icon: "trash-2", danger: true },
])

const selectionMeta = computed(() => {
  const el = primarySelected.value
  if (!el) return ""
  const w = Math.round(emuToPxValue(el.box.width))
  const h = Math.round(emuToPxValue(el.box.height))
  const rot = Math.round(el.box.rotation ?? 0)
  return `${w} × ${h} px · ${rot}°`
})

function onSelectionAction(id: string): void {
  const el = primarySelected.value
  if (!el) return
  if (id === "front") editor.reorderElementZ(el.id, "front")
  else if (id === "align") alignSelected("center")
  else if (id === "duplicate") editor.duplicateElements()
  else if (id === "delete") editor.deleteElements()
}

function alignSelected(edge: "left" | "center" | "right" | "top" | "middle" | "bottom"): void {
  const el = primarySelected.value
  if (!el) return
  const slideW = editor.deck.value.widthEmu
  const slideH = editor.deck.value.heightEmu
  const margin = pxToEmu(32)
  if (edge === "left") editor.updateElementGeometry(el.id, { x: margin })
  else if (edge === "center") editor.updateElementGeometry(el.id, { x: Math.max(0, Math.round((slideW - el.box.width) / 2)) })
  else if (edge === "right") editor.updateElementGeometry(el.id, { x: Math.max(0, slideW - el.box.width - margin) })
  else if (edge === "top") editor.updateElementGeometry(el.id, { y: margin })
  else if (edge === "middle") editor.updateElementGeometry(el.id, { y: Math.max(0, Math.round((slideH - el.box.height) / 2)) })
  else if (edge === "bottom") editor.updateElementGeometry(el.id, { y: Math.max(0, slideH - el.box.height - margin) })
}

function isTextCapable(el: EditablePptxElement): boolean {
  return el.type === "textbox" || el.type === "shape"
}

function layerStatusText(el: EditablePptxElement): string {
  if (editor.selectedElementIds.value.includes(el.id)) return labels.value.selectedHint
  if (el.hidden) return labels.value.hiddenHint
  if (el.locked) return labels.value.lockedHint
  return labels.value.visibleHint
}

const fontFamilyOptions: Array<{ value: string; label: string }> = PPTX_FONT_FAMILIES.map((family) => ({
  value: family,
  label: family,
}))

// ── Responsive Real Zoom & Breakpoints ────────────────────────────
const stageWrapRef = ref<HTMLElement | null>(null)
const fitMode = ref(false)
const fitScale = ref(1)
let stageWrapObserver: ResizeObserver | null = null
let rootObserver: ResizeObserver | null = null

function measureEditorFitScale(): void {
  const el = stageWrapRef.value
  if (!el || el.clientWidth <= 0) return
  const slideWidthPx = Math.max(1, emuToPx(editor.deck.value.widthEmu))
  const pad = el.clientWidth <= 640 ? 20 : 64
  const avail = Math.max(200, el.clientWidth - pad)
  fitScale.value = Math.max(0.25, Math.min(1, Math.round((avail / slideWidthPx) * 100) / 100))
  if (fitMode.value) editor.setZoom(fitScale.value)
}

function measureContainerWidth(): void {
  const root = editorRootRef.value
  if (!root || root.clientWidth <= 0) return
  const wasMobile = isMobileViewport.value
  const nextWidth = root.clientWidth
  containerWidth.value = nextWidth
  const nowMobile = nextWidth <= 640
  if (nowMobile && !wasMobile) {
    navOpen.value = false
    inspectorOpen.value = false
    notesOpen.value = false
    fitMode.value = true
    measureEditorFitScale()
    editor.setZoom(fitScale.value)
  }
}

function onStatusZoomUpdate(percent: number): void {
  if (!Number.isFinite(percent)) return
  fitMode.value = false
  editor.setZoom(Math.max(0.25, Math.min(2, percent / 100)))
}

function cycleEditorZoom(): void {
  if (fitMode.value) {
    fitMode.value = false
    editor.setZoom(1)
  } else if (Math.abs(editor.zoom.value - 1) < 0.05) {
    fitMode.value = false
    editor.setZoom(2)
  } else {
    measureEditorFitScale()
    fitMode.value = true
    editor.setZoom(fitScale.value)
  }
}

watch(() => editor.deck.value.widthEmu, () => {
  if (fitMode.value) measureEditorFitScale()
})

onMounted(() => {
  measureContainerWidth()
  const root = editorRootRef.value
  if (root && typeof ResizeObserver !== "undefined") {
    rootObserver = new ResizeObserver(() => measureContainerWidth())
    rootObserver.observe(root)
  }
  const el = stageWrapRef.value
  if (!el) return
  measureEditorFitScale()
  if (el.clientWidth > 0 && el.clientWidth <= 640) {
    fitMode.value = true
    navOpen.value = false
    notesOpen.value = false
    inspectorOpen.value = false
    editor.setZoom(fitScale.value)
  }
  if (typeof ResizeObserver !== "undefined") {
    stageWrapObserver = new ResizeObserver(() => measureEditorFitScale())
    stageWrapObserver.observe(el)
  }
})

onBeforeUnmount(() => {
  stageWrapObserver?.disconnect()
  stageWrapObserver = null
  rootObserver?.disconnect()
  rootObserver = null
})

const shapeMenuItems = computed<OfficeMenuEntry[]>(() => {
  const shapeLabels = m.value.pptx.shapes
  return PPTX_SHAPE_PRESETS.map((item) => ({
    type: "item" as const,
    id: `shape-${item.preset}`,
    label: shapeLabels[item.preset as keyof typeof shapeLabels] ?? item.label,
    onSelect: () => {
      editor.addShape(item.preset as PptxShapePreset)
    },
  }))
})

const primarySelected = computed<EditablePptxElement | undefined>(() => editor.selectedElements.value[0])

const activeFontFamily = computed(() => primarySelected.value?.style.text?.fontFamily ?? "Calibri")
const activeFontSize = computed(() => {
  const el = primarySelected.value
  if (!el) return 18
  const firstRun = (el.type === "textbox" || el.type === "shape") ? el.paragraphs?.[0]?.runs?.[0]?.style : undefined
  return Math.round(firstRun?.fontSize ?? el.style.text?.fontSize ?? 18)
})
const activeBold = computed(() => Boolean(primarySelected.value?.style.text?.bold))
const activeItalic = computed(() => Boolean(primarySelected.value?.style.text?.italic))
const activeUnderline = computed(() => Boolean(primarySelected.value?.style.text?.underline))
const activeAlign = computed<PptxTextAlign>(() => primarySelected.value?.style.textAlign ?? "left")
const activeTextColor = computed(() => pptxHexToCss(primarySelected.value?.style.text?.color, "#1F2937"))
const activeFillColor = computed(() => {
  const fill = primarySelected.value?.style.fill
  return fill?.type === "solid" ? pptxHexToCss(fill.color, "#2563EB") : "#FFFFFF"
})
const activeStrokeColor = computed(() => pptxHexToCss(primarySelected.value?.style.stroke?.color, "#374151"))
const activeSlideBgColor = computed(() => {
  const fill = editor.activeSlide.value?.background?.fill
  return fill?.type === "solid" ? pptxHexToCss(fill.color, "#FFFFFF") : "#FFFFFF"
})

const auditErrorCount = computed(() => editor.auditIssues.value.filter((i) => i.severity === "error").length)

const statusText = computed(() => {
  const pending = agentSession.pendingProposals.value.length
  if (pending > 0) {
    return formatOfficeMessage(m.value.pptx.editor.proposalsCount, { count: pending })
  }
  return editor.isDirty.value ? m.value.pptx.viewer.status.paused : m.value.pptx.viewer.status.ready
})

function emuToPxValue(emu: number): number {
  return emuToPx(emu)
}

function elementPlainText(el: EditablePptxElement): string {
  return getElementPlainText(el)
}

function slideHasPendingProposal(slideId: string): boolean {
  return (agentSession.pendingBySlideId.value.get(slideId)?.length ?? 0) > 0
}

function slideAuditCount(slideId: string): number {
  return editor.auditIssuesBySlideId.value.get(slideId)?.length ?? 0
}

function thumbFrameStyle(s: EditablePptxSlide): Record<string, string> {
  const aspect = editor.deck.value.widthEmu / Math.max(1, editor.deck.value.heightEmu)
  return {
    aspectRatio: String(aspect),
    background: s.background ? pptxFillToCss(s.background.fill) : "var(--office-paper)",
  }
}

function thumbElementStyle(el: EditablePptxElement): Record<string, string> {
  const w = Math.max(1, editor.deck.value.widthEmu)
  const h = Math.max(1, editor.deck.value.heightEmu)
  return {
    left: `${(el.box.x / w) * 100}%`,
    top: `${(el.box.y / h) * 100}%`,
    width: `${Math.max(2, (el.box.width / w) * 100)}%`,
    height: `${Math.max(2, (el.box.height / h) * 100)}%`,
    background: el.type === "shape"
      ? pptxFillToCss(el.style.fill)
      : el.type === "image"
        ? "var(--office-muted)"
        : "transparent",
    border: el.type === "table" || el.type === "chart" ? "1px solid var(--office-border)" : "none",
  }
}

// ── Slide & Formatting Handlers ────────────────────────────────────────────
function addDefaultChart(): void {
  const slide = editor.activeSlide.value
  if (!slide) return
  const chartEl = createChartElement(slide, {
    box: {
      x: pxToEmu(180),
      y: pxToEmu(160),
      width: pxToEmu(460),
      height: pxToEmu(260),
    },
    data: {
      kind: "column",
      title: m.value.pptx.refine.quarterlyMetrics,
      categories: ["Q1", "Q2", "Q3", "Q4"],
      series: [{ name: "2026", values: [24, 38, 31, 46] }],
    },
  })
  const res = editor.applyTransaction(
    [{ type: "add_element", slideId: slide.id, element: chartEl }],
    { author: "user", description: "Add chart" },
  )
  if (res.ok && res.createdIds[0]) {
    editor.selectElements([res.createdIds[0]])
  }
}

function duplicateActiveSlide(): void {
  const slide = editor.activeSlide.value
  if (slide) editor.duplicateSlide(slide.id)
}

function deleteActiveSlide(): void {
  const slide = editor.activeSlide.value
  if (slide && editor.slideCount.value > 1) editor.deleteSlide(slide.id)
}

function applyLayoutPreset(preset: "title" | "two-column"): void {
  const slideW = editor.deck.value.widthEmu
  const slideH = editor.deck.value.heightEmu
  if (preset === "title") {
    editor.addTextbox({
      box: {
        x: Math.round(slideW * 0.08),
        y: Math.round(slideH * 0.34),
        width: Math.round(slideW * 0.84),
        height: Math.round(slideH * 0.16),
      },
      fontSize: 36,
      bold: true,
    })
  } else {
    const colW = Math.round(slideW * 0.41)
    const top = Math.round(slideH * 0.22)
    const h = Math.round(slideH * 0.62)
    editor.addTextbox({
      box: { x: Math.round(slideW * 0.07), y: top, width: colW, height: h },
      fontSize: 18,
    })
    editor.addTextbox({
      box: { x: Math.round(slideW * 0.52), y: top, width: colW, height: h },
      fontSize: 18,
    })
  }
}

function onFontFamilySelect(event: Event): void {
  const value = (event.target as HTMLSelectElement | null)?.value
  if (value) applyFontFamily(value)
}

function onFontSizeInput(event: Event): void {
  const value = (event.target as HTMLInputElement | null)?.value
  if (value !== undefined) applyFontSize(value)
}

function applyFontFamily(value: string): void {
  if (!primarySelected.value) return
  editor.updateElementStyle(primarySelected.value.id, {
    text: { ...primarySelected.value.style.text, fontFamily: value },
  })
}

function applyFontSize(value: string | number): void {
  if (!primarySelected.value) return
  const num = Number(value)
  if (!Number.isFinite(num) || num <= 0) return
  editor.updateElementStyle(primarySelected.value.id, {
    text: { ...primarySelected.value.style.text, fontSize: Math.max(6, Math.min(240, num)) },
  })
}

function toggleTextFlag(flag: "bold" | "italic" | "underline"): void {
  if (!primarySelected.value) return
  const current = Boolean(primarySelected.value.style.text?.[flag])
  editor.updateElementStyle(primarySelected.value.id, {
    text: { ...primarySelected.value.style.text, [flag]: !current },
  })
}

function applyAlign(align: PptxTextAlign): void {
  if (!primarySelected.value) return
  editor.updateElementStyle(primarySelected.value.id, { textAlign: align })
}

function onTextColorInput(event: Event): void {
  if (!primarySelected.value) return
  const hex = (event.target as HTMLInputElement).value.replace(/^#/u, "").toUpperCase()
  editor.updateElementStyle(primarySelected.value.id, {
    text: { ...primarySelected.value.style.text, color: hex },
  })
}

function onFillColorInput(event: Event): void {
  if (!primarySelected.value) return
  const hex = (event.target as HTMLInputElement).value.replace(/^#/u, "").toUpperCase()
  editor.updateElementStyle(primarySelected.value.id, {
    fill: { type: "solid", color: hex },
  })
}

function onStrokeColorInput(event: Event): void {
  if (!primarySelected.value) return
  const hex = (event.target as HTMLInputElement).value.replace(/^#/u, "").toUpperCase()
  editor.updateElementStyle(primarySelected.value.id, {
    stroke: {
      color: hex,
      widthEmu: primarySelected.value.style.stroke?.widthEmu ?? 12_700,
    },
  })
}

function updateBoxPx(key: "x" | "y" | "width" | "height", raw: string | number): void {
  if (!primarySelected.value) return
  const px = Number(raw)
  if (!Number.isFinite(px)) return
  editor.updateElementGeometry(primarySelected.value.id, {
    [key]: pxToEmu(key === "width" || key === "height" ? Math.max(4, px) : px),
  })
}

function updateRotation(raw: string | number): void {
  if (!primarySelected.value) return
  const deg = Number(raw)
  if (!Number.isFinite(deg)) return
  editor.updateElementGeometry(primarySelected.value.id, { rotation: deg })
}

function setSlideBgHex(hex: string): void {
  editor.setSlideBackground({ fill: { type: "solid", color: hex.replace(/^#/u, "").toUpperCase() } })
}

function onSlideBgInput(event: Event): void {
  setSlideBgHex((event.target as HTMLInputElement).value)
}

function onNotesInput(value: string): void {
  editor.setSpeakerNotes(value)
}

function jumpToIssue(issue: PptxLayoutIssue): void {
  editor.setActiveSlideById(issue.slideId)
  if (issue.elementId) editor.selectElements([issue.elementId])
  if (isMobileViewport.value) navOpen.value = false
  inspectorOpen.value = true
  inspectorTab.value = "objects"
  auditSectionOpen.value = true
}

function onAuditIssueClick(issue: PptxLayoutIssue): void {
  jumpToIssue(issue)
}

// ── Image insertion ────────────────────────────────────────────────────────
function triggerImagePicker(): void {
  imageInputRef.value?.click()
}

async function onImageFilePicked(event: Event): Promise<void> {
  const input = event.target as HTMLInputElement
  const file = input.files?.[0]
  input.value = ""
  if (!file) return
  try {
    const buffer = await file.arrayBuffer()
    const bytes = new Uint8Array(buffer)
    editor.addImage({
      name: file.name,
      altText: file.name,
      mimeType: file.type || "image/png",
      bytes,
    })
  } catch (caught) {
    emit("error", caught instanceof Error ? caught : new Error(String(caught)))
  }
}

// ── Thumbnail drag-reorder ─────────────────────────────────────────────────
function onThumbDragStart(index: number, event: DragEvent): void {
  dragSlideIndex.value = index
  if (event.dataTransfer) {
    event.dataTransfer.effectAllowed = "move"
    event.dataTransfer.setData("text/plain", String(index))
  }
}

function onThumbDragLeave(index: number): void {
  if (dragOverSlideIndex.value === index) dragOverSlideIndex.value = null
}

function onThumbDrop(targetIndex: number): void {
  const from = dragSlideIndex.value
  dragSlideIndex.value = null
  dragOverSlideIndex.value = null
  if (from === null || from === targetIndex) return
  editor.reorderSlides(from, targetIndex)
}

function onThumbDragEnd(): void {
  dragSlideIndex.value = null
  dragOverSlideIndex.value = null
}

// ── Mode switch (Edit <-> Present) ─────────────────────────────────────────
async function setMode(nextMode: PptxEditorMode): Promise<void> {
  if (nextMode === currentMode.value) return
  if (nextMode === "present") {
    isSwitchingMode.value = true
    try {
      const bytes = await editor.toBytes({ mode: "preserve" })
      presentSource.value = bytes
      currentMode.value = "present"
      viewMode.value = "present"
      emit("update:mode", "present")
    } catch (caught) {
      emit("error", caught instanceof Error ? caught : new Error(String(caught)))
    } finally {
      isSwitchingMode.value = false
    }
    return
  }
  currentMode.value = "edit"
  viewMode.value = "normal"
  presentSource.value = null
  emit("update:mode", "edit")
}

function onViewerModeUpdate(viewerMode: "browse" | "present"): void {
  if (viewerMode === "browse" && currentMode.value === "present") {
    void setMode("edit")
  }
}

async function handleSave(options?: OfficeSaveLocalOptions): Promise<OfficeSaveLocalResult | undefined> {
  isSaving.value = true
  try {
    const result = await editor.saveToLocal(options)
    emit("save", result)
    return result
  } catch (caught) {
    emit("error", caught instanceof Error ? caught : new Error(String(caught)))
    return undefined
  } finally {
    isSaving.value = false
  }
}

watch(
  () => props.fileName,
  (nextName) => {
    const trimmed = nextName?.trim()
    if (trimmed) editor.fileName.value = trimmed
  },
  { immediate: true },
)

watch(
  () => props.source,
  (nextSource) => {
    if (!nextSource) return
    void editor.loadFromSource(nextSource, { fileName: props.fileName }).catch((caught) => {
      emit("error", caught instanceof Error ? caught : new Error(String(caught)))
    })
  },
  { immediate: true },
)

watch(
  () => props.mode,
  (nextMode) => {
    if (nextMode !== currentMode.value) {
      void setMode(nextMode)
    }
  },
)

onBeforeUnmount(() => {
  presentSource.value = null
})

defineExpose({
  editor,
  agentSession,
  mode: currentMode,
  setMode,
  toBytes: (options?: OfficeExportBytesOptions) => editor.toBytes(options),
  saveToLocal: (options?: OfficeSaveLocalOptions) => handleSave(options),
  runAudit: (slideId?: string) => editor.runAudit(slideId),
  runLayoutScript: (code: string, slideId?: string) => editor.runLayoutScript(code, slideId),
  undo: () => editor.undo(),
  redo: () => editor.redo(),
  getDeck: () => editor.deck.value,
})
</script>
