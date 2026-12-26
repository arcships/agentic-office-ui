<template>
  <OfficeThemeProvider
    class="pptx-editor-theme"
    :theme="isDark || currentMode === 'present' ? 'dark' : 'light'"
  >
  <section
    class="pptx-editor"
    :class="{ 'pptx-editor--present': currentMode === 'present' }"
    :style="rootStyle"
    :data-office-theme="isDark || currentMode === 'present' ? 'dark' : 'light'"
    :data-editor-mode="currentMode"
    :data-dirty="editor.isDirty.value ? 'true' : undefined"
    data-testid="pptx-editor"
  >
    <!-- Presentation Mode: seamless handoff to full-fidelity PptxViewer playback -->
    <div v-if="currentMode === 'present'" class="pptx-editor__present-wrap" data-testid="pptx-editor-present">
      <div class="pptx-editor__present-bar">
        <OfficeButton
          size="sm"
          variant="outline"
          data-testid="pptx-editor-mode-toggle"
          @click="void setMode('edit')"
        >
          <OfficeIcon name="x" />
          <span>{{ m.pptx.editor.exitPresent }}</span>
        </OfficeButton>
      </div>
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

    <!-- Edit Mode -->
    <template v-else>
      <OfficeToolbar class="pptx-editor__toolbar" label="PPTX Editor Toolbar" :wrap="true">
        <template #leading>
          <OfficeToolbarGroup>
            <OfficeButton
              size="sm"
              variant="default"
              :disabled="isSwitchingMode"
              data-testid="pptx-editor-mode-toggle"
              @click="void setMode('present')"
            >
              <OfficeIcon name="play" />
              <span>{{ m.pptx.editor.present }}</span>
            </OfficeButton>
          </OfficeToolbarGroup>

          <OfficeToolbarSeparator />

          <OfficeToolbarGroup>
            <OfficeIconButton
              icon="undo-2"
              label="Undo"
              size="sm"
              :disabled="!editor.canUndo.value"
              data-testid="pptx-editor-undo"
              @click="editor.undo()"
            />
            <OfficeIconButton
              icon="redo-2"
              label="Redo"
              size="sm"
              :disabled="!editor.canRedo.value"
              data-testid="pptx-editor-redo"
              @click="editor.redo()"
            />
          </OfficeToolbarGroup>

          <OfficeToolbarSeparator />

          <OfficeToolbarGroup>
            <OfficeButton
              size="sm"
              variant="outline"
              data-testid="pptx-editor-add-slide"
              @click="editor.addSlide()"
            >
              <OfficeIcon name="plus" />
              <span>{{ m.pptx.editor.slide }}</span>
            </OfficeButton>
            <OfficeButton
              size="sm"
              variant="ghost"
              :title="m.pptx.editor.insertTextbox"
              data-testid="pptx-editor-insert-textbox"
              @click="editor.addTextbox()"
            >
              <OfficeIcon name="file-text" />
              <span>{{ m.pptx.editor.text }}</span>
            </OfficeButton>
            <OfficeDropdownMenu
              :items="shapeMenuItems"
              label="Shape"
              trigger-variant="ghost"
              trigger-size="sm"
              content-test-id="pptx-editor-shape-menu"
            />
            <OfficeIconButton
              icon="table"
              label="Insert Table"
              size="sm"
              data-testid="pptx-editor-insert-table"
              @click="editor.addTable()"
            />
            <OfficeIconButton
              icon="image"
              label="Insert Image"
              size="sm"
              data-testid="pptx-editor-insert-image"
              @click="triggerImagePicker"
            />
            <input
              ref="imageInputRef"
              type="file"
              accept="image/*"
              class="pptx-editor__hidden-input"
              aria-hidden="true"
              tabindex="-1"
              @change="onImageFilePicked"
            />
          </OfficeToolbarGroup>

          <OfficeToolbarSeparator />

          <!-- Formatting cluster (active when an element is selected) -->
          <OfficeToolbarGroup>
            <OfficeSelect
              class="pptx-editor__font-select"
              :model-value="activeFontFamily"
              :options="fontFamilyOptions"
              size="sm"
              :aria-label="m.pptx.editor.fontFamily"
              :disabled="!primarySelected"
              @update:model-value="applyFontFamily"
            />
            <OfficeInput
              class="pptx-editor__size-input"
              type="number"
              size="sm"
              :model-value="activeFontSize"
              :aria-label="m.pptx.editor.fontSizePt"
              :disabled="!primarySelected"
              @update:model-value="applyFontSize"
            />
            <OfficeIconButton
              icon="bold"
              label="Bold"
              size="sm"
              :active="activeBold"
              :disabled="!primarySelected"
              @click="toggleTextFlag('bold')"
            />
            <OfficeIconButton
              icon="italic"
              label="Italic"
              size="sm"
              :active="activeItalic"
              :disabled="!primarySelected"
              @click="toggleTextFlag('italic')"
            />
            <OfficeIconButton
              icon="underline"
              label="Underline"
              size="sm"
              :active="activeUnderline"
              :disabled="!primarySelected"
              @click="toggleTextFlag('underline')"
            />
            <label class="pptx-editor__color-chip" :title="m.pptx.editor.textColor">
              <span class="pptx-editor__color-chip-label">A</span>
              <input
                type="color"
                :value="activeTextColor"
                :disabled="!primarySelected"
                :aria-label="m.pptx.editor.textColor"
                @input="onTextColorInput"
              />
            </label>
            <OfficeIconButton
              icon="align-left"
              label="Align left"
              size="sm"
              :active="activeAlign === 'left'"
              :disabled="!primarySelected"
              @click="applyAlign('left')"
            />
            <OfficeIconButton
              icon="align-center"
              label="Align center"
              size="sm"
              :active="activeAlign === 'center'"
              :disabled="!primarySelected"
              @click="applyAlign('center')"
            />
            <OfficeIconButton
              icon="align-right"
              label="Align right"
              size="sm"
              :active="activeAlign === 'right'"
              :disabled="!primarySelected"
              @click="applyAlign('right')"
            />
            <label class="pptx-editor__color-chip" :title="m.pptx.editor.fillColor">
              <span class="pptx-editor__color-chip-swatch" :style="{ background: activeFillColor }" />
              <input
                type="color"
                :value="activeFillColor"
                :disabled="!primarySelected"
                :aria-label="m.pptx.editor.fillColor"
                @input="onFillColorInput"
              />
            </label>
            <label class="pptx-editor__color-chip" :title="m.pptx.editor.strokeColor">
              <span class="pptx-editor__color-chip-ring" :style="{ borderColor: activeStrokeColor }" />
              <input
                type="color"
                :value="activeStrokeColor"
                :disabled="!primarySelected"
                :aria-label="m.pptx.editor.strokeColor"
                @input="onStrokeColorInput"
              />
            </label>
          </OfficeToolbarGroup>
        </template>

        <template #trailing>
          <!-- Pending Agent Proposals quick popover -->
          <OfficePopover
            v-if="agentSession.pendingProposals.value.length > 0"
            side="bottom"
            align="end"
            content-test-id="pptx-editor-proposals-popover"
          >
            <template #trigger>
              <OfficeButton
                size="sm"
                variant="outline"
                data-testid="pptx-editor-proposals-trigger"
              >
                <OfficeBadge variant="secondary">{{ agentSession.pendingProposals.value.length }}</OfficeBadge>
                <span>Proposals</span>
              </OfficeButton>
            </template>
            <div class="pptx-editor__popover-body">
              <div class="pptx-editor__popover-head">
                <strong>Pending proposals</strong>
                <div class="pptx-editor__popover-actions">
                  <OfficeButton size="xs" variant="default" @click="agentSession.acceptAllProposals()">Accept all</OfficeButton>
                  <OfficeButton size="xs" variant="outline" @click="agentSession.rejectAllProposals()">Reject all</OfficeButton>
                </div>
              </div>
              <div class="pptx-editor__popover-list">
                <div
                  v-for="prop in agentSession.pendingProposals.value"
                  :key="prop.id"
                  class="pptx-editor__proposal-row"
                >
                  <div class="pptx-editor__proposal-row-text">
                    <span class="pptx-editor__proposal-row-summary">{{ prop.summary }}</span>
                    <span v-if="prop.beforePreview || prop.afterPreview" class="pptx-editor__proposal-row-diff">
                      {{ prop.beforePreview ?? "—" }} → {{ prop.afterPreview ?? "—" }}
                    </span>
                  </div>
                  <div class="pptx-editor__proposal-row-btns">
                    <OfficeIconButton icon="check" label="Accept" size="sm" @click="agentSession.acceptProposal(prop.id)" />
                    <OfficeIconButton icon="x" label="Reject" size="sm" @click="agentSession.rejectProposal(prop.id)" />
                  </div>
                </div>
              </div>
            </div>
          </OfficePopover>

          <!-- Layout Audit badge & popover -->
          <OfficePopover
            side="bottom"
            align="end"
            content-test-id="pptx-editor-audit-popover"
          >
            <template #trigger>
              <OfficeButton
                size="sm"
                variant="outline"
                data-testid="pptx-editor-audit-trigger"
              >
                <OfficeIcon name="triangle-alert" />
                <OfficeBadge
                  :variant="auditErrorCount > 0 ? 'destructive' : editor.auditIssues.value.length > 0 ? 'secondary' : 'outline'"
                  data-testid="pptx-editor-audit-count"
                >
                  {{ editor.auditIssues.value.length }}
                </OfficeBadge>
              </OfficeButton>
            </template>
            <div class="pptx-editor__popover-body">
              <div class="pptx-editor__popover-head">
                <strong>Layout audit ({{ editor.auditIssues.value.length }})</strong>
                <OfficeButton size="xs" variant="outline" @click="editor.runAudit()">Re-run</OfficeButton>
              </div>
              <div v-if="editor.auditIssues.value.length === 0" class="pptx-editor__empty-hint">
                No layout issues detected.
              </div>
              <div v-else class="pptx-editor__popover-list">
                <div
                  v-for="issue in editor.auditIssues.value"
                  :key="issue.id"
                  class="pptx-editor__audit-row"
                >
                  <div class="pptx-editor__audit-row-text">
                    <button
                      type="button"
                      class="pptx-editor__link-btn"
                      @click="jumpToIssue(issue)"
                    >
                      Slide {{ issue.slideIndex + 1 }} · {{ issue.code }}
                    </button>
                    <span>{{ issue.message }}</span>
                  </div>
                  <OfficeButton
                    v-if="issue.suggestedBox"
                    size="xs"
                    variant="outline"
                    @click="editor.applyAuditFix(issue)"
                  >Fix</OfficeButton>
                </div>
              </div>
            </div>
          </OfficePopover>

          <OfficeToolbarSeparator />

          <!-- Zoom -->
          <OfficeToolbarGroup>
            <OfficeIconButton
              icon="minus"
              label="Zoom out"
              size="sm"
              @click="editor.setZoom(editor.zoom.value - 0.1)"
            />
            <span class="pptx-editor__zoom-label">{{ Math.round(editor.zoom.value * 100) }}%</span>
            <OfficeIconButton
              icon="plus"
              label="Zoom in"
              size="sm"
              @click="editor.setZoom(editor.zoom.value + 0.1)"
            />
          </OfficeToolbarGroup>

          <OfficeToolbarSeparator />

          <OfficeIconButton
            icon="columns-2"
            label="Toggle inspector"
            size="sm"
            :active="inspectorOpen"
            data-testid="pptx-editor-inspector-toggle"
            @click="inspectorOpen = !inspectorOpen"
          />
          <OfficeButton
            size="sm"
            variant="outline"
            :disabled="isSaving"
            data-testid="pptx-editor-save"
            @click="void handleSave()"
          >
            <OfficeIcon name="save" />
            <span>Save .pptx</span>
          </OfficeButton>
        </template>
      </OfficeToolbar>

      <!-- Main Workspace -->
      <div class="pptx-editor__body">
        <!-- Left Slide Thumbnail Rail -->
        <aside class="pptx-editor__rail" aria-label="Slides" data-testid="pptx-editor-rail">
          <div class="pptx-editor__rail-header">
            <span class="pptx-editor__rail-title">Slides ({{ editor.slideCount.value }})</span>
            <OfficeIconButton
              icon="plus"
              label="Add slide"
              size="sm"
              @click="editor.addSlide()"
            />
          </div>
          <div class="pptx-editor__rail-list">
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
              @click="editor.setActiveSlide(idx)"
              @dragstart="onThumbDragStart(idx, $event)"
              @dragover.prevent="dragOverSlideIndex = idx"
              @dragleave="onThumbDragLeave(idx)"
              @drop.prevent="onThumbDrop(idx)"
              @dragend="onThumbDragEnd"
            >
              <div class="pptx-editor__thumb-index">{{ idx + 1 }}</div>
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
                    title="Pending Agent proposal"
                    :data-testid="`pptx-editor-thumb-proposal-dot-${idx}`"
                  />
                  <span
                    v-if="slideAuditCount(s.id) > 0"
                    class="pptx-editor__dot pptx-editor__dot--audit"
                    :title="`${slideAuditCount(s.id)} layout audit issue(s)`"
                    :data-testid="`pptx-editor-thumb-audit-dot-${idx}`"
                  />
                </div>
              </div>
              <div class="pptx-editor__thumb-actions" @click.stop>
                <button
                  type="button"
                  class="pptx-editor__thumb-btn"
                  title="Duplicate slide"
                  @click="editor.duplicateSlide(s.id)"
                >
                  <OfficeIcon name="copy" />
                </button>
                <button
                  type="button"
                  class="pptx-editor__thumb-btn"
                  title="Delete slide"
                  :disabled="editor.slideCount.value <= 1"
                  @click="editor.deleteSlide(s.id)"
                >
                  <OfficeIcon name="trash-2" />
                </button>
              </div>
            </div>
          </div>
        </aside>

        <!-- Center Stage -->
        <main class="pptx-editor__stage-wrap">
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

        <!-- Right Collapsible Inspector -->
        <aside
          v-if="inspectorOpen"
          class="pptx-editor__inspector"
          aria-label="Inspector"
          data-testid="pptx-editor-inspector"
        >
          <div class="pptx-editor__inspector-tabs" role="tablist" aria-label="Inspector sections">
            <OfficeButton
              v-for="tab in inspectorTabs"
              :key="tab.value"
              size="xs"
              :variant="inspectorTab === tab.value ? 'secondary' : 'ghost'"
              role="tab"
              :aria-selected="inspectorTab === tab.value"
              :data-testid="`pptx-editor-tab-${tab.value}`"
              @click="inspectorTab = tab.value"
            >
              {{ tab.label }}
            </OfficeButton>
          </div>
          <div class="pptx-editor__inspector-content" role="tabpanel">
            <template v-if="inspectorTab === 'properties'">
              <div v-if="primarySelected" class="pptx-editor__panel-stack">
                <div class="pptx-editor__section-label">{{ primarySelected.name }} ({{ primarySelected.type }})</div>
                <div class="pptx-editor__grid-2">
                  <label class="pptx-editor__field">
                    <span>X (px)</span>
                    <OfficeInput
                      type="number"
                      size="sm"
                      :model-value="Math.round(emuToPxValue(primarySelected.box.x))"
                      @update:model-value="updateBoxPx('x', $event)"
                    />
                  </label>
                  <label class="pptx-editor__field">
                    <span>Y (px)</span>
                    <OfficeInput
                      type="number"
                      size="sm"
                      :model-value="Math.round(emuToPxValue(primarySelected.box.y))"
                      @update:model-value="updateBoxPx('y', $event)"
                    />
                  </label>
                  <label class="pptx-editor__field">
                    <span>W (px)</span>
                    <OfficeInput
                      type="number"
                      size="sm"
                      :model-value="Math.round(emuToPxValue(primarySelected.box.width))"
                      @update:model-value="updateBoxPx('width', $event)"
                    />
                  </label>
                  <label class="pptx-editor__field">
                    <span>H (px)</span>
                    <OfficeInput
                      type="number"
                      size="sm"
                      :model-value="Math.round(emuToPxValue(primarySelected.box.height))"
                      @update:model-value="updateBoxPx('height', $event)"
                    />
                  </label>
                </div>
                <label class="pptx-editor__field">
                  <span>Rotation (°)</span>
                  <OfficeInput
                    type="number"
                    size="sm"
                    :model-value="Math.round(primarySelected.box.rotation ?? 0)"
                    @update:model-value="updateRotation($event)"
                  />
                </label>
                <div class="pptx-editor__section-label">Layer</div>
                <div class="pptx-editor__btn-row">
                  <OfficeButton size="xs" variant="outline" @click="editor.reorderElementZ(primarySelected.id, 'front')">Front</OfficeButton>
                  <OfficeButton size="xs" variant="outline" @click="editor.reorderElementZ(primarySelected.id, 'forward')">Forward</OfficeButton>
                  <OfficeButton size="xs" variant="outline" @click="editor.reorderElementZ(primarySelected.id, 'backward')">Back</OfficeButton>
                  <OfficeButton size="xs" variant="outline" @click="editor.reorderElementZ(primarySelected.id, 'back')">Bottom</OfficeButton>
                </div>
                <div class="pptx-editor__btn-row">
                  <OfficeButton size="xs" variant="outline" @click="editor.duplicateElements()">
                    <OfficeIcon name="copy" /> Duplicate
                  </OfficeButton>
                  <OfficeButton size="xs" variant="outline" @click="editor.deleteElements()">
                    <OfficeIcon name="trash-2" /> Delete
                  </OfficeButton>
                </div>
              </div>
              <div v-else-if="editor.activeSlide.value" class="pptx-editor__panel-stack">
                <div class="pptx-editor__section-label">Slide background</div>
                <label class="pptx-editor__field">
                  <span>Color</span>
                  <input
                    type="color"
                    :value="activeSlideBgColor"
                    aria-label="Slide background color"
                    @input="onSlideBgInput"
                  />
                </label>
                <div class="pptx-editor__section-label">Snapping</div>
                <div class="pptx-editor__btn-row">
                  <OfficeToggle
                    :model-value="editor.snapToGrid.value"
                    size="sm"
                    @update:model-value="editor.snapToGrid.value = Boolean($event)"
                  >Grid</OfficeToggle>
                  <OfficeToggle
                    :model-value="editor.snapToGuides.value"
                    size="sm"
                    @update:model-value="editor.snapToGuides.value = Boolean($event)"
                  >Guides</OfficeToggle>
                </div>
              </div>
            </template>

            <template v-else-if="inspectorTab === 'notes'">
              <div class="pptx-editor__panel-stack">
                <div class="pptx-editor__section-label">Speaker notes (Slide {{ editor.activeSlideIndex.value + 1 }})</div>
                <OfficeTextarea
                  :model-value="editor.activeSlide.value?.speakerNotes ?? ''"
                  :rows="8"
                  placeholder="Add presenter notes for this slide…"
                  data-testid="pptx-editor-notes-input"
                  @update:model-value="onNotesInput"
                />
              </div>
            </template>

            <template v-else-if="inspectorTab === 'proposals'">
              <div class="pptx-editor__panel-stack">
                <div class="pptx-editor__popover-head">
                  <span class="pptx-editor__section-label">Proposals ({{ agentSession.pendingProposals.value.length }})</span>
                  <div v-if="agentSession.pendingProposals.value.length > 0" class="pptx-editor__popover-actions">
                    <OfficeButton size="xs" variant="default" @click="agentSession.acceptAllProposals()">Accept all</OfficeButton>
                    <OfficeButton size="xs" variant="outline" @click="agentSession.rejectAllProposals()">Reject all</OfficeButton>
                  </div>
                </div>
                <div v-if="agentSession.pendingProposals.value.length === 0" class="pptx-editor__empty-hint">
                  No pending Agent proposals.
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
                    <OfficeButton size="xs" variant="default" @click="agentSession.acceptProposal(prop.id)">Accept</OfficeButton>
                    <OfficeButton size="xs" variant="outline" @click="agentSession.rejectProposal(prop.id)">Reject</OfficeButton>
                  </div>
                </div>
              </div>
            </template>

            <template v-else-if="inspectorTab === 'audit'">
              <div class="pptx-editor__panel-stack">
                <div class="pptx-editor__popover-head">
                  <span class="pptx-editor__section-label">Issues ({{ editor.auditIssues.value.length }})</span>
                  <OfficeButton size="xs" variant="outline" @click="editor.runAudit()">Re-run</OfficeButton>
                </div>
                <div v-if="editor.auditIssues.value.length === 0" class="pptx-editor__empty-hint">
                  Slide layout looks clean.
                </div>
                <div
                  v-for="issue in editor.auditIssues.value"
                  :key="issue.id"
                  class="pptx-editor__audit-row"
                >
                  <div class="pptx-editor__audit-row-text">
                    <button type="button" class="pptx-editor__link-btn" @click="jumpToIssue(issue)">
                      Slide {{ issue.slideIndex + 1 }} · {{ issue.code }}
                    </button>
                    <span>{{ issue.message }}</span>
                  </div>
                  <OfficeButton
                    v-if="issue.suggestedBox"
                    size="xs"
                    variant="outline"
                    @click="editor.applyAuditFix(issue)"
                  >Fix</OfficeButton>
                </div>
              </div>
            </template>
          </div>
        </aside>
      </div>

      <OfficeStatusBar
        :page="editor.activeSlideIndex.value + 1"
        :total-pages="editor.slideCount.value"
        :file-name="displayFileName"
        :status="statusText"
        :warning="editor.auditIssues.value.length > 0 ? `${editor.auditIssues.value.length} layout issue(s)` : undefined"
      />
    </template>
  </section>
  </OfficeThemeProvider>
</template>

<script setup lang="ts">
import { computed, onBeforeUnmount, ref, shallowRef, watch } from "vue"
import type {
  OfficeEditApplyMode,
  OfficeExportBytesOptions,
  OfficeSaveLocalOptions,
  OfficeSaveLocalResult,
} from "@arcships/office-interaction"
import type {
  PptxDocumentSessionFactory,
  PptxPreviewSessionFactory,
} from "@arcships/pptx-core/browser"
import {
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
  OfficeBadge,
  OfficeButton,
  OfficeDropdownMenu,
  OfficeIcon,
  OfficeIconButton,
  OfficeInput,
  OfficePopover,
  OfficeSelect,
  OfficeStatusBar,
  OfficeTextarea,
  OfficeThemeProvider,
  OfficeToggle,
  OfficeToolbar,
  OfficeToolbarGroup,
  OfficeToolbarSeparator,
  type OfficeMenuEntry,
  type OfficeSelectOption,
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
import { formatOfficeMessage } from "@arcships/office-interaction"

export type PptxEditorMode = "edit" | "present"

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

const currentMode = ref<PptxEditorMode>(props.mode)
const isSwitchingMode = ref(false)
const isSaving = ref(false)
const presentSource = shallowRef<Uint8Array | null>(null)
const inspectorOpen = ref(props.defaultInspectorOpen)
const inspectorTab = ref("properties")
const imageInputRef = ref<HTMLInputElement | null>(null)
const dragSlideIndex = ref<number | null>(null)
const dragOverSlideIndex = ref<number | null>(null)

const displayFileName = computed(() => props.fileName?.trim() || editor.fileName.value?.trim() || "presentation.pptx")

const rootStyle = computed(() => ({
  height: props.height,
}))

const inspectorTabs = computed<Array<{ value: string; label: string }>>(() => [
  { value: "properties", label: m.value.pptx.editor.props },
  { value: "notes", label: m.value.pptx.editor.notes },
  {
    value: "proposals",
    label: agentSession.pendingProposals.value.length > 0
      ? formatOfficeMessage(m.value.pptx.editor.proposalsCount, { count: agentSession.pendingProposals.value.length })
      : m.value.pptx.editor.proposals,
  },
  {
    value: "audit",
    label: editor.auditIssues.value.length > 0
      ? formatOfficeMessage(m.value.pptx.editor.auditCount, { count: editor.auditIssues.value.length })
      : m.value.pptx.editor.audit,
  },
])

const fontFamilyOptions: OfficeSelectOption[] = PPTX_FONT_FAMILIES.map((family) => ({
  value: family,
  label: family,
}))

const m = usePptxMessages()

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
  if (pending > 0) return `${pending} pending proposal(s)`
  return editor.isDirty.value ? "Unsaved changes" : "Saved"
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
    background: s.background ? pptxFillToCss(s.background.fill) : "var(--office-card)",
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

// ── Formatting & Inspector Handlers ────────────────────────────────────────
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

function onSlideBgInput(event: Event): void {
  const hex = (event.target as HTMLInputElement).value.replace(/^#/u, "").toUpperCase()
  editor.setSlideBackground({ fill: { type: "solid", color: hex } })
}

function onNotesInput(value: string): void {
  editor.setSpeakerNotes(value)
}

function jumpToIssue(issue: PptxLayoutIssue): void {
  editor.setActiveSlideById(issue.slideId)
  if (issue.elementId) editor.selectElements([issue.elementId])
  inspectorOpen.value = true
  inspectorTab.value = "audit"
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
      emit("update:mode", "present")
    } catch (caught) {
      emit("error", caught instanceof Error ? caught : new Error(String(caught)))
    } finally {
      isSwitchingMode.value = false
    }
    return
  }
  currentMode.value = "edit"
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
