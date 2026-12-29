import type { DocPageDef } from "../../types"

export const API_REFERENCE_DOCS_EN: DocPageDef[] = [
  // =========================================================================
  // 1. api-components
  // =========================================================================
  {
    slug: "api-components",
    group: "API 参考",
    title: "Vue Component API",
    enTitle: "Vue Component API",
    description:
      "Quick-reference tables for props, events, slots, and exposed methods across all 14 Vue components for DOCX, XLSX, PPTX, PDF, and OFD.",
    accent: "neutral",
    packages: [
      "@arcships/vue-docx",
      "@arcships/vue-xlsx",
      "@arcships/vue-pptx",
      "@arcships/vue-pdf",
      "@arcships/vue-ofd",
    ],
    demoRoute: "/demos",
    sections: [
      {
        id: "overview",
        title: "Component Overview",
        blocks: [
          {
            type: "table",
            headers: ["Format Package", "Viewer", "Editor", "Document Canvas (Surface / Stage)"],
            rows: [
              ["`@arcships/vue-docx`", "`DocxViewer`", "`DocxEditor`", "`DocxDocumentSurface`"],
              ["`@arcships/vue-xlsx`", "`XlsxViewer`", "— (switched via `chromeVariant=\"editor\"`)", "`XlsxSheetSurface`"],
              ["`@arcships/vue-pptx`", "`PptxViewer`", "`PptxEditor`", "`PptxStage`"],
              ["`@arcships/vue-pdf`", "`PdfViewer`", "`PdfEditor`", "`PdfSurface`"],
              ["`@arcships/vue-ofd`", "`OfdViewer`", "`OfdEditor`", "`OfdPageCanvas`"],
            ],
          },
          {
            type: "p",
            text: "The 4 canvas components above (`DocxDocumentSurface` / `XlsxSheetSurface` / `PptxStage` / `PdfSurface`) all implement `OfficeReferenceSurfaceProps` and `OfficeReferenceSurfaceExposed`. See the [Agent & Interaction API](/#/docs/api-agent-interaction) for the full interfaces.",
          },
        ],
      },
      {
        id: "vue-docx",
        title: "@arcships/vue-docx",
        blocks: [
          {
            type: "p",
            text: "`DocxViewer` — Full read-only Word viewer with built-in toolbar, navigation pane, ruler, comments, and tracked changes pane.",
          },
          {
            type: "table",
            headers: ["Category", "Name", "Type / Signature", "Default"],
            rows: [
              ["Prop", "`file`", "`ArrayBuffer`", "`undefined`"],
              ["Prop", "`model`", "`DocModel`", "`undefined`"],
              ["Prop", "`runtime`", "`DocxRuntime`", "Built-in default Worker"],
              ["Prop", "`fileName`", "`string`", "`\"document.docx\"`"],
              ["Prop", "`layoutOptions`", "`LayoutOptions`", "`undefined`"],
              ["Prop", "`emptyState`", "`string`", "`undefined`"],
              ["Prop", "`className` / `minHeight`", "`string` / `string | number`", "`undefined`"],
              ["Prop", "`showToolbar` / `showRuler`", "`boolean`", "`true`"],
              ["Prop", "`showUpload` / `showDownload`", "`boolean`", "`true`"],
              ["Prop", "`toolbarSearch` / `toolbarFileName` / `toolbarViewControls` / `toolbarReviewControls`", "`boolean`", "`false`"],
              ["Prop", "`defaultThumbnailsOpen`", "`boolean`", "`false`"],
              ["Prop", "`defaultZoom`", "`number`", "`100`"],
              ["Prop", "`isDark`", "`boolean`", "`false`"],
              ["Prop", "`defaultShowTrackedChanges` / `defaultShowComments`", "`boolean`", "`true`"],
              ["Prop", "`showTrackedChanges` / `showComments`", "`boolean | null`", "`null`"],
              ["Prop", "`defaultRevisionDisplay` / `revisionDisplay`", "`DocxRevisionDisplay` / `DocxRevisionDisplay | null`", "`\"inline\"` / `null`"],
              ["Prop", "`defaultViewMode` / `viewMode`", "`DocxViewMode` / `DocxViewMode | null`", "`\"continuous\"` / `null`"],
              ["Prop", "`defaultFitMode` / `fitMode`", "`DocxFitMode | \"none\"` / `DocxFitMode | null`", "`\"none\"` / `null`"],
              ["Prop", "`locale` / `messages`", "`OfficeLocale` / `OfficeMessagesOverride`", "`\"en\"` / `undefined`"],
              ["Prop", "`renderCommentCard` / `renderTrackedChangeCard`", "`(props) => unknown`", "`undefined`"],
              ["Event", "`load-start` / `load-success` / `load-error`", "`[]` / `[result: DocxImportResult]` / `[error: Error]`", "—"],
              ["Event", "`file-selected`", "`[file: File]`", "—"],
              ["Event", "`update:isDark` / `update:showTrackedChanges` / `update:showComments`", "`[boolean]`", "—"],
              ["Event", "`update:revisionDisplay` / `update:viewMode` / `update:fitMode`", "`[DocxRevisionDisplay]` / `[DocxViewMode]` / `[DocxFitMode | \"none\"]`", "—"],
              ["Event", "`searchStateChange`", "`[state: DocxSearchState]`", "—"],
              ["Event", "`requestPageReveal` / `bookmarkMissing`", "`[pageIndex: number]` / `[name: string]`", "—"],
              ["Expose", "`revealBookmark(name)`", "`(name: string) => Promise<DocxBookmarkRevealResult>`", "—"],
            ],
          },
          {
            type: "p",
            text: "`DocxEditor` — Full Word editor supporting an external `DocxEditorController` and `v-model:editable`.",
          },
          {
            type: "table",
            headers: ["Category", "Name", "Type / Signature", "Default"],
            rows: [
              ["Prop", "`editor`", "`DocxEditorController`", "Created internally"],
              ["Prop", "`file` / `model` / `runtime`", "`ArrayBuffer` / `DocModel` / `DocxRuntime`", "`undefined`"],
              ["Prop", "`editable` / `canToggleReadOnly`", "`boolean`", "`true` / `undefined`"],
              ["Prop", "`inputSurface`", "`DocxInputSurface` (`\"contenteditable\" | \"cursor-agent\"`)", "`\"contenteditable\"`"],
              ["Prop", "`showToolbar` / `showRuler` / `showThumbnails`", "`boolean`", "`true` / `true` / `false`"],
              ["Prop", "`revisionDisplay`", "`DocxRevisionDisplay`", "Follows controller"],
              ["Prop", "`isDark` / `minHeight` / `className`", "`boolean` / `string | number` / `string`", "`false` / `undefined`"],
              ["Prop", "`commentAuthor` / `commentInitials`", "`string`", "`undefined`"],
              ["Prop", "`showLinkCard` / `showFormFieldDialog` / `showNodeReorder`", "`boolean`", "`true`"],
              ["Prop", "`showStylePreview` / `showFind` / `showPageSetup` / `showCommentTools` / `showListDepth` / `showColumnControls`", "`boolean`", "`false`"],
              ["Prop", "`locale` / `messages`", "`OfficeLocale` / `OfficeMessagesOverride`", "`\"en\"` / `undefined`"],
              ["Prop", "`renderCommentCard` / `renderTrackedChangeCard` / `renderContextMenu` / `renderTableContextMenu`", "`(props) => unknown`", "`undefined`"],
              ["Event", "`load-error`", "`[error: Error]`", "—"],
              ["Event", "`update:isDark` / `update:editable`", "`[boolean]`", "—"],
              ["Event", "`link-open` / `requestPageReveal` / `bookmarkMissing`", "`[href: string]` / `[pageIndex: number]` / `[name: string]`", "—"],
              ["Expose", "`revealBookmark(name)`", "`(name: string) => Promise<DocxBookmarkRevealResult>`", "—"],
              ["Expose", "`openFind()` / `closeFind()` / `toggleFind()`", "`() => void`", "—"],
            ],
          },
          {
            type: "p",
            text: "`DocxDocumentSurface` — Embeddable paginated document canvas that supports selecting content to create references.",
          },
          {
            type: "table",
            headers: ["Category", "Name", "Type / Signature", "Default"],
            rows: [
              ["Prop", "`model` (required)", "`DocModel`", "—"],
              ["Prop", "`controller`", "`DocxEditorController`", "`undefined`"],
              ["Prop", "`editable` / `surfacePaddingBlockPx` / `layoutOptions` / `theme`", "`boolean` / `number` / `LayoutOptions` / `DocxDocumentTheme`", "`false` / `undefined`"],
              ["Prop", "`zoom` / `zoomScale` / `enableGestureZoom`", "`number` / `number` / `boolean`", "`undefined` / `100` / `true`"],
              ["Prop", "`fitWidth` / `fitMode` / `viewMode` / `spreadAutoFit`", "`boolean` / `\"width\" | \"page\" | null` / `DocxViewMode` / `boolean`", "`undefined` / `null` / `\"continuous\"` / `true`"],
              ["Prop", "`showTrackedChanges` / `revisionDisplay` / `showComments`", "`boolean | null` / `DocxRevisionDisplay | null` / `boolean | null`", "`null`"],
              ["Prop", "`inputSurface`", "`DocxInputSurface`", "`\"contenteditable\"`"],
              ["Prop", "`documentId` / `selectionMode` / `emitReferenceCandidates`", "`string` / `OfficeSelectionMode` / `boolean`", "`undefined` / `\"content\"` / `false`"],
              ["Prop", "`locale` / `messages`", "`OfficeLocale` / `OfficeMessagesOverride`", "`\"en\"` / `undefined`"],
              ["Prop", "`renderCommentCard` / `renderTrackedChangeCard`", "`(props) => unknown`", "`undefined`"],
              ["Event", "`pageCountChange` / `visiblePageRange`", "`[count: number]` / `[{ startPageIndex, endPageIndex }]`", "—"],
              ["Event", "`contextMenu` / `selectionChange` / `objectClick`", "Context menu / selection / `{ kind: \"image\" | \"table\", nodeIndex? }`", "—"],
              ["Event", "`searchStateChange` / `update:zoom`", "`[DocxSearchState]` / `[zoom: number]`", "—"],
              ["Event", "`documentRevisionChange` / `referenceCandidateChange` / `referenceConfirm` / `regionDraftChange` / `selectionCancel` / `referenceResolve` / `referenceError`", "Object reference events", "—"],
              ["Event", "`requestPageReveal` / `bookmarkMissing`", "`[pageIndex: number]` / `[name: string]`", "—"],
              ["Expose", "`scrollToPage(pageIndex)` / `scrollToNode(nodeIndex, opts?)` / `revealBookmark(name)`", "Page and bookmark scroll navigation", "—"],
              ["Expose", "`search(query, opts?)` / `refreshSearch()` / `activateSearchMatch(i)` / `searchNext()` / `searchPrevious()` / `clearSearch()` / `getSearchState()` / `searchState`", "Full-text search controls", "—"],
              ["Expose", "`scrollContainer` / `getDocumentRevision()` / `getCaptureSurface(req)`", "Scroll container, revision number, and region capture", "—"],
              ["Expose", "`getDocumentBlocks(...)` / `confirmBlockReference(...)` / `confirmWordReference(...)`", "Confirm references by block or word", "—"],
              ["Expose", "`describeReference` / `resolveReference` / `scrollToReference` / `captureReferencePreview`", "Standard `OfficeReferenceSurfaceExposed` methods", "—"],
            ],
          },
        ],
      },
      {
        id: "vue-xlsx",
        title: "@arcships/vue-xlsx",
        blocks: [
          {
            type: "p",
            text: "`XlsxViewer` — Spreadsheet viewer and editor; switch the chrome with `chromeVariant=\"editor\"`, `showRibbon`, and `showFormulaBar`.",
          },
          {
            type: "table",
            headers: ["Category", "Name", "Type / Signature", "Default"],
            rows: [
              ["Prop", "`controller` (required)", "`XlsxViewerController`", "—"],
              ["Prop", "`chromeVariant`", "`\"viewer\" | \"editor\"`", "`\"viewer\"`"],
              ["Prop", "`renderMode`", "`XlsxGridRenderMode` (`\"canvas\" | \"dom\"`)", "`\"canvas\"`"],
              ["Prop", "`getCellStyle`", "`(cell, ctx?) => Partial<CSSProperties> | undefined`", "`null`"],
              ["Prop", "`height` / `minHeight` / `rounded` / `isDark` / `readOnly`", "`string` / `string | number` / `boolean`", "`undefined` / `false`"],
              ["Prop", "`selectionColor` / `selectionFillColor`", "`string`", "`undefined`"],
              ["Prop", "`showDefaultToolbar` / `showRibbon` / `showFormulaBar` / `showImages` / `showUpload`", "`boolean`", "Varies by variant"],
              ["Prop", "`showSheetTabs` / `showSheetActions` / `enableSheetManagement` / `showScrollbar` / `showSingleSheetTabs` / `showStatusBar`", "`boolean`", "Varies by configuration"],
              ["Prop", "`activeTabIndex`", "`number`", "Controlled by controller"],
              ["Prop", "`agentSession` / `proposals`", "`XlsxAgentSession | null` / `readonly OfficeEditProposal[]`", "`null` / `undefined`"],
              ["Prop", "`locale` / `documentLocale` / `messages`", "`OfficeLocale` / `string` / `OfficeMessagesOverride`", "`\"en\"` / `undefined`"],
              ["Slot", "`calculation-status`", "`{ status: controller.calculationStatus }`", "—"],
              ["Slot", "`loading` / `empty`", "Unscoped slots", "—"],
              ["Slot", "`error`", "`{ error: localizedError }`", "—"],
              ["Slot", "`deferredLoad`", "`{ fileName, bytes, sizeLabel, resume, cancel }`", "—"],
              ["Slot", "`table-header-menu`", "Passes `headerMenuProps` through unchanged", "—"],
              ["Event", "`cellDoubleClick` / `upload` / `toggleTheme` / `pivot`", "`[cell]` / `[]` / `[]` / `[\"insert\" | \"fields\"]`", "—"],
              ["Event", "`fileDrop` / `tabChange` / `update:activeTabIndex` / `update:readOnly`", "`[File]` / `[XlsxWorkbookTab]` / `[number]` / `[boolean]`", "—"],
              ["Event", "`searchStateChange` / `load-deferred` / `deferred-resumed` / `deferred-cancel`", "`[XlsxSearchState]` / `[{ fileName, bytes }]`", "—"],
              ["Event", "`proposalAccept` / `proposalReject`", "`[proposalId: string]`", "—"],
              ["Expose", "`search` / `activateSearchMatch` / `searchNext` / `searchPrevious` / `clearSearch` / `getSearchState` / `scrollToCell(cell)`", "Search and cell scroll navigation", "—"],
            ],
          },
          {
            type: "p",
            text: "`XlsxSheetSurface` — Embeddable spreadsheet canvas supporting cell and object reference selection.",
          },
          {
            type: "table",
            headers: ["Category", "Name", "Type / Signature", "Default"],
            rows: [
              ["Prop", "`controller` (required)", "`XlsxViewerController`", "—"],
              ["Prop", "`getCellStyle` / `isDark` / `readOnly` / `showImages`", "Same as `XlsxViewer`", "`null` / `false` / `false` / `true`"],
              ["Prop", "`renderMode`", "`\"canvas\" | \"dom\"`", "`\"canvas\"`"],
              ["Prop", "`selectionColor` / `selectionFillColor`", "`string`", "`undefined`"],
              ["Prop", "`zoom` / `enableGestureZoom`", "`number` / `boolean`", "`undefined` / `true`"],
              ["Prop", "`documentId` / `selectionMode` / `emitReferenceCandidates`", "`string` / `OfficeSelectionMode` / `boolean`", "`undefined` / `\"content\"` / `false`"],
              ["Prop", "`agentSession` / `proposals`", "`XlsxAgentSession | null` / `readonly OfficeEditProposal[]`", "`null` / `undefined`"],
              ["Prop", "`locale` / `documentLocale` / `messages`", "`OfficeLocale` / `string` / `OfficeMessagesOverride`", "`\"en\"` / `undefined`"],
              ["Slot", "`table-header-menu`", "Passes `headerMenuProps` through unchanged", "—"],
              ["Event", "`cellDoubleClick` / `contextMenu` / `selectionChange` / `objectClick`", "Cell and drawing object events", "—"],
              ["Event", "`update:zoom` / `searchStateChange` / `proposalAccept` / `proposalReject`", "Zoom, search, and proposal review", "—"],
              ["Event", "`documentRevisionChange` / `referenceCandidateChange` / `referenceConfirm` / `regionDraftChange` / `selectionCancel` / `referenceResolve` / `referenceError`", "Object reference events", "—"],
              ["Expose", "`scrollToCell` / `search` / `activateSearchMatch` / `searchNext` / `searchPrevious` / `clearSearch` / `getSearchState` / `scrollContainer`", "Scroll and search controls", "—"],
              ["Expose", "`getDocumentRevision` / `hitTest` / `describeReference` / `resolveReference` / `scrollToReference` / `captureReferencePreview` / `getCaptureSurface`", "`OfficeReferenceSurfaceExposed` and capture methods", "—"],
            ],
          },
        ],
      },
      {
        id: "vue-pptx",
        title: "@arcships/vue-pptx",
        blocks: [
          {
            type: "p",
            text: "`PptxViewer` — Slide viewer and animation player.",
          },
          {
            type: "table",
            headers: ["Category", "Name", "Type / Signature", "Default"],
            rows: [
              ["Prop", "`source`", "`PptxPreviewSource | null`", "`null`"],
              ["Prop", "`mode` / `viewMode`", "`\"browse\" | \"present\"` / `\"single\" | \"sorter\"`", "Controlled by toolbar"],
              ["Prop", "`height` / `minHeight` / `initialSlide` / `isDark` / `loading` / `fileName`", "Layout and initial state", "`undefined`"],
              ["Prop", "`limits` / `approximation` / `openTimeoutMs`", "`PptxPreviewLimits` / `PptxApproximationPolicy` / `number`", "`undefined`"],
              ["Prop", "`documentSessionFactory` / `sessionFactory`", "Custom parser and preview session factories", "Default browser factory"],
              ["Prop", "`externalMedia` / `externalMediaUrlPolicy`", "`\"disabled\" | \"allowed\"` / `PptxExternalMediaUrlPolicy`", "`\"disabled\"`"],
              ["Prop", "`autoplay` / `showCapabilityStatus` / `showHiddenSlides` / `showNotes` / `showPlaybackControls`", "`boolean`", "Varies by configuration"],
              ["Prop", "`showToolbar` / `showSidebar` / `defaultSidebarOpen` / `showSearch` / `showDownload` / `showUpload` / `showViewMode` / `showWarnings` / `showNotesToggle` / `showPresentToggle` / `showFullscreenControl` / `showContextMenu` / `showFocusTooltip`", "`boolean`", "Varies by configuration"],
              ["Prop", "`linkHandling` / `thumbnailWidth`", "`\"built-in\" | \"host\"` / `number`", "`\"built-in\"`"],
              ["Slot", "`loading` / `waiting` / `empty`", "State slots", "—"],
              ["Slot", "`error` / `cancelled`", "`{ error }`", "—"],
              ["Slot", "`slide-error` / `warnings`", "`{ error, index }` / `{ warnings }`", "—"],
              ["Event", "`loadStart` / `loadSuccess` / `loadError` / `download` / `upload` / `fileDrop`", "Loading and file events", "—"],
              ["Event", "`slideChange` / `stepChange` / `playbackReady` / `playbackStateChange` / `playbackWarning` / `playbackError`", "Playback and step events", "—"],
              ["Event", "`capability` / `mediaRequest` / `action` / `searchStateChange` / `slideError` / `documentError` / `contextMenu`", "Capability, media, and action events", "—"],
              ["Event", "`update:viewMode` / `update:mode` / `update:showNotes`", "Controlled view sync", "—"],
              ["Expose", "`getController()` / `next()` / `previous()` / `play()` / `pause()` / `resume()` / `reset()` / `goToSlide(i)`", "Playback control methods", "—"],
              ["Expose", "`search` / `activateSearchMatch` / `searchNext` / `searchPrevious` / `clearSearch` / `getSearchState` / `refresh` / `enterFullscreen` / `exitFullscreen`", "Search, refresh, and fullscreen", "—"],
            ],
          },
          {
            type: "p",
            text: "`PptxEditor` — Integrated slide editor with built-in presentation playback (`present` mode).",
          },
          {
            type: "table",
            headers: ["Category", "Name", "Type / Signature", "Default"],
            rows: [
              ["Prop", "`source` / `initialDeck` / `deckOptions`", "`PptxEditorSource | null` / `EditablePptxDeck` / `CreateBlankPptxDeckOptions`", "`null` / `undefined`"],
              ["Prop", "`editor` / `agentSession`", "`UsePptxEditorReturn` / `PptxAgentSession`", "Created internally"],
              ["Prop", "`mode` / `fileName` / `isDark` / `height`", "`PptxEditorMode` (`\"edit\" | \"present\"`) / `string` / `boolean` / `string`", "`\"edit\"` / `undefined` / `false` / `\"100%\"`"],
              ["Prop", "`initialZoom` / `showGrid` / `defaultInspectorOpen` / `agentMode`", "`number` / `boolean` / `boolean` / `OfficeEditApplyMode`", "`0.75` / `false` / `true` / `\"review\"`"],
              ["Prop", "`viewerSessionFactory` / `viewerDocumentSessionFactory`", "Forwarded to `PptxViewer` in present mode", "`undefined`"],
              ["Event", "`update:mode` / `save` / `error`", "`[PptxEditorMode]` / `[OfficeSaveLocalResult]` / `[Error]`", "—"],
              ["Expose", "`editor` / `agentSession` / `mode` / `setMode(mode)`", "Controller and mode switching", "—"],
              ["Expose", "`toBytes(opts?)` / `saveToLocal(opts?)` / `runAudit(slideId?)` / `runLayoutScript(code, slideId?)`", "Export, layout audit, and script execution", "—"],
              ["Expose", "`undo()` / `redo()` / `getDeck()`", "History stack and deck reader", "—"],
            ],
          },
          {
            type: "p",
            text: "`PptxStage` — Slide rendering canvas supporting object reference selection.",
          },
          {
            type: "table",
            headers: ["Category", "Name", "Type / Signature", "Default"],
            rows: [
              ["Prop", "`zoom` / `enableGestureZoom` / `scrollContainer`", "`number` / `boolean` / `HTMLElement | null`", "`undefined` / `true` / `null`"],
              ["Prop", "`documentId` / `selectionMode` / `emitReferenceCandidates`", "`string` / `OfficeSelectionMode` / `boolean`", "`undefined` / `\"content\"` / `false`"],
              ["Prop", "`locale` / `messages`", "`OfficeLocale` / `OfficeMessagesOverride`", "`undefined`"],
              ["Event", "`contextMenu` / `selectionChange` / `objectClick` / `linkActivate` / `update:zoom`", "Canvas interaction and zoom events", "—"],
              ["Event", "`documentRevisionChange` / `referenceCandidateChange` / `referenceConfirm` / `regionDraftChange` / `selectionCancel` / `referenceResolve` / `referenceError`", "Object reference events", "—"],
              ["Expose", "`element` / `scrollContainer` / `getDocumentRevision` / `getCaptureSurface`", "DOM node, revision number, and region capture", "—"],
              ["Expose", "`hitTest` / `describeReference` / `resolveReference` / `scrollToReference` / `captureReferencePreview`", "Standard `OfficeReferenceSurfaceExposed` methods", "—"],
            ],
          },
        ],
      },
      {
        id: "vue-pdf",
        title: "@arcships/vue-pdf",
        blocks: [
          {
            type: "p",
            text: "`PdfViewer` — Full PDF viewer powered by the PDFium Worker.",
          },
          {
            type: "table",
            headers: ["Category", "Name", "Type / Signature", "Default"],
            rows: [
              ["Prop", "`src` / `source` / `urlPolicy`", "`string` / `PdfSource` / `PdfUrlPolicy`", "`undefined`"],
              ["Prop", "`runtime` / `pdfiumWasmUrl` / `maxFileSize`", "`PdfRenderRuntime` / `string` / `number`", "Built-in Worker / `50 MiB`"],
              ["Prop", "`password` / `onPassword` / `fileName`", "`string` / `PdfPasswordHandler` / `string`", "`undefined`"],
              ["Prop", "`defaultZoom` / `minZoom` / `maxZoom`", "`PdfZoomLevel` / `number` / `number`", "`1` / `0.5` / `2`"],
              ["Prop", "`pageLayout` / `defaultPageLayout`", "`PdfPageLayout | null` / `PdfPageLayout`", "`null` / `\"single\"`"],
              ["Prop", "`showToolbar` / `showDownload` / `showRotateControls` / `showPrint` / `showStatusBar`", "`boolean`", "`true` (`showStatusBar` defaults to `false`)"],
              ["Prop", "`className` / `minHeight` / `isDark` / `locale` / `messages`", "Theme and localization", "`\"\"` / `undefined` / `false` / `\"en\"`"],
              ["Slot", "`page-overlay`", "`{ page, pageIndex, pageNumber, zoom, rotation }`", "—"],
              ["Event", "`document-load-success` / `document-load-error` / `page-count-change` / `active-page-change`", "Document and page index events", "—"],
              ["Event", "`zoom-change` / `rotation-change` / `update:pageLayout` / `diagnostic` / `selectionChange` / `fileDrop`", "View, diagnostic, and drag-and-drop events", "—"],
              ["Expose", "`thumbnailUrls` / `setActivePage` / `getActivePage` / `getPageCount`", "Thumbnails and page navigation", "—"],
              ["Expose", "`getZoom` / `setZoom` / `setFitMode` / `zoomBy` / `getRotation` / `rotateBy`", "Zoom and rotation", "—"],
              ["Expose", "`clearSelection` / `getSelectionState` / `search(query)` / `download` / `print`", "Selection, search, download, and print", "—"],
              ["Expose", "`getRuntime` / `getRenderDocument` / `getPageAnnotations` / `refreshPage` / `getSourceFormat` / `getDefaultExportFormat` / `isConvertedFromLegacy`", "Runtime and source-format queries", "—"],
            ],
          },
          {
            type: "p",
            text: "`PdfEditor` — PDF editor supporting annotations, form filling, signatures, and permanent redaction.",
          },
          {
            type: "table",
            headers: ["Category", "Name", "Type / Signature", "Default"],
            rows: [
              ["Prop", "`src` / `urlPolicy` / `fileName` / `className`", "Source and styling", "`undefined` / `\"\"`"],
              ["Prop", "`defaultZoom` / `defaultMode` / `annotationAuthor`", "`PdfZoomLevel` / `PdfEditorMode` / `string`", "`\"fit-width\"` / `\"view\"` / `\"Guest\"`"],
              ["Prop", "`features`", "`PdfEditorFeatureFlags`", "All features enabled"],
              ["Prop", "`showToolbar` / `showUpload` / `showDownload` / `isDark` / `locale`", "Toolbar and theme", "`true` / `true` / `true` / `false` / `\"en\"`"],
              ["Event", "`document-load-success` / `document-load-error` / `active-page-change` / `mode-change` / `save`", "`save`: `[buffer: ArrayBuffer, fileName: string]`", "—"],
              ["Expose", "`agentSession` / `applyAgentTransaction` / `acceptProposal` / `rejectProposal` / `acceptAllProposals` / `rejectAllProposals`", "Agent batch edits and proposal review", "—"],
              ["Expose", "`undo` / `redo` / `toBytes` / `saveToLocal` / `getState`", "History stack and local export", "—"],
              ["Expose", "`createAnnotation` / `removeAnnotation` / `setFormFieldValue` / `applyRedactions` / `flattenPage`", "Annotations, forms, redaction, and page flattening", "—"],
              ["Expose", "`getAnnotations` / `getFormFields` / `refreshPage` / `getSourceFormat` / `getDefaultExportFormat` / `isConvertedFromLegacy`", "Page object queries and refresh", "—"],
            ],
          },
          {
            type: "p",
            text: "`PdfSurface` — Embeddable vertically scrolling PDF canvas supporting content reference selection.",
          },
          {
            type: "table",
            headers: ["Category", "Name", "Type / Signature", "Default"],
            rows: [
              ["Prop", "`src` / `source` / `urlPolicy` / `runtime` / `pdfiumWasmUrl` / `maxFileSize` / `password` / `onPassword`", "Same as `PdfViewer`", "—"],
              ["Prop", "`zoom` / `defaultZoom` / `enableGestureZoom` / `fitWidth` / `pageLayout`", "Zoom and layout", "`enableGestureZoom: true`"],
              ["Prop", "`showOutline` / `showThumbnails` / `showStatusBar` / `showToolbar` / `isDark` / `minHeight`", "Optional built-in toolbar and sidebars", "`true` / `true` / `false` / `false` / `false`"],
              ["Prop", "`documentId` / `selectionMode` / `emitReferenceCandidates`", "Reference selection config", "`selectionMode: \"content\"`"],
              ["Event", "`document-load-success` / `document-load-error` / `visible-page-change` / `contextMenu` / `outlineActivate` / `selectionChange` / `searchStateChange` / `diagnostic` / `update:zoom`", "Viewing and interaction events", "—"],
              ["Event", "`linkActivate` / `annotationActivate` / `formFieldChange` / `formFieldError` / `annotationChange` / `annotationError`", "Link, annotation, and form events", "—"],
              ["Event", "`documentRevisionChange` / `referenceCandidateChange` / `referenceConfirm` / `regionDraftChange` / `selectionCancel` / `referenceResolve` / `referenceError`", "Object reference events", "—"],
              ["Expose", "`scrollToPage` / `getOutline` / `getPageLabels` / `getActivePage` / `zoom` / `rotation`", "Outline, page labels, and view state", "—"],
              ["Expose", "`search` / `activateSearchMatch` / `searchNext` / `searchPrevious` / `clearSearch` / `getSearchState` / `clearSelection` / `getSelectionState`", "Search and text selection", "—"],
              ["Expose", "`getPageAnnotations` / `setFormFieldValue` / `updateAnnotationAppearance` / `sourceFormat` / `defaultExportFormat` / `isConvertedFromLegacy`", "Annotation and form read/write", "—"],
              ["Expose", "`getDocumentRevision` / `getCaptureSurface` / `describeReference` / `resolveReference` / `scrollToReference` / `captureReferencePreview`", "`OfficeReferenceSurfaceExposed` and capture methods", "—"],
            ],
          },
        ],
      },
      {
        id: "vue-ofd",
        title: "@arcships/vue-ofd",
        blocks: [
          {
            type: "p",
            text: "`OfdViewer` — GB/T 33190 OFD viewer with electronic seal display and verification.",
          },
          {
            type: "table",
            headers: ["Category", "Name", "Type / Signature", "Default"],
            rows: [
              ["Prop", "`source`", "`Uint8Array | ArrayBuffer | OfdDocument | null`", "`null`"],
              ["Prop", "`fileName` / `locale` / `messages` / `isDark`", "`string` / `string` / `OfficeMessagesOverride` / `boolean`", "`\"document.ofd\"` / `undefined` / `false`"],
              ["Prop", "`initialZoom` / `fitWidthByDefault`", "`number` / `boolean`", "`1` / `true`"],
              ["Prop", "`showSidebar` / `showInspector` / `defaultInspectorTab`", "`boolean` / `boolean` / `\"seals\" | \"customTags\" | \"outlines\" | \"attachments\"`", "`true` / `true` / `\"seals\"`"],
              ["Prop", "`verifySealSignature`", "`OfdSealVerifier`", "`undefined`"],
              ["Event", "`loaded` / `error` / `page-change` / `seal-click` / `seal-verified`", "`[OfdDocument]` / `[Error]` / `[number]` / `[OfdSealInfo]` / `[Record<string, OfdSealVerificationResult>]`", "—"],
              ["Expose", "`getDocument()` / `goToPage(pageIndex)`", "Document model and page navigation", "—"],
              ["Expose", "`exportOfdBytes(mode?)` / `exportOfdAsPdf()`", "`\"incremental\" | \"rewrite\"` export and PDF conversion", "—"],
            ],
          },
          {
            type: "p",
            text: "`OfdEditor` — OFD editor supporting annotations, seals/handwritten signatures, text edits, and Agent proposal review.",
          },
          {
            type: "table",
            headers: ["Category", "Name", "Type / Signature", "Default"],
            rows: [
              ["Prop", "`source` / `fileName` / `locale` / `messages` / `isDark`", "Same as `OfdViewer`", "—"],
              ["Prop", "`initialZoom` / `fitWidthByDefault` / `verifySealSignature`", "`number` / `boolean` / `OfdSealVerifier`", "`1` / `true` / `undefined`"],
              ["Event", "`loaded` / `error` / `session-change` / `seal-verified`", "`session-change`: `[OfdEditableSession | null]`", "—"],
              ["Expose", "`getSession()` / `getModel()` / `undo()` / `redo()`", "Session and history stack", "—"],
              ["Expose", "`toBytes(mode?)` / `saveToLocal()` / `exportOfdAsPdf()`", "Incremental/full export and PDF conversion", "—"],
            ],
          },
          {
            type: "p",
            text: "`OfdPageCanvas` — Single-page vector SVG canvas for OFD.",
          },
          {
            type: "table",
            headers: ["Category", "Name", "Type / Signature", "Default"],
            rows: [
              ["Prop", "`doc` (required) / `page` (required)", "`OfdDocument` / `OfdPage`", "—"],
              ["Prop", "`zoom` / `annotations` / `showSeals`", "`number` / `readonly OfdAnnotation[]` / `boolean`", "`1` / `[]` / `true`"],
              ["Prop", "`editableText` / `highlightedObjectId` / `searchQuery` / `isThumbnail`", "`boolean` / `string` / `string` / `boolean`", "`false` / `undefined` / `\"\"` / `false`"],
              ["Event", "`text-dblclick` / `seal-click` / `annotation-click`", "`{ pageIndex, obj }` / `OfdSealInfo` / `OfdAnnotation`", "—"],
            ],
          },
        ],
      },
    ],
  },

  // =========================================================================
  // 2. api-composables-runtime
  // =========================================================================
  {
    slug: "api-composables-runtime",
    group: "API 参考",
    title: "Composables & Runtime API",
    enTitle: "Composables & Runtime API",
    description:
      "Signatures for viewer and editor composables, Agent sessions across all five formats, core runtimes, exporters, and headless helper functions.",
    accent: "neutral",
    packages: [
      "@arcships/vue-docx",
      "@arcships/docx-core",
      "@arcships/vue-xlsx",
      "@arcships/xlsx-core",
      "@arcships/vue-pptx",
      "@arcships/vue-pdf",
      "@arcships/vue-ofd",
      "@arcships/ofd-core",
    ],
    demoRoute: "/agent-workspace",
    sections: [
      {
        id: "vue-composables",
        title: "Vue Controller Composables",
        blocks: [
          {
            type: "table",
            headers: ["Function", "Package", "Signature", "Key Options & Return Value"],
            rows: [
              [
                "`useDocxEditor`",
                "`@arcships/vue-docx`",
                "`(options?: UseDocxEditorOptions) => DocxEditorController`",
                "Options: `starterModel`, `initialFileName`, `initialStatus`, `statusMessages`, `initialDocumentTheme`, `initialShowTrackedChanges`, `commentAuthor`, etc. Returns a full `DocxEditorController` (selection, formatting, tables, revisions, comments, import/export, undo/redo).",
              ],
              [
                "`useXlsxViewerController`",
                "`@arcships/vue-xlsx`",
                "`(options: UseXlsxViewerControllerOptions) => XlsxViewerController`",
                "Options: `file`, `src`, `fileName`, `urlPolicy`, `runtime`, `createWorker`, `readOnly`, `allowProtectedSheetEditing`, `allowResizeInReadOnly`, `deferLoadingAboveBytes`, `readOnlyAboveBytes`, `maxFileSizeBytes`, `historyMaxEntries`, `historyMaxBytes`, `locale`, `showHiddenSheets`, `skipXmlParsing`, `onDiagnostic`.",
              ],
              [
                "`usePptxDocument`",
                "`@arcships/vue-pptx`",
                "`(target: PptxStageTarget, options?: UsePptxDocumentOptions) => UsePptxDocumentReturn`",
                "Manages `PptxPreviewSource` loading, search state (`PptxSearchState`), slide state (`PptxDocumentState`), and refresh.",
              ],
              [
                "`usePptxPlayback`",
                "`@arcships/vue-pptx`",
                "`(source, options?: UsePptxPlaybackOptions) => UsePptxPlaybackReturn`",
                "Options: `enabled`, `autoplay`, `skipHiddenSlides`, `approximation`, `onEvent`. Returns `controller`, `snapshot`, `status`, `capability`, `lastWarning`, `lastError`, plus `next` / `previous` / `play` / `pause` / `resume` / `reset` / `goToSlide` / `activateObject` / `resumeBlockedMedia` / `dispose`.",
              ],
              [
                "`usePptxEditor`",
                "`@arcships/vue-pptx`",
                "`(options?: UsePptxEditorOptions) => UsePptxEditorReturn`",
                "Options: `initialDeck`, `deckOptions`, `fileName`, `autoAudit` (default `true`), `auditOptions`, `initialZoom` (default `0.75`). Returns `deck`, `opLog`, `revision`, `fileName`, `isLoading`, `error`, `slides`, plus editing, audit, script, and export methods.",
              ],
            ],
          },
        ],
      },
      {
        id: "format-agent-sessions",
        title: "Agent Session Composables (5 Formats)",
        blocks: [
          {
            type: "p",
            text: "All format Agent sessions implement `OfficeEditableSession<TFormat>`, exposing `applyAgentTransaction`, `acceptProposal` / `rejectProposal`, `acceptAllProposals` / `rejectAllProposals`, `undo` / `redo`, `toBytes`, and `saveToLocal`.",
          },
          {
            type: "table",
            headers: ["Function", "Package", "Key Parameters & Options", "Extended Return Members"],
            rows: [
              [
                "`useDocxAgentSession`",
                "`@arcships/vue-docx`",
                "`(controller, options?: UseDocxAgentSessionOptions)`; supports `sourceBytes`, `basePackage`, `documentId`, `fileName`, `sourceFormat`, `defaultExportFormat`, `isConvertedFromLegacy`, `defaultMode` (`\"review\"`), `defaultAuthor` (`\"agent\"`).",
                "`model`, `trackedChanges`, `proposals`, `pendingProposals`, `lastBatchId`, `state`, `dirtyNodeIndexes`, `getDirtyNodeIndexes()`, `getDocumentRevision()`, `markClean()`, `syncFromController()`, `clearProposals(batchId?)`.",
              ],
              [
                "`useXlsxAgentSession`",
                "`@arcships/vue-xlsx`",
                "`(controller, options?: UseXlsxAgentSessionOptions)` (extends `XlsxDriverSessionOptions`).",
                "`pendingProposals`, `getProposals()`, `clearResolvedProposals()`.",
              ],
              [
                "`usePptxAgentSession`",
                "`@arcships/vue-pptx`",
                "`(editor, options?: UsePptxAgentSessionOptions)`; supports `defaultMode` (`\"review\"`), `defaultAuthor` (`\"agent\"`).",
                "`proposals`, `pendingProposals`, `pendingByElementId`, `pendingBySlideId`, `lastBatchId`, `state`, `clearProposals(batchId?)`.",
              ],
              [
                "`usePdfAgentSession`",
                "`@arcships/vue-pdf`",
                "`(host: PdfAgentSessionHost, options?: PdfAgentSessionOptions)`; supports `defaultAuthor`, `defaultMode`, `fileName`, `sourceFormat`, `isConvertedFromLegacy`, `maxHistory`.",
                "`session`, `state`, `isDirty`, `canUndo`, `canRedo`, `pendingProposals`, `sourceFormat`, `defaultExportFormat`, `isConvertedFromLegacy`, `saveDocument`, `recordMutation`, `waitForIdle`.",
              ],
              [
                "`useOfdAgentSession`",
                "`@arcships/vue-ofd`",
                "`(input: Uint8Array | OfdDocument | OfdEditableModel, options?: OfdAgentSessionOptions)`.",
                "`session`, `state`, `isSigned`, `isDirty`, `canUndo`, `canRedo`, `pendingProposals`, `exportOfdAsPdf()`.",
              ],
            ],
          },
        ],
      },
      {
        id: "core-runtimes-helpers",
        title: "Core Runtimes, Exporters & Pure Helpers",
        blocks: [
          {
            type: "code",
            lang: "ts",
            title: "Core runtime & exporter signatures",
            code: `// @arcships/docx-core
function createDocxRuntime(config?: DocxRuntimeConfig): DocxRuntime
function exportDocxBuffer(
  model: DocModel,
  basePackage?: OoxmlPackage,
  options?: DocxExportOptions,
): Promise<ArrayBuffer>
function exportDocxBytePreserving(
  model: DocModel,
  options?: DocxBytePreservingExportOptions,
): Promise<Uint8Array>

// @arcships/xlsx-core/runtime
function createXlsxRuntime(config?: XlsxRuntimeConfig): XlsxRuntime

// @arcships/vue-pdf & @arcships/vue-pdf/headless
function createPdfRenderRuntime(config?: PdfRenderRuntimeConfig): PdfRenderRuntime
function createHeadlessPdfAgentSession(
  source: HeadlessPdfSessionSource,
  options?: HeadlessPdfSessionOptions,
): Promise<HeadlessPdfAgentSession>

// @arcships/ofd-core (also re-exported from @arcships/vue-ofd)
function parseOfdBytes(bytes: Uint8Array, options?: OfdParseOptions): OfdDocument
function createOfdDocumentModel(input: Uint8Array | OfdDocument): OfdEditableModel
function exportOfdBytes(doc: OfdDocument, options?: OfdExportOptions): Uint8Array
function exportOfdAsPdf(doc: OfdDocument, options?: ExportOfdAsPdfOptions): Uint8Array
function verifyOfdSeals(
  doc: OfdDocument,
  verifier: OfdSealVerifier,
): Promise<Record<string, OfdSealVerificationResult>>

// @arcships/office-interaction
function saveBytesToLocal(
  bytes: Uint8Array,
  options?: OfficeSaveLocalOptions,
): Promise<OfficeSaveLocalResult>`,
          },
          {
            type: "table",
            headers: ["Function", "Key Options", "Return Value / Behavior"],
            rows: [
              ["`createDocxRuntime`", "`wasmSource` / `wasmUrl` / `workerUrl` / `createWorker` / `allowMainThreadFallback` / `mainThreadFallbackMaxBytes` / `urlPolicy` / `limits` / `onDiagnostic` / `onSourceGraph`", "Instance for running and cancelling DOCX jobs inside a Worker/WASM runtime."],
              ["`exportDocxBuffer`", "`limits` / `signal` / `bytePreserving` / `onProgress`", "Exports a complete `.docx` `ArrayBuffer`, preferring the Worker; when `bytePreserving.baseBytes` is passed, replaces only modified parts."],
              ["`exportDocxBytePreserving`", "`baseBytes` / `forceFullSerialize`", "Rewrites only edited parts and leaves the rest of the archive untouched (see `exportDocxBytePreservingDetailed` for fallback reasons and stats)."],
              ["`createXlsxRuntime`", "`wasmSource` / `workerUrl` / `createWorker` / `parseOptions` / `limits` / `onDiagnostic`", "XLSX runtime instance exposing `createWorkerClient()` and `dispose()`."],
              ["`createPdfRenderRuntime`", "`wasmUrl` / `operationTimeoutMs` / `runtimeId` / `maxRenderPixels` / `password` / `onPassword` / `maxPasswordAttempts`", "Manages the PDFium Worker engine, page rasterization, annotations, and form read/write."],
              ["`createHeadlessPdfAgentSession`", "`wasmUrl` / `reuseEngine` / `password` / `onPassword` / `operationTimeoutMs` / `maxRenderPixels` / `defaultAuthor` / `defaultMode` / `fileName`", "PDF Agent session with no Vue or Canvas DOM dependency; supports `dispose()` / `await using`."],
              ["`parseOfdBytes`", "`depth` / `maxDepth` / `resolveFonts` / `maxEntries` / `maxSingleEntryBytes` / `maxTotalUncompressedBytes`", "Extracts and parses an OFD archive into an `OfdDocument`, recording SHA-256 checksums for signed parts."],
              ["`createOfdDocumentModel`", "`input: Uint8Array | OfdDocument`", "Creates an editable `OfdEditableModel` tracking text edits, annotations, and redaction regions."],
              ["`exportOfdBytes` / `exportOfdAsPdf`", "`mode: \"incremental\" | \"rewrite\"` / `ExportOfdAsPdfOptions`", "Incremental export preserves existing electronic seals; also supports direct export to standard PDF."],
              ["`verifyOfdSeals`", "`verifier: OfdSealVerifier`", "Iterates over electronic seals in the document, passing `signatureXmlBytes`, `sealBytes`, `signedValueBytes`, and `doc` to your verification callback."],
              ["`saveBytesToLocal`", "`fileName` / `mimeType` / `fileHandle` / `preferFileSystemAccess` / `fallbackOnAbort` / `pickerTimeoutMs` / `signal`", "Prefers the File System Access API and falls back to browser download when unsupported, returning `{ method, byteLength, fileName }`."],
            ],
          },
        ],
      },
    ],
  },

  // =========================================================================
  // 3. api-agent-interaction
  // =========================================================================
  {
    slug: "api-agent-interaction",
    group: "API 参考",
    title: "Agent & Interaction API",
    enTitle: "Agent & Interaction API",
    description:
      "Common functions, options, and interfaces for @arcships/office-agent, @arcships/office-agent/transports, and @arcships/office-interaction.",
    accent: "neutral",
    packages: [
      "@arcships/office-agent",
      "@arcships/office-interaction",
    ],
    demoRoute: "/agent-workspace",
    sections: [
      {
        id: "office-agent-core",
        title: "@arcships/office-agent Core API",
        blocks: [
          {
            type: "table",
            headers: ["Function", "Signature", "Description"],
            rows: [
              ["`createOfficeAgentRuntime`", "`(config?: OfficeAgentRuntimeConfig) => OfficeAgentRuntime`", "Creates a multi-session runtime; supports `maxSessions`, `defaultMode`, `defaultAuthor`, `policy`, `loaders`, `wasmSources`, and `onEvent`."],
              ["`openOfficeSession`", "`(source: OfficeSessionSource, options?: OpenSingleOfficeSessionOptions) => Promise<ManagedOfficeSession>`", "Single-session shortcut that internally creates a `maxSessions: 1` runtime and loads the document."],
              ["`createOfficeAgentBridge`", "`(runtime: OfficeAgentRuntime, options?: OfficeAgentBridgeOptions) => OfficeAgentBridge`", "Wraps JSON-RPC 2.0 request routing and binary encoding (`defaultBinaryEncoding: \"base64\"`)."],
              ["`describeOfficeAgent`", "`(runtime: OfficeAgentRuntime, options?: DescribeOptions) => OfficeAgentDescription`", "Exports a summary and tool list for the runtime or a specific session; supports `compact` mode."],
              ["`extractSessionContent`", "`(session: ManagedOfficeSession, outputFormat?: \"markdown\" | \"json\" | \"text\", overrideBytes?: Uint8Array) => Promise<ExtractContentResult>`", "Extracts plain text, JSON, or Markdown content from sessions across all five formats."],
              ["`captureSessionPreview`", "`(session: ManagedOfficeSession, options?: CapturePreviewOptions) => Promise<CapturePreviewResult>`", "Renders a preview image; supports `pageIndex`, `encoding`, `region`, `annotateMarks`, and `includeDualCoordinates`."],
              ["`parseCanonicalHandle` / `formatCanonicalHandle` / `isCanonicalHandle`", "`(raw: string) => CanonicalHandle | null` / formatter / type guard", "Parses and validates unified cross-format object handles (e.g., `docx:n{i}`)."],
              ["`inspectDocumentCapabilities`", "`(bytes: Uint8Array, format: V2DocumentFormat) => Promise<DocumentCapabilities>`", "Inspects media assets, script types, read/write support, and preservation warnings inside a document."],
              ["`runBatchScript` / `validateBatchScript`", "`<TSnapshot>(script: BatchDslScript, executor: BatchDslExecutor<TSnapshot>) => Promise<BatchDslRunResult>`", "Validates and runs a Batch DSL script; `mode: \"review\"` creates proposals for review, while `mode: \"apply\"` executes atomically with rollback support."],
            ],
          },
          {
            type: "p",
            text: "Media, timeline, and script helpers:",
          },
          {
            type: "table",
            headers: ["Module", "Exported Functions"],
            rows: [
              ["Media (`media-ops`)", "`listMedia`, `inspectMedia`, `extractMedia`, `readMedia`, `replaceMedia`, `sampleMedia`, `updateMediaPlayback`, `parseWebVtt`, `sha256Hex`, `bytesToBase64`, `base64ToBytes`"],
              ["Timeline (`timeline-ops`)", "`inspectTimeline`, `updateTimeline`"],
              ["Scripts (`script-ops`)", "`listScripts`, `readScript`, `stripScripts`"],
              ["VBA (`vba-reader`)", "`extractVbaSourcesFromProjectBin`, `decompressMsOvba`, `hasCfbfMagic`, `parseCfbfStreams`"],
              ["Query & structure (`query-engine` / `structural-verbs`)", "`querySession`, `getSessionItem`, `mutateSession`, `batchMutateSession`, `colIndexToLetters`, `colLettersToIndex`, `parseXlsxCellRef`, `parseXlsxRangeRef`"],
              ["Raw XML & validation (`raw-xml` / `validator`)", "`rawListParts`, `rawGet`, `rawSet`, `assertXmlWellFormed`, `validateXmlWellFormed`, `collectSignedOfdParts`, `isSignedOfdPart`, `validateDocumentBytes`"],
            ],
          },
        ],
      },
      {
        id: "llm-adapters",
        title: "LLM Provider Adapters",
        blocks: [
          {
            type: "table",
            headers: ["Function", "Signature", "Purpose"],
            rows: [
              ["`toOpenAITools`", "`(tools: readonly OfficeAgentToolDefinition[], options?: LlmToolAdapterOptions) => OpenAIToolDefinition[]`", "Converts tool definitions to OpenAI function tools; supports `namespace`, `separator`, and `compact`."],
              ["`toOpenAIToolResult`", "`(result: MultimodalToolResult | unknown) => OpenAIToolResultPayload`", "Converts a tool result (including images) into OpenAI's tool result format."],
              ["`toAnthropicTools`", "`(tools, options?) => AnthropicToolDefinition[]`", "Converts tool definitions to Anthropic `input_schema` format."],
              ["`toAnthropicToolResult`", "`(result) => AnthropicToolResultPayload`", "Converts a tool result into Anthropic content blocks."],
              ["`toGeminiTools`", "`(tools, options?) => GeminiToolsPayload`", "Converts tool definitions to Gemini `functionDeclarations` format."],
              ["`toGeminiToolResult`", "`(result) => GeminiToolResultPayload`", "Converts a tool result into Gemini function response parts."],
              ["`dispatchLlmToolCall`", "`(runtime: OfficeAgentRuntime, input: DispatchLlmToolCallInput) => Promise<OfficeAgentTransactionResult>`", "Parses a namespaced tool name and arguments, then dispatches the call to the matching session transaction."],
              ["`formatNamespacedToolName` / `parseNamespacedToolName`", "Namespace formatting & parsing", "Manages consistent tool name prefixes across multiple sessions."],
              ["`extractMediaBlockFromResult` / `stripLargeBase64FromValue`", "Media & large-payload helpers", "Extracts image/audio blocks or strips oversized base64 fields."],
            ],
          },
        ],
      },
      {
        id: "office-agent-transports",
        title: "@arcships/office-agent/transports",
        blocks: [
          {
            type: "table",
            headers: ["Function", "Type / Role", "Key Options & Returned Handle"],
            rows: [
              ["`createMcpHandler`", "MCP request handler", "Takes `bridge` and `McpHandlerOptions`, returns an `McpHandler` for JSON-RPC / MCP tool requests."],
              ["`registerWebMcpTools`", "WebMCP browser registration", "Takes `WebMcpModelContextLike` and `RegisterWebMcpToolsOptions`, returns a `WebMcpRegistrationHandle`."],
              ["`connectWebSocketBridge`", "WebSocket client bridge", "Takes `WebSocketBridgeOptions` (including `wireMode`), returns a `WebSocketBridgeConnection`."],
              ["`attachWindowMessageBridge`", "Window `postMessage` bridge", "Attaches to a `WindowLike` target, returns a `TransportHandle`."],
              ["`attachMessagePortBridge` / `createMessagePortClient`", "Bidirectional MessagePort RPC", "Server bridge and `OfficeRpcClient` client (supports `collectTransferables` to avoid memory copies)."],
              ["`attachBroadcastChannelBridge` / `createBroadcastChannelClient`", "Same-origin cross-tab channel", "Server bridge and `OfficeRpcClient` client."],
              ["`mountGlobalBridge`", "Global object mount", "Mounts `GlobalBridgeApi` per `GlobalBridgeOptions`, returns a `MountedGlobalBridgeHandle`."],
            ],
          },
        ],
      },
      {
        id: "office-interaction",
        title: "@arcships/office-interaction Interfaces & State Machine",
        blocks: [
          {
            type: "code",
            lang: "ts",
            title: "Core interface shapes",
            code: `interface OfficeObjectReference {
  schemaVersion: 1
  referenceId: string
  document: OfficeDocumentRevision // { format, documentId, revision, contentDigest? }
  kind: OfficeObjectKind
  source: "native" | "structural" | "visual" | "manual"
  locator:
    | { type: "format"; format: OfficeFormat; value: ... }
    | { type: "manual-region"; value: ManualRegionLocator }
  reliability: OfficeObjectReliability // semantic / boundary / hierarchy / relocation
}

interface OfficeEditableSession<TFormat extends OfficeFormat = OfficeFormat>
  extends OfficeSessionFormatMetadata {
  readonly format: TFormat
  getState(): OfficeEditableSessionState
  subscribe(listener: (state: OfficeEditableSessionState) => void): () => void
  getAgentTools(): readonly OfficeAgentToolDefinition[]
  applyAgentTransaction(input: OfficeAgentTransactionInput): Promise<OfficeAgentTransactionResult>
  acceptProposal(proposalId: string): boolean
  rejectProposal(proposalId: string): boolean
  acceptAllProposals(): number
  rejectAllProposals(): number
  undo(): boolean
  redo(): boolean
  toBytes(options?: OfficeExportBytesOptions): Promise<Uint8Array>
  saveToLocal(options?: OfficeSaveLocalOptions): Promise<OfficeSaveLocalResult>
}`,
          },
          {
            type: "table",
            headers: ["Category", "Symbol", "Signature / Description"],
            rows: [
              ["Reference event", "`OfficeReferenceConfirmEvent`", "Event payload emitted when the user confirms a selection (includes `reference`, `trigger`, `additiveRequested`, etc.)."],
              ["Surface interfaces", "`OfficeReferenceSurfaceProps` / `OfficeReferenceSurfaceExposed`", "Shared canvas props (`selectionMode`, `documentId`, `emitReferenceCandidates`) and methods (`describeReference`, `resolveReference`, `scrollToReference`, `captureReferencePreview`)."],
              ["Selection state machine", "`createOfficeSelectionSessionState`", "`(options?: OfficeSelectionSessionOptions) => OfficeSelectionSessionState` (`mode`: `\"content\" | \"object\" | \"region\"`, capped at `MAX_OFFICE_VISIBLE_CANDIDATES = 20`)."],
              ["Selection state machine", "`applyOfficeSelectionKeyboard`", "Pure function handling candidate cycling, entering/exiting nested hierarchies, and Esc cancel."],
              ["Selection state machine", "`confirmOfficeCandidate`", "Confirms the active candidate and returns `{ state, event: OfficeReferenceConfirmEvent }`."],
              ["Selection state machine", "`reduceOfficeSelectionSession` / `reduceOfficeCandidateNavigation`", "Pure reducers driving mode and candidate-list transitions."],
              ["Validation", "`parseOfficeObjectReference` / `parseOfficeReferenceConfirmEvent`", "Strictly validates JSON shape, format enums, and kind/locator pairing; throws `OfficeInteractionValidationError` on failure."],
              ["Serialization", "`serializeOfficeObjectReference` / `deserializeOfficeObjectReference`", "Produces deterministic JSON with fixed key ordering (`canonicalStringifyOfficeJson`), and parses/validates it back."],
              ["Serialization", "`serializeOfficeReferenceConfirmEvent` / `deserializeOfficeReferenceConfirmEvent`", "Serializes a confirm event to canonical JSON, or parses and validates it from JSON."],
            ],
          },
        ],
      },
    ],
  },

  // =========================================================================
  // 4. api-ui-blocks
  // =========================================================================
  {
    slug: "api-ui-blocks",
    group: "API 参考",
    title: "UI Blocks, Chrome & Theme API",
    enTitle: "UI Blocks, Chrome & Theme API",
    description:
      "Reference for @arcships/vue-ui theming and icons, 10 business blocks, shared toolbar chrome, and utility composables.",
    accent: "neutral",
    packages: ["@arcships/vue-ui"],
    demoRoute: "/components",
    sections: [
      {
        id: "theme-icons",
        title: "Theme & Icon System",
        blocks: [
          {
            type: "table",
            headers: ["Export", "Type / Signature", "Description"],
            rows: [
              ["`OfficeThemeProvider`", "Vue component (Slot: default)", "Props: `theme` (`\"light\" | \"dark\" | \"system\"`, default `\"system\"`), `locale`, `density` (default `\"comfortable\"`), `app`, `reduceMotion` (default `false`), `messages`, `as` (default `\"div\"`)."],
              ["`provideOfficeTheme`", "`(context: OfficeThemeContext) => OfficeThemeContext`", "Provides a frozen theme context to descendants (key: `OFFICE_THEME_INJECTION_KEY`)."],
              ["`useOfficeTheme`", "`() => OfficeThemeContext`", "Reads the current reactive `theme`, `resolvedTheme`, `density`, and related state."],
              ["`resolveOfficeTheme`", "`(theme: OfficeTheme, prefersDark: boolean) => OfficeResolvedTheme`", "Resolves `\"system\"` to concrete `\"light\"` or `\"dark\"`."],
              ["`OfficeIcon`", "Vue component", "Props: `name`, `icon`, `hugeicon`, `size`, `strokeWidth` (default `2`), `iconStyle` (`\"line\" | \"duotone\" | \"layered\"`, default `\"line\"`), `variant`, `trigger` (default `\"auto\"`), `color`, `active`, `title`, `label`, `decorative`, `class`."],
              ["`provideOfficeIcons`", "`(icons: OfficeIconRegistry) => OfficeIconRegistry`", "Merges and provides custom icon mappings to descendants (overrides built-in icons on key collision)."],
              ["`useOfficeIcons`", "`() => OfficeIconRegistry`", "Returns the active icon registry (defaults to `OFFICE_ICONS`)."],
            ],
          },
        ],
      },
      {
        id: "business-blocks",
        title: "10 Business Blocks",
        blocks: [
          {
            type: "table",
            headers: ["Component", "Key Props", "Events / Slots", "Expose / Companion Helpers"],
            rows: [
              [
                "`CsvViewer`",
                "`data`, `file`, `src`, `fileName`, `delimiter` (default `\"auto\"`), `search`, `searchDebounce`, `height`, `maxFileSize` (default `50 MiB`), `loading`, `locale`, `messages`",
                "Events: `load`, `error`, `download`, `update:data`",
                "Expose: `reload`, `retry`, `download`, `openFilePicker`, `runSearch`, `clearSearch`, `nextResult`, `previousResult`, `setZoom`, `zoomIn`, `zoomOut`, `selectCell`, `getState`. Helpers: `parseCsvText(text, opts?)`, `decodeCsvBuffer(input)`, `serializeCsv(headers, rows, opts?)`, `detectCsvDelimiter`, `normalizeCsvDelimiter`, `csvCellAddress`, `csvColumnLetters`, `findCsvMatches`, `resolveCsvVisibleRange`.",
              ],
              [
                "`FileSystem`",
                "`currentFolderId`, `defaultFolderId`, `view`, `defaultView` (`\"icons\"`), `selectedId`, `title`, `readOnly`, `loading`, `error`, `emptyMessage`, `getFileUrl`",
                "Events: `update:currentFolderId`, `update:view`, `update:selectedId`, `selection-change`, `open-folder`, `open-file`, `delete-item`; Slot: `preview` (`{ item, url }`)",
                "Expose: `navigate(folderId)`, `currentFolder()`.",
              ],
              [
                "`SchemaBuilder`",
                "`schema`, `title`, `description`, `readOnly`, `loading`, `error`, `emptyMessage`, `className`",
                "Events: `update:schema`, `schema-change`, `validation-change`, `export`",
                "Expose: `toJSONSchema()`, `issues()`, `exportJson`. Helpers: `parseJsonSchema(input)`, `parseSchemaBuilderJsonText(text)`, `serializeSchemaBuilderSchema(schema)`, `validateSchemaBuilderSchema(schema)`, `createEmptySchemaBuilderSchema()`, `createSchemaBuilderField(...)`, `findSchemaBuilderField`, `nextSchemaBuilderFieldName`.",
              ],
              [
                "`FileUpload`",
                "`accept`, `multiple` (`true`), `maxSize` (`Infinity`), `disabled`, `title`, `description`, `browseLabel`, `draggingLabel`, `acceptedFileTypes`, `showFileList`, `showBorderBeam`, `borderBeamTheme`",
                "Events: `files-accepted` (`[File[]]`), `files-rejected` (`[FileUploadRejection[]]`)",
                "—",
              ],
              [
                "`FileThumbnail`",
                "`size` (`\"sm\" | \"md\" | \"lg\"`, default `\"md\"`), `previewImageUrl`, `previewAspectRatio`, `previewClassName`, `isLoading`, `hasError`, `showTypeGlyph`, `showMeta`, `fill`, `previewFill`, `alt`",
                "Slot: `preview`",
                "—",
              ],
              [
                "`SignaturePad`",
                "`width` (`400`), `height` (`200`), `penColor`, `backgroundColor`, `mode` (`\"draw\" | \"typed\"`), `modelValue`, `defaultValue`, `placeholder`, `showControls`, `showClear`, `showCancel`, `showConfirm`, `confirmDisabled`, `disabled`, `guide`, `loading`, `error`, `ariaLabel`",
                "Events: `update:signature`, `update:modelValue`, `clear`, `cancel`, `confirm`",
                "Expose: `clear`, `isEmpty`, `toDataURL`, `confirm`, `focus`.",
              ],
              [
                "`ESignatureFields`",
                "`fields`, `canExport`, `exporting`, `showPreview`, `title`, `description`, `loading`, `error`, `className`",
                "Events: `sign`, `edit`, `clear`, `export` (all `[field: ESignatureField]`)",
                "—",
              ],
              [
                "`BoundingBoxCitations`",
                "`file`, `fields`, `reviewFields`, `pageImage`, `pageWidth`, `pageHeight`, `activeFieldKey`, `showExpected`, `expectedValues`, `readOnly`, `view` (`\"panel\"`), `loading`, `error`, `emptyMessage`",
                "Events: `field-click`, `field-focus`, `update:activeFieldKey`, `update:expected`",
                "—",
              ],
              [
                "`LayoutBlocks`",
                "`file`, `output`, `blocks`, `pageImage`, `pageWidth`, `pageHeight`, `activeBlockId`, `view` (`\"split\"`), `heading`, `emptyMessage`, `renderMarkdown`, `loading`, `error`, `ariaLabel`",
                "Events: `block-click`, `block-focus`, `update:activeBlockId`; Slot: `viewer`",
                "—",
              ],
              [
                "`DocumentSplits`",
                "`splits`, `thumbnailImages`, `withFrameDivider` (`true`), `hideAddSplit`, `disableRemove`, `loading`, `error`, `emptyMessage`",
                "Events: `select-page`, `update:splits`, `splits-change`, `add-split`, `remove-split`",
                "—",
              ],
            ],
          },
        ],
      },
      {
        id: "office-chrome-utils",
        title: "Shared Chrome & Utilities",
        blocks: [
          {
            type: "table",
            headers: ["Component / Utility", "Key Props / Options", "Events / Slots / Expose"],
            rows: [
              [
                "`OfficeRibbon`",
                "`tabs`, `activeTab`, `variant` (`\"ribbon\" | \"viewer\"`), `fileName`, `appBadge`, `navOpen`, `inspectorOpen`, `collapsed`, `isMobile`, `quickActions`, `showNavToggle`, `showInspectorToggle`, `showQuickAccess`, `canUndo`, `canRedo`, `canSave`, `readOnly`",
                "Events: `update:activeTab`, `update:collapsed`, `toggle-nav`, `toggle-inspector`, `command`; Slots: `quick-access`, `viewer-center`, `meta`, `subbar`, `card`, `group-{id}`.",
              ],
              [
                "`OfficeNavPane`",
                "`open` (`true`), `tabs`, `activeTab`, `presentation` (`\"docked\" | \"overlay\"`), `title`, `closeLabel`, `width` (`220`)",
                "Events: `update:activeTab`, `close`; Slots: `header`, default, `footer`.",
              ],
              [
                "`OfficeInspectorPane`",
                "`tabs`, `activeTab`, `presentation` (`\"docked\" | \"overlay-right\" | \"bottom-sheet\"`), `title`, `scopeLabel`, `closeLabel`",
                "Events: `update:activeTab`, `close`; Slot: default.",
              ],
              [
                "`OfficeSelectionOverlay`",
                "`label`, `meta`, `accent`, `sampleText`, `compact`, `inline`, `actions`, `activeIds`, `disabled`",
                "Event: `action` (`[id: string]`); Slot: default.",
              ],
              [
                "`OfficeStatusBar`",
                "`page`, `totalPages`, `status`, `fileName`, `error`, `warning`, `busy`, `leftItems`, `statusBadge`, `statusOk`, `viewModes`, `activeViewMode`, `zoom`, `minZoom` (`30`), `maxZoom` (`200`), `zoomStep` (`10`), `isMobile`, `showNavToggle`, `showInspectorToggle`",
                "Events: `update:activeViewMode`, `update:zoom`, `fit`, `toggle-nav`, `toggle-inspector`; Slots: `start`, `end`.",
              ],
              [
                "`OfficeFindBar`",
                "`query`, `status`, `activeIndex`, `resultCount`, `placeholder`, `inputTestId`, `disabled`, `caseSensitive`, `wholeWord`, `regex`, `showReplace`, `replacement`, `replaceDisabled`, `replaceAllDisabled`, `replaceStatus`",
                "Events: `update:query`, `update:caseSensitive`, `update:wholeWord`, `update:regex`, `update:replacement`, `next`, `previous`, `close`, `replace`, `replaceAll`; Expose: `focus()`, `focusReplace()`.",
              ],
              [
                "`OfficeToastProvider` / `useOfficeToast`",
                "`duration` (`5000`), `limit`, `label`, `closeLabel`, `position` (`\"bottom-right\"`), `disableSwipe`",
                "`useOfficeToast()` returns `add`, `close`, `update`, `promise`, `success`, `error`, `warning`, `info`, `loading`.",
              ],
              [
                "`useViewerKeys`",
                "`options: { pageNavigation?, zoom?, search?, escape?, mode?, onCommand }`",
                "Returns `ViewerKeyboard` (with `onKeydown(event)`); automatically skips shortcuts inside inputs and other editable targets. Also exports `VIEWER_KEYBOARD_SHORTCUTS`, `resolveViewerKeyCommand`, and `isEditableViewerTarget`.",
              ],
              [
                "`useFileDrop`",
                "`options: { accept, onFile, onReject?, enabled? }`",
                "Returns `{ isDragOver, isSupportedFile, onDragEnter, onDragOver, onDragLeave, onDrop, reset }`; companion helpers `FILE_DROP_OUTLINE`, `fileDropExtension`, and `isSupportedDropFile`.",
              ],
            ],
          },
        ],
      },
    ],
  },
]
