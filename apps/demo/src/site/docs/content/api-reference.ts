import type { DocPageDef } from "../types"

export const API_REFERENCE_DOCS: DocPageDef[] = [
  // =========================================================================
  // 1. api-components
  // =========================================================================
  {
    slug: "api-components",
    group: "API 参考",
    title: "Vue 组件 API",
    enTitle: "Vue Component API",
    description:
      "DOCX、XLSX、PPTX、PDF、OFD 共 14 个格式 Vue 组件的 Props、Events、Slots 与 Expose 方法速查表。",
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
        title: "组件一览",
        blocks: [
          {
            type: "table",
            headers: ["格式包", "查看器", "编辑器", "纯文档画布（Surface / Stage）"],
            rows: [
              ["`@arcships/vue-docx`", "`DocxViewer`", "`DocxEditor`", "`DocxDocumentSurface`"],
              ["`@arcships/vue-xlsx`", "`XlsxViewer`", "—（通过 `chromeVariant=\"editor\"` 切换）", "`XlsxSheetSurface`"],
              ["`@arcships/vue-pptx`", "`PptxViewer`", "`PptxEditor`", "`PptxStage`"],
              ["`@arcships/vue-pdf`", "`PdfViewer`", "`PdfEditor`", "`PdfSurface`"],
              ["`@arcships/vue-ofd`", "`OfdViewer`", "`OfdEditor`", "`OfdPageCanvas`"],
            ],
          },
          {
            type: "p",
            text: "上面 4 个画布组件（`DocxDocumentSurface` / `XlsxSheetSurface` / `PptxStage` / `PdfSurface`）都实现了 `OfficeReferenceSurfaceProps` 和 `OfficeReferenceSurfaceExposed`，完整接口见 [Agent 与交互 API](/#/docs/api-agent-interaction)。",
          },
        ],
      },
      {
        id: "vue-docx",
        title: "@arcships/vue-docx",
        blocks: [
          {
            type: "p",
            text: "`DocxViewer` — 完整的只读 Word 查看器，自带工具栏、导航栏、刻度尺、批注和修订栏。",
          },
          {
            type: "table",
            headers: ["类别", "名称", "类型 / 签名", "默认值"],
            rows: [
              ["Prop", "`file`", "`ArrayBuffer`", "`undefined`"],
              ["Prop", "`model`", "`DocModel`", "`undefined`"],
              ["Prop", "`runtime`", "`DocxRuntime`", "内部默认 Worker"],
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
              ["Prop", "`defaultRevisionDisplay` / `revisionDisplay`", "`DocxRevisionDisplay` / `DocxRevisionDisplay | null`", "`\"balloons\"` / `null`"],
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
            text: "`DocxEditor` — 完整的 Word 编辑器，支持传入 `DocxEditorController` 和 `v-model:editable`。",
          },
          {
            type: "table",
            headers: ["类别", "名称", "类型 / 签名", "默认值"],
            rows: [
              ["Prop", "`editor`", "`DocxEditorController`", "内部自动创建"],
              ["Prop", "`file` / `model` / `runtime`", "`ArrayBuffer` / `DocModel` / `DocxRuntime`", "`undefined`"],
              ["Prop", "`editable` / `canToggleReadOnly`", "`boolean`", "`true` / `undefined`"],
              ["Prop", "`inputSurface`", "`DocxInputSurface` (`\"contenteditable\" | \"cursor-agent\"`)", "`\"contenteditable\"`"],
              ["Prop", "`showToolbar` / `showRuler` / `showThumbnails`", "`boolean`", "`true` / `true` / `false`"],
              ["Prop", "`revisionDisplay`", "`DocxRevisionDisplay`", "跟随 controller"],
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
            text: "`DocxDocumentSurface` — 可嵌入你页面的分页文档画布，支持选中内容生成引用。",
          },
          {
            type: "table",
            headers: ["类别", "名称", "类型 / 签名", "默认值"],
            rows: [
              ["Prop", "`model` (必填)", "`DocModel`", "—"],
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
              ["Event", "`contextMenu` / `selectionChange` / `objectClick`", "上下文菜单 / 选区 / `{ kind: \"image\" | \"table\", nodeIndex? }`", "—"],
              ["Event", "`searchStateChange` / `update:zoom`", "`[DocxSearchState]` / `[zoom: number]`", "—"],
              ["Event", "`documentRevisionChange` / `referenceCandidateChange` / `referenceConfirm` / `regionDraftChange` / `selectionCancel` / `referenceResolve` / `referenceError`", "对象引用事件", "—"],
              ["Event", "`requestPageReveal` / `bookmarkMissing`", "`[pageIndex: number]` / `[name: string]`", "—"],
              ["Expose", "`scrollToPage(pageIndex)` / `scrollToNode(nodeIndex, opts?)` / `revealBookmark(name)`", "页面与书签滚动定位", "—"],
              ["Expose", "`search(query, opts?)` / `refreshSearch()` / `activateSearchMatch(i)` / `searchNext()` / `searchPrevious()` / `clearSearch()` / `getSearchState()` / `searchState`", "全文搜索控制", "—"],
              ["Expose", "`scrollContainer` / `getDocumentRevision()` / `getCaptureSurface(req)`", "滚动容器、版本号与区域截图方法", "—"],
              ["Expose", "`getDocumentBlocks(...)` / `confirmBlockReference(...)` / `confirmWordReference(...)`", "按块或按词确认引用", "—"],
              ["Expose", "`describeReference` / `resolveReference` / `scrollToReference` / `captureReferencePreview`", "`OfficeReferenceSurfaceExposed` 标准方法", "—"],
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
            text: "`XlsxViewer` — 表格查看器和编辑器，通过 `chromeVariant=\"editor\"`、`showRibbon`、`showFormulaBar` 切换界面。",
          },
          {
            type: "table",
            headers: ["类别", "名称", "类型 / 签名", "默认值"],
            rows: [
              ["Prop", "`controller` (必填)", "`XlsxViewerController`", "—"],
              ["Prop", "`chromeVariant`", "`\"viewer\" | \"editor\"`", "`\"viewer\"`"],
              ["Prop", "`renderMode`", "`XlsxGridRenderMode` (`\"canvas\" | \"dom\"`)", "`\"canvas\"`"],
              ["Prop", "`getCellStyle`", "`(cell, ctx?) => Partial<CSSProperties> | undefined`", "`null`"],
              ["Prop", "`height` / `minHeight` / `rounded` / `isDark` / `readOnly`", "`string` / `string | number` / `boolean`", "`undefined` / `false`"],
              ["Prop", "`selectionColor` / `selectionFillColor`", "`string`", "`undefined`"],
              ["Prop", "`showDefaultToolbar` / `showRibbon` / `showFormulaBar` / `showImages` / `showUpload`", "`boolean`", "按变体配置"],
              ["Prop", "`showSheetTabs` / `showSheetActions` / `enableSheetManagement` / `showScrollbar` / `showSingleSheetTabs` / `showStatusBar`", "`boolean`", "按配置控制"],
              ["Prop", "`activeTabIndex`", "`number`", "由 controller 控制"],
              ["Prop", "`agentSession` / `proposals`", "`XlsxAgentSession | null` / `readonly OfficeEditProposal[]`", "`null` / `undefined`"],
              ["Prop", "`locale` / `documentLocale` / `messages`", "`OfficeLocale` / `string` / `OfficeMessagesOverride`", "`\"en\"` / `undefined`"],
              ["Slot", "`calculation-status`", "`{ status: controller.calculationStatus }`", "—"],
              ["Slot", "`loading` / `empty`", "无作用域插槽", "—"],
              ["Slot", "`error`", "`{ error: localizedError }`", "—"],
              ["Slot", "`deferredLoad`", "`{ fileName, bytes, sizeLabel, resume, cancel }`", "—"],
              ["Slot", "`table-header-menu`", "原样传入 `headerMenuProps`", "—"],
              ["Event", "`cellDoubleClick` / `upload` / `toggleTheme` / `pivot`", "`[cell]` / `[]` / `[]` / `[\"insert\" | \"fields\"]`", "—"],
              ["Event", "`fileDrop` / `tabChange` / `update:activeTabIndex` / `update:readOnly`", "`[File]` / `[XlsxWorkbookTab]` / `[number]` / `[boolean]`", "—"],
              ["Event", "`searchStateChange` / `load-deferred` / `deferred-resumed` / `deferred-cancel`", "`[XlsxSearchState]` / `[{ fileName, bytes }]`", "—"],
              ["Event", "`proposalAccept` / `proposalReject`", "`[proposalId: string]`", "—"],
              ["Expose", "`search` / `activateSearchMatch` / `searchNext` / `searchPrevious` / `clearSearch` / `getSearchState` / `scrollToCell(cell)`", "搜索与单元格滚动定位", "—"],
            ],
          },
          {
            type: "p",
            text: "`XlsxSheetSurface` — 可嵌入你页面的表格画布，支持选中单元格或对象生成引用。",
          },
          {
            type: "table",
            headers: ["类别", "名称", "类型 / 签名", "默认值"],
            rows: [
              ["Prop", "`controller` (必填)", "`XlsxViewerController`", "—"],
              ["Prop", "`getCellStyle` / `isDark` / `readOnly` / `showImages`", "同 `XlsxViewer`", "`null` / `false` / `false` / `true`"],
              ["Prop", "`renderMode`", "`\"canvas\" | \"dom\"`", "`\"canvas\"`"],
              ["Prop", "`selectionColor` / `selectionFillColor`", "`string`", "`undefined`"],
              ["Prop", "`zoom` / `enableGestureZoom`", "`number` / `boolean`", "`undefined` / `true`"],
              ["Prop", "`documentId` / `selectionMode` / `emitReferenceCandidates`", "`string` / `OfficeSelectionMode` / `boolean`", "`undefined` / `\"content\"` / `false`"],
              ["Prop", "`agentSession` / `proposals`", "`XlsxAgentSession | null` / `readonly OfficeEditProposal[]`", "`null` / `undefined`"],
              ["Prop", "`locale` / `documentLocale` / `messages`", "`OfficeLocale` / `string` / `OfficeMessagesOverride`", "`\"en\"` / `undefined`"],
              ["Slot", "`table-header-menu`", "原样传入 `headerMenuProps`", "—"],
              ["Event", "`cellDoubleClick` / `contextMenu` / `selectionChange` / `objectClick`", "单元格与绘图对象事件", "—"],
              ["Event", "`update:zoom` / `searchStateChange` / `proposalAccept` / `proposalReject`", "缩放、搜索与修改建议审阅", "—"],
              ["Event", "`documentRevisionChange` / `referenceCandidateChange` / `referenceConfirm` / `regionDraftChange` / `selectionCancel` / `referenceResolve` / `referenceError`", "对象引用事件", "—"],
              ["Expose", "`scrollToCell` / `search` / `activateSearchMatch` / `searchNext` / `searchPrevious` / `clearSearch` / `getSearchState` / `scrollContainer`", "滚动与搜索控制", "—"],
              ["Expose", "`getDocumentRevision` / `hitTest` / `describeReference` / `resolveReference` / `scrollToReference` / `captureReferencePreview` / `getCaptureSurface`", "`OfficeReferenceSurfaceExposed` 与截图方法", "—"],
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
            text: "`PptxViewer` — 幻灯片查看和动画播放器。",
          },
          {
            type: "table",
            headers: ["类别", "名称", "类型 / 签名", "默认值"],
            rows: [
              ["Prop", "`source`", "`PptxPreviewSource | null`", "`null`"],
              ["Prop", "`mode` / `viewMode`", "`\"browse\" | \"present\"` / `\"single\" | \"sorter\"`", "工具栏控制"],
              ["Prop", "`height` / `minHeight` / `initialSlide` / `isDark` / `loading` / `fileName`", "布局与初始状态", "`undefined`"],
              ["Prop", "`limits` / `approximation` / `openTimeoutMs`", "`PptxPreviewLimits` / `PptxApproximationPolicy` / `number`", "`undefined`"],
              ["Prop", "`documentSessionFactory` / `sessionFactory`", "自定义解析与预览会话工厂", "默认浏览器工厂"],
              ["Prop", "`externalMedia` / `externalMediaUrlPolicy`", "`\"disabled\" | \"allowed\"` / `PptxExternalMediaUrlPolicy`", "`\"disabled\"`"],
              ["Prop", "`autoplay` / `showCapabilityStatus` / `showHiddenSlides` / `showNotes` / `showPlaybackControls`", "`boolean`", "按配置控制"],
              ["Prop", "`showToolbar` / `showSidebar` / `defaultSidebarOpen` / `showSearch` / `showDownload` / `showUpload` / `showViewMode` / `showWarnings` / `showNotesToggle` / `showPresentToggle` / `showFullscreenControl` / `showContextMenu` / `showFocusTooltip`", "`boolean`", "按配置控制"],
              ["Prop", "`linkHandling` / `thumbnailWidth`", "`\"built-in\" | \"host\"` / `number`", "`\"built-in\"`"],
              ["Slot", "`loading` / `waiting` / `empty`", "状态插槽", "—"],
              ["Slot", "`error` / `cancelled`", "`{ error }`", "—"],
              ["Slot", "`slide-error` / `warnings`", "`{ error, index }` / `{ warnings }`", "—"],
              ["Event", "`loadStart` / `loadSuccess` / `loadError` / `download` / `upload` / `fileDrop`", "加载与文件事件", "—"],
              ["Event", "`slideChange` / `stepChange` / `playbackReady` / `playbackStateChange` / `playbackWarning` / `playbackError`", "播放与步进事件", "—"],
              ["Event", "`capability` / `mediaRequest` / `action` / `searchStateChange` / `slideError` / `documentError` / `contextMenu`", "能力、媒体与动作事件", "—"],
              ["Event", "`update:viewMode` / `update:mode` / `update:showNotes`", "受控视图同步", "—"],
              ["Expose", "`getController()` / `next()` / `previous()` / `play()` / `pause()` / `resume()` / `reset()` / `goToSlide(i)`", "回放控制方法", "—"],
              ["Expose", "`search` / `activateSearchMatch` / `searchNext` / `searchPrevious` / `clearSearch` / `getSearchState` / `refresh` / `enterFullscreen` / `exitFullscreen`", "搜索、刷新与全屏", "—"],
            ],
          },
          {
            type: "p",
            text: "`PptxEditor` — 集成编辑与演示播放（Present）的幻灯片编辑器。",
          },
          {
            type: "table",
            headers: ["类别", "名称", "类型 / 签名", "默认值"],
            rows: [
              ["Prop", "`source` / `initialDeck` / `deckOptions`", "`PptxEditorSource | null` / `EditablePptxDeck` / `CreateBlankPptxDeckOptions`", "`null` / `undefined`"],
              ["Prop", "`editor` / `agentSession`", "`UsePptxEditorReturn` / `PptxAgentSession`", "内部自动创建"],
              ["Prop", "`mode` / `fileName` / `isDark` / `height`", "`PptxEditorMode` (`\"edit\" | \"present\"`) / `string` / `boolean` / `string`", "`\"edit\"` / `undefined` / `false` / `\"100%\"`"],
              ["Prop", "`initialZoom` / `showGrid` / `defaultInspectorOpen` / `agentMode`", "`number` / `boolean` / `boolean` / `OfficeEditApplyMode`", "`0.75` / `false` / `true` / `\"review\"`"],
              ["Prop", "`viewerSessionFactory` / `viewerDocumentSessionFactory`", "演示模式下直接传给 `PptxViewer`", "`undefined`"],
              ["Event", "`update:mode` / `save` / `error`", "`[PptxEditorMode]` / `[OfficeSaveLocalResult]` / `[Error]`", "—"],
              ["Expose", "`editor` / `agentSession` / `mode` / `setMode(mode)`", "控制器与模式切换", "—"],
              ["Expose", "`toBytes(opts?)` / `saveToLocal(opts?)` / `runAudit(slideId?)` / `runLayoutScript(code, slideId?)`", "导出、排版审计与脚本执行", "—"],
              ["Expose", "`undo()` / `redo()` / `getDeck()`", "历史栈与文档读取", "—"],
            ],
          },
          {
            type: "p",
            text: "`PptxStage` — 幻灯片渲染画布，支持选中对象生成引用。",
          },
          {
            type: "table",
            headers: ["类别", "名称", "类型 / 签名", "默认值"],
            rows: [
              ["Prop", "`zoom` / `enableGestureZoom` / `scrollContainer`", "`number` / `boolean` / `HTMLElement | null`", "`undefined` / `true` / `null`"],
              ["Prop", "`documentId` / `selectionMode` / `emitReferenceCandidates`", "`string` / `OfficeSelectionMode` / `boolean`", "`undefined` / `\"content\"` / `false`"],
              ["Prop", "`locale` / `messages`", "`OfficeLocale` / `OfficeMessagesOverride`", "`undefined`"],
              ["Event", "`contextMenu` / `selectionChange` / `objectClick` / `linkActivate` / `update:zoom`", "画布交互与缩放事件", "—"],
              ["Event", "`documentRevisionChange` / `referenceCandidateChange` / `referenceConfirm` / `regionDraftChange` / `selectionCancel` / `referenceResolve` / `referenceError`", "对象引用事件", "—"],
              ["Expose", "`element` / `scrollContainer` / `getDocumentRevision` / `getCaptureSurface`", "DOM 节点、版本号与区域截图方法", "—"],
              ["Expose", "`hitTest` / `describeReference` / `resolveReference` / `scrollToReference` / `captureReferencePreview`", "`OfficeReferenceSurfaceExposed` 标准方法", "—"],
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
            text: "`PdfViewer` — 基于 PDFium Worker 的完整 PDF 查看器。",
          },
          {
            type: "table",
            headers: ["类别", "名称", "类型 / 签名", "默认值"],
            rows: [
              ["Prop", "`src` / `source` / `urlPolicy`", "`string` / `PdfSource` / `PdfUrlPolicy`", "`undefined`"],
              ["Prop", "`runtime` / `pdfiumWasmUrl` / `maxFileSize`", "`PdfRenderRuntime` / `string` / `number`", "内置 Worker / `50 MiB`"],
              ["Prop", "`password` / `onPassword` / `fileName`", "`string` / `PdfPasswordHandler` / `string`", "`undefined`"],
              ["Prop", "`defaultZoom` / `minZoom` / `maxZoom`", "`PdfZoomLevel` / `number` / `number`", "`1` / `0.5` / `2`"],
              ["Prop", "`pageLayout` / `defaultPageLayout`", "`PdfPageLayout | null` / `PdfPageLayout`", "`null` / `\"single\"`"],
              ["Prop", "`showToolbar` / `showDownload` / `showRotateControls` / `showPrint` / `showStatusBar`", "`boolean`", "`true`（`showStatusBar` 默认 `false`）"],
              ["Prop", "`className` / `minHeight` / `isDark` / `locale` / `messages`", "主题与国际化", "`\"\"` / `undefined` / `false` / `\"en\"`"],
              ["Slot", "`page-overlay`", "`{ page, pageIndex, pageNumber, zoom, rotation }`", "—"],
              ["Event", "`document-load-success` / `document-load-error` / `page-count-change` / `active-page-change`", "文档与页码事件", "—"],
              ["Event", "`zoom-change` / `rotation-change` / `update:pageLayout` / `diagnostic` / `selectionChange` / `fileDrop`", "视图、诊断与拖拽事件", "—"],
              ["Expose", "`thumbnailUrls` / `setActivePage` / `getActivePage` / `getPageCount`", "缩略图与页码", "—"],
              ["Expose", "`getZoom` / `setZoom` / `setFitMode` / `zoomBy` / `getRotation` / `rotateBy`", "缩放与旋转", "—"],
              ["Expose", "`clearSelection` / `getSelectionState` / `search(query)` / `download` / `print`", "选区、搜索、下载与打印", "—"],
              ["Expose", "`getRuntime` / `getRenderDocument` / `getPageAnnotations` / `refreshPage` / `getSourceFormat` / `getDefaultExportFormat` / `isConvertedFromLegacy`", "运行时与来源格式查询", "—"],
            ],
          },
          {
            type: "p",
            text: "`PdfEditor` — 支持批注、表单填写、签名和永久脱敏的 PDF 编辑器。",
          },
          {
            type: "table",
            headers: ["类别", "名称", "类型 / 签名", "默认值"],
            rows: [
              ["Prop", "`src` / `urlPolicy` / `fileName` / `className`", "来源与外观", "`undefined` / `\"\"`"],
              ["Prop", "`defaultZoom` / `defaultMode` / `annotationAuthor`", "`PdfZoomLevel` / `PdfEditorMode` / `string`", "`\"fit-width\"` / `\"view\"` / `\"Guest\"`"],
              ["Prop", "`features`", "`PdfEditorFeatureFlags`", "全部功能开启"],
              ["Prop", "`showToolbar` / `showUpload` / `showDownload` / `isDark` / `locale`", "工具栏与主题", "`true` / `true` / `true` / `false` / `\"en\"`"],
              ["Event", "`document-load-success` / `document-load-error` / `active-page-change` / `mode-change` / `save`", "`save`: `[buffer: ArrayBuffer, fileName: string]`", "—"],
              ["Expose", "`agentSession` / `applyAgentTransaction` / `acceptProposal` / `rejectProposal` / `acceptAllProposals` / `rejectAllProposals`", "Agent 批量修改与建议审阅", "—"],
              ["Expose", "`undo` / `redo` / `toBytes` / `saveToLocal` / `getState`", "历史栈与本地导出", "—"],
              ["Expose", "`createAnnotation` / `removeAnnotation` / `setFormFieldValue` / `applyRedactions` / `flattenPage`", "批注、表单、脱敏和固化页面", "—"],
              ["Expose", "`getAnnotations` / `getFormFields` / `refreshPage` / `getSourceFormat` / `getDefaultExportFormat` / `isConvertedFromLegacy`", "页面对象查询与刷新", "—"],
            ],
          },
          {
            type: "p",
            text: "`PdfSurface` — 可嵌入你页面的纵向滚动 PDF 画布，支持选中内容生成引用。",
          },
          {
            type: "table",
            headers: ["类别", "名称", "类型 / 签名", "默认值"],
            rows: [
              ["Prop", "`src` / `source` / `urlPolicy` / `runtime` / `pdfiumWasmUrl` / `maxFileSize` / `password` / `onPassword`", "同 `PdfViewer`", "—"],
              ["Prop", "`zoom` / `defaultZoom` / `enableGestureZoom` / `fitWidth` / `pageLayout`", "缩放与布局", "`enableGestureZoom: true`"],
              ["Prop", "`showOutline` / `showThumbnails` / `showStatusBar` / `showToolbar` / `isDark` / `minHeight`", "可选内置工具栏与侧栏", "`true` / `true` / `false` / `false` / `false`"],
              ["Prop", "`documentId` / `selectionMode` / `emitReferenceCandidates`", "引用选择配置", "`selectionMode: \"content\"`"],
              ["Event", "`document-load-success` / `document-load-error` / `visible-page-change` / `contextMenu` / `outlineActivate` / `selectionChange` / `searchStateChange` / `diagnostic` / `update:zoom`", "浏览与交互事件", "—"],
              ["Event", "`linkActivate` / `annotationActivate` / `formFieldChange` / `formFieldError` / `annotationChange` / `annotationError`", "链接、批注与表单事件", "—"],
              ["Event", "`documentRevisionChange` / `referenceCandidateChange` / `referenceConfirm` / `regionDraftChange` / `selectionCancel` / `referenceResolve` / `referenceError`", "对象引用事件", "—"],
              ["Expose", "`scrollToPage` / `getOutline` / `getPageLabels` / `getActivePage` / `zoom` / `rotation`", "大纲、页标签与视图", "—"],
              ["Expose", "`search` / `activateSearchMatch` / `searchNext` / `searchPrevious` / `clearSearch` / `getSearchState` / `clearSelection` / `getSelectionState`", "搜索与文本选区", "—"],
              ["Expose", "`getPageAnnotations` / `setFormFieldValue` / `updateAnnotationAppearance` / `sourceFormat` / `defaultExportFormat` / `isConvertedFromLegacy`", "批注与表单读写", "—"],
              ["Expose", "`getDocumentRevision` / `getCaptureSurface` / `describeReference` / `resolveReference` / `scrollToReference` / `captureReferencePreview`", "`OfficeReferenceSurfaceExposed` 与截图方法", "—"],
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
            text: "`OfdViewer` — GB/T 33190 OFD 查看器，支持电子签章查看与验签。",
          },
          {
            type: "table",
            headers: ["类别", "名称", "类型 / 签名", "默认值"],
            rows: [
              ["Prop", "`source`", "`Uint8Array | ArrayBuffer | OfdDocument | null`", "`null`"],
              ["Prop", "`fileName` / `locale` / `messages` / `isDark`", "`string` / `string` / `OfficeMessagesOverride` / `boolean`", "`\"document.ofd\"` / `undefined` / `false`"],
              ["Prop", "`initialZoom` / `fitWidthByDefault`", "`number` / `boolean`", "`1` / `true`"],
              ["Prop", "`showSidebar` / `showInspector` / `defaultInspectorTab`", "`boolean` / `boolean` / `\"seals\" | \"customTags\" | \"outlines\" | \"attachments\"`", "`true` / `true` / `\"seals\"`"],
              ["Prop", "`verifySealSignature`", "`OfdSealVerifier`", "`undefined`"],
              ["Event", "`loaded` / `error` / `page-change` / `seal-click` / `seal-verified`", "`[OfdDocument]` / `[Error]` / `[number]` / `[OfdSealInfo]` / `[Record<string, OfdSealVerificationResult>]`", "—"],
              ["Expose", "`getDocument()` / `goToPage(pageIndex)`", "文档模型与翻页", "—"],
              ["Expose", "`exportOfdBytes(mode?)` / `exportOfdAsPdf()`", "`\"incremental\" | \"rewrite\"` 导出与转 PDF", "—"],
            ],
          },
          {
            type: "p",
            text: "`OfdEditor` — OFD 编辑器，支持批注、签章/手写签名、文字修改和 Agent 修改建议审阅。",
          },
          {
            type: "table",
            headers: ["类别", "名称", "类型 / 签名", "默认值"],
            rows: [
              ["Prop", "`source` / `fileName` / `locale` / `messages` / `isDark`", "同 `OfdViewer`", "—"],
              ["Prop", "`initialZoom` / `fitWidthByDefault` / `verifySealSignature`", "`number` / `boolean` / `OfdSealVerifier`", "`1` / `true` / `undefined`"],
              ["Event", "`loaded` / `error` / `session-change` / `seal-verified`", "`session-change`: `[OfdEditableSession | null]`", "—"],
              ["Expose", "`getSession()` / `getModel()` / `undo()` / `redo()`", "会话与历史栈", "—"],
              ["Expose", "`toBytes(mode?)` / `saveToLocal()` / `exportOfdAsPdf()`", "增量/全量导出与 PDF 转换", "—"],
            ],
          },
          {
            type: "p",
            text: "`OfdPageCanvas` — 单页 OFD 矢量 SVG 画布。",
          },
          {
            type: "table",
            headers: ["类别", "名称", "类型 / 签名", "默认值"],
            rows: [
              ["Prop", "`doc` (必填) / `page` (必填)", "`OfdDocument` / `OfdPage`", "—"],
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
    title: "Composables 与 Runtime API",
    enTitle: "Composables & Runtime API",
    description:
      "查看器和编辑器的 Composables、五种格式的 Agent Session，以及核心运行时、导出和不依赖界面的辅助函数签名速查。",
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
        title: "Vue 控制器 Composables",
        blocks: [
          {
            type: "table",
            headers: ["函数", "所属包", "签名", "核心选项与返回值"],
            rows: [
              [
                "`useDocxEditor`",
                "`@arcships/vue-docx`",
                "`(options?: UseDocxEditorOptions) => DocxEditorController`",
                "选项：`starterModel`、`initialFileName`、`initialStatus`、`statusMessages`、`initialDocumentTheme`、`initialShowTrackedChanges`、`commentAuthor` 等；返回完整 `DocxEditorController`（选区、格式、表格、修订、批注、导入导出、撤销重做）。",
              ],
              [
                "`useXlsxViewerController`",
                "`@arcships/vue-xlsx`",
                "`(options: UseXlsxViewerControllerOptions) => XlsxViewerController`",
                "选项：`file`、`src`、`fileName`、`urlPolicy`、`runtime`、`createWorker`、`readOnly`、`allowProtectedSheetEditing`、`allowResizeInReadOnly`、`deferLoadingAboveBytes`、`readOnlyAboveBytes`、`maxFileSizeBytes`、`historyMaxEntries`、`historyMaxBytes`、`locale`、`showHiddenSheets`、`skipXmlParsing`、`onDiagnostic`。",
              ],
              [
                "`usePptxDocument`",
                "`@arcships/vue-pptx`",
                "`(target: PptxStageTarget, options?: UsePptxDocumentOptions) => UsePptxDocumentReturn`",
                "管理 `PptxPreviewSource` 加载、搜索状态（`PptxSearchState`）、幻灯片状态（`PptxDocumentState`）和刷新。",
              ],
              [
                "`usePptxPlayback`",
                "`@arcships/vue-pptx`",
                "`(source, options?: UsePptxPlaybackOptions) => UsePptxPlaybackReturn`",
                "选项：`enabled`、`autoplay`、`skipHiddenSlides`、`approximation`、`onEvent`；返回 `controller`、`snapshot`、`status`、`capability`、`lastWarning`、`lastError` 及 `next` / `previous` / `play` / `pause` / `resume` / `reset` / `goToSlide` / `activateObject` / `resumeBlockedMedia` / `dispose`。",
              ],
              [
                "`usePptxEditor`",
                "`@arcships/vue-pptx`",
                "`(options?: UsePptxEditorOptions) => UsePptxEditorReturn`",
                "选项：`initialDeck`、`deckOptions`、`fileName`、`autoAudit`（默认 `true`）、`auditOptions`、`initialZoom`（默认 `0.75`）；返回 `deck`、`opLog`、`revision`、`fileName`、`isLoading`、`error`、`slides` 及编辑/审计/脚本/导出方法。",
              ],
            ],
          },
        ],
      },
      {
        id: "format-agent-sessions",
        title: "五格式 Agent Session Composables",
        blocks: [
          {
            type: "p",
            text: "所有格式的 Agent Session 都实现了 `OfficeEditableSession<TFormat>`，提供 `applyAgentTransaction`、`acceptProposal` / `rejectProposal`、`acceptAllProposals` / `rejectAllProposals`、`undo` / `redo`、`toBytes` 和 `saveToLocal`。",
          },
          {
            type: "table",
            headers: ["函数", "所属包", "关键参数与选项", "扩展返回成员"],
            rows: [
              [
                "`useDocxAgentSession`",
                "`@arcships/vue-docx`",
                "`(controller, options?: UseDocxAgentSessionOptions)`；支持 `sourceBytes`、`basePackage`、`documentId`、`fileName`、`sourceFormat`、`defaultExportFormat`、`isConvertedFromLegacy`、`defaultMode`（`\"review\"`）、`defaultAuthor`（`\"agent\"`）。",
                "`model`、`trackedChanges`、`proposals`、`pendingProposals`、`lastBatchId`、`state`、`dirtyNodeIndexes`、`getDirtyNodeIndexes()`、`getDocumentRevision()`、`markClean()`、`syncFromController()`、`clearProposals(batchId?)`。",
              ],
              [
                "`useXlsxAgentSession`",
                "`@arcships/vue-xlsx`",
                "`(controller, options?: UseXlsxAgentSessionOptions)`（继承 `XlsxDriverSessionOptions`）。",
                "`pendingProposals`、`getProposals()`、`clearResolvedProposals()`。",
              ],
              [
                "`usePptxAgentSession`",
                "`@arcships/vue-pptx`",
                "`(editor, options?: UsePptxAgentSessionOptions)`；支持 `defaultMode`（`\"review\"`）、`defaultAuthor`（`\"agent\"`）。",
                "`proposals`、`pendingProposals`、`pendingByElementId`、`pendingBySlideId`、`lastBatchId`、`state`、`clearProposals(batchId?)`。",
              ],
              [
                "`usePdfAgentSession`",
                "`@arcships/vue-pdf`",
                "`(host: PdfAgentSessionHost, options?: PdfAgentSessionOptions)`；支持 `defaultAuthor`、`defaultMode`、`fileName`、`sourceFormat`、`isConvertedFromLegacy`、`maxHistory`。",
                "`session`、`state`、`isDirty`、`canUndo`、`canRedo`、`pendingProposals`、`sourceFormat`、`defaultExportFormat`、`isConvertedFromLegacy`、`saveDocument`、`recordMutation`、`waitForIdle`。",
              ],
              [
                "`useOfdAgentSession`",
                "`@arcships/vue-ofd`",
                "`(input: Uint8Array | OfdDocument | OfdEditableModel, options?: OfdAgentSessionOptions)`。",
                "`session`、`state`、`isSigned`、`isDirty`、`canUndo`、`canRedo`、`pendingProposals`、`exportOfdAsPdf()`。",
              ],
            ],
          },
        ],
      },
      {
        id: "core-runtimes-helpers",
        title: "核心运行时、导出与纯逻辑辅助函数",
        blocks: [
          {
            type: "code",
            lang: "ts",
            title: "核心运行时与导出函数签名",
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
            headers: ["函数", "主要配置项", "返回值 / 行为"],
            rows: [
              ["`createDocxRuntime`", "`wasmSource` / `wasmUrl` / `workerUrl` / `createWorker` / `allowMainThreadFallback` / `mainThreadFallbackMaxBytes` / `urlPolicy` / `limits` / `onDiagnostic` / `onSourceGraph`", "在 Worker/WASM 中运行和取消 DOCX 任务的实例。"],
              ["`exportDocxBuffer`", "`limits` / `signal` / `bytePreserving` / `onProgress`", "优先在 Worker 中导出完整 `.docx` `ArrayBuffer`；传入 `bytePreserving.baseBytes` 时只替换改过的部分。"],
              ["`exportDocxBytePreserving`", "`baseBytes` / `forceFullSerialize`", "只改编辑过的部分，原文件其余内容原样保留（另有 `exportDocxBytePreservingDetailed` 返回回退原因和统计）。"],
              ["`createXlsxRuntime`", "`wasmSource` / `workerUrl` / `createWorker` / `parseOptions` / `limits` / `onDiagnostic`", "提供 `createWorkerClient()` 与 `dispose()` 的 XLSX 运行时实例。"],
              ["`createPdfRenderRuntime`", "`wasmUrl` / `operationTimeoutMs` / `runtimeId` / `maxRenderPixels` / `password` / `onPassword` / `maxPasswordAttempts`", "管理 PDFium Worker 引擎、页面栅格化、批注与表单读写。"],
              ["`createHeadlessPdfAgentSession`", "`wasmUrl` / `reuseEngine` / `password` / `onPassword` / `operationTimeoutMs` / `maxRenderPixels` / `defaultAuthor` / `defaultMode` / `fileName`", "不依赖 Vue 和 Canvas DOM 的 PDF Agent 会话，支持 `dispose()` / `await using`。"],
              ["`parseOfdBytes`", "`depth` / `maxDepth` / `resolveFonts` / `maxEntries` / `maxSingleEntryBytes` / `maxTotalUncompressedBytes`", "解压并解析 OFD 为 `OfdDocument`，同时记录签章文件的 SHA-256 校验值。"],
              ["`createOfdDocumentModel`", "`input: Uint8Array | OfdDocument`", "创建可编辑的 `OfdEditableModel`，记录文字修改、批注和脱敏区域。"],
              ["`exportOfdBytes` / `exportOfdAsPdf`", "`mode: \"incremental\" | \"rewrite\"` / `ExportOfdAsPdfOptions`", "增量导出可保留原有签章不被破坏，也支持直接导出为标准 PDF。"],
              ["`verifyOfdSeals`", "`verifier: OfdSealVerifier`", "遍历文档里的电子印章，把 `signatureXmlBytes`、`sealBytes`、`signedValueBytes` 和 `doc` 传给你的验签回调。"],
              ["`saveBytesToLocal`", "`fileName` / `mimeType` / `fileHandle` / `preferFileSystemAccess` / `fallbackOnAbort` / `pickerTimeoutMs` / `signal`", "优先调用 File System Access API 保存文件，不支持时改用浏览器下载，返回 `{ method, byteLength, fileName }`。"],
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
    title: "Agent 与交互 API",
    enTitle: "Agent & Interaction API",
    description:
      "@arcships/office-agent、@arcships/office-agent/transports 和 @arcships/office-interaction 的常用函数、参数与接口说明。",
    accent: "neutral",
    packages: [
      "@arcships/office-agent",
      "@arcships/office-interaction",
    ],
    demoRoute: "/agent-workspace",
    sections: [
      {
        id: "office-agent-core",
        title: "@arcships/office-agent 核心 API",
        blocks: [
          {
            type: "table",
            headers: ["函数", "签名", "说明"],
            rows: [
              ["`createOfficeAgentRuntime`", "`(config?: OfficeAgentRuntimeConfig) => OfficeAgentRuntime`", "创建多会话运行时；支持 `maxSessions`、`defaultMode`、`defaultAuthor`、`policy`、`loaders`、`wasmSources` 和 `onEvent`。"],
              ["`openOfficeSession`", "`(source: OfficeSessionSource, options?: OpenSingleOfficeSessionOptions) => Promise<ManagedOfficeSession>`", "单会话快捷入口，内部会创建一个 `maxSessions: 1` 的运行时并加载文档。"],
              ["`createOfficeAgentBridge`", "`(runtime: OfficeAgentRuntime, options?: OfficeAgentBridgeOptions) => OfficeAgentBridge`", "封装 JSON-RPC 2.0 请求转发与二进制编码（`defaultBinaryEncoding: \"base64\"`）。"],
              ["`describeOfficeAgent`", "`(runtime: OfficeAgentRuntime, options?: DescribeOptions) => OfficeAgentDescription`", "导出运行时或指定会话的摘要与工具列表；支持 `compact` 精简模式。"],
              ["`extractSessionContent`", "`(session: ManagedOfficeSession, outputFormat?: \"markdown\" | \"json\" | \"text\", overrideBytes?: Uint8Array) => Promise<ExtractContentResult>`", "提取五种格式会话的纯文本、JSON 或 Markdown 内容。"],
              ["`captureSessionPreview`", "`(session: ManagedOfficeSession, options?: CapturePreviewOptions) => Promise<CapturePreviewResult>`", "生成预览图；支持 `pageIndex`、`encoding`、`region`、`annotateMarks` 和 `includeDualCoordinates`。"],
              ["`parseCanonicalHandle` / `formatCanonicalHandle` / `isCanonicalHandle`", "`(raw: string) => CanonicalHandle | null` / 格式化 / 类型守卫", "解析和校验跨格式统一的对象编号（如 `docx:n{i}`）。"],
              ["`inspectDocumentCapabilities`", "`(bytes: Uint8Array, format: V2DocumentFormat) => Promise<DocumentCapabilities>`", "检查文档里的媒体资源、脚本类型、读写支持情况和保留告警。"],
              ["`runBatchScript` / `validateBatchScript`", "`<TSnapshot>(script: BatchDslScript, executor: BatchDslExecutor<TSnapshot>) => Promise<BatchDslRunResult>`", "校验并运行 Batch DSL 脚本；`mode: \"review\"` 生成待审阅的修改建议，`mode: \"apply\"` 直接按批执行并支持回滚。"],
            ],
          },
          {
            type: "p",
            text: "媒体、时间轴与脚本辅助函数：",
          },
          {
            type: "table",
            headers: ["模块", "导出函数"],
            rows: [
              ["媒体 (`media-ops`)", "`listMedia`、`inspectMedia`、`extractMedia`、`readMedia`、`replaceMedia`、`sampleMedia`、`updateMediaPlayback`、`parseWebVtt`、`sha256Hex`、`bytesToBase64`、`base64ToBytes`"],
              ["时间轴 (`timeline-ops`)", "`inspectTimeline`、`updateTimeline`"],
              ["脚本 (`script-ops`)", "`listScripts`、`readScript`、`stripScripts`"],
              ["VBA (`vba-reader`)", "`extractVbaSourcesFromProjectBin`、`decompressMsOvba`、`hasCfbfMagic`、`parseCfbfStreams`"],
              ["查询与结构 (`query-engine` / `structural-verbs`)", "`querySession`、`getSessionItem`、`mutateSession`、`batchMutateSession`、`colIndexToLetters`、`colLettersToIndex`、`parseXlsxCellRef`、`parseXlsxRangeRef`"],
              ["原始 XML 与校验 (`raw-xml` / `validator`)", "`rawListParts`、`rawGet`、`rawSet`、`assertXmlWellFormed`、`validateXmlWellFormed`、`collectSignedOfdParts`、`isSignedOfdPart`、`validateDocumentBytes`"],
            ],
          },
        ],
      },
      {
        id: "llm-adapters",
        title: "LLM 多模型适配器",
        blocks: [
          {
            type: "table",
            headers: ["函数", "签名", "作用"],
            rows: [
              ["`toOpenAITools`", "`(tools: readonly OfficeAgentToolDefinition[], options?: LlmToolAdapterOptions) => OpenAIToolDefinition[]`", "转换为 OpenAI function tools 定义；支持 `namespace`、`separator`、`compact`。"],
              ["`toOpenAIToolResult`", "`(result: MultimodalToolResult | unknown) => OpenAIToolResultPayload`", "把工具执行结果（含图片）转成 OpenAI 的 tool result 格式。"],
              ["`toAnthropicTools`", "`(tools, options?) => AnthropicToolDefinition[]`", "转换为 Anthropic `input_schema` 工具定义。"],
              ["`toAnthropicToolResult`", "`(result) => AnthropicToolResultPayload`", "转成 Anthropic 的 content blocks 格式。"],
              ["`toGeminiTools`", "`(tools, options?) => GeminiToolsPayload`", "转换为 Gemini `functionDeclarations` 工具定义。"],
              ["`toGeminiToolResult`", "`(result) => GeminiToolResultPayload`", "转成 Gemini 的 function response parts 格式。"],
              ["`dispatchLlmToolCall`", "`(runtime: OfficeAgentRuntime, input: DispatchLlmToolCallInput) => Promise<OfficeAgentTransactionResult>`", "解析带命名空间的工具名与参数并分发至对应会话事务。"],
              ["`formatNamespacedToolName` / `parseNamespacedToolName`", "命名空间拼接与解析", "统一管理多会话工具名称前缀。"],
              ["`extractMediaBlockFromResult` / `stripLargeBase64FromValue`", "媒体与大字段处理", "提取图片/音频块，或裁掉过大的 base64 字段。"],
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
            headers: ["函数", "类型 / 作用", "关键选项与返回句柄"],
            rows: [
              ["`createMcpHandler`", "MCP 请求处理器", "接受 `bridge` 与 `McpHandlerOptions`，返回 `McpHandler` 处理 JSON-RPC / MCP 工具协议。"],
              ["`registerWebMcpTools`", "WebMCP 浏览器注册", "接收 `WebMcpModelContextLike` 与 `RegisterWebMcpToolsOptions`，返回 `WebMcpRegistrationHandle`。"],
              ["`connectWebSocketBridge`", "WebSocket 客户端桥", "接收 `WebSocketBridgeOptions`（含 `wireMode`），返回 `WebSocketBridgeConnection`。"],
              ["`attachWindowMessageBridge`", "Window `postMessage` 桥", "挂载至 `WindowLike`，返回 `TransportHandle`。"],
              ["`attachMessagePortBridge` / `createMessagePortClient`", "MessagePort 双向 RPC", "服务端桥接与 `OfficeRpcClient` 客户端（支持 `collectTransferables` 减少内存拷贝）。"],
              ["`attachBroadcastChannelBridge` / `createBroadcastChannelClient`", "同源跨标签页通道", "服务端桥接与 `OfficeRpcClient` 客户端。"],
              ["`mountGlobalBridge`", "全局对象挂载", "按 `GlobalBridgeOptions` 挂载 `GlobalBridgeApi`，返回 `MountedGlobalBridgeHandle`。"],
            ],
          },
        ],
      },
      {
        id: "office-interaction",
        title: "@arcships/office-interaction 接口与状态机",
        blocks: [
          {
            type: "code",
            lang: "ts",
            title: "核心接口结构",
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
            headers: ["类别", "符号", "签名 / 说明"],
            rows: [
              ["引用事件", "`OfficeReferenceConfirmEvent`", "用户确认选中内容后触发的事件数据（含 `reference`、`trigger`、`additiveRequested` 等）。"],
              ["Surface 接口", "`OfficeReferenceSurfaceProps` / `OfficeReferenceSurfaceExposed`", "画布组件共用的 `selectionMode` / `documentId` / `emitReferenceCandidates` 与 `describeReference` / `resolveReference` / `scrollToReference` / `captureReferencePreview`。"],
              ["选择状态机", "`createOfficeSelectionSessionState`", "`(options?: OfficeSelectionSessionOptions) => OfficeSelectionSessionState`（`mode`: `\"content\" | \"object\" | \"region\"`，上限 `MAX_OFFICE_VISIBLE_CANDIDATES = 20`）。"],
              ["选择状态机", "`applyOfficeSelectionKeyboard`", "纯函数处理候选切换、进退嵌套层级与 Esc 取消。"],
              ["选择状态机", "`confirmOfficeCandidate`", "确认当前激活候选并返回 `{ state, event: OfficeReferenceConfirmEvent }`。"],
              ["选择状态机", "`reduceOfficeSelectionSession` / `reduceOfficeCandidateNavigation`", "纯函数 reducer 驱动模式与候选列表变更。"],
              ["校验", "`parseOfficeObjectReference` / `parseOfficeReferenceConfirmEvent`", "严格校验 JSON 形状、格式枚举与 kind/locator 匹配，失败抛 `OfficeInteractionValidationError`。"],
              ["序列化", "`serializeOfficeObjectReference` / `deserializeOfficeObjectReference`", "按固定键顺序生成标准 JSON（`canonicalStringifyOfficeJson`），并支持解析和校验。"],
              ["序列化", "`serializeOfficeReferenceConfirmEvent` / `deserializeOfficeReferenceConfirmEvent`", "把确认事件转为标准 JSON，或从 JSON 解析并校验。"],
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
    title: "UI Blocks、Chrome 与主题 API",
    enTitle: "UI Blocks, Chrome & Theme API",
    description:
      "@arcships/vue-ui 的主题与图标、10 个业务组件、通用工具栏外壳以及实用 Composables 参考。",
    accent: "neutral",
    packages: ["@arcships/vue-ui"],
    demoRoute: "/components",
    sections: [
      {
        id: "theme-icons",
        title: "主题与图标系统",
        blocks: [
          {
            type: "table",
            headers: ["导出", "类型 / 签名", "说明"],
            rows: [
              ["`OfficeThemeProvider`", "Vue 组件（Slot: 默认）", "Props：`theme`（`\"light\" | \"dark\" | \"system\"`，默认 `\"system\"`）、`locale`、`density`（默认 `\"comfortable\"`）、`app`、`reduceMotion`（默认 `false`）、`messages`、`as`（默认 `\"div\"`）。"],
              ["`provideOfficeTheme`", "`(context: OfficeThemeContext) => OfficeThemeContext`", "给下级组件提供冻结的主题配置（key: `OFFICE_THEME_INJECTION_KEY`）。"],
              ["`useOfficeTheme`", "`() => OfficeThemeContext`", "读取当前 `theme`、`resolvedTheme`、`density` 等响应式状态。"],
              ["`resolveOfficeTheme`", "`(theme: OfficeTheme, prefersDark: boolean) => OfficeResolvedTheme`", "解析 `\"system\"` 到具体 `\"light\"` 或 `\"dark\"`。"],
              ["`OfficeIcon`", "Vue 组件", "Props：`name`、`icon`、`hugeicon`、`size`、`strokeWidth`（默认 `2`）、`iconStyle`（`\"line\" | \"duotone\" | \"layered\"`，默认 `\"line\"`）、`variant`、`trigger`（默认 `\"auto\"`）、`color`、`active`、`title`、`label`、`decorative`、`class`。"],
              ["`provideOfficeIcons`", "`(icons: OfficeIconRegistry) => OfficeIconRegistry`", "合并并向下级提供自定义图标映射（同名时覆盖内置图标）。"],
              ["`useOfficeIcons`", "`() => OfficeIconRegistry`", "获取当前生效的图标注册表（默认 `OFFICE_ICONS`）。"],
            ],
          },
        ],
      },
      {
        id: "business-blocks",
        title: "10 个业务组件（Blocks）",
        blocks: [
          {
            type: "table",
            headers: ["组件", "核心 Props", "Events / Slots", "Expose / 配套函数"],
            rows: [
              [
                "`CsvViewer`",
                "`data`、`file`、`src`、`fileName`、`delimiter`（默认 `\"auto\"`）、`search`、`searchDebounce`、`height`、`maxFileSize`（默认 `50 MiB`）、`loading`、`locale`、`messages`",
                "Events：`load`、`error`、`download`、`update:data`",
                "Expose：`reload`、`retry`、`download`、`openFilePicker`、`runSearch`、`clearSearch`、`nextResult`、`previousResult`、`setZoom`、`zoomIn`、`zoomOut`、`selectCell`、`getState`。配套：`parseCsvText(text, opts?)`、`decodeCsvBuffer(input)`、`serializeCsv(headers, rows, opts?)`、`detectCsvDelimiter`、`normalizeCsvDelimiter`、`csvCellAddress`、`csvColumnLetters`、`findCsvMatches`、`resolveCsvVisibleRange`。",
              ],
              [
                "`FileSystem`",
                "`currentFolderId`、`defaultFolderId`、`view`、`defaultView`（`\"icons\"`）、`selectedId`、`title`、`readOnly`、`loading`、`error`、`emptyMessage`、`getFileUrl`",
                "Events：`update:currentFolderId`、`update:view`、`update:selectedId`、`selection-change`、`open-folder`、`open-file`、`delete-item`；Slot：`preview` (`{ item, url }`)",
                "Expose：`navigate(folderId)`、`currentFolder()`。",
              ],
              [
                "`SchemaBuilder`",
                "`schema`、`title`、`description`、`readOnly`、`loading`、`error`、`emptyMessage`、`className`",
                "Events：`update:schema`、`schema-change`、`validation-change`、`export`",
                "Expose：`toJSONSchema()`、`issues()`、`exportJson`。配套：`parseJsonSchema(input)`、`parseSchemaBuilderJsonText(text)`、`serializeSchemaBuilderSchema(schema)`、`validateSchemaBuilderSchema(schema)`、`createEmptySchemaBuilderSchema()`、`createSchemaBuilderField(...)`、`findSchemaBuilderField`、`nextSchemaBuilderFieldName`。",
              ],
              [
                "`FileUpload`",
                "`accept`、`multiple`（`true`）、`maxSize`（`Infinity`）、`disabled`、`title`、`description`、`browseLabel`、`draggingLabel`、`acceptedFileTypes`、`showFileList`、`showBorderBeam`、`borderBeamTheme`",
                "Events：`files-accepted` (`[File[]]`)、`files-rejected` (`[FileUploadRejection[]]`)",
                "—",
              ],
              [
                "`FileThumbnail`",
                "`size`（`\"sm\" | \"md\" | \"lg\"`，默认 `\"md\"`）、`previewImageUrl`、`previewAspectRatio`、`previewClassName`、`isLoading`、`hasError`、`showTypeGlyph`、`showMeta`、`fill`、`previewFill`、`alt`",
                "Slot：`preview`",
                "—",
              ],
              [
                "`SignaturePad`",
                "`width`（`400`）、`height`（`200`）、`penColor`、`backgroundColor`、`mode`（`\"draw\" | \"typed\"`）、`modelValue`、`defaultValue`、`placeholder`、`showControls`、`showClear`、`showCancel`、`showConfirm`、`confirmDisabled`、`disabled`、`guide`、`loading`、`error`、`ariaLabel`",
                "Events：`update:signature`、`update:modelValue`、`clear`、`cancel`、`confirm`",
                "Expose：`clear`、`isEmpty`、`toDataURL`、`confirm`、`focus`。",
              ],
              [
                "`ESignatureFields`",
                "`fields`、`canExport`、`exporting`、`showPreview`、`title`、`description`、`loading`、`error`、`className`",
                "Events：`sign`、`edit`、`clear`、`export`（均为 `[field: ESignatureField]`）",
                "—",
              ],
              [
                "`BoundingBoxCitations`",
                "`file`、`fields`、`reviewFields`、`pageImage`、`pageWidth`、`pageHeight`、`activeFieldKey`、`showExpected`、`expectedValues`、`readOnly`、`view`（`\"panel\"`）、`loading`、`error`、`emptyMessage`",
                "Events：`field-click`、`field-focus`、`update:activeFieldKey`、`update:expected`",
                "—",
              ],
              [
                "`LayoutBlocks`",
                "`file`、`output`、`blocks`、`pageImage`、`pageWidth`、`pageHeight`、`activeBlockId`、`view`（`\"split\"`）、`heading`、`emptyMessage`、`renderMarkdown`、`loading`、`error`、`ariaLabel`",
                "Events：`block-click`、`block-focus`、`update:activeBlockId`；Slot：`viewer`",
                "—",
              ],
              [
                "`DocumentSplits`",
                "`splits`、`thumbnailImages`、`withFrameDivider`（`true`）、`hideAddSplit`、`disableRemove`、`loading`、`error`、`emptyMessage`",
                "Events：`select-page`、`update:splits`、`splits-change`、`add-split`、`remove-split`",
                "—",
              ],
            ],
          },
        ],
      },
      {
        id: "office-chrome-utils",
        title: "共享界面外壳与实用工具",
        blocks: [
          {
            type: "table",
            headers: ["组件 / 工具", "核心 Props / 选项", "Events / Slots / Expose"],
            rows: [
              [
                "`OfficeRibbon`",
                "`tabs`、`activeTab`、`variant`（`\"ribbon\" | \"viewer\"`）、`fileName`、`appBadge`、`navOpen`、`inspectorOpen`、`collapsed`、`isMobile`、`quickActions`、`showNavToggle`、`showInspectorToggle`、`showQuickAccess`、`canUndo`、`canRedo`、`canSave`、`readOnly`",
                "Events：`update:activeTab`、`update:collapsed`、`toggle-nav`、`toggle-inspector`、`command`；Slots：`quick-access`、`viewer-center`、`meta`、`subbar`、`card`、`group-{id}`。",
              ],
              [
                "`OfficeNavPane`",
                "`open`（`true`）、`tabs`、`activeTab`、`presentation`（`\"docked\" | \"overlay\"`）、`title`、`closeLabel`、`width`（`220`）",
                "Events：`update:activeTab`、`close`；Slots：`header`、默认、`footer`。",
              ],
              [
                "`OfficeInspectorPane`",
                "`tabs`、`activeTab`、`presentation`（`\"docked\" | \"overlay-right\" | \"bottom-sheet\"`）、`title`、`scopeLabel`、`closeLabel`",
                "Events：`update:activeTab`、`close`；Slot：默认。",
              ],
              [
                "`OfficeSelectionOverlay`",
                "`label`、`meta`、`accent`、`sampleText`、`compact`、`inline`、`actions`、`activeIds`、`disabled`",
                "Event：`action` (`[id: string]`)；Slot：默认。",
              ],
              [
                "`OfficeStatusBar`",
                "`page`、`totalPages`、`status`、`fileName`、`error`、`warning`、`busy`、`leftItems`、`statusBadge`、`statusOk`、`viewModes`、`activeViewMode`、`zoom`、`minZoom`（`30`）、`maxZoom`（`200`）、`zoomStep`（`10`）、`isMobile`、`showNavToggle`、`showInspectorToggle`",
                "Events：`update:activeViewMode`、`update:zoom`、`fit`、`toggle-nav`、`toggle-inspector`；Slots：`start`、`end`。",
              ],
              [
                "`OfficeFindBar`",
                "`query`、`status`、`activeIndex`、`resultCount`、`placeholder`、`inputTestId`、`disabled`、`caseSensitive`、`wholeWord`、`regex`、`showReplace`、`replacement`、`replaceDisabled`、`replaceAllDisabled`、`replaceStatus`",
                "Events：`update:query`、`update:caseSensitive`、`update:wholeWord`、`update:regex`、`update:replacement`、`next`、`previous`、`close`、`replace`、`replaceAll`；Expose：`focus()`、`focusReplace()`。",
              ],
              [
                "`OfficeToastProvider` / `useOfficeToast`",
                "`duration`（`5000`）、`limit`、`label`、`closeLabel`、`position`（`\"bottom-right\"`）、`disableSwipe`",
                "`useOfficeToast()` 返回 `add`、`close`、`update`、`promise`、`success`、`error`、`warning`、`info`、`loading`。",
              ],
              [
                "`useViewerKeys`",
                "`options: { pageNavigation?, zoom?, search?, escape?, mode?, onCommand }`",
                "返回 `ViewerKeyboard`（含 `onKeydown(event)`）；在输入框等可编辑元素里自动跳过快捷键，并导出 `VIEWER_KEYBOARD_SHORTCUTS`、`resolveViewerKeyCommand`、`isEditableViewerTarget`。",
              ],
              [
                "`useFileDrop`",
                "`options: { accept, onFile, onReject?, enabled? }`",
                "返回 `{ isDragOver, isSupportedFile, onDragEnter, onDragOver, onDragLeave, onDrop, reset }`；配套 `FILE_DROP_OUTLINE`、`fileDropExtension`、`isSupportedDropFile`。",
              ],
            ],
          },
        ],
      },
    ],
  },
]
