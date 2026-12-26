export interface OfdRectMm {
  x: number
  y: number
  width: number
  height: number
}

export interface OfdRectPx {
  x: number
  y: number
  width: number
  height: number
}

/** 6-parameter affine matrix [a, b, c, d, e, f] mapping (x, y) -> (a*x + c*y + e, b*x + d*y + f) */
export type OfdCtm = readonly [number, number, number, number, number, number]

export interface OfdCtmDecomposition {
  translateX: number
  translateY: number
  scaleX: number
  scaleY: number
  rotationDeg: number
  skewXDeg: number
}

export interface OfdColor {
  r: number
  g: number
  b: number
  a: number
  css: string
}

export type OfdPathCommand =
  | { type: "M"; x: number; y: number }
  | { type: "L"; x: number; y: number }
  | { type: "Q"; x1: number; y1: number; x: number; y: number }
  | { type: "B"; x1: number; y1: number; x2: number; y2: number; x: number; y: number }
  | {
      type: "A"
      rx: number
      ry: number
      rotation: number
      largeArcFlag: number
      sweepFlag: number
      x: number
      y: number
    }
  | { type: "C" }

export interface OfdClipArea {
  kind: "path" | "rect"
  boundaryMm?: OfdRectMm
  ctm?: OfdCtm
  commands?: OfdPathCommand[]
  svgPath?: string
}

export interface OfdCGTransform {
  codePosition: number
  codeCount: number
  glyphCount: number
  glyphs: number[]
  resolvedText?: string
}

export interface OfdTextCode {
  x: number
  y: number
  deltaX: number[]
  deltaY: number[]
  text: string
}

export interface OfdTextObject {
  kind: "text"
  id: string
  layerId?: string
  boundaryMm: OfdRectMm
  ctm?: OfdCtm
  effectiveCtm?: OfdCtm
  clips: OfdClipArea[]
  fontId?: string
  fontFamily?: string
  sizeMm: number
  weight?: number
  italic?: boolean
  hScale?: number
  fillColor?: OfdColor
  strokeColor?: OfdColor
  stroke?: boolean
  fill?: boolean
  lineWidthMm?: number
  textCodes: OfdTextCode[]
  cgTransforms: OfdCGTransform[]
  text: string
  redacted?: boolean
}

export interface OfdPathObject {
  kind: "path"
  id: string
  layerId?: string
  boundaryMm: OfdRectMm
  ctm?: OfdCtm
  effectiveCtm?: OfdCtm
  clips: OfdClipArea[]
  stroke: boolean
  fill: boolean
  lineWidthMm: number
  strokeColor?: OfdColor
  fillColor?: OfdColor
  lineCap?: "butt" | "round" | "square"
  lineJoin?: "miter" | "round" | "bevel"
  dashPattern?: number[]
  dashOffset?: number
  abbreviatedData: string
  commands: OfdPathCommand[]
  svgPath: string
}

export interface OfdImageObject {
  kind: "image"
  id: string
  layerId?: string
  boundaryMm: OfdRectMm
  ctm?: OfdCtm
  effectiveCtm?: OfdCtm
  clips: OfdClipArea[]
  resourceId: string
  mimeType?: string
  bytes?: Uint8Array
  dataUrl?: string
  widthPx?: number
  heightPx?: number
}

export type OfdGraphicObject = OfdTextObject | OfdPathObject | OfdImageObject

export type OfdLayerZOrder = "Background" | "Body" | "Foreground"

export interface OfdLayer {
  id: string
  type: OfdLayerZOrder
  ctm?: OfdCtm
  objects: OfdGraphicObject[]
}

export interface OfdTemplatePage {
  id: string
  name?: string
  zOrder: OfdLayerZOrder
  baseLoc: string
  widthMm: number
  heightMm: number
  layers: OfdLayer[]
}

export interface OfdPage {
  id: string
  pageIndex: number
  baseLoc: string
  widthMm: number
  heightMm: number
  applicationBoxMm?: OfdRectMm
  contentBoxMm?: OfdRectMm
  templateRefs: Array<{ templateId: string; zOrder: OfdLayerZOrder }>
  layers: OfdLayer[]
  texts: string[]
  pathCount: number
  imageCount: number
  cgTransformCount: number
  usesTemplateId?: string
}

export interface OfdFontResource {
  id: string
  fontName: string
  familyName?: string
  charset?: string
  fontFilePath?: string
  fontFileBytes?: Uint8Array
}

export interface OfdMediaResource {
  id: string
  type: string
  format: string
  mediaFilePath: string
  mimeType: string
  bytes?: Uint8Array
  dataUrl?: string
  widthPx?: number
  heightPx?: number
}

export interface OfdOutlineItem {
  title: string
  pageId?: string
  pageIndex?: number
  topMm?: number
  children: OfdOutlineItem[]
}

export interface OfdCustomTagEntry {
  typeId: string
  namespace?: string
  fileLoc: string
  fields: Record<string, string>
  rawXml: string
}

export interface OfdAttachment {
  id: string
  name: string
  format?: string
  size?: number
  fileLoc: string
  bytes?: Uint8Array
}

export type OfdAnnotationType =
  | "Highlight"
  | "Underline"
  | "Rect"
  | "Arrow"
  | "Freehand"
  | "Comment"
  | "FreeText"
  | "Stamp"
  | "Redact"
  | "Link"
  | "Path"
  | "Watermark"

export interface OfdAnnotation {
  id: string
  type: OfdAnnotationType | (string & {})
  pageIndex: number
  pageId?: string
  boundaryMm: OfdRectMm
  remark?: string
  creator?: string
  lastModDate?: string
  color?: string
  dataUrl?: string
  pointsMm?: Array<{ x: number; y: number }>
  subtype?: string
  parameters?: Record<string, string>
  isNew?: boolean
}

export type OfdSealPictureType = "png" | "gif" | "bmp" | "jpg" | "jpeg" | "svg" | "ofd" | "unknown"

export interface OfdSealStampAnnot {
  id: string
  pageRef?: string
  pageIndex: number
  boundaryMm: OfdRectMm
}

export type OfdSealVerificationStatus = "verified" | "invalid" | "untrusted" | "unknown"

export interface OfdSealVerificationInput {
  seal: OfdSealInfo
  signatureXmlBytes?: Uint8Array
  sealBytes?: Uint8Array
  signedValueBytes?: Uint8Array
  doc: OfdDocument
}

export interface OfdSealVerificationResult {
  status: OfdSealVerificationStatus
  signerName?: string
  issuerName?: string
  reason?: string
  verifiedAt?: string
}

export type OfdSealVerifier = (
  input: OfdSealVerificationInput,
) => Promise<OfdSealVerificationResult> | OfdSealVerificationResult

export interface OfdSealInfo {
  signId: string
  type: string
  providerName?: string
  providerVersion?: string
  company?: string
  signatureMethod?: string
  signatureDateTime?: string
  signaturePath: string
  sealPath?: string
  signedValuePath?: string
  esId?: string
  sealName?: string
  sealTypeCode?: number
  validStart?: string
  validEnd?: string
  createDate?: string
  pictureType: OfdSealPictureType
  pictureWidth?: number
  pictureHeight?: number
  pictureBytes?: Uint8Array
  pictureDataUrl?: string
  /** Populated when pictureType === "ofd" (recursive nested vector seal, depth <= 2). */
  nestedOfd?: OfdDocument
  stampAnnots: OfdSealStampAnnot[]
  /** Always structural-only: no SM2/SM3 CA cryptographic verification is performed. */
  verificationLevel: "structural-only"
  structuralDigests: Record<string, string>
  pageIndex: number
  boundaryMm: OfdRectMm
}

export interface OfdDocInfo {
  docId?: string
  title?: string
  author?: string
  subject?: string
  creator?: string
  creationDate?: string
  modDate?: string
  keywords?: string[]
}

export interface OfdDocument {
  version: string
  docType: string
  docRootPath: string
  signaturesPath?: string
  annotationsPath?: string
  customTagsPath?: string
  attachmentsPath?: string
  docInfo: OfdDocInfo
  defaultPageAreaMm: OfdRectMm
  fonts: Record<string, OfdFontResource>
  medias: Record<string, OfdMediaResource>
  templates: Record<string, OfdTemplatePage>
  pages: OfdPage[]
  outlines: OfdOutlineItem[]
  customTagEntries: OfdCustomTagEntry[]
  /** Flattened key/value map across all custom tags (e.g. eInvoice InvoiceNo, TotalInclTax). */
  customTags: Record<string, string>
  attachments: OfdAttachment[]
  annotations: OfdAnnotation[]
  seals: OfdSealInfo[]
  /** Convenience alias: alias of `seals` for checking `signs.length === 0`. */
  signs: OfdSealInfo[]
  verificationLevel: "structural-only"
  immutablePartSha256: Record<string, string>
  /** Exact raw bytes of every ZIP entry captured at parse time for byte-identical incremental saves. */
  rawEntries: Record<string, Uint8Array>
  /** Sub-OFD recursion depth (0 = root document). */
  recursionDepth: number
  /** Whether any page content has been mutated in memory. */
  contentMutated?: boolean
  /** Map of pageIndex -> objectId -> updated text (for rewrite export). */
  textEdits?: Record<number, Record<string, string>>
  /** List of physical redactions pending/applied for rewrite export. */
  redactions?: Array<{ pageIndex: number; boundaryMm: OfdRectMm; color?: string }>
  warnings: string[]
}

export type OfdSaveMode = "incremental" | "rewrite"

export interface OfdExportOptions {
  mode?: OfdSaveMode
}

export interface OfdParseOptions {
  depth?: number
  maxDepth?: number
  maxEntries?: number
  maxSingleEntryBytes?: number
  maxTotalUncompressedBytes?: number
  resolveFonts?: boolean
}

export interface OfdSearchHit {
  pageIndex: number
  objectId: string
  matchText: string
  context: string
  boundaryMm: OfdRectMm
  startOffset: number
  endOffset: number
}
