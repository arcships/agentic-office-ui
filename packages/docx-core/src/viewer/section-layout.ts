import type { DocModel } from "../engine/types";

export interface DocumentLayoutMetrics {
  pageWidthPx: number;
  pageHeightPx: number;
  marginsPx: {
    top: number;
    right: number;
    bottom: number;
    left: number;
  };
  headerDistancePx: number;
  footerDistancePx: number;
  docGridLinePitchPx?: number;
}

export interface DocumentPageBorderEdge {
  cssBorder?: string;
  offsetPx?: number;
  shadow?: boolean;
  /** Normalized `#rrggbb` border colour, when the document specifies one. */
  color?: string;
}

export interface DocumentPageBorders {
  top?: DocumentPageBorderEdge;
  right?: DocumentPageBorderEdge;
  bottom?: DocumentPageBorderEdge;
  left?: DocumentPageBorderEdge;
}

/**
 * Word's default page: US Letter at 96 dpi (12240 × 15840 twips). A document
 * whose section properties omit `w:pgSz` is paginated at this size, matching
 * the Word environment the fidelity oracle was captured in.
 */
export const DEFAULT_DOC_PAGE_WIDTH = 816;
export const DEFAULT_DOC_PAGE_HEIGHT = 1056;
/** Word's default margins: 1 in top/bottom, 1.25 in left/right. */
export const DEFAULT_DOC_PAGE_MARGIN = 96;
export const DEFAULT_DOC_PAGE_SIDE_MARGIN = 120;
/** Word's default header/footer distance: 0.5 in. */
export const DEFAULT_DOC_PAGE_FURNITURE_DISTANCE = 48;
export const TWIPS_PER_PIXEL = 15;

export const DEFAULT_DOCUMENT_LAYOUT: DocumentLayoutMetrics = {
  pageWidthPx: DEFAULT_DOC_PAGE_WIDTH,
  pageHeightPx: DEFAULT_DOC_PAGE_HEIGHT,
  marginsPx: {
    top: DEFAULT_DOC_PAGE_MARGIN,
    right: DEFAULT_DOC_PAGE_SIDE_MARGIN,
    bottom: DEFAULT_DOC_PAGE_MARGIN,
    left: DEFAULT_DOC_PAGE_SIDE_MARGIN
  },
  headerDistancePx: DEFAULT_DOC_PAGE_FURNITURE_DISTANCE,
  footerDistancePx: DEFAULT_DOC_PAGE_FURNITURE_DISTANCE,
  docGridLinePitchPx: undefined
};

export function pageMarginPaddingStyle(
  marginsPx: DocumentLayoutMetrics["marginsPx"]
): {
  paddingTop: string;
  paddingRight: string;
  paddingBottom: string;
  paddingLeft: string;
} {
  return {
    paddingTop: `${marginsPx.top}px`,
    paddingRight: `${marginsPx.right}px`,
    paddingBottom: `${marginsPx.bottom}px`,
    paddingLeft: `${marginsPx.left}px`,
  };
}

/**
 * Origin that floating DOCX images are positioned against.
 *
 * `.docx-page-surface` is the positioned ancestor of every page body: its
 * padding box starts at the page edge (the margins are rendered as padding), so
 * `page`-relative anchors are measured from `left/top = 0` while
 * `margin`/`column`-relative anchors are offset by the page margins.
 */
export interface DocxFloatingPageOriginPx {
  left: number;
  top: number;
  marginLeft: number;
  marginTop: number;
  columnLeft: number;
  columnTop: number;
  pageWidth: number;
}

export function resolveFloatingPageOriginPx(
  pageWidthPx: number | undefined,
  marginsPx?: { top: number; right: number; bottom: number; left: number }
): DocxFloatingPageOriginPx {
  const pageWidth =
    Number.isFinite(pageWidthPx) && (pageWidthPx as number) > 0
      ? Math.max(1, Math.round(pageWidthPx as number))
      : DEFAULT_DOC_PAGE_WIDTH;
  const marginLeft = Number.isFinite(marginsPx?.left)
    ? Math.max(0, Math.round(marginsPx?.left as number))
    : 0;
  const marginTop = Number.isFinite(marginsPx?.top)
    ? Math.max(0, Math.round(marginsPx?.top as number))
    : 0;

  return {
    left: 0,
    top: 0,
    marginLeft,
    marginTop,
    columnLeft: marginLeft,
    columnTop: marginTop,
    pageWidth,
  };
}

export function twipsToPixels(twips?: number): number | undefined {
  if (!Number.isFinite(twips)) {
    return undefined;
  }

  return Math.max(0, Math.round((twips as number) / TWIPS_PER_PIXEL));
}

function readTwipsAttribute(tagXml: string | undefined, attribute: string): number | undefined {
  if (!tagXml) {
    return undefined;
  }

  const match = tagXml.match(new RegExp(`${attribute}="(\\d+)"`, "i"));
  if (!match?.[1]) {
    return undefined;
  }

  const parsed = Number(match[1]);
  return Number.isFinite(parsed) ? parsed : undefined;
}

function readStringAttribute(
  tagXml: string | undefined,
  attribute: string
): string | undefined {
  if (!tagXml) {
    return undefined;
  }

  return tagXml.match(new RegExp(`${attribute}="([^"]+)"`, "i"))?.[1];
}

function resolvePageSizeForOrientation(params: {
  widthPx: number;
  heightPx: number;
  orientation?: string;
}): { widthPx: number; heightPx: number } {
  const normalizedOrientation = params.orientation?.trim().toLowerCase();
  const widthPx = Math.max(1, params.widthPx);
  const heightPx = Math.max(1, params.heightPx);

  if (normalizedOrientation === "landscape" && widthPx < heightPx) {
    return { widthPx: heightPx, heightPx: widthPx };
  }

  if (normalizedOrientation === "portrait" && widthPx > heightPx) {
    return { widthPx: heightPx, heightPx: widthPx };
  }

  return { widthPx, heightPx };
}

function normalizeHexColor(value?: string): string | undefined {
  if (!value) {
    return undefined;
  }

  const normalized = value.trim();
  if (!normalized || normalized.toLowerCase() === "auto") {
    return undefined;
  }

  if (/^[0-9a-fA-F]{6}$/.test(normalized)) {
    return `#${normalized}`;
  }

  if (/^#[0-9a-fA-F]{6}$/.test(normalized)) {
    return normalized;
  }

  return undefined;
}

/**
 * Resolve a document-level page background from the raw `w:background/@w:color`
 * value. Word writes bare six-digit values (for example `FFF2CC`); CSS needs a
 * leading `#`. `auto` and malformed values return `undefined` so callers keep
 * the theme page colour.
 */
export function resolveDocumentBackgroundColor(
  value?: string
): string | undefined {
  return normalizeHexColor(value);
}

function borderTypeToCssStyle(rawType?: string): string | undefined {
  const value = rawType?.trim().toLowerCase();
  if (!value || value === "none" || value === "nil") {
    return undefined;
  }

  if (value === "double") {
    return "double";
  }

  if (
    value === "dashed" ||
    value === "dashsmallgap" ||
    value === "dotdash" ||
    value === "dotdotdash"
  ) {
    return "dashed";
  }

  if (value === "dotted") {
    return "dotted";
  }

  return "solid";
}

function pointsToPixels(points?: number): number | undefined {
  if (!Number.isFinite(points)) {
    return undefined;
  }

  return Math.max(0, Math.round((points as number) * (96 / 72)));
}

function parseSectionPageBorderEdge(
  sectionPropertiesXml: string | undefined,
  edge: "top" | "right" | "bottom" | "left"
): DocumentPageBorderEdge | undefined {
  if (!sectionPropertiesXml) {
    return undefined;
  }

  const bordersXml = sectionPropertiesXml.match(
    /<w:pgBorders\b[\s\S]*?<\/w:pgBorders>/i
  )?.[0];
  if (!bordersXml) {
    return undefined;
  }

  const edgeTag = bordersXml.match(new RegExp(`<w:${edge}\\b[^>]*/?>`, "i"))?.[0];
  if (!edgeTag) {
    return undefined;
  }

  const cssStyle = borderTypeToCssStyle(readStringAttribute(edgeTag, "w:val"));
  if (!cssStyle) {
    return undefined;
  }

  const sizeEighthPt = Number(readStringAttribute(edgeTag, "w:sz"));
  const widthPx =
    Number.isFinite(sizeEighthPt) && sizeEighthPt > 0
      ? Math.max(0.5, Number((sizeEighthPt / 6).toFixed(2)))
      : 1;
  const color =
    normalizeHexColor(readStringAttribute(edgeTag, "w:color")) ?? "#000000";
  const offsetPoints = Number(readStringAttribute(edgeTag, "w:space"));

  return {
    cssBorder: `${widthPx}px ${cssStyle} ${color}`,
    offsetPx: pointsToPixels(offsetPoints) ?? 0,
    shadow:
      readStringAttribute(edgeTag, "w:shadow")?.trim().toLowerCase() === "1" ||
      readStringAttribute(edgeTag, "w:shadow")?.trim().toLowerCase() === "true",
    color,
  };
}

export function parseSectionPageBorders(
  sectionPropertiesXml?: string
): DocumentPageBorders | undefined {
  if (!sectionPropertiesXml || !/<w:pgBorders\b/i.test(sectionPropertiesXml)) {
    return undefined;
  }

  const borders: DocumentPageBorders = {
    top: parseSectionPageBorderEdge(sectionPropertiesXml, "top"),
    right: parseSectionPageBorderEdge(sectionPropertiesXml, "right"),
    bottom: parseSectionPageBorderEdge(sectionPropertiesXml, "bottom"),
    left: parseSectionPageBorderEdge(sectionPropertiesXml, "left"),
  };

  return borders.top || borders.right || borders.bottom || borders.left
    ? borders
    : undefined;
}

export function parseSectionLayout(
  sectionPropertiesXml?: string,
  fallbackLayout: DocumentLayoutMetrics = DEFAULT_DOCUMENT_LAYOUT
): DocumentLayoutMetrics {
  if (!sectionPropertiesXml) {
    return fallbackLayout;
  }

  const pageSizeTag = sectionPropertiesXml.match(/<w:pgSz\b[^>]*>/i)?.[0];
  const pageMarginTag = sectionPropertiesXml.match(/<w:pgMar\b[^>]*>/i)?.[0];
  const docGridTag = sectionPropertiesXml.match(/<w:docGrid\b[^>]*\/?>/i)?.[0];

  const rawPageWidthPx =
    twipsToPixels(readTwipsAttribute(pageSizeTag, "w:w")) ?? fallbackLayout.pageWidthPx;
  const rawPageHeightPx =
    twipsToPixels(readTwipsAttribute(pageSizeTag, "w:h")) ?? fallbackLayout.pageHeightPx;
  const pageSize = resolvePageSizeForOrientation({
    widthPx: rawPageWidthPx,
    heightPx: rawPageHeightPx,
    orientation: readStringAttribute(pageSizeTag, "w:orient"),
  });
  const topMarginPx =
    twipsToPixels(readTwipsAttribute(pageMarginTag, "w:top")) ?? fallbackLayout.marginsPx.top;
  const rightMarginPx =
    twipsToPixels(readTwipsAttribute(pageMarginTag, "w:right")) ?? fallbackLayout.marginsPx.right;
  const bottomMarginPx =
    twipsToPixels(readTwipsAttribute(pageMarginTag, "w:bottom")) ?? fallbackLayout.marginsPx.bottom;
  const leftMarginPx =
    twipsToPixels(readTwipsAttribute(pageMarginTag, "w:left")) ?? fallbackLayout.marginsPx.left;
  const headerDistancePx =
    twipsToPixels(readTwipsAttribute(pageMarginTag, "w:header")) ?? fallbackLayout.headerDistancePx;
  const footerDistancePx =
    twipsToPixels(readTwipsAttribute(pageMarginTag, "w:footer")) ?? fallbackLayout.footerDistancePx;
  // Word only snaps lines to the document grid for explicit grid types.
  // A bare <w:docGrid w:linePitch="..."/> (type "default") stores the pitch
  // but applies no grid, and Word writes that boilerplate into most documents.
  const docGridType = readStringAttribute(docGridTag, "w:type")?.toLowerCase();
  const docGridLinePitchTwips =
    readTwipsAttribute(docGridTag, "w:linePitch") ??
    readTwipsAttribute(docGridTag, "w:line-pitch");
  const docGridLinePitchPx =
    docGridType === "lines" ||
    docGridType === "linesandchars" ||
    docGridType === "snaptochars"
      ? (docGridLinePitchTwips !== undefined
          ? docGridLinePitchTwips / TWIPS_PER_PIXEL
          : undefined) ?? fallbackLayout.docGridLinePitchPx
      : fallbackLayout.docGridLinePitchPx;

  return {
    pageWidthPx: pageSize.widthPx,
    pageHeightPx: pageSize.heightPx,
    marginsPx: {
      top: topMarginPx,
      right: rightMarginPx,
      bottom: bottomMarginPx,
      left: leftMarginPx
    },
    headerDistancePx,
    footerDistancePx,
    docGridLinePitchPx
  };
}

export function resolveDocumentSectionPropertiesXml(model: DocModel): string | undefined {
  return model.metadata.sections?.[0]?.sectionPropertiesXml ?? model.metadata.sectionPropertiesXml;
}

export function resolveDocumentLayout(model: DocModel): DocumentLayoutMetrics {
  return parseSectionLayout(resolveDocumentSectionPropertiesXml(model));
}
