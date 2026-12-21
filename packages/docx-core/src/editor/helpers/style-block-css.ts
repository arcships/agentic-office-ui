// Paragraph border style-to-CSS conversion helpers.
// Upstream editor.tsx: lines 15036-15079.

import type {
  NumberingDefinitionSet,
  ParagraphAlignment,
  ParagraphBorderSet,
  ParagraphBorderStyle,
  ParagraphNode,
  ParagraphStyle,
  TableBorderStyle
} from "../../engine/types";
import { pointsToPixels } from "./ooxml-helpers";
import {
  normalizeBorderType,
  paragraphBorderVisible,
  tableBorderToCss
} from "./table-utils";
import { resolveListParagraphIndent } from "./xml-parsing-extra";

const JUSTIFIED_ALIGNMENTS = new Set<ParagraphAlignment>([
  "justify",
  "both",
  "distribute",
  "thaiDistribute"
]);

/** Map an OOXML `w:jc` value to a CSS `text-align` keyword. */
function paragraphAlignmentToCss(
  align: ParagraphAlignment | undefined
): string | undefined {
  if (!align) {
    return undefined;
  }
  if (JUSTIFIED_ALIGNMENTS.has(align)) {
    return "justify";
  }
  if (align === "low") {
    return "left";
  }
  return align;
}

export function isJustifiedAlignment(
  align: ParagraphAlignment | undefined
): boolean {
  return align !== undefined && JUSTIFIED_ALIGNMENTS.has(align);
}

/** CSS for paragraph direction/RTL plus extended alignment values. */
function paragraphDirectionStyle(
  style: ParagraphStyle | undefined
): Record<string, string | undefined> {
  if (!style?.direction) {
    return {};
  }
  return {
    direction: style.direction,
    unicodeBidi: "embed"
  };
}

export function paragraphTypographyStyle(
  style: ParagraphStyle | undefined
): Record<string, string | undefined> {
  return {
    textAlign: paragraphAlignmentToCss(style?.align),
    ...paragraphDirectionStyle(style)
  };
}

export function paragraphBorderToCss(
  border: ParagraphBorderStyle | undefined
): string | undefined {
  return tableBorderToCss(border as TableBorderStyle | undefined);
}

export function paragraphBorderPaddingPx(
  border: ParagraphBorderStyle | undefined
): number | undefined {
  const type = normalizeBorderType(border?.type);
  if (!type || type === "none" || type === "nil") {
    return undefined;
  }

  return pointsToPixels(border?.spacePt);
}

export function paragraphBorderStrokeWidthPx(
  border: ParagraphBorderStyle | undefined
): number {
  const type = normalizeBorderType(border?.type);
  if (!type || type === "none" || type === "nil") {
    return 0;
  }

  const sizeEighthPt = border?.sizeEighthPt;
  return Number.isFinite(sizeEighthPt) && (sizeEighthPt as number) > 0
    ? Math.max(0.5, Number(((sizeEighthPt as number) / 6).toFixed(2)))
    : 1;
}

export function paragraphBorderInsetPx(
  border: ParagraphBorderStyle | undefined
): number {
  const type = normalizeBorderType(border?.type);
  if (!type || type === "none" || type === "nil") {
    return 0;
  }

  return (
    paragraphBorderStrokeWidthPx(border) +
    (paragraphBorderPaddingPx(border) ?? 0)
  );
}

function paragraphBorderEdgeSignature(
  border: ParagraphBorderStyle | undefined
): string {
  if (!paragraphBorderVisible(border)) {
    return "none";
  }
  const type = normalizeBorderType(border?.type) ?? "single";
  const width = paragraphBorderStrokeWidthPx(border);
  const color = (border?.color ?? "").trim().toLowerCase();
  const space =
    Number.isFinite(border?.spacePt) && (border?.spacePt as number) >= 0
      ? Math.round((border?.spacePt as number) * 100) / 100
      : 0;
  return `${type}|${width}|${color}|${space}`;
}

function paragraphBorderSetSignature(
  borders: ParagraphBorderSet | undefined
): string | undefined {
  if (!borders) {
    return undefined;
  }
  const hasBoxBorder =
    paragraphBorderVisible(borders.top) ||
    paragraphBorderVisible(borders.right) ||
    paragraphBorderVisible(borders.bottom) ||
    paragraphBorderVisible(borders.left);
  if (!hasBoxBorder) {
    return undefined;
  }
  return [
    paragraphBorderEdgeSignature(borders.top),
    paragraphBorderEdgeSignature(borders.right),
    paragraphBorderEdgeSignature(borders.bottom),
    paragraphBorderEdgeSignature(borders.left),
    paragraphBorderEdgeSignature(borders.between)
  ].join(";");
}

/**
 * Return true when two consecutive paragraphs share identical paragraph border
 * settings and horizontal indents so Word merges their outer border box
 * (ECMA-376 Part 1 §17.3.1.24).
 */
export function paragraphsMergeBorders(
  first: ParagraphNode | undefined,
  second: ParagraphNode | undefined,
  numberingDefinitions?: NumberingDefinitionSet
): boolean {
  if (!first || !second) {
    return false;
  }
  const firstSig = paragraphBorderSetSignature(first.style?.borders);
  if (!firstSig) {
    return false;
  }
  const secondSig = paragraphBorderSetSignature(second.style?.borders);
  if (firstSig !== secondSig) {
    return false;
  }
  const firstIndent = resolveListParagraphIndent(first, numberingDefinitions);
  const secondIndent = resolveListParagraphIndent(second, numberingDefinitions);
  return (
    (firstIndent?.leftTwips ?? 0) === (secondIndent?.leftTwips ?? 0) &&
    (firstIndent?.rightTwips ?? 0) === (secondIndent?.rightTwips ?? 0)
  );
}
