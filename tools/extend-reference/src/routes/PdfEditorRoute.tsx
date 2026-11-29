import * as React from "react";

import { PDFEditor } from "@/components/extend/pdf-editor";

/**
 * Upstream docs composition for `/docs/components/pdf-editor`.
 *
 * Source of truth: `apps/v4/components/pdf-editor-docs.tsx:100`
 * (`PdfEditorDemo`) -> `pdf-editor-preview-client.tsx` (`PdfEditorPreviewClient`).
 *
 * The docs page shell and the usage code block are page scaffolding and stay
 * out of the product region; the preview card box is reproduced so both sides
 * hand the editor the same available width (see
 * `docs/testing/ui-parity-routes.md`).
 */
function readParam(params: URLSearchParams, name: string): string | null {
  const value = params.get(name);
  return value === null || value.trim() === "" ? null : value;
}

export function PdfEditorRoute(): React.ReactElement {
  const params = new URLSearchParams(window.location.search);
  const doc = readParam(params, "doc") ?? "/fixtures/sample.pdf";

  return (
    <div className="route-shell">
      <div
        data-slot="component-preview"
        className="group relative flex flex-col overflow-hidden rounded-xl border"
      >
        <PDFEditor
          src={doc}
          fileName="attention-is-all-you-need.pdf"
          className="h-[720px]"
          defaultZoom="fit-width"
          defaultMode="annotate"
          annotationAuthor="Extend"
        />
      </div>
    </div>
  );
}
