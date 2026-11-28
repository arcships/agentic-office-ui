import * as React from "react";

import { PptxViewerPreview } from "@/components/extend/pptx-viewer";

/**
 * Upstream docs composition for `/docs/components/pptx-viewer`.
 *
 * Excludes the docs code/props scaffolding; the product region is the upstream
 * `PptxViewerPreview` in the same route shell contract as the PDF/DOCX routes.
 * The fixture, zoom and initial slide come from the query.
 */
export function PptxViewerRoute(): React.ReactElement {
  const params = new URLSearchParams(window.location.search);
  const src = params.get("doc") || "/fixtures/pptx-viewer.pptx";
  const zoom = Number(params.get("zoom") ?? "100");
  const defaultZoom = Number.isFinite(zoom) ? zoom : 100;
  const height = params.get("height") ?? "708";

  return (
    <div className="route-shell" style={{ maxWidth: "none", padding: 24 }}>
      <div
        data-slot="component-preview"
        className="group relative flex flex-col overflow-hidden rounded-xl border"
      >
        <div style={{ height: `${height}px` }}>
          <PptxViewerPreview
            src={src}
            fileName="pptx-viewer.pptx"
            className="h-full"
            defaultZoom={defaultZoom}
            defaultThumbnailSidebarOpen={false}
            showDownload={false}
            showUpload={false}
          />
        </div>
      </div>
    </div>
  );
}
