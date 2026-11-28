import * as React from "react";

import { DocxViewerPreview } from "@/components/extend/docx-viewer";

/**
 * Upstream docs composition for `/docs/components/docx-viewer`.
 *
 * The docs page's code/props scaffolding is excluded; the product region is
 * the upstream `DocxViewerPreview` inside the same 1200px/24px route shell as
 * the PDF route. The fixture and theme come from the query contract.
 */
export function DocxViewerRoute(): React.ReactElement {
  const params = new URLSearchParams(window.location.search);
  const doc = params.get("doc") || "/fixtures/docx-viewer.docx";
  const dark = params.get("theme") === "dark";
  const zoom = Number(params.get("zoom") ?? "100");
  const defaultZoom = Number.isFinite(zoom) ? zoom : 100;
  const height = params.get("height") ?? "702";
  const [isDark, setIsDark] = React.useState(dark);

  React.useEffect(() => {
    setIsDark(dark);
  }, [dark]);

  return (
    <div className="route-shell" style={{ maxWidth: "none", padding: 17 }}>
      <div
        data-slot="component-preview"
        className="group relative flex flex-col overflow-hidden rounded-xl border"
      >
        <div style={{ height: `${height}px` }}>
          <DocxViewerPreview
            src={doc}
            fileName="docx-viewer.docx"
            className="h-full"
            defaultZoom={defaultZoom}
            isDark={isDark}
            onIsDarkChange={setIsDark}
            showDownload={false}
            showUpload={false}
          />
        </div>
      </div>
    </div>
  );
}
