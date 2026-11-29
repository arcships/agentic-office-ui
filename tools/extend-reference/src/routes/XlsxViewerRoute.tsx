import * as React from "react";

import { XlsxViewerPreview } from "@/components/extend/xlsx-viewer";

/**
 * Upstream docs composition for `/docs/components/xlsx-viewer`.
 *
 * Excludes the docs code/props scaffolding; the product region is the upstream
 * `XlsxViewerPreview` in the shared route shell. The fixture, zoom and theme
 * come from the query.
 */
export function XlsxViewerRoute(): React.ReactElement {
  const params = new URLSearchParams(window.location.search);
  const src = params.get("doc") || "/fixtures/xlsx-viewer.xlsx";
  const dark = params.get("theme") === "dark";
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
          <XlsxViewerPreview
            src={src}
            fileName="xlsx-viewer.xlsx"
            className="h-full"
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
