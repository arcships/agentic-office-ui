import * as React from "react";

import { XlsxEditorPreview } from "@/components/extend/xlsx-editor";

/** Upstream docs composition for `/docs/components/xlsx-editor`. */
export function XlsxEditorRoute(): React.ReactElement {
  const params = new URLSearchParams(window.location.search);
  const src = params.get("doc") || "/fixtures/xlsx-viewer.xlsx";
  const dark = params.get("theme") === "dark";
  const height = params.get("height") ?? "626";
  const [isDark, setIsDark] = React.useState(dark);

  React.useEffect(() => setIsDark(dark), [dark]);

  return (
    <div className="route-shell" style={{ maxWidth: "none", padding: 17 }}>
      <div
        data-slot="component-preview"
        className="group relative flex flex-col overflow-hidden rounded-xl border"
      >
        <div style={{ height: `${height}px` }}>
          <XlsxEditorPreview
            src={src}
            fileName="xlsx-viewer.xlsx"
            className="h-full"
            isDark={isDark}
            onIsDarkChange={setIsDark}
          />
        </div>
      </div>
    </div>
  );
}
