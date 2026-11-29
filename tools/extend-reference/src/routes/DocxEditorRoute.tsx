import * as React from "react";

import { DocxEditorPreview } from "@/components/extend/docx-editor";

/** Upstream docs composition for `/docs/components/docx-editor`. */
export function DocxEditorRoute(): React.ReactElement {
  const params = new URLSearchParams(window.location.search);
  const doc = params.get("doc") || "/fixtures/docx-viewer.docx";
  const dark = params.get("theme") === "dark";
  const height = params.get("height") ?? "702";
  const [isDark, setIsDark] = React.useState(dark);

  React.useEffect(() => setIsDark(dark), [dark]);

  return (
    <div className="route-shell" style={{ maxWidth: "none", padding: 17 }}>
      <div
        data-slot="component-preview"
        className="group relative flex flex-col overflow-hidden rounded-xl border"
      >
        <div style={{ height: `${height}px` }}>
          <DocxEditorPreview
            src={doc}
            fileName="docx-viewer.docx"
            className="h-full"
            isDark={isDark}
            onIsDarkChange={setIsDark}
          />
        </div>
      </div>
    </div>
  );
}
