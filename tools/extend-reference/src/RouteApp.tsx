import * as React from "react";

import { CsvViewerRoute } from "./routes/CsvViewerRoute";
import { FileComponentsRoute } from "./routes/FileComponentsRoute";
import { FileSystemRoute } from "./routes/FileSystemRoute";
import { DocxEditorRoute } from "./routes/DocxEditorRoute";
import { DocxViewerRoute } from "./routes/DocxViewerRoute";
import { PdfEditorRoute } from "./routes/PdfEditorRoute";
import { PdfViewerRoute } from "./routes/PdfViewerRoute";
import { PptxViewerRoute } from "./routes/PptxViewerRoute";
import { SchemaBuilderRoute } from "./routes/SchemaBuilderRoute";
import { XlsxEditorRoute } from "./routes/XlsxEditorRoute";
import { XlsxViewerRoute } from "./routes/XlsxViewerRoute";

/** Query contract shared with `tools/parity-fixtures/routes.json`. */
export type RouteId = "pdf-viewer" | "pdf-editor" | "docx-viewer" | "docx-editor" | "pptx-viewer" | "xlsx-viewer" | "xlsx-editor" | "csv-viewer" | "file-components" | "file-system" | "schema-builder";

const routes: Record<RouteId, React.ComponentType> = {
  "pdf-viewer": PdfViewerRoute,
  "pdf-editor": PdfEditorRoute,
  "docx-viewer": DocxViewerRoute,
  "docx-editor": DocxEditorRoute,
  "pptx-viewer": PptxViewerRoute,
  "xlsx-viewer": XlsxViewerRoute,
  "xlsx-editor": XlsxEditorRoute,
  "csv-viewer": CsvViewerRoute,
  "file-components": FileComponentsRoute,
  "file-system": FileSystemRoute,
  "schema-builder": SchemaBuilderRoute,
};

export function RouteApp(): React.ReactElement {
  const params = new URLSearchParams(window.location.search);
  const routeId = (params.get("route") ?? "pdf-viewer") as RouteId;
  const theme = params.get("theme") === "dark" ? "dark" : "light";

  // Upstream dark mode is the `.dark` class variant (next-themes
  // attribute="class"), applied on <html> exactly like the docs site.
  React.useLayoutEffect(() => {
    document.documentElement.classList.toggle("dark", theme === "dark");
    document.documentElement.style.colorScheme = theme;
    document.documentElement.dataset.parityRoute = routeId;
    document.documentElement.dataset.parityTheme = theme;
  }, [routeId, theme]);

  const Route = routes[routeId];
  if (!Route) {
    return (
      <p style={{ padding: 24 }}>
        Unknown route “{routeId}”. Known routes: {Object.keys(routes).join(", ")}.
      </p>
    );
  }

  return <Route />;
}
