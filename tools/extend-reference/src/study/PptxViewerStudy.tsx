/* PPTX viewer chrome study (issue #281). */
import * as React from "react";

import { PptxViewerPreview } from "../upstream/components/extend/pptx-viewer";

export function PptxViewerStudy(): React.ReactElement {
  const params = new URLSearchParams(window.location.search);
  const theme = params.get("theme") === "dark" ? "dark" : "light";
  const [isDark, setIsDark] = React.useState(theme === "dark");
  React.useEffect(() => setIsDark(theme === "dark"), [theme]);
  React.useEffect(() => { document.documentElement.dataset.studyReady = "true"; }, []);
  return (
    <main className="pptx-study-surface">
      <section className="pptx-study-stage" data-study-stage data-study-frame>
        <div className="pptx-study-viewer">
          <PptxViewerPreview
            className="h-full"
            fileName="pptx-viewer.pptx"
            defaultZoom={100}
            defaultThumbnailSidebarOpen={false}
            showDownload
            showUpload
            src="/fixtures/pptx-viewer.pptx"
          />
        </div>
      </section>
    </main>
  );
}
