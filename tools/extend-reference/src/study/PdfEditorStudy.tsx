import * as React from "react";
import { PDFEditor } from "../upstream/components/extend/pdf-editor";

export function PdfEditorStudy(): React.ReactElement {
  const params = new URLSearchParams(window.location.search);
  const theme = params.get("theme") === "dark" ? "dark" : "light";
  React.useEffect(() => { document.documentElement.dataset.studyReady = "true"; }, []);
  return (
    <main className="pdf-study-surface">
      <section className="pdf-study-stage" data-study-stage data-study-frame>
        <div className="pdf-study-editor">
          <PDFEditor
            src="/fixtures/sample.pdf"
            fileName="sample.pdf"
            className="h-full"
            defaultZoom="fit-width"
            defaultMode="annotate"
            annotationAuthor="Extend"
          />
        </div>
      </section>
    </main>
  );
}
