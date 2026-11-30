import * as React from "react";
import { DocxEditorPreview } from "../upstream/components/extend/docx-editor";
export function DocxAnnotationsStudy(): React.ReactElement {
  const params = new URLSearchParams(window.location.search);
  const doc = params.get("doc") || "review-threads.docx";
  const isDark = params.get("theme") === "dark";
  React.useEffect(() => { document.documentElement.dataset.studyReady = "true"; }, []);
  return (
    <main className="docx-annotations-surface">
      <section className="docx-annotations-stage" data-study-stage>
        <div className="docx-annotations-editor">
          <DocxEditorPreview src={`/fixtures/${doc}`} fileName={doc} className="h-full" isDark={isDark} />
        </div>
      </section>
    </main>
  );
}
