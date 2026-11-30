/*
 * DOCX editor chrome study (issue #277): full upstream editor, clipped to the
 * app bar + format row (plus open popups/dialogs when a state opens one).
 */
import * as React from "react";

import { DocxEditorPreview } from "../upstream/components/extend/docx-editor";

export function DocxEditorStudy(): React.ReactElement {
  const params = new URLSearchParams(window.location.search);
  const theme = params.get("theme") === "dark" ? "dark" : "light";
  const review = params.get("doc") === "review";
  const comments = params.get("doc") === "comments";
  const src = review
    ? "/fixtures/review-threads.docx"
    : comments
      ? "/fixtures/review-comments.docx"
      : "/fixtures/docx-viewer.docx";
  const [isDark, setIsDark] = React.useState(theme === "dark");

  React.useEffect(() => setIsDark(theme === "dark"), [theme]);
  React.useEffect(() => { document.documentElement.dataset.studyReady = "true"; }, []);

  return (
    <main className="docx-study-surface">
      <section className="docx-study-stage" data-study-stage data-study-frame>
        <div className="docx-study-editor">
          <DocxEditorPreview
            className="h-full"
            fileName={review ? "review-threads.docx" : comments ? "review-comments.docx" : "docx-viewer.docx"}
            isDark={isDark}
            onIsDarkChange={setIsDark}
            src={src}
          />
        </div>
      </section>
    </main>
  );
}
