/*
 * XLSX editor chrome study (issue #269, first slice).
 *
 * The full upstream editor is mounted so the toolbar hooks receive the real
 * workbook/selection context; captures clip the app bar + format row + formula
 * row and never compare the grid/tabs.
 */
import * as React from "react";

import { XlsxEditorPreview } from "../upstream/components/extend/xlsx-editor";

const SRC = "/fixtures/xlsx-editor-study.xlsx";

export function XlsxEditorStudy(): React.ReactElement {
  const params = new URLSearchParams(window.location.search);
  const theme = params.get("theme") === "dark" ? "dark" : "light";
  const [isDark, setIsDark] = React.useState(theme === "dark");

  React.useEffect(() => {
    setIsDark(theme === "dark");
  }, [theme]);

  React.useEffect(() => {
    document.documentElement.dataset.studyReady = "true";
  }, []);

  return (
    <main className="xlsx-study-surface">
      <section className="xlsx-study-stage" data-study-stage data-study-frame>
        <div className="xlsx-study-editor">
          <XlsxEditorPreview
            className="h-full"
            fileName="xlsx-editor-study.xlsx"
            isDark={isDark}
            onIsDarkChange={setIsDark}
            src={SRC}
          />
        </div>
      </section>
    </main>
  );
}
