/*
 * XLSX sheet-tabs study (issue #273).
 *
 * The full upstream editor is mounted so WorkbookSheetTabs gets the real
 * workbook/sheets; captures clip only the tab strip (plus the hover preview
 * when one is open).
 */
import * as React from "react";

import { XlsxEditorPreview } from "../upstream/components/extend/xlsx-editor";

export function XlsxTabsStudy(): React.ReactElement {
  const params = new URLSearchParams(window.location.search);
  const theme = params.get("theme") === "dark" ? "dark" : "light";
  const overflow = params.get("doc") === "overflow";
  const [isDark, setIsDark] = React.useState(theme === "dark");

  React.useEffect(() => {
    setIsDark(theme === "dark");
  }, [theme]);

  React.useEffect(() => {
    document.documentElement.dataset.studyReady = "true";
  }, []);

  return (
    <main className="xlsx-study-surface">
      <section className="xlsx-study-stage xlsx-tabs-study-stage" data-study-stage data-study-frame>
        <div className="xlsx-tabs-study-editor">
          <XlsxEditorPreview
            className="h-full"
            fileName={overflow ? "xlsx-tabs-overflow.xlsx" : "xlsx-editor-study.xlsx"}
            isDark={isDark}
            onIsDarkChange={setIsDark}
            src={overflow ? "/fixtures/xlsx-tabs-overflow.xlsx" : "/fixtures/xlsx-editor-study.xlsx"}
          />
        </div>
      </section>
    </main>
  );
}
