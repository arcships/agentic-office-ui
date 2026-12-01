import * as React from "react";
import { SchemaBuilderPanel } from "../upstream/components/extend/schema-builder";

export function SchemaParityStudy(): React.ReactElement {
  const params = new URLSearchParams(window.location.search);
  const theme = params.get("theme") === "dark" ? "dark" : "light";
  const state = params.get("state") || "default";
  React.useEffect(() => { document.documentElement.dataset.studyReady = "true"; }, []);
  return (
    <main className="schema-study-surface">
      <div className="schema-study-panel" data-study-stage>
        <SchemaBuilderPanel
          className="h-full"
          defaultSchema={state === "empty" ? { properties: [] } : undefined}
          theme={theme}
        />
      </div>
    </main>
  );
}
