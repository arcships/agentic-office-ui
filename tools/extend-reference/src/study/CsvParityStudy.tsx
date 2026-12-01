import * as React from "react";
import { CsvViewer } from "../upstream/components/extend/csv-viewer";

export function CsvParityStudy(): React.ReactElement {
  const params = new URLSearchParams(window.location.search);
  const doc = params.get("doc") || "csv-viewer.csv";
  const state = params.get("state") || "default";
  const [data, setData] = React.useState<string | null>(null);

  React.useEffect(() => {
    let alive = true;
    fetch(`/fixtures/${doc}`)
      .then((response) => response.text())
      .then((text) => {
        if (alive) {
          setData(text);
          document.documentElement.dataset.studyReady = "true";
        }
      })
      .catch(() => {
        if (alive) document.documentElement.dataset.studyError = "fetch";
      });
    return () => { alive = false; };
  }, [doc]);

  return (
    <main className="csv-study-surface" data-study-state={state}>
      <section className="csv-study-stage" data-study-stage>
        <div className="csv-study-viewer">
          {data === null ? <div className="csv-study-loading">Loading</div> : (
            <CsvViewer data={data} search className="h-full" />
          )}
        </div>
      </section>
    </main>
  );
}
