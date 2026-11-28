import * as React from "react";

import { CsvViewer } from "@/components/extend/csv-viewer";

/**
 * Upstream docs composition for `/docs/components/csv-tsv-viewer`.
 *
 * The Glide canvas is an implementation difference from our DOM table; this
 * route is for structural/behavioural comparison, not a pixel gate. The same
 * CSV text is used by both sides.
 */
export function CsvViewerRoute(): React.ReactElement {
  const params = new URLSearchParams(window.location.search);
  const src = params.get("doc") || "/fixtures/csv-viewer.csv";
  const height = Number(params.get("height") ?? "560");
  const [data, setData] = React.useState("");

  React.useEffect(() => {
    let alive = true;
    fetch(src)
      .then((response) => response.text())
      .then((text) => {
        if (alive) setData(text);
      });
    return () => {
      alive = false;
    };
  }, [src]);

  return (
    <div className="route-shell" style={{ maxWidth: "none", padding: 17 }}>
      <div
        data-slot="component-preview"
        className="group relative flex flex-col overflow-hidden rounded-xl border"
      >
        <div style={{ height: `${Number.isFinite(height) ? height : 560}px` }}>
          <CsvViewer data={data} search className="h-full" />
        </div>
      </div>
    </div>
  );
}
