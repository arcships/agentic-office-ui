import * as React from "react";

import { SchemaBuilderPanel } from "@/components/extend/schema-builder";

/**
 * Upstream docs composition for `/docs/components/schema-builder`.
 *
 * Structural/behavioural reference only: upstream uses dnd-kit + @pierre/diffs;
 * our implementation is a Vue form/JSON builder. No pixel gate.
 */
export function SchemaBuilderRoute(): React.ReactElement {
  return (
    <div className="route-shell" style={{ maxWidth: "none", padding: 17 }}>
      <div
        data-slot="component-preview"
        className="relative overflow-hidden rounded-xl border"
        style={{ height: 720 }}
      >
        <SchemaBuilderPanel className="h-full" />
      </div>
    </div>
  );
}
