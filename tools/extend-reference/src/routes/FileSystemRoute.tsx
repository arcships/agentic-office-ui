import * as React from "react";

import { FileSystem, type FileSystemItem } from "@/components/extend/file-system";

const ITEMS: FileSystemItem[] = [
  { kind: "folder", path: "contracts/" },
  { kind: "file", path: "contracts/master-services-agreement.pdf", contentType: "application/pdf", size: 248_000 },
  { kind: "file", path: "contracts/vendor-terms.docx", contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", size: 38_000 },
  { kind: "folder", path: "invoices/" },
  { kind: "file", path: "invoices/2026-01.pdf", contentType: "application/pdf", size: 88_000 },
  { kind: "file", path: "invoices/2026-02.pdf", contentType: "application/pdf", size: 91_000 },
  { kind: "file", path: "invoices/2026-03.pdf", contentType: "application/pdf", size: 93_000 },
  { kind: "file", path: "brand-assets.pdf", contentType: "application/pdf", size: 1_240_000 },
  { kind: "file", path: "notes.txt", contentType: "text/plain", size: 1_200 },
];

/**
 * Upstream docs composition for `/docs/components/file-system`.
 *
 * Structural/behavioural reference only: the upstream tree uses @pierre/trees
 * while our implementation is a Vue tree. No pixel gate.
 */
export function FileSystemRoute(): React.ReactElement {
  return (
    <div className="route-shell" style={{ maxWidth: "none", padding: 17 }}>
      <div
        data-slot="component-preview"
        className="relative overflow-hidden rounded-xl border"
        style={{ height: 620 }}
      >
        <FileSystem items={ITEMS} title="Files" defaultView="icons" />
      </div>
    </div>
  );
}
