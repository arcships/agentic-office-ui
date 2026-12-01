import * as React from "react";
import { FileSystem, type FileSystemItem, type FileSystemView } from "../upstream/components/extend/file-system";

export const FS_ITEMS: FileSystemItem[] = [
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

const VIEWS = new Set<FileSystemView>(["icons", "list", "columns", "gallery"]);

export function FileSystemParityStudy(): React.ReactElement {
  const params = new URLSearchParams(window.location.search);
  const state = params.get("state") ?? "default";
  const requested = state.replace(/^view-/, "") as FileSystemView;
  const view: FileSystemView = VIEWS.has(requested) ? requested : "icons";
  React.useEffect(() => { document.documentElement.dataset.studyReady = "true"; }, []);
  return (
    <main className="fs-study-surface">
      <div className="fs-study-panel" data-study-stage>
        <FileSystem
          items={state === "empty" ? [] : FS_ITEMS}
          title="Files"
          defaultView={state === "empty" ? "icons" : view}
        />
      </div>
    </main>
  );
}
