import * as React from "react";

import { FileThumbnail } from "../vendor/extend/file-thumbnail";
import { FileUpload } from "../vendor/extend/file-upload";
import { fixtureDocument } from "../fixtures";

const png = fixtureDocument("png");
const pdf = fixtureDocument("pdf");

/** Structural/behavioural reference for `/file-components`. */
export function FileComponentsRoute(): React.ReactElement {
  return (
    <div className="route-shell" style={{ maxWidth: "none", padding: 17 }}>
      <div
        data-slot="component-preview"
        className="grid grid-cols-2 gap-6 overflow-hidden rounded-xl border bg-background p-6"
      >
        <div className="min-w-0">
          <FileUpload />
        </div>
        <div className="flex items-start gap-4">
          <FileThumbnail file={{ name: pdf.name, type: pdf.type }} className="size-24" />
          <FileThumbnail
            file={{ name: png.name, type: png.type }}
            className="size-24"
            previewImageUrl={png.asset}
          />
        </div>
      </div>
    </div>
  );
}
