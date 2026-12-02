import type { FileSystemItem } from "@arcships/vue-ui"

/**
 * Reference fixture for `/file-system` in bare mode (#348).
 *
 * Mirrors the pinned reference route
 * (`tools/extend-reference/src/routes/FileSystemRoute.tsx`): four root entries —
 * two folders and two files — with the same names, MIME types and byte sizes.
 * The reference supplies no timestamps, so `updatedAt` stays unset here rather
 * than being invented for the demo.
 */
export const FILE_SYSTEM_REFERENCE_FIXTURE: FileSystemItem[] = [
  {
    id: "contracts",
    name: "contracts",
    kind: "folder",
    children: [
      {
        id: "contracts-master-services-agreement",
        name: "master-services-agreement.pdf",
        kind: "file",
        size: 248_000,
        mime: "application/pdf",
      },
      {
        id: "contracts-vendor-terms",
        name: "vendor-terms.docx",
        kind: "file",
        size: 38_000,
        mime: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      },
    ],
  },
  {
    id: "invoices",
    name: "invoices",
    kind: "folder",
    children: [
      {
        id: "invoices-2026-01",
        name: "2026-01.pdf",
        kind: "file",
        size: 88_000,
        mime: "application/pdf",
      },
      {
        id: "invoices-2026-02",
        name: "2026-02.pdf",
        kind: "file",
        size: 91_000,
        mime: "application/pdf",
      },
      {
        id: "invoices-2026-03",
        name: "2026-03.pdf",
        kind: "file",
        size: 93_000,
        mime: "application/pdf",
      },
    ],
  },
  {
    id: "brand-assets",
    name: "brand-assets.pdf",
    kind: "file",
    size: 1_240_000,
    mime: "application/pdf",
  },
  {
    id: "notes",
    name: "notes.txt",
    kind: "file",
    size: 1_200,
    mime: "text/plain",
  },
]
