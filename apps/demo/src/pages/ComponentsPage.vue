<template>
  <OfficeThemeProvider :theme="theme">
    <div class="page" data-testid="components-page">
      <h1>Components</h1>
      <p class="desc">Verify SignaturePad, ESignatureFields, FileUpload, FileThumbnail, BoundingBoxCitations, LayoutBlocks, DocumentSplits, Spinner and Tooltip with real fixtures.</p>

      <div class="component-grid product-surface">
        <section>
          <h2>SignaturePad</h2>
          <SignaturePad
            ref="sigRef"
            :width="400"
            :height="200"
            @update:signature="onSignatureUpdate"
          />
          <div class="sig-actions">
            <button type="button" @click="sigRef?.clear(); sig = null; emptyStatus = 'Empty'">Clear</button>
            <button type="button" @click="emptyStatus = sigRef?.isEmpty() ? 'Empty' : 'Has signature'">Check empty</button>
          </div>
        <p class="sig-preview">Status: {{ emptyStatus }}</p>
        <p v-if="sig" class="sig-preview">Signature captured ({{ sig.length }} chars)</p>
        <h3 class="demo-subhead">Typed signature</h3>
        <SignaturePad
          mode="typed"
          :model-value="typedSignature"
          show-confirm
          show-cancel
          @update:model-value="typedSignature = $event"
          @confirm="confirmedSignature = $event"
        />
        <p class="sig-preview">Typed: {{ typedSignature || "—" }}</p>
        <p v-if="confirmedSignature" class="sig-preview">Confirmed: {{ confirmedSignature }}</p>
      </section>

      <section>
        <h2>ESignatureFields</h2>
        <div class="split">
          <ESignatureFields
            :fields="signatureFields"
            :can-export="Boolean(signatureFields[0]?.imageDataUrl)"
            show-preview
            @sign="signFirstField"
            @edit="signFirstField"
            @clear="clearFirstSignature"
            @export="exportStatus = 'Signed PDF export requested'"
          />
          <div class="side-panel">
            <h3>State</h3>
            <pre>{{ signatureFields[0]?.imageDataUrl ? "Signed" : "Unsigned" }}</pre>
            <p v-if="exportStatus" class="sig-preview">{{ exportStatus }}</p>
          </div>
        </div>
      </section>

      <section>
        <h2>FileUpload</h2>
        <div class="split">
          <div>
            <h3>Accepted PDF/DOCX, max 2MB</h3>
            <FileUpload
              accept=".pdf,.docx"
              :max-size="2 * 1024 * 1024"
              title="Click to upload or drop files"
              description="PDF or DOCX, up to 2 MB"
              @files-accepted="uploaded = $event"
            />
            <p v-if="uploaded.length" class="result">Uploaded: {{ uploaded.map(f => f.name).join(', ') }}</p>
          </div>
          <div>
            <h3>Disabled state</h3>
            <FileUpload
              accept=".xlsx"
              disabled
              title="Upload disabled"
              description="This drop zone is not interactive"
            />
          </div>
        </div>
      </section>

      <section>
        <h2>FileThumbnail</h2>
        <div class="thumbnail-grid">
          <FileThumbnail
            :file="{ name: 'large-contract.pdf', type: 'application/pdf' }"
            :size="96"
          />
          <FileThumbnail
            :file="{ name: 'legal-contract.docx', type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }"
            :size="96"
          />
          <FileThumbnail
            :file="{ name: 'financial-model.xlsx', type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }"
            :size="96"
          />
          <FileThumbnail
            :file="{ name: 'contract-page.png', type: 'image/png' }"
            :size="96"
            show-meta
            preview-image-url="/samples/contract-page.png"
          />
          <FileThumbnail
            :file="{ name: 'very-long-unknown-document-name-without-known-type.bin', type: '' }"
            :size="96"
          />
        </div>
      </section>

      <section>
        <h2>BoundingBoxCitations</h2>
        <div class="split">
          <BoundingBoxCitations
            file="/samples/invoice.png"
            :fields="fields"
            @field-click="selectedField = $event"
          />
          <div class="side-panel">
            <h3>Selected field</h3>
            <pre>{{ selectedField ? JSON.stringify(selectedField, null, 2) : 'Click a field box or list row' }}</pre>
            <h3>Empty state</h3>
            <BoundingBoxCitations file="/samples/invoice.png" :fields="[]" />
          </div>
        </div>
        <h3 class="demo-subhead">Review mode (Extend HumanReviewPanel)</h3>
        <div class="split split--stack">
          <div class="review-surface">
            <BoundingBoxCitations
              view="split"
              page-image="/samples/contract-page.png"
              :review-fields="reviewFields"
              :active-field-key="activeReviewField"
              :expected-values="reviewExpected"
              @field-focus="activeReviewField = $event.key"
              @update:expected="onReviewExpected"
            />
          </div>
          <div class="side-panel">
            <h3>Active field</h3>
            <pre>{{ activeReviewField }}</pre>
            <h3>Expected draft</h3>
            <pre>{{ JSON.stringify(reviewExpected, null, 2) }}</pre>
          </div>
        </div>
      </section>

      <section>
        <h2>LayoutBlocks</h2>
        <div class="split">
          <LayoutBlocks
            file="/samples/contract-page.png"
            :output="ocrOutput"
            @block-click="selectedBlock = $event"
          />
          <div class="side-panel">
            <h3>Selected block</h3>
            <pre>{{ selectedBlock ? JSON.stringify(selectedBlock, null, 2) : 'Click an OCR block or list row' }}</pre>
            <h3>Empty state</h3>
            <LayoutBlocks file="/samples/contract-page.png" :output="emptyOcrOutput" />
          </div>
        </div>
        <h3 class="demo-subhead">Extend block panel + markdown</h3>
        <LayoutBlocks
          view="panel"
          heading="Layout blocks"
          :blocks="extendBlocks"
          render-markdown
          :active-block-id="activeOcrBlock"
          @update:active-block-id="activeOcrBlock = $event"
          @block-click="selectedBlock = $event"
        />
      </section>

      <section>
        <h2>DocumentSplits</h2>
        <div :style="{ height: '640px', border: '1px solid var(--border)', borderRadius: '10px', overflow: 'hidden' }">
          <DocumentSplits
            :splits="splits"
            :thumbnail-images="splitThumbnails"
            :with-frame-divider="false"
            @update:splits="splits = $event"
            @select-page="selectedSplitPage = $event"
          />
        </div>
        <p class="sig-preview">Selected page: {{ selectedSplitPage ?? "—" }}</p>
      </section>

      <section>
        <h2>Spinner</h2>
        <div class="spinner-row">
          <Spinner />
          <div class="loading-card"><Spinner /> Loading document...</div>
          <button class="button-like"><Spinner /> Processing</button>
        </div>
      </section>

      <section>
        <h2>Tooltip</h2>
        <div class="tooltip-row">
          <Tooltip content="Tooltip appears on hover after a short delay." :delay-ms="100">
            <button class="button-like">Hover top</button>
          </Tooltip>
          <Tooltip content="Focusable tooltip for keyboard verification." side="bottom" :delay-ms="100">
            <button class="button-like">Focus bottom</button>
          </Tooltip>
          <Tooltip content="A longer tooltip message that validates wrapping and readable visual styling near viewport edges." side="right" align="start" :delay-ms="100">
            <button class="button-like">Long right</button>
          </Tooltip>
        </div>
      </section>
    </div>
  </div>
  </OfficeThemeProvider>
</template>

<script setup lang="ts">
import { ref } from "vue"
import {
  BoundingBoxCitations,
  DocumentSplits,
  ESignatureFields,
  FileThumbnail,
  FileUpload,
  LayoutBlocks,
  OfficeThemeProvider,
  SignaturePad,
  Spinner,
  Tooltip,
  type BoundingBoxField,
  type BoundingBoxReviewField,
  type DocumentSplit,
  type ESignatureField,
  type LayoutBlock,
  type OfficeJsonValue,
  type OfficeTheme,
  type ParsedOcrOutput,
} from "@arcships/vue-ui"
import { readDemoTheme } from "../lib/demo-visual-settings"

const theme = ref<OfficeTheme>(readDemoTheme())

const sigRef = ref<InstanceType<typeof SignaturePad> | null>(null)
const sig = ref<string | null>(null)
const emptyStatus = ref("Empty")
const typedSignature = ref<string | null>(null)
const confirmedSignature = ref<string | null>(null)
const exportStatus = ref("")
const activeReviewField = ref<string | undefined>("vendor_name")
const reviewExpected = ref<Record<string, OfficeJsonValue>>({})
const activeOcrBlock = ref<string | undefined>("block-1")
const selectedSplitPage = ref<number | null>(null)
const uploaded = ref<File[]>([])

const fields = ref<BoundingBoxField[]>([
  { id: "vendor", label: "Vendor", page: 1, rect: [0.07, 0.10, 0.48, 0.15], value: "Northwind Industrial Supplies", confidence: 0.96 },
  { id: "tax_id", label: "Tax ID", page: 1, rect: [0.07, 0.135, 0.33, 0.17], value: "US-98-7654321", confidence: 0.83 },
  { id: "invoice_no", label: "Invoice #", page: 1, rect: [0.64, 0.10, 0.91, 0.14], value: "INV-2026-0705", confidence: 0.74 },
  { id: "total", label: "Total Due", page: 1, rect: [0.64, 0.64, 0.92, 0.70], value: "$2,882.58", confidence: 0.42 },
  { id: "terms", label: "Payment Terms", page: 1, rect: [0.07, 0.88, 0.58, 0.91], value: "Net 30", confidence: 0.91 },
])

const ocrOutput = ref<ParsedOcrOutput>({
  width: 1000,
  height: 1330,
  blocks: [
    { id: "title", kind: "title", bbox: [90, 65, 640, 55], text: "MASTER SERVICES AGREEMENT", confidence: 0.98 },
    { id: "h1", kind: "header", bbox: [90, 148, 360, 42], text: "1. Scope of Services", confidence: 0.93 },
    { id: "body1", kind: "text", bbox: [90, 195, 820, 130], text: "Provider will deliver document intelligence and workflow automation.", confidence: 0.89 },
    { id: "h2", kind: "header", bbox: [90, 360, 310, 42], text: "2. Service Levels", confidence: 0.91 },
    { id: "body2", kind: "text", bbox: [90, 410, 820, 130], text: "Provider will maintain availability targets and escalation paths.", confidence: 0.86 },
    { id: "table", kind: "table", bbox: [90, 870, 820, 190], text: "Authorized Signatures", confidence: 0.77 },
    { id: "footer", kind: "footer", bbox: [90, 1195, 650, 30], text: "Confidential", confidence: 0.64 },
  ],
})

const emptyOcrOutput: ParsedOcrOutput = { width: 1000, height: 1330, blocks: [] }
const selectedField = ref<BoundingBoxField | null>(null)
const selectedBlock = ref<LayoutBlock | null>(null)

const SIGNATURE_IMAGE =
  "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAPoAAAA6CAYAAACZBESJAAACUklEQVR42u3dy47CMAxAUVqxZ8P/f+Fs+AJmMRoJjWCgbR5OfO4aShP71m764HQCAAAAAAAAAAAA8CFLjx+9XK73d5+53b4W4QHKsEaUfMvnAASs6L8C/1exHyVX2eN0XGJB9GKSv0o2SRan2xILon+URFsSZcvBAfVjo9sierXkIHv96r11bgk/Fk0X444mhAW6OjHZE5fH710u17vYJK/opaqxc/Z4MREfFf1UOuh/K48KEqsrEp/EotcItmQqE49aFVd8krXutZPqWRJpF/tK3vP30EH0lkF2c0dc6cieRPReSUX8WLK12gc50FD0SNe8s1f7aBW19P7sXQPIKPzUomduJSOP9ci+HT14Zz2dqCJ65AnMEugR7iY8sirvvoyOoo9yq+rsso82vp4P02Q58C+Sa64AW+k2Z89Ys06USo5nczXrTT5rZnkeH8qYNXFB9mJVZPSJmSGwniCTC9Ur+gwVZOQAE1w3VFX02RJs9PFo2fGKM8l/BBl1PKp57HhEOfguRwczSxUZcUxW2eOL3eopznfbXiTX9kkjOan3zH2pmO3ZjhcCDig7ycdvw/ds+0hunnsPGCTPOL+ftvil9meRWONUdZI72OzlLLFUGsSiRnzXT37Q21n67gPJgUaCZd8PjM1qCuJWdX9FBaimAMgOaN0BogOA9h1Q0QEQffDKbhYwIq7P7pA84186RcZ9BkSvkvi9E6uVgCO+gMMBJpjo2mAVDFBBgIJYjCM7iA6yg+jOkckOopMdIDrZgUa4TNPpXN0lMhA9kfCkRwu+ATiMGdq08K5VAAAAAElFTkSuQmCC"

const signatureFields = ref<ESignatureField[]>([
  { id: "signature-1", label: "Authorized signature", page: 1, bbox: { x: 300, y: 504, width: 250, height: 58 } },
])

const reviewFields = ref<BoundingBoxReviewField[]>([
  {
    key: "vendor_name",
    schema: { type: "string", title: "Vendor name" },
    actual: "Northwind Industrial Supplies",
    expected: "Northwind Industrial Supplies",
    location: { page: 1, area: { left: 8, top: 9, width: 42, height: 4.5 } },
  },
  {
    key: "invoice_total",
    schema: { type: "number", title: "Invoice total" },
    actual: 2882.58,
    expected: 2882.58,
    location: { page: 1, area: { left: 62, top: 64, width: 30, height: 4 } },
  },
  {
    key: "payment_terms",
    schema: { type: "string", title: "Payment terms", description: "Net terms from the contract." },
    actual: "Net 30",
    expected: "Net 30",
    location: { page: 1, area: { left: 8, top: 88, width: 50, height: 4 } },
  },
])

const extendBlocks = ref<LayoutBlock[]>([
  { id: "block-1", type: "heading", kind: "heading", bbox: [90, 65, 640, 55], page: 1, confidence: 0.98, text: "## MASTER SERVICES AGREEMENT" },
  { id: "block-2", type: "paragraph", kind: "paragraph", bbox: [90, 148, 820, 130], page: 1, confidence: 0.89, text: "Provider will deliver **document intelligence** and `workflow automation` for finance operations." },
  { id: "block-3", type: "table", kind: "table", bbox: [90, 870, 820, 190], page: 2, confidence: 0.77, text: "Service level targets and response windows." },
  { id: "block-4", type: "figure", kind: "figure", bbox: [90, 1195, 650, 60], page: 2, confidence: 0.91, text: "Figure 1 — Payment flow" },
])

const splits = ref<DocumentSplit[]>([
  { id: "split-1", title: "Abstract and intro", pages: ["page-1", "page-2", "page-3"] },
  { id: "split-2", title: "Model architecture", pages: ["page-4", "page-5", "page-6", "page-7"] },
  { id: "split-3", title: "Training and results", pages: ["page-8", "page-9", "page-10"] },
])

const splitThumbnails = Object.fromEntries(
  splits.value.flatMap((group) => group.pages.map((pageId) => [pageId, "/samples/contract-page.png"])),
)

function onReviewExpected(key: string, value: OfficeJsonValue) {
  reviewExpected.value = { ...reviewExpected.value, [key]: value }
}

function signFirstField() {
  signatureFields.value = signatureFields.value.map((field) => ({
    ...field,
    imageDataUrl: SIGNATURE_IMAGE,
  }))
}

function clearFirstSignature() {
  signatureFields.value = signatureFields.value.map((field) => ({
    ...field,
    imageDataUrl: undefined,
  }))
  exportStatus.value = "Signature cleared"
}

function onSignatureUpdate(value: string | null) {
  sig.value = value
  emptyStatus.value = value ? "Has signature" : "Empty"
}
</script>

<style scoped>
.page { padding: 24px; max-width: 1240px; margin: 0 auto; width: 100%; min-width: 0; }
h1 { margin-bottom: 4px; font-size: 20px; font-weight: 650; letter-spacing: -0.02em; }
h2 { font-size: 14px; font-weight: 650; margin-bottom: 10px; }
h3 { font-size: 12px; font-weight: 600; margin-bottom: 8px; color: var(--muted-foreground); }
.desc { color: var(--muted-foreground); margin-bottom: 20px; font-size: 13px; line-height: 1.5; }
.component-grid { display: flex; flex-direction: column; gap: 16px; }
section { border: 0.5px solid var(--border); border-radius: var(--radius-lg); padding: 18px; background: var(--card); box-shadow: var(--shadow-sm); }
.sig-actions, .spinner-row, .tooltip-row { display: flex; gap: 8px; flex-wrap: wrap; align-items: center; margin-top: 8px; }
.sig-actions button, .button-like { display: inline-flex; align-items: center; gap: 6px; padding: 5px 12px; border: 0.5px solid var(--border); border-radius: var(--radius-md); cursor: pointer; background: var(--background); color: var(--foreground); font-size: 12px; box-shadow: var(--shadow-sm); }
.sig-actions button:hover, .button-like:hover { background: var(--accent); }
.sig-preview, .result { font-size: 12px; color: var(--muted-foreground); margin-top: 8px; }
.demo-subhead { margin-top: 20px; }
.thumbnail-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(min(240px, 100%), 1fr)); gap: 14px; min-width: 0; }
.split { display: grid; grid-template-columns: minmax(0, 1fr) minmax(260px, 380px); gap: 16px; align-items: start; min-width: 0; }
.split--stack { grid-template-columns: minmax(0, 1fr); }
.review-surface { width: 100%; min-width: 0; overflow-x: auto; }
.review-surface :deep(input) { min-width: 0; max-width: 100%; width: 100%; }
.side-panel { border: 0.5px solid var(--border); border-radius: var(--radius-md); padding: 12px; background: var(--surface-subtle); }
.side-panel pre { max-height: 260px; overflow: auto; white-space: pre-wrap; font-size: 11px; }
.loading-card { display: inline-flex; align-items: center; gap: 8px; padding: 10px 12px; border: 0.5px solid var(--border); border-radius: var(--radius-md); color: var(--muted-foreground); }
@media (max-width: 820px) { .split { grid-template-columns: minmax(0, 1fr); } section { padding: 14px; } }
</style>

