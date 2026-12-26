import assert from "node:assert/strict"
import { readFileSync } from "node:fs"
import { dirname, resolve } from "node:path"
import { fileURLToPath } from "node:url"
import test, { after } from "node:test"
import { GlobalRegistrator } from "@happy-dom/global-registrator"

GlobalRegistrator.register({ url: "http://localhost/" })

const { vue, waitFor } = await import("./vue-test-renderer.mjs")
const { OfdEditor, OfdViewer } = await import("../../packages/vue-ofd/dist/index.js")

const __dirname = dirname(fileURLToPath(import.meta.url))
const repoRoot = resolve(__dirname, "../..")
const signedVatBytes = new Uint8Array(
  readFileSync(resolve(repoRoot, "tests/wps-ofd-corpus/files/ofd-einvoice-vat.ofd")),
)
const signedGovBytes = new Uint8Array(
  readFileSync(resolve(repoRoot, "tests/wps-ofd-corpus/files/ofd-gov-redheader-sealed.ofd")),
)

after(() => {
  GlobalRegistrator.unregister()
})

async function mountComponent(component, props = {}) {
  const host = document.createElement("div")
  document.body.append(host)
  const warnings = []
  const app = vue.createApp({
    render: () => vue.h(component, props),
  })
  app.config.warnHandler = (msg) => warnings.push(msg)
  app.mount(host)
  await vue.nextTick()
  return {
    host,
    warnings,
    unmount() {
      app.unmount()
      host.remove()
    },
  }
}

test("OfdViewer defaults to structural-only UI when verifySealSignature is omitted", async () => {
  const emitted = []
  const mounted = await mountComponent(OfdViewer, {
    source: signedVatBytes,
    onSealVerified: (res) => emitted.push(res),
  })
  try {
    assert.ok(mounted.host.querySelector("[data-ofd-seal-disclaimer]"))
    assert.equal(mounted.host.querySelector("[data-ofd-seal-verification-status]"), null)
    assert.equal(emitted.length, 0)
  } finally {
    mounted.unmount()
  }
})

test("OfdViewer runs verifySealSignature, emits seal-verified, and renders status badge & metadata", async () => {
  const emitted = []
  const mounted = await mountComponent(OfdViewer, {
    source: signedVatBytes,
    verifySealSignature: async () => ({
      status: "verified",
      signerName: "Zhang San",
      issuerName: "CN-Test-CA",
      reason: "Chain valid",
    }),
    onSealVerified: (res) => emitted.push(res),
  })
  try {
    await waitFor(
      () => mounted.host.querySelector("[data-ofd-seal-verification-status]") !== null,
      "OfdViewer seal verification badge",
    )
    assert.equal(emitted.length, 1)
    const badge = mounted.host.querySelector("[data-ofd-seal-verification-status]")
    assert.equal(badge.getAttribute("data-ofd-seal-verification-status"), "verified")
    assert.equal(badge.textContent.trim(), "verified")
    assert.ok(badge.classList.contains("ofd-badge--success"))
    const text = mounted.host.textContent
    assert.ok(text.includes("Zhang San"))
    assert.ok(text.includes("CN-Test-CA"))
    assert.ok(text.includes("Chain valid"))
  } finally {
    mounted.unmount()
  }
})

test("OfdViewer guards against stale seal verification results when source changes", async () => {
  let resolveFirst
  const firstPromise = new Promise((res) => {
    resolveFirst = res
  })
  const emitted = []
  const sourceRef = vue.ref(signedVatBytes)

  const host = document.createElement("div")
  document.body.append(host)
  const app = vue.createApp({
    render: () =>
      vue.h(OfdViewer, {
        source: sourceRef.value,
        verifySealSignature: (input) => {
          if (input.doc.customTags?.InvoiceNo) {
            return firstPromise
          }
          return { status: "untrusted", reason: "Root not installed" }
        },
        onSealVerified: (res) => emitted.push(res),
      }),
  })
  app.mount(host)
  try {
    await vue.nextTick()
    sourceRef.value = signedGovBytes
    await waitFor(
      () => host.querySelector("[data-ofd-seal-verification-status]")?.textContent?.trim() === "untrusted",
      "second document untrusted badge",
    )
    // Now resolve the stale first request; it MUST be ignored.
    resolveFirst({ status: "verified", reason: "stale" })
    await new Promise((r) => setTimeout(r, 20))
    await vue.nextTick()
    assert.equal(emitted.length, 1)
    const badge = host.querySelector("[data-ofd-seal-verification-status]")
    assert.equal(badge.getAttribute("data-ofd-seal-verification-status"), "untrusted")
    assert.equal(host.textContent.includes("stale"), false)
  } finally {
    app.unmount()
    host.remove()
  }
})

test("OfdEditor defaults to structural-only UI and renders verification badge when verifySealSignature is provided", async () => {
  const defaultMounted = await mountComponent(OfdEditor, { source: signedVatBytes })
  try {
    const tabs = [...defaultMounted.host.querySelectorAll('[role="tab"]')]
    const sealsTab = tabs.find((t) => t.textContent.includes("(1)"))
    assert.ok(sealsTab)
    sealsTab.click()
    await vue.nextTick()
    assert.equal(defaultMounted.host.querySelector("[data-ofd-seal-verification-status]"), null)
  } finally {
    defaultMounted.unmount()
  }

  const emitted = []
  const verifiedMounted = await mountComponent(OfdEditor, {
    source: signedVatBytes,
    verifySealSignature: async () => ({
      status: "invalid",
      signerName: "Revoked Signer",
      reason: "Signature mismatch",
    }),
    onSealVerified: (res) => emitted.push(res),
  })
  try {
    const tabs = [...verifiedMounted.host.querySelectorAll('[role="tab"]')]
    const sealsTab = tabs.find((t) => t.textContent.includes("(1)"))
    assert.ok(sealsTab)
    sealsTab.click()
    await waitFor(
      () => verifiedMounted.host.querySelector("[data-ofd-seal-verification-status]") !== null,
      "OfdEditor seal verification badge",
    )
    assert.equal(emitted.length, 1)
    const badge = verifiedMounted.host.querySelector("[data-ofd-seal-verification-status]")
    assert.equal(badge.getAttribute("data-ofd-seal-verification-status"), "invalid")
    assert.ok(badge.classList.contains("ofd-badge--destructive"))
    assert.ok(verifiedMounted.host.textContent.includes("Revoked Signer"))
    assert.ok(verifiedMounted.host.textContent.includes("Signature mismatch"))
  } finally {
    verifiedMounted.unmount()
  }
})
