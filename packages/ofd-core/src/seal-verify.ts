import type {
  OfdDocument,
  OfdSealVerificationInput,
  OfdSealVerificationResult,
  OfdSealVerifier,
} from "./types"
import { findZipEntryCaseInsensitive } from "./zip"

function lookupEntryBytes(
  rawEntries: Record<string, Uint8Array>,
  path: string | undefined,
): Uint8Array | undefined {
  if (!path) return undefined
  return findZipEntryCaseInsensitive(rawEntries, path)?.bytes
}

/**
 * Run a host-supplied CA cryptographic verifier over every seal in an `OfdDocument`.
 * Preserves structural-only `verificationLevel` defaults on `doc` and each `seal` (ADR-04).
 * Errors thrown by `verifier` for an individual seal are caught and reported as `"unknown"`.
 */
export async function verifyOfdSeals(
  doc: OfdDocument,
  verifier: OfdSealVerifier,
): Promise<Record<string, OfdSealVerificationResult>> {
  const results: Record<string, OfdSealVerificationResult> = {}
  const rawEntries = doc.rawEntries ?? {}

  for (const seal of doc.seals) {
    const input: OfdSealVerificationInput = {
      seal,
      signatureXmlBytes: lookupEntryBytes(rawEntries, seal.signaturePath),
      sealBytes: lookupEntryBytes(rawEntries, seal.sealPath),
      signedValueBytes: lookupEntryBytes(rawEntries, seal.signedValuePath),
      doc,
    }
    try {
      const result = await verifier(input)
      results[seal.signId] = result
    } catch (err) {
      results[seal.signId] = {
        status: "unknown",
        reason: err instanceof Error ? err.message : String(err),
      }
    }
  }

  return results
}
