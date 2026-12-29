/**
 * Class D zero-`eval` declarative batch DSL runner (`runBatchScript`).
 *
 * Enforces:
 * - Explicit schema version `"2.0"`
 * - Strict op allowlist (zero arbitrary code execution)
 * - Forbidden key guard rejecting any `eval`/`js`/`code`/`function` fields
 * - Explicit `budget: { maxSteps, maxMs }`
 * - `"review"` (dry-run proposal) vs `"immediate"` modes
 * - Atomic snapshot + rollback on any step error or budget timeout
 */

import { OfficeAgentError } from "./protocol"

export const BATCH_DSL_ALLOWED_OPS = Object.freeze([
  "listScripts",
  "readScript",
  "listMedia",
  "inspectMedia",
  "extractMedia",
  "replaceMedia",
  "updateMediaPlayback",
  "sampleMedia",
  "inspectTimeline",
  "updateTimeline",
  "query",
  "get",
  "mutate",
  "stripScripts",
  "getCapabilities",
] as const)

export type BatchDslOp = (typeof BATCH_DSL_ALLOWED_OPS)[number]

const ALLOWED_OP_SET = new Set<string>(BATCH_DSL_ALLOWED_OPS)

const FORBIDDEN_KEYS = new Set<string>([
  "eval",
  "js",
  "code",
  "javascript",
  "function",
  "newfunction",
  "__proto__",
  "constructor",
  "prototype",
])

export interface BatchDslBudget {
  maxSteps: number
  maxMs: number
}

export interface BatchDslStep {
  id: string
  op: BatchDslOp | (string & {})
  [key: string]: unknown
}

export interface BatchDslScript {
  version: "2.0"
  budget: BatchDslBudget
  mode: "review" | "immediate"
  steps: BatchDslStep[]
}

export interface BatchDslStepResult {
  stepId: string
  op: string
  ok: boolean
  result?: unknown
  error?: string
}

export interface BatchDslExecutor<TSnapshot = unknown> {
  snapshot(): Promise<TSnapshot> | TSnapshot
  restore(snapshot: TSnapshot): Promise<void> | void
  executeStep(step: BatchDslStep): Promise<unknown> | unknown
}

export interface BatchDslRunResult {
  ok: boolean
  mode: "review" | "immediate"
  rolledBack: boolean
  executedSteps: number
  failedStepId?: string
  error?: string
  errorCode?: string
  results: BatchDslStepResult[]
  proposals?: BatchDslStep[]
}

function assertNoForbiddenKeys(value: unknown, path: string, seen: WeakSet<object>): void {
  if (value === null || typeof value !== "object") return
  if (seen.has(value as object)) return
  seen.add(value as object)

  if (Array.isArray(value)) {
    for (let i = 0; i < value.length; i += 1) {
      assertNoForbiddenKeys(value[i], `${path}[${i}]`, seen)
    }
    return
  }

  for (const key of Object.keys(value as Record<string, unknown>)) {
    if (FORBIDDEN_KEYS.has(key.toLowerCase())) {
      throw new OfficeAgentError(
        "POLICY_DENIED",
        `ZERO_EVAL_VIOLATION: forbidden field "${key}" at ${path}.${key}.`,
        { data: { code: "ZERO_EVAL_VIOLATION", field: key, path: `${path}.${key}` } },
      )
    }
    assertNoForbiddenKeys((value as Record<string, unknown>)[key], `${path}.${key}`, seen)
  }
}

export function validateBatchScript(script: BatchDslScript): void {
  if (!script || typeof script !== "object") {
    throw new OfficeAgentError("INVALID_PARAMS", "Batch script must be an object.")
  }
  assertNoForbiddenKeys(script, "script", new WeakSet())

  if (script.version !== "2.0") {
    throw new OfficeAgentError(
      "INVALID_PARAMS",
      `Unsupported batch script version "${String((script as { version?: unknown }).version)}"; expected "2.0".`,
    )
  }

  if (
    !script.budget ||
    typeof script.budget !== "object" ||
    !Number.isInteger(script.budget.maxSteps) ||
    script.budget.maxSteps <= 0 ||
    typeof script.budget.maxMs !== "number" ||
    !Number.isFinite(script.budget.maxMs) ||
    script.budget.maxMs <= 0
  ) {
    throw new OfficeAgentError(
      "INVALID_PARAMS",
      "Batch script requires positive budget { maxSteps, maxMs }.",
    )
  }

  if (script.mode !== "review" && script.mode !== "immediate") {
    throw new OfficeAgentError(
      "INVALID_PARAMS",
      `Invalid batch script mode "${String((script as { mode?: unknown }).mode)}"; expected "review" or "immediate".`,
    )
  }

  if (!Array.isArray(script.steps)) {
    throw new OfficeAgentError("INVALID_PARAMS", "Batch script steps must be an array.")
  }

  if (script.steps.length > script.budget.maxSteps) {
    throw new OfficeAgentError(
      "POLICY_DENIED",
      `BATCH_BUDGET_EXCEEDED: step count ${script.steps.length} exceeds maxSteps ${script.budget.maxSteps}.`,
      { data: { code: "BATCH_BUDGET_EXCEEDED", stepCount: script.steps.length, maxSteps: script.budget.maxSteps } },
    )
  }

  for (let i = 0; i < script.steps.length; i += 1) {
    const step = script.steps[i]
    if (!step || typeof step !== "object") {
      throw new OfficeAgentError("INVALID_PARAMS", `Batch step at index ${i} must be an object.`)
    }
    if (typeof step.id !== "string" || step.id.length === 0) {
      throw new OfficeAgentError("INVALID_PARAMS", `Batch step at index ${i} must have a non-empty string "id".`)
    }
    if (typeof step.op !== "string" || !ALLOWED_OP_SET.has(step.op)) {
      throw new OfficeAgentError(
        "POLICY_DENIED",
        `ZERO_EVAL_VIOLATION: disallowed batch op "${String(step.op)}" in step "${step.id}".`,
        { data: { code: "ZERO_EVAL_VIOLATION", op: step.op, stepId: step.id } },
      )
    }
  }
}

export async function runBatchScript<TSnapshot = unknown>(
  script: BatchDslScript,
  executor: BatchDslExecutor<TSnapshot>,
): Promise<BatchDslRunResult> {
  validateBatchScript(script)

  if (script.mode === "review") {
    return {
      ok: true,
      mode: "review",
      rolledBack: false,
      executedSteps: 0,
      results: [],
      proposals: script.steps.map((step) => ({ ...step })),
    }
  }

  const snapshot = await executor.snapshot()
  const startedAt = Date.now()
  const results: BatchDslStepResult[] = []
  let executedSteps = 0

  for (const step of script.steps) {
    const elapsed = Date.now() - startedAt
    if (elapsed > script.budget.maxMs) {
      await executor.restore(snapshot)
      return {
        ok: false,
        mode: "immediate",
        rolledBack: true,
        executedSteps,
        failedStepId: step.id,
        error: `BATCH_BUDGET_EXCEEDED: elapsed ${elapsed}ms exceeded maxMs ${script.budget.maxMs}ms.`,
        errorCode: "BATCH_BUDGET_EXCEEDED",
        results,
      }
    }

    try {
      const value = await executor.executeStep(step)
      executedSteps += 1
      results.push({
        stepId: step.id,
        op: step.op,
        ok: true,
        result: value,
      })

      const afterElapsed = Date.now() - startedAt
      if (afterElapsed > script.budget.maxMs) {
        await executor.restore(snapshot)
        return {
          ok: false,
          mode: "immediate",
          rolledBack: true,
          executedSteps,
          failedStepId: step.id,
          error: `BATCH_BUDGET_EXCEEDED: elapsed ${afterElapsed}ms exceeded maxMs ${script.budget.maxMs}ms.`,
          errorCode: "BATCH_BUDGET_EXCEEDED",
          results,
        }
      }
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err)
      const errorCode =
        err instanceof OfficeAgentError
          ? (typeof err.data === "object" && err.data && "code" in err.data
              ? String((err.data as { code: unknown }).code)
              : err.code)
          : "TOOL_FAILED"
      results.push({
        stepId: step.id,
        op: step.op,
        ok: false,
        error: message,
      })
      await executor.restore(snapshot)
      return {
        ok: false,
        mode: "immediate",
        rolledBack: true,
        executedSteps: executedSteps + 1,
        failedStepId: step.id,
        error: message,
        errorCode,
        results,
      }
    }
  }

  return {
    ok: true,
    mode: "immediate",
    rolledBack: false,
    executedSteps,
    results,
  }
}
