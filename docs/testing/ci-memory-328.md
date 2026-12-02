# CI memory pressure and suite chunking (#328)

## Problem

The Build/test job is killed without an assertion at a moving point: unit test 339,
component tests 321/322/341/342. Heap caps of 1.5–2GB and earlier batching did not fix it.
The kill is not tied to one test file or assertion.

## Local reproduction

Method:

- Linux, `systemd-run --user --scope -p MemoryMax=<limit> -p MemorySwapMax=0`.
- `NODE_OPTIONS=--max-old-space-size=2048`, matching CI.
- Component command from `scripts/ci/run-suite.mjs` for `vue-component-behavior` (the group
  containing the Xlsx/Pdf/Docx/Toolbar tests), plus the isolated `vue-ui-chrome` file.
- A process-tree sampler read `/proc/<pid>/stat` RSS every 200–250ms and the scope
  `memory.current`/`memory.stat`. The same probe now lives in
  `scripts/ci/memory-probe.mjs`.

Measurements (Node 22.23.3 unless noted):

| Run | Limit | Result | Peak RSS | Notes |
|---|---:|---|---:|---|
| component group 1 (417 tests) | 6G | pass | 799MB | `vue-component-behavior`; 49.9s |
| component group 1 (417 tests) | 1G | pass | 730MB | same group |
| component group 2 (293 tests) | 6G | pass | 408MB | DOCX group |
| component group 3 (312 tests) | 6G | pass | 672MB | PDF/PPTX group |
| component group 4 (267 tests, 1 unrelated DOCX i18n failure) | 6G | fail | 900MB | XLSX group |
| component group 5 (27 tests) | 6G | pass | 371MB | touch/image |
| `vue-ui-chrome.test.mjs` (28 tests) | 6G | pass | 321MB | isolated Toolbar/Search tests |
| `vue-ui-chrome.test.mjs` (28 tests) | 512M | pass | 302MB | isolated file |
| component group 1 (417 tests) | 512M | **SIGTERM/SIGKILL** | 598MB RSS / ~500MB cgroup | killed after test 400, no assertion |

The 6G local runs do not reproduce the CI kill point; the 512M scope does reproduce a
memory-pressure kill with no assertion. The failure therefore follows the runner's process/cgroup
budget and cumulative test-runner state, not a deterministic assertion in the test at the kill
number.

## Fix

### Unit suite

`coreBehaviorChunkSize` is now **1** instead of 2. Every unit test file runs in a fresh
`node --test` process, bounding the test-runner parent heap and V8 heap.

### Component suite

`chunkComponentCommand` splits every multi-file component command into **six-file chunks**. The
special `vue-components-non-pdf` / `vue-components-pdf` commands remain one file each because
they use name/skip patterns. No test is removed or skipped.

CI runs those chunks as a **4-job matrix**: `CI_COMPONENT_SHARDS=4`,
`CI_COMPONENT_SHARD=1..4`. Each job gets a fresh `ubuntu-latest` runner/cgroup and runs one
round-robin shard. Round-robin distribution is deterministic: every component file appears in
exactly one shard.

The main `check` job now `needs: component`, so unit tests, packaging and the release-candidate
upload still wait for every component shard to pass.

The component job keeps `NODE_OPTIONS=--max-old-space-size=2048`; the cap is a guard, not the
primary fix.

### Diagnostics

`scripts/ci/memory-probe.mjs` wraps the unit and component commands in CI:

- samples the child process tree RSS and cgroup `memory.current`/`memory.stat`;
- appends a JSONL sample every 250ms and writes `*-summary.json`;
- records the exit code/signal, peak RSS, peak cgroup, peak process count and elapsed time;
- writes evidence under `output/acceptance/memory/` before artifact upload.

If the child or the whole cgroup is killed, the last JSONL sample remains available instead of
only an `ELIFECYCLE` line.

## Expected CI behavior

- Unit chunks: 140-ish independent one-file processes instead of 70 two-file parents.
- Component: ~31 six-file commands distributed over 4 fresh runner jobs.
- A component failure identifies the shard and the chunk step id; the memory summary shows
  whether the failure was an assertion or a resource kill.
- The suite still fails on any test failure; no assertions, files or budgets were weakened.

## Local verification notes

`systemd-run` is the local reproduction harness; it is not required in CI. The CI memory probe
uses `/proc`/cgroup v2 on Ubuntu. Non-Linux runs still report wrapper RSS and exit status but not
the child process tree.

The pre-existing unrelated `i18n-source.test.mjs` failure from the DOCX #336 slice is outside
this issue and is not touched here.

## CI verification (PR #338)

Run `46826330577` after the split:

| job | result | duration | notes |
|---|---|---|---|
| Acceptance shard (self-test) | PASS | 8m38s | three unit probes complete; no unit chunk kill |
| Component suite (1/4) | PASS | 7m00s | fresh runner/cgroup; no OOM |
| Component suite (4/4) | PASS | 5m39s | fresh runner/cgroup; no OOM |
| Component suite (2/4) | FAIL | 4m13s | known `i18n-source` DOCX assertion (`DocxParagraphHost.vue` aria-label), not a memory kill |
| Component suite (3/4) | FAIL | 5m48s | pre-fix missing `duke_sheets_wasm.js`; fixed in the follow-up commit below |
| Build, test and package | SKIPPED | — | correctly gated on the component matrix |

The memory probe reported `component-2` at 8.4s with peak RSS 542MB and cgroup 3.0GB before the
i18n assertion; it did not report an OOM signal. The shard runs that reached the end passed,
and the unit self-test completes.

The remaining non-memory failure is outside this issue and is not modified here: the current
master contains a DOCX #336/#337 i18n assertion in `DocxParagraphHost.vue`. It must be resolved
separately before the PR can be green.

The shard-3 failure was the stale test import, not the runner. `xlsx-data-validation.test.mjs`
now resolves `@arcships/duke-sheets-wasm` and its exported wasm subpath through
`requireFromXlsxCore.resolve(...)`, matching the #318 `dist/` package layout. Local shard 3/4
then passed: 50 tests, including the WASM validation/protection case.

## Post-merge verification

After merging master `bac12777` (DOCX #337/#340), the four component shards were rerun locally
against the merged tree with `CI_PREBUILT=1`:

- shard 1/4: PASS
- shard 2/4: PASS (DOCX i18n assertion resolved on master)
- shard 3/4: PASS (wasm package-export fix)
- shard 4/4: PASS
