#!/usr/bin/env node
/**
 * Run a CI command while recording process-tree RSS and cgroup memory.
 *
 * Issue #328: the GitHub component/unit steps are killed with no assertion and
 * moving test numbers. This wrapper persists memory samples even when the
 * child (or the whole cgroup) is killed, so the next CI failure has evidence
 * instead of another ELIFECYCLE-only log.
 *
 * Linux is the CI target. On other platforms it still reports the wrapper RSS
 * and the child exit code, but cgroup/process-tree readings are unavailable.
 */
import { spawn } from "node:child_process";
import { appendFileSync, mkdirSync, readFileSync, readdirSync, writeFileSync } from "node:fs";
import path from "node:path";
import process from "node:process";

const separator = process.argv.indexOf("--");
if (separator < 0 || !process.argv[separator + 1]) {
  console.error("usage: node scripts/ci/memory-probe.mjs --label <label> -- <command> [...args]");
  process.exit(2);
}
const labelIndex = process.argv.indexOf("--label");
const label = labelIndex >= 0 ? process.argv[labelIndex + 1] : "command";
const command = process.argv[separator + 1];
const args = process.argv.slice(separator + 2);
const evidence = path.resolve(
  process.env.CI_MEMORY_EVIDENCE ||
    path.join("output", "ci-memory", `${label}-${Date.now()}.jsonl`),
);
mkdirSync(path.dirname(evidence), { recursive: true });
writeFileSync(evidence, "");

const started = Date.now();
let child;
let peakRssKb = 0;
let peakCgroupKb = 0;
let peakProcesses = 0;
let lastSample = null;

function processRows() {
  const rows = [];
  try {
    for (const entry of readdirSync("/proc")) {
      if (!/^\d+$/u.test(entry)) continue;
      try {
        const stat = readFileSync(`/proc/${entry}/stat`, "utf8");
        const close = stat.lastIndexOf(")");
        const fields = stat.slice(close + 2).split(" ");
        rows.push({
          pid: Number(entry),
          ppid: Number(fields[1]),
          rssKb: Number(fields[21]) * 4,
        });
      } catch {
        // Process disappeared between readdir and read.
      }
    }
  } catch {
    // /proc is unavailable on non-Linux runners.
  }
  return rows;
}

function cgroupReading() {
  try {
    const cgroup = readFileSync("/proc/self/cgroup", "utf8").trim().split("\n").pop().split(":")[2];
    const base = `/sys/fs/cgroup${cgroup}`;
    const current = Number(readFileSync(`${base}/memory.current`, "utf8").trim()) / 1024;
    const stat = readFileSync(`${base}/memory.stat`, "utf8");
    const statValue = (key) => {
      const line = stat.split("\n").find((item) => item.startsWith(`${key} `));
      return line ? Number(line.split(" ")[1]) / 1024 : 0;
    };
    return {
      currentKb: Math.round(current),
      anonKb: Math.round(statValue("anon")),
      fileKb: Math.round(statValue("file")),
    };
  } catch {
    return null;
  }
}

function sample() {
  const rows = processRows();
  const ids = new Set([child?.pid].filter(Boolean));
  let changed = true;
  while (changed) {
    changed = false;
    for (const row of rows) {
      if (ids.has(row.ppid) && !ids.has(row.pid)) {
        ids.add(row.pid);
        changed = true;
      }
    }
  }
  const tree = rows.filter((row) => ids.has(row.pid));
  const rssKb = tree.reduce((sum, row) => sum + row.rssKb, 0);
  const cgroup = cgroupReading();
  peakRssKb = Math.max(peakRssKb, rssKb);
  peakProcesses = Math.max(peakProcesses, tree.length);
  if (cgroup) peakCgroupKb = Math.max(peakCgroupKb, cgroup.currentKb);
  lastSample = {
    atMs: Date.now() - started,
    rssKb,
    processes: tree.length,
    cgroup,
  };
  appendFileSync(evidence, `${JSON.stringify(lastSample)}\n`);
}

child = spawn(command, args, { stdio: "inherit", env: process.env });
const timer = setInterval(sample, 250);
const heartbeat = setInterval(() => {
  if (!lastSample) return;
  console.error(
    `[memory:${label}] t=${(lastSample.atMs / 1000).toFixed(1)}s ` +
      `rss=${(lastSample.rssKb / 1024).toFixed(0)}MB ` +
      `procs=${lastSample.processes} ` +
      `cgroup=${lastSample.cgroup ? `${(lastSample.cgroup.currentKb / 1024).toFixed(0)}MB` : "n/a"} ` +
      `peakRss=${(peakRssKb / 1024).toFixed(0)}MB`,
  );
}, 5000);

child.on("exit", (code, signal) => {
  sample();
  clearInterval(timer);
  clearInterval(heartbeat);
  const summary = {
    label,
    command: [command, ...args],
    evidence,
    exitCode: code,
    signal,
    elapsedMs: Date.now() - started,
    peakRssKb,
    peakRssMb: Math.round(peakRssKb / 1024),
    peakCgroupKb: peakCgroupKb || null,
    peakCgroupMb: peakCgroupKb ? Math.round(peakCgroupKb / 1024) : null,
    peakProcesses,
    lastSample,
  };
  const summaryPath = evidence.replace(/\.jsonl$/u, "-summary.json");
  writeFileSync(summaryPath, `${JSON.stringify(summary, null, 2)}\n`);
  console.error(`[memory:${label}] END ${JSON.stringify(summary)}`);
  process.exitCode = code ?? (signal ? 128 : 1);
});
