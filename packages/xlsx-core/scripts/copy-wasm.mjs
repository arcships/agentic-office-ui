import { copyFileSync, mkdirSync } from "node:fs";
import { fileURLToPath } from "node:url";

const wasmSource = fileURLToPath(new URL("../../duke-sheets-wasm/dist/duke_sheets_wasm_bg.wasm", import.meta.url));
const distDir = new URL("../dist/", import.meta.url);

mkdirSync(distDir, { recursive: true });
copyFileSync(wasmSource, new URL("duke_sheets_wasm_bg.wasm", distDir));
console.log("Copied duke_sheets_wasm_bg.wasm to dist/");
