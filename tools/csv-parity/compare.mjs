#!/usr/bin/env node
import { execFileSync } from "node:child_process";
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
const here=path.dirname(fileURLToPath(import.meta.url));const root=path.resolve(here,"../..");
const captures=path.join(root,"docs/testing/csv-parity-study/captures");
const log=JSON.parse(readFileSync(path.join(captures,"capture-log.json"),"utf8"));
const entries=new Map(log.entries.map(e=>[`${e.app}|${e.viewport}|${e.theme}|${e.state}`,e]));
const states=[...new Set(log.entries.map(e=>e.state))];const viewports=[...new Set(log.entries.map(e=>e.viewport))];const themes=[...new Set(log.entries.map(e=>e.theme))];
function metric(a,b){try{execFileSync("magick",["compare","-metric","AE","-fuzz","1%",a,b,"null:"],{encoding:"utf8",stdio:["ignore","pipe","pipe"]});return 0;}catch(error){const m=`${error.stderr??""}`.match(/\(([0-9.e-]+)\)/);return m?Number(m[1]):null;}}
const rows=[];
for(const viewport of viewports)for(const theme of themes)for(const state of states){
 const ref=entries.get(`reference|${viewport}|${theme}|${state}`);const sub=entries.get(`subject|${viewport}|${theme}|${state}`);
 if(!ref||!sub||ref.error||sub.error)continue;
 const rp=path.join(root,ref.screenshot),sp=path.join(root,sub.screenshot);
 if(!existsSync(rp)||!existsSync(sp))continue;
 const sameSize=ref.clip.width===sub.clip.width&&ref.clip.height===sub.clip.height;
 const changed=metric(rp,sp);
 rows.push({state,viewport,theme,reference:ref.clip,subject:sub.clip,sameSize,changedPixelRatio:changed==null?null:Number(changed.toFixed(6))});
}
const subjectOnly=[];
for(const viewport of viewports)for(const theme of themes)for(const state of states){
 const ref=entries.get(`reference|${viewport}|${theme}|${state}`);const sub=entries.get(`subject|${viewport}|${theme}|${state}`);
 if(!ref&&sub&&!sub.error)subjectOnly.push({state,viewport,theme,subject:sub.clip});
}
writeFileSync(path.join(captures,"gap-report.json"),`${JSON.stringify({generatedAt:new Date().toISOString(),rows,subjectOnly},null,2)}\n`);
const lines=["# CSV viewer — automated parity","",`Generated ${new Date().toISOString()}.`,"","| State | Viewport | Theme | Ref size | Subject size | Same size | Changed px |","|---|---|---|---|---|---:|---:|"];
for(const r of rows)lines.push(`| ${r.state} | ${r.viewport} | ${r.theme} | ${r.reference.width}×${r.reference.height} | ${r.subject.width}×${r.subject.height} | ${r.sameSize?"yes":"NO"} | ${r.changedPixelRatio==null?"—":`${(r.changedPixelRatio*100).toFixed(3)}%`} |`);
lines.push("","## Subject-only extensions","");
lines.push("| State | Viewport | Theme | Subject size |","|---|---|---|---:|");
for(const r of subjectOnly)lines.push(`| ${r.state} | ${r.viewport} | ${r.theme} | ${r.subject.width}×${r.subject.height} |`);
writeFileSync(path.join(captures,"comparison.md"),`${lines.join("\n").replace(/\n+$/u, "")}\n`);
console.log(`▸ ${path.relative(root,path.join(captures,"comparison.md"))}`);
