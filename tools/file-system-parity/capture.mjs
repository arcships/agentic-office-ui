#!/usr/bin/env node
/** FileSystem parity study (#300). */
import { createReadStream, existsSync, statSync, mkdirSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
const here=path.dirname(fileURLToPath(import.meta.url));const root=path.resolve(here,"../..");const outDir=path.join(root,"docs/testing/file-system-parity-study/captures");
const APPS={reference:path.join(root,"tools/extend-reference/dist"),subject:path.join(root,"tools/vue-reference/dist")};
const STATES=["icons","list","columns","gallery","list-folder","list-expanded","selection","gallery-folder","search","filter","sort-open","empty"];
const VIEW_STATES=new Set(["icons","list","columns","gallery","list-folder","list-expanded","selection"]);
const mime={".html":"text/html",".js":"text/javascript",".css":"text/css",".woff2":"font/woff2",".png":"image/png",".wasm":"application/wasm"};
function arg(n,f){const i=process.argv.indexOf(n);return i>=0?process.argv[i+1]:f;}
function vp(spec){const [s,m]=spec.split(":");const [width,height]=s.split("x").map(Number);return{width,height,touch:m==="touch",name:spec};}
function serve(dir){return new Promise(resolve=>{const server=createServer((req,res)=>{const u=new URL(req.url??"/","http://x");const f=path.join(dir,decodeURIComponent(u.pathname));if(!existsSync(f)||statSync(f).isDirectory()){res.writeHead(404);res.end();return;}res.writeHead(200,{"content-type":mime[path.extname(f)]??"application/octet-stream"});createReadStream(f).pipe(res);});server.listen(0,"127.0.0.1",()=>resolve(server));});}
async function pw(){return import(pathToFileURL(`${process.env.HOME}/.local/share/mise/installs/playwright/latest/node_modules/playwright/index.mjs`).href);}
async function apply(page,state){
  if(state==="list-folder"){
    // The view is selected by the study URL; mobile intentionally hides the
    // four view tabs behind the compact view selector.
    const contracts=page.locator('[role=option]',{hasText:'contracts'}).first();if(await contracts.count()){await contracts.dblclick();await page.waitForTimeout(600);}
  }
  if(state==="list-expanded"){
    const contracts=page.locator('[role=option]',{hasText:'contracts'}).first();
    const disclosure=contracts.locator('.fs-list__disclosure, [data-pierre-tree-disclosure], button').first();
    if(await disclosure.count())await disclosure.click({force:true});
    await page.waitForTimeout(400);
  }
  if(state==="selection"){
    const item=page.locator('[role=option]',{hasText:'brand-assets.pdf'}).first();if(await item.count())await item.click();await page.waitForTimeout(300);
  }
  if(state==="gallery-folder"){
    const contracts=page.locator('.fs-gallery__tile[aria-label*="invoices" i], .fs-gallery__tile[title="invoices"], [role=option][title="invoices"]').first();
    if(await contracts.count())await contracts.click();
    await page.waitForTimeout(500);
  }
  if(state==="search"){
    const input=page.getByRole('searchbox').first();
    if(!(await input.isVisible().catch(()=>false))){
      const trigger=page.getByRole('button',{name:'Search',exact:true}).first();
      if(await trigger.count()) await trigger.click();
      await page.waitForTimeout(250);
    }
    const box=page.getByRole('searchbox').first();
    if(await box.count()){await box.fill('invoice');await page.waitForTimeout(400);}
  }
  if(state==="filter"){
    const filter=page.locator('button[aria-label=Filter]').first();if(await filter.count()){await filter.click();await page.waitForTimeout(300);}
  }
  if(state==="sort-open"){
    const sort=page.locator('button[aria-label="Sort by"], button[aria-label="Sort"]').first();
    if(await sort.count()){await sort.click();await page.waitForTimeout(350);}
  }
}
async function capture(page,app,viewport,theme,state){
  const view=VIEW_STATES.has(state)?(state.startsWith("list")?"list":state==="gallery-folder"?"gallery":state):"icons";
  await page.goto(`${page.__origin}?state=${view}&theme=${theme}`,{waitUntil:"networkidle"});
  await page.waitForFunction(()=>document.documentElement.dataset.studyReady==="true",{timeout:30000});await page.waitForTimeout(1500);await apply(page,state);
  const metrics=await page.evaluate(()=>{const stage=document.querySelector("[data-study-stage]");const r=e=>{const b=e.getBoundingClientRect();return{x:Math.round(b.x),y:Math.round(b.y),width:Math.round(b.width),height:Math.round(b.height)};};return{stage:r(stage),text:stage.textContent.trim().replace(/\s+/g," ").slice(0,400),tiles:[...stage.querySelectorAll('[role=option], .fs-tile, .fs-gallery__tile')].map(r).slice(0,12)};});
  const rel=path.join(app,viewport.name,theme,`${state}.png`);const file=path.join(outDir,rel);mkdirSync(path.dirname(file),{recursive:true});await page.screenshot({path:file,clip:metrics.stage});return{app,viewport:viewport.name,theme,state,clip:metrics.stage,screenshot:path.relative(root,file),metrics};
}
const {chromium}=await pw();const browser=await chromium.launch();const apps=(arg("--app","reference,subject")??"").split(",").filter(Boolean);const servers={};for(const app of apps)servers[app]=await serve(APPS[app]);const entries=[];
try{for(const app of apps)for(const vn of (arg("--viewports","1440x900,390x844,390x844:touch")??"").split(","))for(const theme of (arg("--themes","light,dark")??"").split(","))for(const state of (arg("--states",STATES.join(","))??"").split(",")){
  const v=vp(vn);const context=await browser.newContext({viewport:{width:v.width,height:v.height},deviceScaleFactor:2,hasTouch:v.touch,colorScheme:theme});const page=await context.newPage();page.__origin=`http://127.0.0.1:${servers[app].address().port}/file-system-parity-study.html`;
  try{const e=await capture(page,app,v,theme,state);entries.push(e);console.log(`${app} ${vn} ${theme} ${state} -> ${e.clip.width}x${e.clip.height}`);}catch(error){console.log(`${app} ${vn} ${theme} ${state} ERROR ${error.message}`);entries.push({app,viewport:vn,theme,state,error:error.message});}finally{await context.close();}
}}
finally{await browser.close();for(const s of Object.values(servers))s.close();}
mkdirSync(outDir,{recursive:true});writeFileSync(path.join(outDir,"capture-log.json"),JSON.stringify({generatedAt:new Date().toISOString(),entries},null,2)+"\n");console.log(`${entries.length} captures`);
