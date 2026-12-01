#!/usr/bin/env node
/** CSV viewer parity study (issue #298). */
import { createReadStream, existsSync, statSync, mkdirSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, "../..");
const outDir = path.join(root, "docs/testing/csv-parity-study/captures");
const APPS = {
  reference: path.join(root, "tools/extend-reference/dist"),
  subject: path.join(root, "tools/vue-reference/dist"),
  spec: path.join(root, "tools"),
};
const PREFIXES = {
  reference: "/csv-parity-study.html",
  subject: "/csv-parity-study.html",
  spec: "/csv-parity/spec/index.html",
};
const SPEC_STATES = new Set(["default"]);
const ALL_STATES = ["default","empty","parse-error","fetch-error","error","search-open","search-active","search-next","search-prev","file-menu","zoom-open","wide","long","selection","hover","scroll","loading"];
const VIEWPORTS = ["1440x900","390x844","390x844:touch"];
const THEMES = ["light","dark"];
const REFERENCE_STATES = new Set(ALL_STATES.filter((state) => state !== "fetch-error"));
const DOCS = { default:"csv-viewer.csv", empty:"csv-empty.csv", "parse-error":"csv-parse-error.csv", "fetch-error":"csv-viewer.csv", error:"csv-fatal-error.csv", "search-open":"csv-viewer.csv", "search-active":"csv-viewer.csv", "search-next":"csv-viewer.csv", "search-prev":"csv-viewer.csv", hover:"csv-viewer.csv", "file-menu":"csv-viewer.csv", "zoom-open":"csv-viewer.csv", wide:"csv-wide.csv", long:"csv-long.csv", selection:"csv-viewer.csv", scroll:"csv-long.csv", loading:"csv-viewer.csv" };
const mime = { ".html":"text/html", ".js":"text/javascript", ".css":"text/css", ".csv":"text/csv", ".woff2":"font/woff2", ".png":"image/png" };
function arg(name, fallback){const i=process.argv.indexOf(name);return i>=0?process.argv[i+1]:fallback;}
function parseViewport(spec){const [size,mode]=spec.split(":");const [width,height]=size.split("x").map(Number);return{width,height,touch:mode==="touch",name:spec};}
function serve(dirname){return new Promise(resolve=>{const server=createServer((req,res)=>{const url=new URL(req.url??"/","http://127.0.0.1");const file=path.join(dirname,decodeURIComponent(url.pathname));if(!existsSync(file)||statSync(file).isDirectory()){res.writeHead(404);res.end();return;}res.writeHead(200,{"content-type":mime[path.extname(file)]??"application/octet-stream"});createReadStream(file).pipe(res);});server.listen(0,"127.0.0.1",()=>resolve(server));});}
async function loadPlaywright(){return import(pathToFileURL(`${process.env.HOME}/.local/share/mise/installs/playwright/latest/node_modules/playwright/index.mjs`).href);}
async function clickIf(page, selector){const l=page.locator(selector).first();if(await l.count()){await l.click({force:true});return true;}return false;}
async function applyState(page, state){
  if(state==="search-open"||state.startsWith("search-")){
    await clickIf(page,'[aria-label="Search CSV"]');
    await page.waitForTimeout(250);
    if(state!=="search-open"){
      const input=page.locator('input[placeholder="Search CSV"]').first();
      if(await input.count()){await input.fill("Acme");}
      await page.waitForTimeout(650);
      if(state==="search-next") await clickIf(page,'[aria-label="Next result"]');
      if(state==="search-prev"){await clickIf(page,'[aria-label="Next result"]');await page.waitForTimeout(300);await clickIf(page,'[aria-label="Previous result"]');}
      await page.waitForTimeout(450);
    }
  }
  if(state==="file-menu"){await clickIf(page,'[aria-label="Open CSV actions"]');await page.waitForTimeout(350);}
  if(state==="zoom-open"){await clickIf(page,'[aria-label="Zoom level"]');await page.waitForTimeout(350);}
  if(state==="hover"){
    const target=await page.evaluate(()=>{
      const cell=document.querySelector('[data-study-stage] [data-csv-cell="1:1"]');
      if(cell){const r=cell.getBoundingClientRect();return{x:r.x+r.width/2,y:r.y+r.height/2};}
      const canvas=[...document.querySelectorAll("[data-study-stage] canvas")].map(e=>{const r=e.getBoundingClientRect();return{area:r.width*r.height,r};}).sort((a,b)=>b.area-a.area)[0]?.r;
      return canvas?{x:canvas.x+220,y:canvas.y+90}:null;
    });
    if(target){await page.mouse.move(target.x,target.y);await page.waitForTimeout(300);}
  }
  if(state==="selection"){
    const target=await page.evaluate(()=>{
      const cell=document.querySelector('[data-study-stage] [data-csv-cell="1:1"]');
      if(cell){const r=cell.getBoundingClientRect();return{x:r.x+r.width/2,y:r.y+r.height/2};}
      const canvas=[...document.querySelectorAll("[data-study-stage] canvas")].map(e=>{const r=e.getBoundingClientRect();return{area:r.width*r.height,r};}).sort((a,b)=>b.area-a.area)[0]?.r;
      return canvas?{x:canvas.x+220,y:canvas.y+90}:null;
    });
    if(target){await page.mouse.click(target.x,target.y);await page.waitForTimeout(400);}
  }
  if(state==="scroll"){
    const target=await page.evaluate(()=>{
      const viewport=document.querySelector('[data-study-stage] [data-testid="csv-viewport"]');
      if(viewport){const r=viewport.getBoundingClientRect();return{x:r.x+r.width/2,y:r.y+r.height/2};}
      const canvas=[...document.querySelectorAll("[data-study-stage] canvas")].map(e=>{const r=e.getBoundingClientRect();return{area:r.width*r.height,r};}).sort((a,b)=>b.area-a.area)[0]?.r;
      return canvas?{x:canvas.x+canvas.width/2,y:canvas.y+canvas.height/2}:null;
    });
    if(target){await page.mouse.move(target.x,target.y);await page.mouse.wheel(0,900);await page.waitForTimeout(600);}
  }
}
async function capture(page, app, viewport, theme, state){
  const doc=DOCS[state]??"csv-viewer.csv";
  if(state==="loading"){
    // Keep Glide's dynamic chunk pending so the reference's own Spinner state
    // is measurable; the initial study/app chunks still load normally.
    await page.route("**/assets/*.js",route=>{
      const file=route.request().url().split("/").pop()??"";
      if(/^(client|index)-/.test(file))return;
      return route.continue();
    });
    await page.addStyleTag({content:"*{animation:none!important}"});
  }
  await page.goto(`${page.__origin}${page.__prefix}?state=${state}&theme=${theme}&doc=${doc}`,{waitUntil:state==="loading"?"domcontentloaded":"networkidle"});
  await page.waitForFunction(()=>document.documentElement.dataset.studyReady==="true",{timeout:30000});
  await page.waitForTimeout(state==="loading"?600:1600);
  await applyState(page,state);
  const metrics=await page.evaluate(()=>{const rect=e=>{const r=e.getBoundingClientRect();return{x:Math.round(r.x),y:Math.round(r.y),width:Math.round(r.width),height:Math.round(r.height)};};const stage=document.querySelector("[data-study-stage],[data-spec-stage]");const buttons=[...stage.querySelectorAll("button,[role=combobox],canvas")].filter(e=>{const r=e.getBoundingClientRect();return r.width>1&&r.height>1;}).map(e=>({label:e.getAttribute("aria-label"),tag:e.tagName,rect:rect(e)}));const text=stage.textContent.trim().replace(/\s+/g," ").slice(0,240);return{stage:rect(stage),buttons,text,canvases:stage.querySelectorAll("canvas").length};});
  const clip=metrics.stage;
  const relative=path.join(app,viewport.name,theme,`${state}.png`);const target=path.join(outDir,relative);
  mkdirSync(path.dirname(target),{recursive:true});
  await page.screenshot({path:target,clip});
  return{app,state,theme,viewport:viewport.name,screenshot:path.relative(root,target),clip,metrics};
}
async function main(){
  const appFilter=(arg("--app","reference,subject")??"").split(",").filter(Boolean);
  const stateFilter=new Set((arg("--states","")??"").split(",").filter(Boolean));
  const viewportFilter=new Set((arg("--viewports",VIEWPORTS.join(","))??"").split(",").filter(Boolean));
  const themeFilter=new Set((arg("--themes",THEMES.join(","))??"").split(",").filter(Boolean));
  const {chromium}=await loadPlaywright();const browser=await chromium.launch();
  const servers={};for(const app of appFilter)servers[app]=await serve(APPS[app]);
  const entries=[];
  try{
    for(const app of appFilter)for(const viewportName of VIEWPORTS){
      if(!viewportFilter.has(viewportName))continue;
      const viewport=parseViewport(viewportName);
      for(const theme of THEMES){if(!themeFilter.has(theme))continue;
        for(const state of ALL_STATES){if(stateFilter.size&&!stateFilter.has(state))continue;
          if(app==="reference"&&!REFERENCE_STATES.has(state))continue;
          if(app==="spec"&&!SPEC_STATES.has(state))continue;
          const context=await browser.newContext({viewport:{width:viewport.width,height:viewport.height},deviceScaleFactor:2,hasTouch:viewport.touch,colorScheme:theme});
          const page=await context.newPage();page.__origin=`http://127.0.0.1:${servers[app].address().port}`;page.__prefix=PREFIXES[app];
          try{const entry=await capture(page,app,viewport,theme,state);entries.push(entry);console.log(`  ${app} ${viewportName} ${theme} ${state} → ${entry.clip.width}x${entry.clip.height}`);}
          catch(error){console.log(`  ${app} ${viewportName} ${theme} ${state} → ERROR ${error.message}`);entries.push({app,state,theme,viewport:viewportName,error:error.message});}
          finally{await context.close();}
        }
      }
    }
  }finally{await browser.close();for(const server of Object.values(servers))server.close();}
  const log={generatedAt:new Date().toISOString(),states:[...new Set(entries.map(e=>e.state))],entries};
  mkdirSync(outDir,{recursive:true});writeFileSync(path.join(outDir,"capture-log.json"),`${JSON.stringify(log,null,2)}\n`);
  console.log(`\n▸ ${entries.length} captures`);console.log(`▸ ${path.relative(root,path.join(outDir,"capture-log.json"))}`);
}
main().catch(error=>{console.error(error);process.exit(1);});
