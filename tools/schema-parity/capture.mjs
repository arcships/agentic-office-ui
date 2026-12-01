#!/usr/bin/env node
/** SchemaBuilder parity study (#299). */
import { createReadStream, existsSync, statSync, mkdirSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, "../..");
const outDir = path.join(root, "docs/testing/schema-parity-study/captures");
const APPS = {
  reference: path.join(root, "tools/extend-reference/dist"),
  subject: path.join(root, "tools/vue-reference/dist"),
};
const ALL_STATES = ["default","hover","focus","enum-collapsed","type-menu","array-open","array-menu","json","empty","drag","validation","read-only","loading","error"];
const REFERENCE_STATES = new Set(["default","hover","focus","enum-collapsed","type-menu","array-open","array-menu","json","empty","drag"]);
const VIEWPORTS = ["1440x900","390x844","390x844:touch"];
const THEMES = ["light","dark"];
const mime = { ".html":"text/html", ".js":"text/javascript", ".css":"text/css", ".woff2":"font/woff2", ".png":"image/png", ".wasm":"application/wasm" };
function arg(name, fallback){const i=process.argv.indexOf(name);return i>=0?process.argv[i+1]:fallback;}
function parseViewport(spec){const [size,mode]=spec.split(":");const [width,height]=size.split("x").map(Number);return{width,height,touch:mode==="touch",name:spec};}
function serve(dirname){return new Promise(resolve=>{const server=createServer((req,res)=>{const url=new URL(req.url??"/","http://127.0.0.1");const file=path.join(dirname,decodeURIComponent(url.pathname));if(!existsSync(file)||statSync(file).isDirectory()){res.writeHead(404);res.end();return;}res.writeHead(200,{"content-type":mime[path.extname(file)]??"application/octet-stream"});createReadStream(file).pipe(res);});server.listen(0,"127.0.0.1",()=>resolve(server));});}
async function loadPlaywright(){return import(pathToFileURL(`${process.env.HOME}/.local/share/mise/installs/playwright/latest/node_modules/playwright/index.mjs`).href);}
async function clickIf(page, selector){const l=page.locator(selector).first();if(await l.count()){await l.click({force:true});return true;}return false;}
async function applyState(page, state){
  if(state==="hover"){
    const row=page.locator('[data-schema-builder-property-row-id], [data-field-id]').first();
    if(await row.count()) await row.hover();
    await page.waitForTimeout(250);
  }
  if(state==="focus"){
    const handle=page.locator('.sb-drag-handle, button[aria-label^="Drag "]').first();
    if(await handle.count()) await handle.focus();
    await page.waitForTimeout(200);
  }
  if(state==="enum-collapsed"){
    const trigger=page.locator('button', { hasText: /Configure enums|Configure schema/ }).first();
    if(await trigger.count()) await trigger.click();
    await page.waitForTimeout(350);
  }
  if(state==="type-menu"){
    const trigger=page.locator('.sb-type-trigger').first();
    if(await trigger.count()) await trigger.click();
    else {
      const fallback=page.locator('button').filter({ hasText: /^String$/ }).first();
      if(await fallback.count()) await fallback.click();
    }
    await page.waitForTimeout(350);
  }
  if(state==="array-open"||state==="array-menu"){
    const stage=await page.locator("[data-study-stage]").boundingBox();
    if(stage){await page.mouse.move(stage.x+stage.width/2,stage.y+stage.height/2);await page.mouse.wheel(0,700);}
    await page.waitForTimeout(500);
    if(state==="array-menu"){
      const trigger=page.locator('.sb-type-trigger--item, button').filter({hasText:/Array<object>/}).last();
      if(await trigger.count()) await trigger.click();
      await page.waitForTimeout(350);
    }
  }
  if(state==="json"){
    const tab=page.getByRole("tab",{name:/JSON/});
    if(await tab.count()) await tab.click();
    await page.waitForTimeout(2500);
  }
  if(state==="drag"){
    const handle=page.locator('.sb-drag-handle, button[aria-label^="Drag "]').first();
    if(await handle.count()){
      const box=await handle.boundingBox();
      if(box){
        await page.mouse.move(box.x+box.width/2,box.y+box.height/2);
        await page.mouse.down();
        await page.mouse.move(box.x+60,box.y+90,{steps:6});
        await page.waitForTimeout(350);
      }
    }
  }
}
async function capture(page, app, viewport, theme, state){
  await page.goto(`${page.__origin}${page.__prefix}?state=${state}&theme=${theme}`,{waitUntil:"networkidle"});
  await page.waitForFunction(()=>document.documentElement.dataset.studyReady==="true",{timeout:30000});
  await page.waitForTimeout(1600);
  await applyState(page,state);
  const metrics=await page.evaluate(()=>{const rect=e=>{const r=e.getBoundingClientRect();return{x:Math.round(r.x),y:Math.round(r.y),width:Math.round(r.width),height:Math.round(r.height)};};const stage=document.querySelector("[data-study-stage]");return{stage:rect(stage),text:stage.textContent.trim().replace(/\s+/g," ").slice(0,280),tables:[...stage.querySelectorAll("table")].map(rect),rows:[...stage.querySelectorAll("tbody")].map(rect),badges:[...stage.querySelectorAll(".sb-type-badge, [class*=rounded-full]")].filter(e=>e.getBoundingClientRect().height>10&&e.getBoundingClientRect().height<40).map(e=>({text:e.textContent.trim(),rect:rect(e)})).slice(0,8)};});const clip=metrics.stage;const relative=path.join(app,viewport.name,theme,`${state}.png`);const target=path.join(outDir,relative);mkdirSync(path.dirname(target),{recursive:true});await page.screenshot({path:target,clip});return{app,state,theme,viewport:viewport.name,screenshot:path.relative(root,target),clip,metrics};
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
          const context=await browser.newContext({viewport:{width:viewport.width,height:viewport.height},deviceScaleFactor:2,hasTouch:viewport.touch,colorScheme:theme});
          const page=await context.newPage();page.__origin=`http://127.0.0.1:${servers[app].address().port}`;page.__prefix="/schema-parity-study.html";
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
