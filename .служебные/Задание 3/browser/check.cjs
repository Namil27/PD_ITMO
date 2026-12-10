const {chromium}=require('playwright');
const fs=require('fs');
(async()=>{
const browser=await chromium.launch({executablePath:'/usr/bin/chromium',headless:true,args:['--no-sandbox']});
const page=await browser.newPage({viewport:{width:1440,height:1000}});
const base=process.argv[2]||'http://127.0.0.1:8765/style-guide-project/';
let results=[];
for(const slug of ['', 'accessibility/', 'examples/project-readme/', 'examples/local-build/']){
const r=await page.goto(base+slug);await page.locator('h1').waitFor();
results.push({url:base+slug,status:r.status(),h1:await page.locator('h1').allTextContents(),overflow:await page.evaluate(()=>document.documentElement.scrollWidth>innerWidth)});
await page.screenshot({path:'.служебные/Задание 3/'+(slug.replaceAll('/','-')||'home')+'.png',fullPage:true});
}
await page.goto(base+'accessibility/');
// A 720 CSS-pixel viewport reproduces the layout width at 200% zoom in a 1440-pixel window.
await page.setViewportSize({width:720,height:700});
await page.screenshot({path:'.служебные/Задание 3/narrow.png',fullPage:true});
results.push({narrowOverflow:await page.evaluate(()=>document.documentElement.scrollWidth>innerWidth)});
let focus=[];for(let i=0;i<8;i++){await page.keyboard.press('Tab');focus.push(await page.evaluate(()=>({tag:document.activeElement.tagName,text:document.activeElement.textContent.trim().slice(0,60)})));}
results.push({keyboard:focus});
await browser.close();fs.writeFileSync('.служебные/Задание 3/browser-results.json',JSON.stringify(results,null,2));console.log(JSON.stringify(results));
})();
