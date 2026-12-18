import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { before, after, test } from 'node:test';
import { runtime } from './browser-runtime.mjs';
const { chromium } = await import(process.env.PLAYWRIGHT_MODULE || 'playwright');
const styles = await readFile(new URL('../public/styles.css', import.meta.url), 'utf8');
let browser;
before(async () => { browser = await chromium.launch({headless:true, ...(process.env.CHROME_EXECUTABLE ? {executablePath:process.env.CHROME_EXECUTABLE} : {})}); });
after(async () => { await browser?.close(); });
const frame = page => page.evaluate(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))));
async function setup(t) {
  const page = await browser.newPage({viewport:{width:1200,height:900}});
  t.after(() => page.close());
  await page.setContent(`<style>${styles} #document {width:500px;height:700px;overflow:auto;padding:12px;box-sizing:border-box}</style><div id="document" class="office-viewer-surface"></div>`);
  await page.addScriptTag({content:runtime});
  await page.evaluate(() => {
    window.zoomEvents=[];
    officeTest.install('document','word','/review.docx','<div class="word-pages"><div class="word-page"><svg width="800" height="1100"><text x="40" y="80">Selectable document text</text></svg></div></div>',()=>{},()=>{});
    officeTest.fit('document','word',true, zoom => zoomEvents.push(zoom));
  });
  await frame(page);
  return page;
}
async function geometry(page) {
  return page.evaluate(() => {
    const host=document.getElementById('document');
    const paper=host.querySelector('.word-page');
    return {zoom:zoomEvents.at(-1),pageWidth:paper.getBoundingClientRect().width,available:host.clientWidth-24};
  });
}
test('fit width keeps the complete page visible and follows host resizing', async t => {
  const page=await setup(t);
  let size=await geometry(page);
  assert.ok(size.pageWidth<=size.available && size.zoom<100);
  await page.evaluate(() => {document.getElementById('document').style.width='320px';});
  await frame(page);
  const narrow=await geometry(page);
  assert.ok(narrow.zoom<size.zoom && narrow.pageWidth<=narrow.available);
  await page.evaluate(() => {document.getElementById('document').style.width='1100px';});
  await frame(page);
  assert.equal((await geometry(page)).zoom,100,'fit does not enlarge small pages beyond actual size');
});
test('manual zoom survives resizing, and re-enabling fit resumes adaptation', async t => {
  const page=await setup(t);
  await page.evaluate(() => {officeTest.fit('document','word',false,()=>{});officeTest.zoom('document',0.75);document.getElementById('document').style.width='320px';});
  await frame(page);
  assert.equal(await page.locator('.word-page').evaluate(el => el.getBoundingClientRect().width),600);
  await page.evaluate(() => officeTest.fit('document','word',true,zoom=>zoomEvents.push(zoom)));
  await frame(page);
  const fitted=await geometry(page);
  assert.ok(fitted.pageWidth<=fitted.available);
});
test('disposal retires width observers and pending callbacks', async t => {
  const page=await setup(t);
  const count=await page.evaluate(() => {officeTest.dispose('document');document.getElementById('document').style.width='300px';return zoomEvents.length;});
  await frame(page);
  assert.equal(await page.evaluate(()=>zoomEvents.length),count);
});
test('pinch changes zoom while ordinary wheel scrolling preserves it', async t => {
  const page=await setup(t);
  await page.evaluate(() => {
    officeTest.fit('document','word',false,()=>{});
    officeTest.pinch('document','word',10,200,zoom=>zoomEvents.push(zoom));
    document.getElementById('document').dispatchEvent(new WheelEvent('wheel',{deltaY:-10,ctrlKey:true,cancelable:true,clientX:100,clientY:200}));
  });
  await frame(page);
  const pinched=await page.evaluate(()=>zoomEvents.at(-1));
  await page.evaluate(()=>document.getElementById('document').dispatchEvent(new WheelEvent('wheel',{deltaY:50,cancelable:true})));
  await frame(page);
  assert.equal(await page.evaluate(()=>zoomEvents.at(-1)),pinched);
  assert.ok(pinched>59);
});

test('fit width supports pptx slides and ignores vertically stacked mobile annotation rail', async t => {
  const page = await browser.newPage({viewport:{width:600,height:900}});
  t.after(() => page.close());
  await page.setContent(`<style>${styles} #document {width:400px;height:700px;overflow:auto;padding:12px;box-sizing:border-box} .office-context-layout {display:flex;flex-direction:column;column-gap:20px} .office-context-rail {width:376px}</style><div id="document" class="office-viewer-surface"></div>`);
  await page.addScriptTag({content:runtime});
  await page.evaluate(() => {
    window.zoomEvents=[];
    officeTest.install('document','pptx','/slides.pptx','<div class="office-context-layout"><div class="word-pages pptx-pages"><article class="word-page pptx-slide"><svg width="720" height="405"></svg></article></div><aside class="office-context-rail"></aside></div>',()=>{},()=>{});
    officeTest.fit('document','pptx',true, zoom => zoomEvents.push(zoom));
  });
  await frame(page);
  const zoom = await page.evaluate(() => zoomEvents.at(-1));
  // Available width is 400 - 24 = 376, natural is 720 -> floor(376/720*100) = 52%.
  assert.equal(zoom, 52);
});

test('two-finger touch pinch zooms while single-finger touch leaves scrolling untouched', async t => {
  const page=await setup(t);
  await page.evaluate(() => {
    officeTest.fit('document','word',false,()=>{});
    officeTest.zoom('document',1.0);
    zoomEvents.length=0;
    officeTest.pinch('document','word',25,300,zoom=>zoomEvents.push(zoom));
    const host=document.getElementById('document');
    const makeTouch=(type,points)=>{
      const ev=new Event(type,{bubbles:true,cancelable:true});
      Object.defineProperty(ev,'touches',{value:points});
      return ev;
    };
    // Single-finger touch must not preventDefault or zoom.
    const single=makeTouch('touchstart',[{clientX:100,clientY:100}]);
    host.dispatchEvent(single);
    window.singlePrevented=single.defaultPrevented;
    // Two-finger pinch out from distance 100 to 150 -> ~150% zoom.
    const start=makeTouch('touchstart',[{clientX:100,clientY:200},{clientX:200,clientY:200}]);
    host.dispatchEvent(start);
    window.pinchStartPrevented=start.defaultPrevented;
    const move=makeTouch('touchmove',[{clientX:75,clientY:200},{clientX:225,clientY:200}]);
    host.dispatchEvent(move);
    window.pinchMovePrevented=move.defaultPrevented;
    host.dispatchEvent(makeTouch('touchend',[]));
  });
  await frame(page);
  assert.equal(await page.evaluate(()=>zoomEvents.at(-1)),150);
  await page.evaluate(() => {
    const host=document.getElementById('document');
    const makeTouch=(type,points)=>{
      const ev=new Event(type,{bubbles:true,cancelable:true});
      Object.defineProperty(ev,'touches',{value:points});
      return ev;
    };
    // 3->2 finger transition must lazily seed pinch and preventDefault on move.
    host.dispatchEvent(makeTouch('touchstart',[{clientX:100,clientY:200},{clientX:200,clientY:200},{clientX:300,clientY:200}]));
    host.dispatchEvent(makeTouch('touchend',[{clientX:100,clientY:200},{clientX:200,clientY:200}]));
    const seedMove=makeTouch('touchmove',[{clientX:100,clientY:200},{clientX:200,clientY:200}]);
    host.dispatchEvent(seedMove);
    window.threeToTwoSeedPrevented=seedMove.defaultPrevented;
    const zoomMove=makeTouch('touchmove',[{clientX:50,clientY:200},{clientX:250,clientY:200}]);
    host.dispatchEvent(zoomMove);
    window.threeToTwoMovePrevented=zoomMove.defaultPrevented;
    host.dispatchEvent(makeTouch('touchend',[]));
  });
  await frame(page);
  const result=await page.evaluate(()=>({
    singlePrevented:window.singlePrevented,
    pinchStartPrevented:window.pinchStartPrevented,
    pinchMovePrevented:window.pinchMovePrevented,
    threeToTwoSeedPrevented:window.threeToTwoSeedPrevented,
    threeToTwoMovePrevented:window.threeToTwoMovePrevented,
    zoom:zoomEvents.at(-1),
  }));
  assert.equal(result.singlePrevented,false);
  assert.equal(result.pinchStartPrevented,true);
  assert.equal(result.pinchMovePrevented,true);
  assert.equal(result.threeToTwoSeedPrevented,true);
  assert.equal(result.threeToTwoMovePrevented,true);
  assert.equal(result.zoom,300);
  // Lifting a 3rd finger during an active 2-finger pinch must reset baseline so
  // the remaining 2-finger pair re-seeds cleanly at current zoom without jumping.
  await page.evaluate(() => {
    officeTest.zoom('document',1.0);
    zoomEvents.length=0;
    const host=document.getElementById('document');
    const makeTouch=(type,points)=>{
      const ev=new Event(type,{bubbles:true,cancelable:true});
      Object.defineProperty(ev,'touches',{value:points});
      return ev;
    };
    host.dispatchEvent(makeTouch('touchstart',[{clientX:100,clientY:200},{clientX:200,clientY:200}]));
    host.dispatchEvent(makeTouch('touchend',[{clientX:100,clientY:200},{clientX:350,clientY:200}]));
    host.dispatchEvent(makeTouch('touchmove',[{clientX:100,clientY:200},{clientX:350,clientY:200}]));
    host.dispatchEvent(makeTouch('touchend',[]));
  });
  await frame(page);
  assert.equal(await page.evaluate(()=>zoomEvents.length),0,'re-seeding after 3->2 lift must not jump zoom');
});
