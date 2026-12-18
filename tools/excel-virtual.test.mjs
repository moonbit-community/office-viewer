import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { before, after, test } from 'node:test';
import { runtime } from './browser-runtime.mjs';
const { chromium } = await import(process.env.PLAYWRIGHT_MODULE || 'playwright');
const styles = await readFile(new URL('../public/styles.css', import.meta.url), 'utf8');
const bytes = (await readFile(new URL('./fixtures/large-workbook.xlsx', import.meta.url))).toString('base64');
let browser;
before(async () => { browser = await chromium.launch({headless:true}); });
after(async () => { await browser?.close(); });
async function setup(t, fillColor) {
  const page = await browser.newPage({viewport:{width:1200,height:900}});
  const errors=[]; page.on('pageerror', e=>errors.push(e.message));
  t.after(async()=>{await page.close(); assert.deepEqual(errors,[]);});
  await page.setContent(`<style>${styles} #document{width:900px;height:800px}</style><div id="document" class="surface sheet-surface"></div>`);
  await page.addScriptTag({content:runtime});
  await page.evaluate(({bytes,fillColor})=>{
    window.events=[];
    window.html=officeTest.renderExcel(bytes);
    if(window.html.startsWith('ERROR:')) throw new Error(window.html);
    if(fillColor){
      const content=document.createElement('template');content.innerHTML=window.html;
      const metadata=content.content.querySelector('.office-virtual-workbook');
      const model=JSON.parse(metadata.textContent);
      // Exercise an unfilled style alongside an explicit fill in the virtual data.
      model.styles['0']='font-weight:bold';
      model.styles['1']=`background-color:${fillColor}`;
      model.sheets.Sparse.cells.find(([row,col])=>row===1&&col===1)[3]=0;
      model.sheets.Sparse.cells.push([1,2,'FILLED',1,'',false]);
      metadata.textContent=JSON.stringify(model);
      window.html=content.innerHTML;
    }
    officeTest.install('document','excel','/docs/large.xlsx',window.html,v=>events.push(JSON.parse(v)),()=>{});
    officeTest.freeze('document');
  },{bytes,fillColor});
  await frame(page);
  return page;
}
async function frame(page){await page.evaluate(()=>new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r))));}
async function search(page,value){await page.evaluate(v=>officeTest.search('document',v),value);await frame(page);}
async function drag(page,start,end){
  const a=await page.locator(`td[data-cell="${start}"]`).boundingBox();
  const b=await page.locator(`td[data-cell="${end}"]`).boundingBox();
  assert.ok(a && b);
  await page.mouse.move(a.x+a.width/2,a.y+a.height/2);await page.mouse.down();
  await page.mouse.move(b.x+b.width/2,b.y+b.height/2);await page.mouse.up();
}
test('all Excel rows and columns remain reachable with bounded cell nodes',async t=>{
  const page=await setup(t);
  assert.ok(await page.locator('td[data-cell]').count()<3000);
  assert.equal(await page.locator('td[data-cell="A1"]').textContent(),'START');
  await page.locator('section[data-sheet="Sparse"] .office-sheet-viewport').evaluate(v=>{v.scrollTop=v.scrollHeight;v.scrollLeft=v.scrollWidth;});
  await frame(page);
  assert.equal(await page.locator('td[data-cell="XFD1048576"]').textContent(),'LAST_CELL');
  assert.ok(await page.locator('td[data-cell]').count()<3000);
  await page.locator('section[data-sheet="Sparse"] .office-sheet-viewport').evaluate(v=>{v.scrollTop=0;v.scrollLeft=0;});await frame(page);
  assert.equal(await page.locator('td[data-cell="A1"]').textContent(),'START');
  assert.equal(await page.locator('.truncated').count(),0);
});
test('unfilled frozen cells stay opaque while headers and authored fills retain their colors',async t=>{
  const page=await setup(t,'#dce6f0');
  await page.addStyleTag({content:'#document td { background-color: transparent; }'});
  const sheet=page.locator('section[data-sheet="Sparse"]');
  const colors=()=>sheet.locator('td[data-cell="A1"],td[data-cell="B1"],th').evaluateAll(cells=>({
    unfilled:getComputedStyle(cells.find(c=>c.dataset.cell==='A1')).backgroundColor,
    filled:getComputedStyle(cells.find(c=>c.dataset.cell==='B1')).backgroundColor,
    headers:cells.filter(c=>c.tagName==='TH').map(c=>getComputedStyle(c).backgroundColor),
  }));
  const initial=await colors();
  assert.equal(initial.unfilled,'rgb(255, 255, 255)');
  assert.equal(initial.filled,'rgb(220, 230, 240)');
  assert.ok(initial.headers.length>0);
  assert.ok(initial.headers.every(color=>color!=='rgb(255, 255, 255)'&&color!=='rgba(0, 0, 0, 0)'));
  await sheet.locator('.office-sheet-viewport').evaluate(v=>{v.scrollTop=2000;});
  await frame(page);
  const scrolled=await colors();
  assert.equal(scrolled.unfilled,initial.unfilled);
  assert.equal(scrolled.filled,initial.filled);
  assert.ok(scrolled.headers.every(color=>initial.headers.includes(color)));
});
test('full-data search reveals cells beyond the previous row and column limits',async t=>{
  const page=await setup(t);
  await search(page,'BEYOND_1000');
  assert.equal(await page.locator('td.office-search-hit').textContent(),'BEYOND_1000');
  await drag(page,'A1200','B1200');
  const event=await page.evaluate(()=>events.at(-1));
  assert.equal(event.range,'A1200:B1200');
  assert.equal(event.cells.find(c=>c.address==='B1200').text,'42');
  assert.equal(await page.locator('td[data-cell="B1200"]').getAttribute('data-formula'),'21*2');
  await search(page,'BEYOND_256');
  assert.equal(await page.locator('td.office-search-hit').getAttribute('data-cell'),'IW1200');
  await search(page,'LAST_CELL');
  assert.equal(await page.locator('td.office-search-hit').getAttribute('data-cell'),'XFD1048576');
});
test('merged source coordinates, frozen panes, zoom and disposal survive lazy rendering',async t=>{
  const page=await setup(t);
  await search(page,'MERGED');
  const merged=page.locator('td[data-cell="A1000"]');
  assert.equal(await merged.getAttribute('rowspan'),'3');
  assert.equal(await merged.getAttribute('colspan'),'2');
  await drag(page,'A1000','A1000');
  assert.equal(await page.evaluate(()=>events.at(-1).range),'A1000:B1002');
  await page.evaluate(()=>officeTest.zoom('document',1.5));await frame(page);
  await search(page,'LAST_CELL');
  assert.equal(await page.locator('td[data-cell="XFD1048576"]').textContent(),'LAST_CELL');
  await page.evaluate(()=>officeTest.dispose('document'));
  const count=await page.locator('td[data-cell]').count();
  await page.locator('section[data-sheet="Sparse"] .office-sheet-viewport').evaluate(v=>{v.scrollTop=0;v.scrollLeft=0;});await frame(page);
  assert.equal(await page.locator('td[data-cell]').count(),count);
});

test('range selection keeps its source anchor when scrolling recycles the original nodes',async t=>{
  const page=await setup(t);
  await search(page,'BEYOND_1000');
  const a=await page.locator('td[data-cell="A1200"]').boundingBox();
  await page.mouse.move(a.x+a.width/2,a.y+a.height/2);await page.mouse.down();
  await page.locator('section[data-sheet="Sparse"] .office-sheet-viewport').evaluate(v=>{v.scrollTop+=2000;});await frame(page);
  const target=await page.locator('td[data-cell]').evaluateAll(cells=>cells.filter(c=>+c.dataset.row>1250&&c.dataset.col==='1').map(c=>({address:c.dataset.cell,...(()=>{const r=c.getBoundingClientRect();return {x:r.x+r.width/2,y:r.y+r.height/2};})()})).find(p=>p.y>150&&p.y<500));
  assert.ok(target);
  await page.mouse.move(target.x,target.y);await page.mouse.up();
  const event=await page.evaluate(()=>events.at(-1));
  assert.equal(event.range,`A1200:${target.address}`);
  assert.equal(event.cells.find(c=>c.address==='A1200').text,'BEYOND_1000');
  await page.evaluate(()=>officeTest.clear('document'));
  await page.locator('section[data-sheet="Sparse"] .office-sheet-viewport').evaluate(v=>{v.scrollTop+=100;});await frame(page);
  assert.equal(await page.locator('.office-cell-selected').count(),0);
});

test('inactive sheets release their cell nodes and Notes navigate into an unloaded window',async t=>{
  const page=await setup(t);
  assert.equal(await page.locator('section[data-sheet="Other"] td').count(),0);
  await search(page,'SECOND_TAIL');
  assert.equal(await page.locator('td.office-search-hit').getAttribute('data-cell'),'A1500');
  assert.equal(await page.locator('section[data-sheet="Sparse"] td').count(),0);
  assert.equal(await page.getByRole("button",{name:"Show source",exact:true}).isEnabled(),true);
  const found=await page.evaluate(()=>{
    const annotations=JSON.parse(document.querySelector('.office-annotations-metadata').textContent);
    const item=annotations.items.find(item=>item.anchor.cell==='IW1200');
    return officeTest.focus('document',JSON.stringify(item));
  });
  assert.equal(found,true);await frame(page);
  assert.equal(await page.locator('td[data-cell="IW1200"] .office-note-marker').count(),1);
  await page.locator('td[data-cell="IW1200"]').click();
  assert.equal(await page.locator('[data-excel-value]').textContent(),'BEYOND_256');
  assert.equal(await page.locator('section[data-sheet="Other"] td').count(),0);
});

test('clearing an older feedback selection preserves a newer pointer gesture while Escape cancels it',async t=>{
  const page=await setup(t);
  await search(page,'BEYOND_1000');
  const cell=await page.locator('td[data-cell="A1200"]').boundingBox();
  await page.mouse.move(cell.x+cell.width/2,cell.y+cell.height/2);
  await page.mouse.down();
  await page.evaluate(()=>officeTest.clear('document'));
  await page.mouse.up();
  assert.equal(await page.evaluate(()=>events.at(-1).range),'A1200');
  const before=await page.evaluate(()=>events.length);
  await page.mouse.down();await page.keyboard.press('Escape');await page.mouse.up();
  assert.equal(await page.evaluate(()=>events.length),before);
});

test('__officeSearchExcel counts and navigates virtual matches across rows and columns',async t=>{
  const page=await setup(t);
  const first=await page.evaluate(()=>document.getElementById('document').__officeSearchExcel('BEYOND',0,true));
  assert.equal(first.current,1);
  assert.ok(first.total>=2);
  await frame(page);
  assert.equal(await page.locator('td.office-search-current').getAttribute('data-cell'),'A1200');
  const second=await page.evaluate(()=>document.getElementById('document').__officeSearchExcel('BEYOND',1,true));
  assert.equal(second.current,2);
  assert.equal(second.total,first.total);
  await frame(page);
  assert.equal(await page.locator('td.office-search-current').getAttribute('data-cell'),'IW1200');
  const cleared=await page.evaluate(()=>document.getElementById('document').__officeSearchExcel('',0,false));
  assert.deepEqual(cleared,{current:0,total:0});
  await frame(page);
  assert.equal(await page.locator('td.office-search-current').count(),0);
});

test('virtual note markers emit no literal text, cross-boundary merge copy stays sorted, and empty cells emit canonical selection',async t=>{
  const page=await setup(t);
  await page.evaluate(()=>{
    const annotations=JSON.parse(document.querySelector('.office-annotations-metadata').textContent);
    const item=annotations.items.find(item=>item.anchor.cell==='IW1200');
    officeTest.focus('document',JSON.stringify(item));
  });
  await frame(page);
  const marker=page.locator('td[data-cell="IW1200"] .office-note-marker');
  assert.equal(await marker.count(),1);
  assert.equal(await marker.textContent(),'');
  assert.equal(await page.locator('td[data-cell="IW1200"]').textContent(),'BEYOND_256');
  // Select an empty cell and verify a canonical empty selection entry is emitted.
  await search(page,'START');
  await drag(page,'C1','C1');
  const emptySel=await page.evaluate(()=>events.at(-1));
  assert.equal(emptySel.range,'C1');
  assert.deepEqual(emptySel.cells,[{address:'C1',row:1,column:3,text:''}]);
  // Re-install with unsorted records and a merge A2:B3, then select starting inside the merge at C3..B2 (anchor outside top-left).
  await page.evaluate(()=>{
    const content=document.createElement('template');content.innerHTML=window.html;
    const metadata=content.content.querySelector('.office-virtual-workbook');
    const model=JSON.parse(metadata.textContent);
    model.sheets.Sparse.merges=[[2,1,3,2]];
    model.sheets.Sparse.cells=[
      [3,3,'TAIL',0,'',false],
      [2,1,'SPAN_TOP_LEFT',0,'',false],
      [1,2,'HIT_EARLY',0,'',false],
      [1,1,'START',0,'',false],
    ];
    metadata.textContent=JSON.stringify(model);
    officeTest.install('document','excel','/docs/sorted.xlsx',content.innerHTML,v=>events.push(JSON.parse(v)),()=>{});
    officeTest.freeze('document');
  });
  await frame(page);
  // Search matches must be sorted by (row, col) regardless of JSON record order.
  const firstHit=await page.evaluate(()=>document.getElementById('document').__officeSearchExcel('T',0,false));
  assert.ok(firstHit.total>=3);
  await frame(page);
  assert.equal(await page.locator('td.office-search-current').getAttribute('data-cell'),'A1');
  // Drag across B1..C3 so merge A2:B3 starts strictly left of the selection bounds (B1:C3).
  await drag(page,'B1','C3');
  const crossMergedSel=await page.evaluate(()=>events.at(-1));
  assert.equal(crossMergedSel.range,'B1:C3');
  assert.deepEqual(crossMergedSel.cells.map(c=>c.address),['B1','A2','C3']);
  assert.equal(crossMergedSel.cells[1].text,'SPAN_TOP_LEFT');
});

test('virtual Excel fit-width stays readable, touch scrolling preserves selection, and disposal clears active sheet',async t=>{
  const page=await setup(t);
  await page.evaluate(()=>{
    window.zooms=[];
    officeTest.fit('document','excel',true,z=>zooms.push(z));
  });
  await frame(page);
  const fitted=await page.evaluate(()=>zooms.at(-1));
  assert.ok(fitted>=50 && fitted<=100,`virtual Excel fit-width should stay >= 50%, got ${fitted}`);
  // Select A1 via mouse, then simulate a touch drag (scroll) — must not preventDefault or wipe selection.
  await drag(page,'A1','A1');
  const beforeCount=await page.evaluate(()=>events.length);
  const touchResult=await page.evaluate(()=>{
    const cell=document.querySelector('td[data-cell="A1"]');
    const down=new PointerEvent('pointerdown',{bubbles:true,cancelable:true,pointerType:'touch',pointerId:11,clientX:100,clientY:100});
    cell.dispatchEvent(down);
    window.dispatchEvent(new PointerEvent('pointermove',{bubbles:true,cancelable:true,pointerType:'touch',pointerId:11,clientX:100,clientY:140}));
    window.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,cancelable:true,pointerType:'touch',pointerId:11,clientX:100,clientY:140}));
    return {defaultPrevented:down.defaultPrevented,selectedCount:document.querySelectorAll('td.office-cell-selected').length};
  });
  assert.equal(touchResult.defaultPrevented,false);
  assert.equal(touchResult.selectedCount,1);
  assert.equal(await page.evaluate(()=>events.length),beforeCount);
  // A clean touch tap (no movement) selects the tapped cell.
  await page.evaluate(()=>{
    const cell=document.querySelector('td[data-cell="B1"]');
    cell.dispatchEvent(new PointerEvent('pointerdown',{bubbles:true,cancelable:true,pointerType:'touch',pointerId:12,isPrimary:true,clientX:120,clientY:100}));
    window.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,cancelable:true,pointerType:'touch',pointerId:12,isPrimary:true,clientX:120,clientY:100}));
  });
  assert.equal(await page.evaluate(()=>events.at(-1).range),'B1');
  // Orphaned touch pointerdown without pointerup must self-heal on blur and on next isPrimary pointerdown.
  await page.evaluate(()=>{
    const a1=document.querySelector('td[data-cell="A1"]');
    a1.dispatchEvent(new PointerEvent('pointerdown',{bubbles:true,cancelable:true,pointerType:'touch',pointerId:21,isPrimary:true,clientX:100,clientY:100}));
    window.dispatchEvent(new Event('blur'));
    const c1=document.querySelector('td[data-cell="C1"]');
    c1.dispatchEvent(new PointerEvent('pointerdown',{bubbles:true,cancelable:true,pointerType:'touch',pointerId:22,isPrimary:false,clientX:140,clientY:100}));
    window.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,cancelable:true,pointerType:'touch',pointerId:22,isPrimary:false,clientX:140,clientY:100}));
  });
  assert.equal(await page.evaluate(()=>events.at(-1).range),'C1');
  await page.evaluate(()=>{
    const a1=document.querySelector('td[data-cell="A1"]');
    a1.dispatchEvent(new PointerEvent('pointerdown',{bubbles:true,cancelable:true,pointerType:'touch',pointerId:23,isPrimary:true,clientX:100,clientY:100}));
    // Never deliver pointerup for id 23; next gesture with isPrimary=true must clear stale map and select A1.
    a1.dispatchEvent(new PointerEvent('pointerdown',{bubbles:true,cancelable:true,pointerType:'touch',pointerId:24,isPrimary:true,clientX:100,clientY:100}));
    window.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,cancelable:true,pointerType:'touch',pointerId:24,isPrimary:true,clientX:100,clientY:100}));
  });
  assert.equal(await page.evaluate(()=>events.at(-1).range),'A1');
  // Switch to narrow Other sheet while fit-width is active: zoom must refit to 100%.
  await page.getByRole('tab',{name:'Other',exact:true}).click();
  await frame(page);
  await frame(page);
  assert.equal(await page.evaluate(()=>zooms.at(-1)),100);
  assert.equal(await page.locator('#document').getAttribute('data-office-active-sheet'),'Other');
  await page.evaluate(()=>{
    officeTest.install('document','excel','/docs/large.xlsx',window.html,v=>events.push(JSON.parse(v)),()=>{});
    officeTest.freeze('document');
  });
  await frame(page);
  assert.equal(await page.locator('#document').getAttribute('data-office-active-sheet'),'Other');
  await page.evaluate(()=>{
    officeTest.install('document','excel','/docs/another.xlsx',window.html,v=>events.push(JSON.parse(v)),()=>{});
    officeTest.freeze('document');
  });
  await frame(page);
  assert.equal(await page.locator('#document').getAttribute('data-office-active-sheet'),'Sparse');
  await page.evaluate(()=>officeTest.dispose('document'));
  assert.equal(await page.locator('#document').getAttribute('data-office-active-sheet'),null);
});
