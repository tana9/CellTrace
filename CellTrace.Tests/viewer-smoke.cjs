const fs=require('node:fs'),vm=require('node:vm'),a=require('node:assert/strict');
class E{constructor(tagName='div'){this.tagName=tagName;this.children=[];this.value='';this.dataset={};this.attrs={};this.style={setProperty(k,v){this[k]=v}};this.classList={contains:name=>(this.className??'').split(' ').includes(name),add(){},remove(){}}}append(...c){this.children.push(...c)}insertBefore(child,before){this.children.splice(this.children.indexOf(before),0,child)}replaceChildren(...c){this.children=c}setAttribute(k,v){this.attrs[k]=v}removeAttribute(k){delete this.attrs[k]}getAttribute(k){return this.attrs[k]??null}contains(n){return this.all().includes(n)}addEventListener(k,v){this[k]=v}focus(){this.focused=true}scrollIntoView(){this.scrolled=true}querySelector(selector){if(selector==='button')return this.all().find(n=>n.tagName==='button')??null;if(selector==='.cell[tabindex="0"]')return this.all().find(n=>n.classList.contains('cell')&&n.tabIndex===0)??null;throw Error('Unexpected selector '+selector)}setPointerCapture(){}getContext(type){if(this.tagName!=='canvas'||type!=='2d')return null;return {font:'',measureText(){return {width:this.font.includes('"Wide"')?8:7}}}}getBoundingClientRect(){return {left:41,top:28,right:133,bottom:56,width:92,height:28}}get tHead(){return {offsetHeight:28}}all(){return [this,...this.children.flatMap(c=>c.all())]}}
const elements={},documentEvents={};const ctx=vm.createContext({HTMLElement:E,document:{documentElement:{clientWidth:1280,clientHeight:840},addEventListener:(type,handler)=>documentEvents[type]=handler,createElement:tag=>new E(tag),getElementById:id=>elements[id]??=new E()},workbook:JSON.parse(fs.readFileSync('CellTrace.Tests/bin/Debug/net11.0-windows/sales-snapshot.json','utf8'))});
ctx.window=undefined;ctx.reviewRequest=null;
const clip=[];ctx.navigator={clipboard:{writeText:t=>{clip.push(t);return Promise.resolve();}}};
const stored=new Map();let storageWrites=0;ctx.localStorage={getItem:k=>stored.get(k)??null,setItem:(k,v)=>{storageWrites++;stored.set(k,String(v));},removeItem:k=>{stored.delete(k);}};
for (const asset of ['viewer-dom.js', 'cell-address.js', 'grid-layout.js', 'grid-keyboard.js', 'formula-preview.js', 'reference-tree.js', 'cell-search.js', 'panel-splitter.js', 'formula-dock-splitter.js', 'checks-review-detail.js', 'source-preview.js', 'cell-copy.js', 'viewer-state.js', 'navigation.js', 'navigation-history.js', 'viewer-shortcuts.js', 'cell-styles.js', 'column-widths.js', 'row-heights.js', 'grid.js', 'grid-spill.js', 'grid-decoration.js', 'dependent-index.js', 'lookup-estimate.js', 'references-panel.js', 'trace-inputs.js', 'grid-highlight.js', 'range-selection.js', 'sheet-list.js', 'formula-inventory.js', 'formula-list-state.js', 'formula-list-layout.js', 'formula-list-filters.js', 'formula-list-table.js', 'formula-list.js', 'search-navigation.js', 'reference-path.js', 'pinned-cells.js', 'cell-menu.js', 'browser-menu.js', 'cell-inspector.js', 'if-analysis.js', 'checks-review.js', 'address-jump.js', 'workbook-load.js', 'viewer-render.js', 'viewer.js']) vm.runInContext(fs.readFileSync('CellTrace/Presentation/WebUi/'+asset,'utf8'),ctx,{filename:asset});
const run=s=>vm.runInContext(s,ctx);
// The tree's first level (the selected cell's direct sources or dependents): each row's label, value and link.
const levelOne=()=>{const root=elements['trace-tree'].children[0]?.children[0];const list=root?.children.find(c=>c.tagName==='ul');return (list?.children??[]).filter(li=>li.children[0]?.className==='trace-row').map(li=>{const parts=li.children[0].children.filter(p=>p.className!=='trace-toggle'&&p.className!=='trace-badge');return {label:parts[0]?.textContent,value:parts[1]?.textContent,link:parts[0]};});};
const sourceRow=i=>levelOne().at(i)?.link;
const treeText=()=>run("referenceTreeText($('trace-tree'))");
a.equal(run('loadWorkbook(workbook)'),true);
// A workbook saved in manual calculation says its saved results may be older than their inputs.
a.equal(elements['calc-notice'].hidden,true);run('loadWorkbook({...workbook,manualCalculation:true})');a.equal(elements['calc-notice'].hidden,false);run('loadWorkbook(workbook)');a.equal(elements['calc-notice'].hidden,true);
// The sample's layout, read from its snapshot so that expectations follow the sample when rows are added to it.
const layout=(()=>{
 const column=c=>{let s='';for(;c>0;c=Math.floor((c-1)/26))s=String.fromCharCode(65+(c-1)%26)+s;return s;};
 const point=address=>{const m=/^([A-Z]+)(\d+)$/.exec(address);return {r:+m[2],c:[...m[1]].reduce((n,ch)=>n*26+ch.charCodeAt(0)-64,0)};};
 const address=(r,c)=>column(c)+r;
 const sheetOf=name=>ctx.workbook.sheets.find(s=>s.name===name);
 // Filled as the viewer counts it: a formula or a saved value; formatting alone does not count.
 const filled=(name,r,c)=>{const cell=sheetOf(name).cells.find(x=>x.address===address(r,c));return !!cell&&(cell.formula!=null||(cell.valueState!=='blank'&&(cell.value??'')!==''));};
 const hiddenRow=(name,r)=>(sheetOf(name).rowHeights??[]).some(h=>h.isHidden&&r>=h.firstRow&&r<=h.lastRow);
 const hiddenColumn=(name,c)=>(sheetOf(name).columnWidths??[]).some(w=>w.isHidden&&c>=w.firstColumn&&c<=w.lastColumn);
 const step=(name,p,dr,dc)=>{let q={r:p.r+dr,c:p.c+dc};while(q.r>=1&&q.c>=1&&(hiddenRow(name,q.r)||hiddenColumn(name,q.c)))q={r:q.r+dr,c:q.c+dc};return q.r>=1&&q.c>=1?q:null;};
 /** The last filled row and column, merged areas included, as Ctrl+End finds them. */
 const usedEnd=name=>{const s=sheetOf(name);let r=0,c=0;for(const cell of s.cells){const p=point(cell.address);if(!filled(name,p.r,p.c))continue;const m=s.mergedRanges.map(x=>x.split(':').map(point)).find(([f,l])=>p.r>=f.r&&p.r<=l.r&&p.c>=f.c&&p.c<=l.c);r=Math.max(r,m?m[1].r:p.r);c=Math.max(c,m?m[1].c:p.c);}return {r,c};};
 /** Where Ctrl+arrow lands when a filled cell lies ahead: the end of the run, or the next filled cell. */
 const ctrlStep=(name,from,dr,dc)=>{
  let p=point(from),q=step(name,p,dr,dc);
  if(filled(name,p.r,p.c)&&q&&filled(name,q.r,q.c)){for(;q&&filled(name,q.r,q.c);q=step(name,q,dr,dc))p=q;return address(p.r,p.c);}
  const end=usedEnd(name);
  for(;q&&q.r<=end.r&&q.c<=end.c;q=step(name,q,dr,dc))if(filled(name,q.r,q.c))return address(q.r,q.c);
  throw Error('Nothing filled ahead of '+name+'!'+from);
 };
 const firstHiddenRow=name=>(sheetOf(name).rowHeights??[]).find(h=>h.isHidden)?.firstRow;
 return {column,address,usedEnd,ctrlStep,firstHiddenRow};
})();
a.equal(elements.welcome.hidden,true);a.equal(elements['sheet-title'].textContent,'集計');a.equal(elements.summary.attrs['data-state'],'cached');a.equal(elements.grid.all().filter(n=>n.className==='active-head').length,2);a.equal(elements.selected.textContent,'集計!B3');a.equal(elements.value.textContent,'11,240');a.equal(elements.tabs.children.find(x=>x.textContent==='売上明細').className,'has-reference');a.match(sourceRow(0).textContent,/SalesAmounts → 売上明細!E4:E6/);
a.equal(elements.grid.attrs.role,'grid');a.equal(elements.grid.attrs['aria-rowcount'],'1048577');a.equal(elements.grid.attrs['aria-colcount'],'16385');
{const selected=elements.grid.all().find(x=>x.attrs.role==='gridcell'&&x.tabIndex===0);a.equal(selected.attrs['aria-selected'],'true');a.equal(selected.attrs['aria-label'],'集計!B3: 11,240');a.equal(selected.attrs['aria-rowindex'],'4');a.equal(selected.attrs['aria-colindex'],'3');a.ok(elements.grid.all().some(x=>x.attrs['aria-selected']==='false'));}
sourceRow(0).click();a.equal(elements.selected.textContent,'売上明細!E4');a.equal(levelOne().length,2);for(const cell of ['C4','D4','E5','E6'])a.match(elements.grid.all().find(x=>x.title?.startsWith('売上明細!'+cell+':')).className,/\bref\b/);a.ok(elements.grid.all().some(n=>n.colSpan===5));a.equal(elements.grid.all().find(n=>n.colSpan===5).children[0].attrs['aria-colspan'],'5');elements.back.click();a.equal(elements.welcome.hidden,true);a.equal(elements['sheet-title'].textContent,'集計');a.equal(elements.summary.attrs['data-state'],'cached');a.equal(elements.grid.all().filter(n=>n.className==='active-head').length,2);a.equal(elements.selected.textContent,'集計!B3');
elements.impact.click();a.match(sourceRow(0).textContent,/集計!B4/);
{const at=a1=>elements.grid.all().find(x=>x.title?.startsWith('集計!'+a1+':'));elements.sources.click();
a.match(at('B4').className,/\bdependent\b/,'dependents are marked while the sources tab is open');a.match(at('B4').title,/（影響先）/);a.doesNotMatch(at('B4').className,/\bref\b/);
elements.address.value='集計!B4';elements.jump.submit({preventDefault(){}});a.match(at('B3').className,/\bref\b/,'sources stay marked next to dependents');
elements['legend-sources'].click();a.equal(elements['legend-sources'].attrs['aria-pressed'],'false');a.doesNotMatch(at('B3').className,/\bref\b/,'sources can be turned off');
elements.address.value='集計!B3';elements.jump.submit({preventDefault(){}});a.match(at('B4').className,/\bdependent\b/,'dependents stay on while sources are off');
elements['legend-dependents'].click();a.doesNotMatch(at('B4').className,/\bdependent\b/,'dependents can be turned off on their own');
elements['legend-sources'].click();elements['legend-dependents'].click();a.match(at('B4').className,/\bdependent\b/);a.equal(elements['legend-dependents'].attrs['aria-pressed'],'true');
elements.address.value='集計!B3';elements.jump.submit({preventDefault(){}});elements.impact.click();}
console.log('PASS: the grid marks sources and dependents in their own styles, each switched from the legend');
elements.address.value='集計!B7';elements.jump.submit({preventDefault(){}});elements.sources.click();a.equal(sourceRow(0).textContent,'売上明細!E4');
console.log('PASS: workbook snapshot, named range and cross-sheet jumps, merge, reverse links, direct range and warnings');

// Sheet names compare like C#'s OrdinalIgnoreCase: one character at a time, no ß → SS expansion.
a.equal(run('norm("Sheet1")'),'SHEET1');a.equal(run('norm("straße")'),'STRAßE');a.notEqual(run('norm("straße")'),run('norm("STRASSE")'));
console.log('PASS: sheet name matching follows the C# case-insensitive comparison');

elements.address.value='集計!B4';elements.jump.submit({preventDefault(){}});
a.match(elements.grid.all().find(x=>x.title?.startsWith('集計!B3:')).className,/\bref\b/);
a.equal(elements.tabs.children.find(x=>x.textContent==='設定').className,'has-reference');
console.log('PASS: focused formula marks same-sheet cells and cross-sheet tabs');
const key = (key, mods={}) => {
 const target = elements.grid.all().find(x => x.attrs.role==='gridcell'&&x.tabIndex===0);
 let handled=false;
 elements.grid.keydown({target,key,preventDefault(){handled=true},...mods});
 return handled;
};
a.equal(key('ArrowUp'),true);
a.equal(elements.selected.textContent,'集計!B3');
a.ok(elements.grid.all().find(x=>x.attrs.role==='gridcell'&&x.tabIndex===0).focused);
a.equal(key('ArrowRight'),true);
a.equal(elements.selected.textContent,'集計!C3');
a.equal(key('ArrowDown'),true);
a.equal(elements.selected.textContent,'集計!C4');
a.equal(key('ArrowLeft'),true);
a.equal(elements.selected.textContent,'集計!B4');
a.equal(key('ArrowLeft',{target:elements.address}),false);
elements.address.value='売上明細!A1';elements.jump.submit({preventDefault(){}});
key('ArrowLeft');a.equal(elements.selected.textContent,'売上明細!A1');
key('ArrowRight');a.equal(elements.selected.textContent,'売上明細!G1','the hidden column F is passed over');
key('ArrowLeft');a.equal(elements.selected.textContent,'売上明細!A1');
elements.address.value='集計!J22';elements.jump.submit({preventDefault(){}});
key('ArrowRight');key('ArrowDown');a.equal(elements.selected.textContent,'集計!K23');
console.log('PASS: four arrow keys, focus retention, merged cells, bounds, and viewport shift');

// Hidden columns are passed over, as in Excel. 売上明細 hides the empty column F between E and G.
{
 const at=address=>{elements.address.value=address;elements.jump.submit({preventDefault(){}});};
 const selected=()=>elements.selected.textContent;
 at('売上明細!E4');key('ArrowRight');a.equal(selected(),'売上明細!G4','an arrow passes over a hidden column');
 key('ArrowLeft');a.equal(selected(),'売上明細!E4');
 const runEnd=layout.ctrlStep('売上明細','E4',0,1);
 key('ArrowRight',{ctrlKey:true});a.equal(selected(),'売上明細!'+runEnd,'Ctrl+arrow reads E and G as one run');
 key('ArrowLeft',{ctrlKey:true});a.equal(selected(),'売上明細!'+layout.ctrlStep('売上明細',runEnd,0,-1));
 const cell=(address,value)=>({address,value,valueType:'Text',valueState:'input'});
 run(`loadWorkbook(${JSON.stringify({fileName:'Hidden.xlsx',sheets:[{name:'S',mergedRanges:['C2:E2'],
  columnWidths:[{firstColumn:1,lastColumn:1,width:10,isHidden:true},{firstColumn:4,lastColumn:4,width:10,isHidden:true},{firstColumn:6,lastColumn:6,width:10,isHidden:true}],
  cells:[cell('A1','hidden'),cell('B1','b'),cell('C2','merged'),cell('F3','last')]}]})})`);
 at('S!C1');key('Home');a.equal(selected(),'S!B1','Home goes to the first column that shows');
 key('Home',{ctrlKey:true});a.equal(selected(),'S!B1');
 key('End',{ctrlKey:true});a.equal(selected(),'S!E3','Ctrl+End stops at the last column that shows');
 at('S!B1');key('ArrowLeft');a.equal(selected(),'S!B1','nothing shows to the left: the selection stays');
 at('S!B2');key('ArrowRight');a.equal(selected(),'S!C2');
 key('ArrowRight');a.equal(selected(),'S!G2','a merged area is left whole, then the hidden F is passed over');
 at('S!C3');key('ArrowRight');a.equal(selected(),'S!E3','the hidden D is passed over');
 run('loadWorkbook(workbook)');
}
console.log('PASS: arrows, Ctrl+arrows, Home and Ctrl+End pass over hidden columns');

// Row heights: 設定 hides one row, and every sample sheet's title row is 24pt against the default 15pt.
{
 const at=address=>{elements.address.value=address;elements.jump.submit({preventDefault(){}});};
 const selected=()=>elements.selected.textContent;
 const hidden=layout.firstHiddenRow('設定');
 at('設定!A'+(hidden-1));
 const rows=elements.grid.children[2].children;
 a.equal(rows[hidden-1].className,'row-hidden','a row hidden in Excel collapses');
 a.equal(rows[0].style['--row-height'],'45px','a 24pt title row is 24/15 of the grid row');
 a.equal(rows[1].style['--row-height'],undefined,'a row of the default height keeps the grid row');
 key('ArrowDown');a.equal(selected(),'設定!A'+(hidden+1),'an arrow passes over a hidden row');
 key('ArrowUp');a.equal(selected(),'設定!A'+(hidden-1));
 key('ArrowDown',{ctrlKey:true});a.equal(selected(),'設定!'+layout.ctrlStep('設定','A'+(hidden-1),1,0),'Ctrl+arrow passes over it too, to the end of the run below');
 const cell=(address,value)=>({address,value,valueType:'Text',valueState:'input'});
 run(`loadWorkbook(${JSON.stringify({fileName:'Rows.xlsx',sheets:[{name:'S',mergedRanges:[],defaultRowHeight:15,
  rowHeights:[{firstRow:1,lastRow:1,height:15,isHidden:true},{firstRow:3,lastRow:4,height:15,isHidden:true},{firstRow:6,lastRow:6,height:2,isHidden:false}],
  cells:[cell('A2','first'),cell('A5','last')]}]})})`);
 a.equal(run("book.sheets.get(norm('S')).rowHeightRanges[2].height"),6,'a very low row stays clickable');
 at('S!B5');key('Home',{ctrlKey:true});a.equal(selected(),'S!A2','Ctrl+Home goes to the first row that shows');
 key('PageDown');a.equal(selected(),'S!A26','a page counts only the rows that show: 5 to 26');
 key('PageUp');a.equal(selected(),'S!A2');
 key('ArrowUp');a.equal(selected(),'S!A2','nothing shows above: the selection stays');
 run('loadWorkbook(workbook)');
}
console.log('PASS: row heights in proportion, hidden rows collapsed and passed over by the keyboard');
// A long run of hidden rows is drawn as headings alone, and the rows after it still fill the screen.
{
 const cell=(address,value)=>({address,value,valueType:'Text',valueState:'input'});
 run(`loadWorkbook(${JSON.stringify({fileName:'Hidden.xlsx',sheets:[{name:'S',mergedRanges:['B3:C900'],defaultRowHeight:15,
  rowHeights:[{firstRow:3,lastRow:900,height:15,isHidden:true}],cells:[cell('A1','top'),cell('B3','merged'),cell('A500','hidden'),cell('A901','after')]}]})})`);
 run("go(state('S','A1'))");
 const view=run('grid');
 a.ok(view.r0+view.rows-1>=901+15,'rows after 898 hidden ones still fill the window: up to '+(view.r0+view.rows-1));
 a.equal(view.cells.some(c=>c.r>=4&&c.r<=900),false,'hidden rows hold no cells');
 a.ok(view.cells.some(c=>c.label==='B3'),'a merged area starting in a hidden row is still drawn');
 run("go(state('S','A500'))");
 a.ok(run('grid').cells.some(c=>c.label==='A500'),'a hidden cell chosen by address is drawn so it can be selected');
 run('loadWorkbook(workbook)');
}
console.log('PASS: a long run of hidden rows costs no cells and leaves no gap at the bottom');
// The window and a page follow the rows' heights: hidden and low rows add rows, tall ones make a page shorter.
{
 const at=address=>{elements.address.value=address;elements.jump.submit({preventDefault(){}});};
 const selected=()=>elements.selected.textContent;
 const cell=(address,value)=>({address,value,valueType:'Text',valueState:'input'});
 run(`loadWorkbook(${JSON.stringify({fileName:'Heights.xlsx',sheets:[{name:'S',mergedRanges:[],defaultRowHeight:15,
  rowHeights:[{firstRow:1,lastRow:1,height:15,isHidden:true},{firstRow:3,lastRow:4,height:15,isHidden:true},{firstRow:6,lastRow:6,height:3,isHidden:false}],
  cells:[cell('A2','first')]},{name:'T',mergedRanges:[],defaultRowHeight:15,
  rowHeights:[{firstRow:3,lastRow:10,height:30,isHidden:false}],cells:[cell('A1','first')]}]})})`);
 at('S!A2');
 // 22 rows of 28px fill 616px; three hidden rows and a 6px row leave 510px, so four more rows come in.
 a.equal(run('grid.rows'),26,'hidden and low rows make room for more rows in the window');
 a.equal(elements.grid.children[2].children.length,26);
 at('T!A1');
 a.equal(run('grid.rows'),22,'tall rows keep the usual window');
 key('PageDown');a.equal(selected(),'T!A15','a page holds as many rows as fit by height: 28px, eight of 56px and five of 28px');
 key('PageUp');a.equal(selected(),'T!A1');
 run('loadWorkbook(workbook)');
}
console.log('PASS: the window and PgUp/PgDn follow the rows\' heights');

// Excel-style jumps on 集計, whose column B starts with runs of filled cells between blanks (B3:B5, B7, B9:B13).
{
 const at=address=>{elements.address.value='集計!'+address;elements.jump.submit({preventDefault(){}});};
 const selected=()=>elements.selected.textContent;
 const used=layout.usedEnd('集計');
 const down=from=>layout.ctrlStep('集計',from,1,0);
 const runEnd=down('B3'),next=down(runEnd),later=down(down(next));
 at('B3');a.equal(key('ArrowDown',{ctrlKey:true}),true);a.equal(selected(),'集計!'+runEnd,'to the end of a filled run');
 key('ArrowDown',{ctrlKey:true});a.equal(selected(),'集計!'+next,'over blanks to the next filled cell');
 key('ArrowDown',{ctrlKey:true});key('ArrowDown',{ctrlKey:true});a.equal(selected(),'集計!'+later);
 key('ArrowUp',{ctrlKey:true});a.equal(selected(),'集計!'+layout.ctrlStep('集計',later,-1,0));
 at('B'+used.r);key('ArrowDown',{ctrlKey:true});a.equal(selected(),'集計!B1048576','past the used range: the sheet edge');
 at('C3');key('ArrowRight',{ctrlKey:true});a.equal(selected(),'集計!'+layout.address(3,used.c),'nothing filled ahead: the used range edge');
 at('B9');a.equal(key('Home'),true);a.equal(selected(),'集計!A9');
 a.equal(key('End',{ctrlKey:true}),true);a.equal(selected(),'集計!'+layout.address(used.r,used.c));
 a.equal(key('Home',{ctrlKey:true}),true);a.equal(selected(),'集計!A1');
 at('B3');a.equal(key('PageDown'),true);a.equal(selected(),'集計!B25');
 a.equal(key('PageUp'),true);a.equal(selected(),'集計!B3');
 key('PageUp');a.equal(selected(),'集計!A1','page up stops at row 1, on the merged title');
 a.equal(key('End'),false,'End alone is left alone');
 a.equal(key('PageDown',{ctrlKey:true}),false,'Ctrl+PgDn stays the sheet switch');
 a.equal(key('Home',{shiftKey:true}),true,'Shift+Home extends the selected range');key('Escape');
}
console.log('PASS: Ctrl+arrow, Home, Ctrl+Home, Ctrl+End, PgUp and PgDn move like Excel');

// Moving inside the visible window keeps the same cell buttons and only moves the selection marks.
elements.address.value='集計!B3';elements.jump.submit({preventDefault(){}});
const tableBodyBefore=elements.grid.children[2];
key('ArrowDown');
a.equal(elements.grid.children[2],tableBodyBefore);
a.equal(elements.grid.all().filter(x=>x.attrs.role==='gridcell'&&x.tabIndex===0).length,1);
a.ok(elements.grid.all().find(x=>x.attrs.role==='gridcell'&&x.tabIndex===0).title.startsWith('集計!B4'));
a.equal(elements.grid.all().filter(n=>n.className==='active-head').length,2);
console.log('PASS: moving within the window redecorates the grid without rebuilding it');

elements.address.value='売上明細!C1';elements.jump.submit({preventDefault(){}});
a.equal(elements.selected.textContent,'売上明細!A1');
a.equal(elements.address.value,'売上明細!A1');
const mergedSelection=elements.grid.all().find(x=>x.attrs.role==='gridcell'&&x.tabIndex===0);
a.equal(mergedSelection.textContent,'売上明細（すべて架空）');
a.equal(elements.value.textContent,mergedSelection.textContent);
a.equal(mergedSelection.focused,true);
a.equal(elements.origin.disabled,true);
a.equal(elements.origin.textContent,'起点 売上明細!A1 へ','the button names the cell moved to from the address box');
key('ArrowRight');a.equal(elements.selected.textContent,'売上明細!G1');
a.equal(elements.origin.disabled,false);
a.equal(elements.origin.textContent,'起点 売上明細!A1 へ','moving on keeps the origin');
a.match(elements.origin.title,/売上明細!A1 へ戻ります/);
const mergedReferenceWorkbook=JSON.parse(JSON.stringify(ctx.workbook));
mergedReferenceWorkbook.sheets.find(s=>s.name==='売上明細').cells.push({
 address:'H99', formula:'=C1', value:'0', valueType:'Number', valueState:'cached',
 analysis:{refs:[{sheet:'売上明細',addr:'C1',r1:1,r2:1,c1:3,c2:3}],warnings:[]}
});
ctx.mergedReferenceWorkbook=mergedReferenceWorkbook;
run('loadWorkbook(mergedReferenceWorkbook)');
elements.address.value='売上明細!H99';elements.jump.submit({preventDefault(){}});
const mergedLink=sourceRow(0);
a.equal(mergedLink.textContent,'売上明細!C1');
mergedLink.click();
a.equal(elements.selected.textContent,'売上明細!A1');
a.equal(elements.value.textContent,'売上明細（すべて架空）');
run('loadWorkbook(workbook)');
console.log('PASS: entering a merged interior address selects its anchor and shows the same value in grid and detail');

elements.address.value='集計!A1';elements.jump.submit({preventDefault(){}});
const resizeHandle = () => elements.grid.all().find(x=>x.title?.startsWith('A列の幅を調整'));
const colWidth = () => elements.grid.children[0].children[1].style.width;
const handle=resizeHandle(), initialWidth=elements.grid.style.width;
a.equal(colWidth(),'215px','Excel column width is applied to the rendered grid');
elements['sheet-scroll'].scrollLeft=0;
handle.pointerdown({button:0,isPrimary:true,pointerId:1,clientX:100,preventDefault(){}});
handle.pointermove({pointerId:1,clientX:160});
handle.pointerup({pointerId:1});
a.equal(colWidth(),'275px');
a.equal(parseInt(elements.grid.style.width),parseInt(initialWidth)+60);
key('ArrowDown');a.equal(colWidth(),'275px');
elements.tabs.children.find(x=>x.textContent==='設定').click();a.equal(colWidth(),'187px','設定 keeps its own A width');
elements.tabs.children.find(x=>x.textContent==='集計').click();a.equal(colWidth(),'275px');
resizeHandle().dblclick();a.equal(colWidth(),'215px');
{
 const handle=resizeHandle(),before=elements.selected.textContent;
 a.equal(handle.attrs.role,'separator');a.equal(handle.attrs['aria-orientation'],'vertical');a.equal(handle.attrs['aria-controls'],'grid');
 a.equal(handle.attrs['aria-valuenow'],'215');a.equal(handle.attrs['aria-valuetext'],'215 ピクセル');
 handle.keydown({key:'ArrowRight',preventDefault(){}});a.equal(colWidth(),'231px');a.equal(handle.attrs['aria-valuenow'],'231');
 let gridHandled=false;elements.grid.keydown({target:handle,key:'ArrowRight',preventDefault(){gridHandled=true}});
 a.equal(gridHandled,false,'resizer arrows do not move the selected cell');a.equal(elements.selected.textContent,before);
 handle.keydown({key:'ArrowLeft',preventDefault(){}});a.equal(colWidth(),'215px');
 handle.keydown({key:'End',preventDefault(){}});a.equal(colWidth(),'640px');a.equal(handle.attrs['aria-valuemax'],'640');
 handle.keydown({key:'Home',preventDefault(){}});a.equal(colWidth(),'215px','Home restores the source width');
}
a.equal(fs.readFileSync('CellTrace/App.xaml','utf8').includes('ThemeMode="Light"'),true);
const css=fs.readdirSync('CellTrace/Presentation/WebUi').filter(f=>f.endsWith('.css')).map(f=>fs.readFileSync('CellTrace/Presentation/WebUi/'+f,'utf8')).join('\n');
a.match(css,/color-scheme:only light/);a.doesNotMatch(css,/prefers-color-scheme/);a.match(css,/\.column-resizer\{[^}]*width:24px/);a.match(css,/\.column-resizer:focus-visible/);
console.log('PASS: column drag, per-sheet width and reset, fixed light appearance');
const fontLayoutWorkbook=JSON.parse(JSON.stringify(ctx.workbook));
fontLayoutWorkbook.defaultFontName='Wide';
const fontLayoutSheet=fontLayoutWorkbook.sheets.find(s=>s.name==='集計');
fontLayoutSheet.columnWidths=[
 {firstColumn:1,lastColumn:1,width:19.710625,isHidden:false},
 {firstColumn:3,lastColumn:4,width:15.710625,isHidden:false},
 {firstColumn:6,lastColumn:6,width:9.140625,isHidden:true}
];
ctx.fontLayoutWorkbook=fontLayoutWorkbook;
run('loadWorkbook(fontLayoutWorkbook)');
const layoutColumns=elements.grid.children[0].children, layoutHeaders=elements.grid.children[1].children[0].children;
a.equal(layoutColumns[1].style.width,'158px','font metrics change the Excel width conversion');
a.equal(layoutColumns[2].style.width,'72px','default width uses workbook font metrics');
a.equal(layoutColumns[3].style.width,'126px');a.equal(layoutColumns[4].style.width,'126px');
a.equal(layoutColumns[6].style.width,'0px','hidden columns remain collapsed');
a.equal(layoutHeaders[6].className,'column-hidden');
elements['sheet-scroll'].scrollLeft=0;
const hiddenHandle=layoutHeaders[6].children[0];
a.equal(hiddenHandle.attrs['aria-valuenow'],'0');a.equal(hiddenHandle.attrs['aria-valuetext'],'非表示');
hiddenHandle.pointerdown({button:0,isPrimary:true,pointerId:2,clientX:100,preventDefault(){}});
hiddenHandle.pointermove({pointerId:2,clientX:160});
hiddenHandle.pointerup({pointerId:2});
a.equal(layoutColumns[6].style.width,'60px','a hidden column can be revealed by dragging its boundary');
hiddenHandle.dblclick();a.equal(layoutColumns[6].style.width,'0px','reset restores the hidden state');
a.equal(layoutHeaders[6].className,'column-hidden');
hiddenHandle.keydown({key:'ArrowRight',preventDefault(){}});a.equal(layoutColumns[6].style.width,'16px','keyboard resize reveals a hidden column');
a.equal(layoutHeaders[6].className,'');a.equal(hiddenHandle.attrs['aria-valuetext'],'16 ピクセル');
hiddenHandle.keydown({key:'Home',preventDefault(){}});a.equal(layoutColumns[6].style.width,'0px');a.equal(layoutHeaders[6].className,'column-hidden');
run('loadWorkbook(workbook)');
console.log('PASS: font-aware column widths, collapsed hidden columns and resize-to-reveal');
const sheetKey = (key,mods={}) => {
 let handled=false;
 documentEvents.keydown({key,ctrlKey:true,preventDefault(){handled=true},...mods});
 return handled;
};
elements.address.value='集計!B4';elements.jump.submit({preventDefault(){}});
a.equal(sheetKey('PageUp'),true);a.equal(elements.selected.textContent,'集計!B4');
a.equal(sheetKey('PageDown',{shiftKey:true}),false);
a.equal(sheetKey('PageDown',{ctrlKey:false}),false);
a.equal(sheetKey('PageDown'),true);a.match(elements.selected.textContent,/^売上明細!/);
a.ok(elements.grid.all().find(x=>x.attrs.role==='gridcell'&&x.tabIndex===0).focused);
const sheetCell=elements.selected.textContent;
a.equal(sheetKey('PageDown'),true);a.match(elements.selected.textContent,/^設定!/);
a.equal(sheetKey('PageDown'),true);a.match(elements.selected.textContent,/^作業用!/,'hidden sheets are switched to as well');
a.equal(sheetKey('PageDown'),true);a.match(elements.selected.textContent,/^作業用!/);
a.equal(sheetKey('PageUp'),true);a.match(elements.selected.textContent,/^設定!/);
a.equal(sheetKey('PageUp'),true);a.equal(elements.selected.textContent,sheetCell);
a.equal(sheetKey('PageUp'),true);a.equal(elements.selected.textContent,'集計!B4');
a.doesNotMatch(fs.readFileSync('CellTrace/Presentation/WebUi/Viewer.html','utf8'),/<header\b/i);
console.log('PASS: Ctrl+Page Up/Down, no wrapping, focus and per-sheet selection, no HTML header');
elements.address.value='売上明細!E4';elements.jump.submit({preventDefault(){}});
a.equal(elements['formula-preview-panel'].hidden,false);
a.equal(elements.formula.children.map(part=>part.textContent).join(''),'=C4*D4');
a.equal(elements['formula-preview'].children.map(part=>part.textContent).join(''),'=12*450');
const priceRef=elements.formula.children.find(part=>part.textContent==='D4');
a.equal(priceRef.className,'formula-value-link');
a.equal(priceRef.title,'売上明細!D4');
a.equal(priceRef.attrs['aria-label'],'D4：売上明細!D4へ移動');
a.notEqual(priceRef.tabIndex,-1,'the formula\'s links are the tab stops');
priceRef.click();
a.equal(elements.selected.textContent,'売上明細!D4');
elements.back.click();
const priceLink=elements['formula-preview'].children.find(part=>part.textContent==='450');
a.equal(priceLink.title,'売上明細!D4');
a.equal(priceLink.attrs['aria-label'],'450：売上明細!D4へ移動');
a.equal(priceLink.tabIndex,-1,'the value links repeat the formula\'s, so Tab skips them');
priceLink.click();
a.equal(elements.selected.textContent,'売上明細!D4');
a.equal(elements['annotations-panel'].hidden,false);
a.match(elements['annotations-list'].children[0].children[1].textContent,/架空のサンプル/);
a.match(elements.grid.all().find(x=>x.title?.startsWith('売上明細!D4:')).className,/has-annotation/);
elements.back.click();
a.equal(elements.selected.textContent,'売上明細!E4');
a.equal(elements['annotations-panel'].hidden,true);
elements.address.value='集計!B4';elements.jump.submit({preventDefault(){}});
a.equal(elements['formula-preview'].children.map(part=>part.textContent).join(''),'=ROUND(11240*0.1,0)');
const rateLink=elements['formula-preview'].children.find(part=>part.textContent==='0.1');
a.equal(rateLink.title,'設定!B3');
rateLink.click();
a.equal(elements.selected.textContent,'設定!B3');
elements.address.value='集計!B3';elements.jump.submit({preventDefault(){}});
a.equal(elements['formula-preview'].children.map(part=>part.textContent).join(''),'=SUM(SalesAmounts)');
elements.address.value='売上明細!C4';elements.jump.submit({preventDefault(){}});
a.equal(elements['formula-preview-panel'].hidden,true);
a.equal(run(`
 formulaValueParts('=A1+A2+A3+A4+C4',[
  {start:1,length:2,sheet:'X',address:'A1'},
  {start:4,length:2,sheet:'X',address:'A2'},
  {start:7,length:2,sheet:'X',address:'A3'},
  {start:10,length:2,sheet:'X',address:'A4'},
  {start:13,length:2,sheet:'X',address:'C4'}
 ],(s,a)=>({
  A1:{value:'-1.23456',valueType:'Number',formattedValue:'-1.23',valueState:'input'},
  A2:{value:null,valueState:'missingCache'},
  A3:{value:'0',valueType:'Number',valueState:'cached'},
  A4:{value:'999',valueType:'Text',valueState:'input'}
 })[a]).map(part=>part.text).join('')
`),'=(-1.23456)+〔未取得〕+0+A4+C4');
a.deepEqual(JSON.parse(run(`JSON.stringify(
 formulaReferenceParts('=SUM(A1:A3)*Rate+INDIRECT(B1)',[
  {start:5,length:5,sheet:'X',address:'A1',range:'A1:A3'},
  {start:12,length:4,literal:'0.1'},
  {start:26,length:2,sheet:'X',address:'B1'},
  {start:17,length:12,indirect:[{sheet:'X',address:'B1'}]}
 ],(s,a)=>({A1:{value:'5',valueType:'Number',valueState:'input'},B1:{value:'#REF!',valueType:'Error',valueState:'cached'}})[a],
 {sheet:'X',sheetName:n=>n}))`)),[
 {text:'=SUM('},{text:'A1:A3',sheet:'X',address:'A1',range:'A1:A3'},{text:')*'},{text:'Rate',range:null},
 {text:'+INDIRECT('},{text:'B1',sheet:'X',address:'B1',range:null},{text:')'}
]);
console.log('PASS: preview substitutes saved raw values, preserves ranges and missing values, and hides for inputs; the formula links its references as written');

const treeNodes=()=>elements['trace-tree'].all();
const expandable=target=>treeNodes().find(x=>x.className==='trace-toggle'&&x.attrs['aria-label']==='参照を展開：'+target);
const treeLink=target=>treeNodes().find(x=>x.className==='trace-link'&&x.title===target);
elements.address.value='集計!B5';elements.jump.submit({preventDefault(){}});
elements.sources.click();
a.equal(elements.sources.attrs['aria-pressed'],'true');
expandable('集計!B3').click();
expandable('売上明細!E4:E6').click();
expandable('売上明細!E4').click();
a.ok(treeLink('売上明細!C4'));
a.ok(treeLink('売上明細!D4'));
a.equal(elements.selected.textContent,'集計!B5');
treeLink('売上明細!D4').click();
a.equal(elements.selected.textContent,'売上明細!D4');
a.equal(elements['annotations-panel'].hidden,false);
elements.back.click();
a.equal(elements.selected.textContent,'集計!B5');

run(`
 const testRef=(addr,r,c)=>({sheet:'Test',addr,r1:r,r2:r,c1:c,c2:c});
 const testCell=(address,refs,warnings=[])=>({address,formula:'=1',value:'1',analysis:{refs,warnings}});
 loadWorkbook({sheets:[{name:'Test',mergedRanges:[],cells:[
  testCell('A1',[testRef('B1',1,2),{sheet:'Test',addr:'C:C',r1:1,r2:1048576,c1:3,c2:3}]),
  testCell('B1',[testRef('A1',1,1)],['動的参照は未確定']),
  ...Array.from({length:27},(_,i)=>({address:'C'+(i+1),value:String(i+1),valueType:'Number'}))
 ]}]})
`);
elements.sources.click();
expandable('Test!B1').click();
a.ok(treeNodes().some(x=>x.className==='trace-badge'&&x.textContent==='循環参照'));
a.ok(treeNodes().some(x=>x.textContent==='動的参照は未確定'));
expandable('Test!C:C').click();
a.ok(treeLink('Test!C25'));
a.equal(treeLink('Test!C26'),undefined);
treeNodes().find(x=>x.textContent==='次の25件を表示').click();
a.ok(treeLink('Test!C27'));
a.equal(treeNodes().find(x=>x.textContent==='次の25件を表示')!=null,true);
a.equal(treeNodes().find(x=>x.textContent==='次の25件を表示').focused,undefined);
console.log('PASS: multi-level source tree, range expansion, pagination, warnings and loop protection');

vm.runInContext(fs.readFileSync('CellTrace/Presentation/WebUi/workbook-drop.js','utf8'),ctx);
run("installWorkbookDrop(document,{postMessageWithAdditionalObjects(){},postMessage(){}})");
const dragData=(files,items=[])=>({files,items,types:['Files']});
const drag=(name,dataTransfer)=>documentEvents[name]({dataTransfer,preventDefault(){}});
const dropCue=run("document.getElementById('drop-cue')");
let data=dragData([{name:'Second.XLSX'}]);
drag('dragenter',data);
a.equal(dropCue.hidden,false);a.equal(dropCue.attrs['data-drop-state'],'ready');
drag('dragleave',data);a.equal(dropCue.hidden,true);
data=dragData([{name:'example.txt'}]);drag('dragover',data);
a.equal(dropCue.hidden,true);a.equal(data.dropEffect,'none');
data=dragData([{name:'a.xlsx'},{name:'b.xlsx'}]);drag('dragover',data);a.equal(dropCue.hidden,true);
data=dragData([],[{kind:'file',type:''}]);drag('dragover',data);
a.equal(dropCue.attrs['data-drop-state'],'pending');a.equal(data.dropEffect,'copy');
data=dragData([],[{kind:'file',type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}]);
drag('dragover',data);a.equal(dropCue.attrs['data-drop-state'],'ready');
// Macro-enabled workbooks are accepted (their macros are never run); other Excel formats are not.
data=dragData([{name:'Macro.xlsm'}]);drag('dragover',data);a.equal(dropCue.attrs['data-drop-state'],'ready');
data=dragData([],[{kind:'file',type:'application/vnd.ms-excel.sheet.macroEnabled.12'}]);
drag('dragover',data);a.equal(dropCue.attrs['data-drop-state'],'ready');
for(const name of ['old.xls','binary.xlsb']){data=dragData([{name}]);drag('dragover',data);a.equal(dropCue.hidden,true);}
data=dragData([{name:'Second.xlsx'}]);drag('drop',data);a.equal(dropCue.hidden,true);
console.log('PASS: blue cue for one Excel workbook, no cue for invalid files, neutral when type is protected');
const traceScroll=elements['trace-tree'];
traceScroll.scrollTop=87;traceScroll.scrollLeft=12;
elements['sheet-scroll'].scrollTop=45;elements['sheet-scroll'].scrollLeft=27;
treeLink('Test!C27').click();
a.equal(elements.selected.textContent,'Test!C27');
a.equal(elements.forward.disabled,true);
a.equal(elements.back.disabled,false);
elements.back.click();
a.equal(elements.selected.textContent,'Test!A1');
a.equal(elements.sources.attrs['aria-pressed'],'true');
a.ok(treeLink('Test!C27')); // The second range page and branches were restored.
a.ok(treeNodes().some(x=>x.textContent==='循環参照'));
a.equal(traceScroll.scrollTop,87);a.equal(traceScroll.scrollLeft,12);
a.equal(elements['sheet-scroll'].scrollTop,45);a.equal(elements['sheet-scroll'].scrollLeft,27);
a.equal(elements.forward.disabled,false);
elements.forward.click();
a.equal(elements.selected.textContent,'Test!C27');
elements.back.click();
treeLink('Test!C26').click();
a.equal(elements.selected.textContent,'Test!C26');
a.equal(elements.forward.disabled,true); // A different journey replaces the forward history.
const originalBackCount=run('nav.back.length');
key('ArrowRight');key('ArrowDown');
a.equal(elements.selected.textContent,'Test!D27');
a.equal(run('nav.back.length'),originalBackCount);
elements.back.click();a.equal(elements.selected.textContent,'Test!A1');
run('loadWorkbook(workbook)');
a.equal(elements.back.disabled,true);a.equal(elements.forward.disabled,true);
console.log('PASS: back and forward restore tree branches, pagination and scroll; new navigation forks history');

for(const move of [
 () => key('ArrowRight'),
 () => elements.grid.all().find(x=>x.title==='集計!C99').click()
]){
 elements.address.value='集計!A99';elements.jump.submit({preventDefault(){}});
 elements.address.value='集計!B5';elements.jump.submit({preventDefault(){}});
 elements.back.click();
 a.equal(elements.selected.textContent,'集計!A99');
 a.equal(elements.forward.disabled,false);
 key('ArrowLeft'); // A boundary no-op must not erase a valid forward entry.
 elements.grid.all().find(x=>x.attrs.role==='gridcell'&&x.tabIndex===0).click(); // Nor should clicking the current cell.
 a.equal(elements.forward.disabled,false);
 const before=run('nav.back.length');
 move();
 a.match(elements.selected.textContent,/^集計![BC]99$/);
 a.equal(run('nav.back.length'),before);
 a.equal(elements.forward.disabled,true);
}
run('loadWorkbook(workbook)');
console.log('PASS: arrow moves and grid clicks clear stale forward history without adding back entries');

elements.address.value='単価';elements.jump.submit({preventDefault(){}});
a.equal(elements['cell-search'].hidden,false);
// The header cell matches by value; formulas that use the 単価 column match by their text.
const valueHits=elements['search-results'].children.map(item=>item.children[0]).filter(b=>b.children[1].textContent!=='数式');
a.equal(valueHits.length,1);
const found=valueHits[0];
a.equal(found.children[0].textContent,'売上明細!D3');
found.click();
a.equal(elements.selected.textContent,'売上明細!D3');
a.equal(elements['cell-search'].hidden,true);
elements.back.click();a.equal(elements.selected.textContent,'集計!B3');
const searchAddresses=query=>{elements.address.value=query;elements.jump.submit({preventDefault(){}});return [...elements['search-results'].children].map(item=>item.children[0].children[0].textContent);};
// Numbers match both the shown text and the saved value; text search still works as before.
a.ok(searchAddresses('11,240').includes('集計!B3'));
a.ok(searchAddresses('11240').includes('集計!B3'));
a.ok(searchAddresses('10%').includes('設定!B3'));
elements['close-search'].click();
// Formulas match their text and show the formula; a value match keeps showing the value.
const formulaHits=query=>{searchAddresses(query);return [...elements['search-results'].children].map(item=>item.children[0].children.map(c=>c.textContent));};
const byName=formulaHits('salesamounts');
a.ok(byName.some(([addr,kind,text])=>addr==='集計!B3'&&kind==='数式'&&/SalesAmounts/.test(text)),'defined name inside a formula');
a.match(elements['search-summary'].textContent,/うち数式 \d+件/);
a.ok(formulaHits('11,240').every(parts=>parts[1]!=='数式'));
elements['close-search'].click();
console.log('PASS: cell search finds numbers by shown text and saved value, and formulas by their text');
elements.address.value='これは見つからない';elements.jump.submit({preventDefault(){}});
a.match(elements['search-summary'].textContent,/一致するセルはありません/);
elements['close-search'].click();a.equal(elements['cell-search'].hidden,true);
elements.address.value='売上明細！Ｄ４';elements.jump.submit({preventDefault(){}});
a.equal(elements.selected.textContent,'売上明細!D4');
const splitter=elements['panel-splitter'];
elements.workspace.clientWidth=1100;
elements['detail-panel'].getBoundingClientRect=()=>({width:parseInt(elements.workspace.style['--detail-width']??'330')});
splitter.pointerdown({button:0,isPrimary:true,pointerId:3,clientX:600,preventDefault(){}});
storageWrites=0;
splitter.pointermove({pointerId:3,clientX:550});splitter.pointermove({pointerId:3,clientX:510});
a.equal(storageWrites,0,'dragging must not write storage on every move');
splitter.pointerup({pointerId:3});
a.equal(elements.workspace.style['--detail-width'],'420px');
a.equal(storageWrites,1);a.equal(stored.get('celltrace.detailWidth'),'420');
{
 // A new viewer session starts with the saved width; damaged values fall back to the default.
 const layout=new E(),handle=new E();
 run('installPanelSplitter')(layout,handle,new E());
 a.equal(layout.style['--detail-width'],'420px');
 stored.set('celltrace.detailWidth','abc');
 const fresh=new E();run('installPanelSplitter')(fresh,new E(),new E());
 a.equal(fresh.style['--detail-width'],undefined);
 stored.set('celltrace.detailWidth','420');
}
console.log('PASS: detail panel width is saved once per drag and restored');
splitter.keydown({key:'ArrowRight',preventDefault(){}});a.equal(elements.workspace.style['--detail-width'],'396px');
splitter.dblclick();a.equal(elements.workspace.style['--detail-width'],'330px');
console.log('PASS: workbook text search and jump, no matches, fullwidth addresses, resizable panel and reset');

run('loadWorkbook(workbook)');
// The formula list is where the workbook's issues are listed: saved errors, missing results, unresolved references,
// and, once the review is on, its findings, typed values among formulas included.
{
 run('loadWorkbook(workbook)');
 const listRows=()=>elements['formula-list-rows'].children.map(tr=>{
  const pick=tr.children[1].children.find(b=>b.className!=='formula-group-toggle'&&b.className!=='formula-group-count');
  return tr.children[0].textContent+'!'+pick.textContent+'|'+tr.children[3].textContent+'|'+tr.children[4].textContent;
 });
 elements['workbook-view-formulas'].click();
 elements['formula-list-sheet'].value='';elements['formula-list-sheet'].change();
 elements['formula-list-warnings'].checked=true;elements['formula-list-warnings'].change();
 const before=listRows();
 a.ok(before.some(r=>r.startsWith('集計!B15|')&&r.endsWith('|数式エラー')),'saved errors are listed');
 a.ok(before.some(r=>r.startsWith('設定!B6|')&&r.endsWith('|未取得')),'missing results are listed');
 a.ok(before.some(r=>r.startsWith('集計!B16|')&&r.endsWith('|参照未確定')),'unresolved references are listed');
 a.ok(!before.some(r=>r.startsWith('集計!B17|')),'an IF with fixed references is not unresolved');
 a.equal(elements['review-enabled'].checked,false);
 a.equal(elements['formula-list-review-status'].textContent,'');
 a.equal(elements.grid.all().some(x=>x.className?.includes('needs-review')),false);
 run("window={chrome:{webview:{postMessage:x=>reviewRequest=x}}}");
 elements['review-enabled'].checked=true;
 elements['review-enabled'].change();
 a.equal(run('reviewRequest'),'celltrace:formula-review');
 a.equal(elements['formula-list-review-status'].textContent,'数式のずれ：チェック中…');
 run("receiveFormulaReview(999,[{name:'売上明細',findings:[]}])");
 a.equal(elements['formula-list-review-status'].textContent,'数式のずれ：チェック中…','a stale answer is ignored');
 run(`receiveFormulaReview(0,[
  {name:'売上明細',findings:[{address:'I5',kind:'formulaMismatch',expectedFormula:'=G5*H5',above:'I4',below:'I6'}]},
  {name:'設定',findings:[{address:'B3',kind:'manualNumber',expectedFormula:'=B2*2',above:'B2',below:'B4'}]}])`);
 a.equal(elements['formula-list-review-status'].textContent,'数式のずれ：2件');
 const after=listRows();
 a.ok(after.some(r=>r.startsWith('売上明細!I5|')&&r.endsWith('|数式のずれ')));
 a.ok(after.includes('設定!B3|（数式なし）|数式のずれ'),'a typed value the review flags is listed with the formulas');
 a.ok(elements['formula-list-sheet'].children.every(o=>!o.textContent.includes('設定（')||o.textContent==='設定（'+run("formulaList.inventory.sheets.get('設定').formulas")+'件）'),'sheet counts stay counts of formulas');
 elements['formula-list-rows'].children.find(tr=>tr.children[0].textContent==='売上明細'&&tr.children[1].children.some(b=>b.textContent==='I5')).children[1].children.find(b=>b.textContent==='I5').click();
 a.equal(elements.selected.textContent,'売上明細!I5');
 a.equal(elements['review-detail'].hidden,false);
 a.equal(elements['review-detail'].children[1].children[1].textContent,'=G5*H5');
 a.equal(elements.formula.children.map(part=>part.textContent).join(''),'=G4*H5');
 a.ok(elements.grid.all().some(x=>x.className?.includes('needs-review')));
 run("go(state('設定','B3'));showCellInFormulaList(state('設定','B3'))");
 a.equal(run("formulaList.rows[formulaList.selected].sheet+'!'+formulaList.rows[formulaList.selected].addr"),'設定!B3','the list shows a flagged typed value');
 elements['review-enabled'].checked=false;
 elements['review-enabled'].change();
 a.equal(elements['formula-list-review-status'].textContent,'');
 a.ok(!listRows().some(r=>r.includes('数式のずれ')),'turning the review off takes its findings out of the list');
 a.equal(elements['review-detail'].hidden,true);
 a.equal(elements.grid.all().some(x=>x.className?.includes('needs-review')),false);
 run('loadWorkbook(workbook)');
 run("window={chrome:{webview:{postMessage(){}}}}");
 elements['workbook-view-formulas'].click();
 elements['review-enabled'].checked=true;elements['review-enabled'].change();
 run("receiveFormulaReview(book.revision,null)");
 a.equal(elements['formula-list-review-status'].textContent,'チェックできませんでした。もう一度お試しください。');
 a.equal(elements['review-enabled'].checked,false);
 run("window=undefined");
}
console.log('PASS: the formula list lists issues; opt-in review, stale response, flagged typed values, turning off, failure');

// The SUM omission check was removed: no comparison code, panel or result category remains.
a.equal(run("typeof checkSumRange"),'undefined');
a.equal(run("loadWorkbook(workbook)"),true);
run("go({sheet:'集計',addr:'B10'})");
a.match(sourceRow(0).textContent,/SalesDetails\[小計（円）\].*売上明細!E4:E7/);
console.log('PASS: parsed structured reference renders; the SUM omission check is gone');

run("go({sheet:'売上明細',addr:'E7'})");
a.deepEqual(levelOne().map(r=>r.label.split(' → ').at(-1)),['売上明細!C7','売上明細!D7']);
a.equal(elements['formula-preview'].children.map(c=>c.textContent).join(''),'=5*120');
console.log('PASS: workbook snapshot resolves [@列] from formula position');

run(`loadWorkbook({fileName:'issues.xlsx',sheets:[{name:'test',mergedRanges:[],cells:[
  {address:'B3',formula:'=1/0',value:'#DIV/0!',valueState:'cached',valueType:'Error'},
  {address:'C2',formula:'=0',value:'0',valueState:'cached',valueType:'Number'},
  {address:'D2',formula:'=""',value:'',valueState:'cached',valueType:'Text'},
  {address:'E2',value:'#REF!',valueState:'input',valueType:'Text'},
  {address:'B2',formula:'=1+1',valueState:'missingCache',valueType:'Blank'},
  {address:'A3',formula:'=NA()',value:'#N/A',valueState:'cached',valueType:'Error'}
]}]})`);
elements['workbook-view-formulas'].click();
elements['formula-list-warnings'].checked=true;elements['formula-list-warnings'].change();
a.deepEqual(elements['formula-list-rows'].children.map(tr=>tr.children[1].children[0].textContent+' '+tr.children[4].textContent),
 ['B2 未取得','A3 数式エラー','B3 数式エラー'],'0, an empty text and a typed error text are not issues');
console.log('PASS: saved formula errors and missing caches are the formula list\'s issues');

// Form-like sheets can carry thousands of merges; drawing a window must not scan all of them per cell.
const mergeStart=performance.now();
run(`loadWorkbook({fileName:'forms.xlsx',sheets:[{name:'forms',cells:[{address:'A15000',value:'x',valueType:'Text',valueState:'input'}],
  mergedRanges:Array.from({length:20000},(_,i)=>'A'+(i+1)+':B'+(i+1))}]})`);
elements.address.value='forms!B15000';elements.jump.submit({preventDefault(){}});
const mergeElapsed=performance.now()-mergeStart;
a.equal(elements.selected.textContent,'forms!A15000');
a.ok(elements.grid.all().filter(n=>n.colSpan===2).length>=20);
a.ok(mergeElapsed<1000,'drawing 20,000 merges took '+Math.round(mergeElapsed)+' ms');
console.log('PASS: thousands of merged ranges render by window, not by scanning every merge per cell');

run("loadWorkbook(workbook)");
const crossLink=elements['trace-tree'].all().find(n=>'data-source-preview' in n.attrs);
a.ok(crossLink);
crossLink.pointerenter({pointerType:'mouse'});
a.equal(elements['source-preview'].hidden,false);
a.equal(elements['source-preview-target'].textContent,'売上明細!E4:E6');
a.equal(elements.selected.textContent,'集計!B3');
a.equal(elements['source-preview-grid'].all().find(n=>n.className==='source-preview-anchor').textContent,'5,400');
crossLink.pointerleave();
a.equal(elements['source-preview'].hidden,true);
console.log('PASS: cross-sheet link preview displays neighbors without navigation');

// Why a cell has no sources or dependents: a value, a formula without references, or references that cannot be followed.
{
 const at=address=>{elements.address.value=address;elements.jump.submit({preventDefault(){}});};
 const links=()=>elements['trace-tree'].all().filter(n=>n.className==='trace-message').map(n=>n.textContent).join('|');
 run('loadWorkbook(workbook)');
 a.equal(run(`book.sheets.get(norm('集計')).map.get('B16').analysis.unresolvedReferences[0]`),run('indirectUndetermined'),'the viewer knows the analyzer\'s INDIRECT reason');
 at('集計!A3');elements.sources.click();a.equal(links(),'入力値のため参照元なし');
 at('集計!B15');a.equal(links(),'参照を含まない数式','=1/0 refers to nothing');
 at('集計!B16');a.match(treeText(),/INDIRECT（保存値から） → 集計!B3/);a.equal(elements.notice.textContent,'','the warning is a row of the tree, not said again below it');a.ok(links().includes(run('indirectEstimated')));
 at('集計!B3');elements.impact.click();a.equal(elements.notice.textContent,'INDIRECTは保存値から推定した参照先で数えています');
 elements.sources.click();
 const formula=(address,text,reasons,extra={})=>({address,formula:text,value:'0',valueType:'Number',valueState:'cached',analysis:{refs:[],warnings:reasons,unresolvedReferences:reasons,...extra}});
 run(`loadWorkbook(${JSON.stringify({fileName:'Gaps.xlsx',sheets:[{name:'S',mergedRanges:[],cells:[
  {address:'A1',value:'1',valueType:'Number',valueState:'input'},
  formula('B1','=[1]S!A1',['外部ブックの値は、このブックに保存されたものです（外部のファイルは開いていません）']),
  formula('B2','=INDIRECT(C1)',['INDIRECT: 動的に決まる参照は未確定'],{operands:[{start:1,length:12,linkOnly:true,indirect:[{sheet:'S',address:'C1'}]}]})]}]})})`);
 at('S!B1');a.equal(links(),'外部ブックの値は、このブックに保存されたものです（外部のファイルは開いていません）|特定できた参照元なし','the reason, then that nothing was found');
 a.equal(elements['formula-warning'].textContent,'外部ブックの値は、このブックに保存されたものです（外部のファイルは開いていません）','a value kept from another workbook is not an unknown reference');
 at('S!B2');a.equal(elements['formula-warning'].textContent,'追えない参照: INDIRECT: 動的に決まる参照は未確定','an INDIRECT whose cell is empty stays unknown');
 at('S!A1');elements.impact.click();a.equal(links(),'特定できた影響先なし');
 a.match(elements.notice.textContent,/参照先を特定できない数式が1件/);
 elements.sources.click();
 run('loadWorkbook(workbook)');
}
console.log('PASS: an empty source or dependent list says why: a value, no references, unsupported, unknown or estimated');
// The workbook Excel saved with the precedents its trace finds (Fixtures/make-excel-references.ps1). The viewer's
// references are Excel's, plus where INDIRECT pointed when saved, which Excel's trace leaves out.
{
 const expected=JSON.parse(fs.readFileSync('CellTrace.Tests/Fixtures/ExcelReferences.expected.json','utf8'));
 ctx.excelReferences=JSON.parse(fs.readFileSync('CellTrace.Tests/bin/Debug/net11.0-windows/excel-references-snapshot.json','utf8'));
 run('loadWorkbook(excelReferences)');
 const range=reference=>{const at=reference.lastIndexOf('!');return reference.slice(0,at)+'!'+run(`rect(${JSON.stringify(reference.slice(at+1).replaceAll('$',''))}).addr`);};
 for(const [name,entry] of Object.entries(expected)){
  const [sheet,addr]=name.split('!');
  const refs=run(`(book.index.get(cellId(${JSON.stringify(sheet)},${JSON.stringify(addr)}))?.refs??[]).filter(r=>!r.literal).map(r=>r.sheet+'!'+r.addr)`).map(range).sort();
  const traced=[...entry.precedents,...(entry.indirect?[entry.indirect]:[])].map(range).sort();
  a.deepEqual([...new Set(refs)],[...new Set(traced)],name+' '+entry.formula);
 }
 run('loadWorkbook(workbook)');
}
console.log('PASS: references and INDIRECT targets match what Excel traces and evaluates');
// A sheet with more formatted empty cells than the reader sends says so beside the visible range.
{
 run('loadWorkbook(workbook)');
 a.doesNotMatch(elements.status.textContent,/省略/,'the sample sends every formatted empty cell');
 a.equal(elements.status.attrs.title,undefined);
 run(`loadWorkbook(${JSON.stringify({fileName:'Many.xlsx',sheets:[{name:'S',mergedRanges:[],blankCellsOmitted:true,cells:[{address:'A1',value:'1',valueType:'Number',valueState:'input'}]}]})})`);
 a.match(elements.status.textContent,/^表示範囲 A1〜.*（空のセルの書式を一部省略）$/);
 a.match(elements.status.attrs.title,/1万件/);
 run('loadWorkbook(workbook)');
 a.equal(elements.status.attrs.title,undefined,'the note goes with the sheet');
}
console.log('PASS: the status line says when a sheet\'s formatted empty cells were cut off');

ctx.getComputedStyle=()=>({maxHeight:'1165px'});
elements['sheet-scroll'].clientWidth=1840;
elements.grid.contains=()=>false;
run('loadWorkbook(workbook)');
a.equal(elements.grid.children[1].children[0].children.length,30);
a.equal(elements.grid.children[2].children.length,41);
elements.address.value='XFD1048576';
elements.jump.submit({preventDefault(){}});
a.equal(elements.selected.textContent,'集計!XFD1048576');
a.match(elements.status.textContent,/〜XFD1048576/);
ctx.getComputedStyle=()=>({maxHeight:'503px'});
elements['sheet-scroll'].clientWidth=810;
run('resizeCurrentGrid()');
a.equal(elements.grid.children[1].children[0].children.length,14);
a.equal(elements.grid.children[2].children.length,22);
a.equal(elements.selected.textContent,'集計!XFD1048576');
console.log('PASS: larger viewport shows more rows and columns; resize keeps selection at Excel boundary');

const impactSheet='Impact';
const impactRefs=[
 {sheet:impactSheet,addr:'C1',r1:1,r2:1,c1:3,c2:3},
 {sheet:impactSheet,addr:'C1:C2',r1:1,r2:2,c1:3,c2:3}
];
ctx.impactWorkbook={fileName:'Impact.xlsx',sheets:[{
 name:impactSheet,mergedRanges:[],
 cells:Array.from({length:123},(_,i)=>({
  address:'B'+(i+1),formula:'=C1+SUM(C1:C2)',value:'0',valueType:'Number',valueState:'cached',
  analysis:{refs:i===0?[...impactRefs,{sheet:impactSheet,addr:'C3',r1:3,r2:3,c1:3,c2:3}]:impactRefs,warnings:[]}
 }))
}]};
const impactJump=address=>{
 elements.address.value=impactSheet+'!'+address;
 elements.jump.submit({preventDefault(){}});
};
const impactRows=()=>levelOne().map(row=>row.label);
const nextPage=()=>elements['trace-tree'].all().find(x=>x.textContent==='次の25件を表示');
for(const loadImpact of ['loadWorkbook(impactWorkbook)','loadWorkbook(impactWorkbook,0,{includeReview:false})']){
 run(loadImpact);
 impactJump('C1');elements.impact.click();
 a.equal(elements['impact-count'].textContent,'123');
 a.equal(impactRows().length,25,'a long level shows 25 at a time');
 a.equal(impactRows()[0],'Impact!B1');
 a.equal(impactRows().at(-1),'Impact!B25');
 for(let page=0;page<4;page++) nextPage().click();
 a.equal(impactRows().length,123);
 a.equal(impactRows().at(-1),'Impact!B123');
 sourceRow(-1).click();
 a.equal(elements.selected.textContent,'Impact!B123');
 elements.back.click();
 a.equal(elements.selected.textContent,'Impact!C1');
 a.equal(elements.impact.attrs['aria-pressed'],'true');
 a.equal(impactRows().length,123,'the pages shown come back with the cell');
 impactJump('C2');
 a.equal(impactRows().length,25,'another cell starts on its first page');
 impactJump('C3');
 a.deepEqual(impactRows(),['Impact!B1']);
 impactJump('C4');
 a.match(treeText(),/影響先なし/);
 elements.sources.click();
}
run('loadWorkbook(workbook)');console.log('PASS: a long level of dependents pages 25 at a time in app and exported viewer; pages come back with the cell');
{
 const frames=[], timers=[];
 ctx.requestAnimationFrame=fn=>frames.push(fn);
 ctx.setTimeout=fn=>timers.push(fn);
 const range={sheet:impactSheet,addr:'C1:BN2',r1:1,r2:2,c1:3,c2:66};
 ctx.largeImpactWorkbook={fileName:'Large impact.xlsx',sheets:[{name:impactSheet,mergedRanges:[],
  cells:Array.from({length:5000},(_,i)=>({address:'B'+(i+1),formula:'=SUM(C1:BN2)',
   analysis:{refs:[range,range],warnings:[]}}))}]};
 run('loadWorkbook(largeImpactWorkbook)');
 impactJump('C1');
 a.equal(elements['impact-count'].textContent,'…');
 a.equal(run('book.dependents'),null,'do not build the large index before the workbook can paint');
 frames.splice(0).forEach(f=>f());
 timers.splice(0).forEach(f=>f());
 a.equal(elements['impact-count'].textContent,'5,000');
 a.equal(run(`(function count(n){return n ? (n.entries?.length ?? 0)+count(n.left)+count(n.right) : 0})(book.dependents.get('Impact'))`),1);
 elements.impact.click();
 a.equal(impactRows().length,25);
 a.equal(impactRows().at(-1),'Impact!B25');
 delete ctx.requestAnimationFrame;
 delete ctx.setTimeout;
 run('loadWorkbook(workbook)');
}
console.log('PASS: large workbook badge defers counting, stores one shared range and the dependents tab pages its tree');

vm.runInContext(fs.readFileSync('CellTrace/Presentation/WebUi/workbook-transfer.js','utf8'),ctx);
ctx.transferHeader={
 workbook:{fileName:'Large.xlsx',sheets:[
  {name:'Front',mergedRanges:[],cells:[]},
  {name:'Empty',mergedRanges:[],cells:[]},
  {name:'Back',mergedRanges:[],cells:[]}
 ]},
 cellCounts:[2,0,1]
};
ctx.frontCells=[
 {address:'B1',formula:'=Back!A1',value:'42',valueType:'Number',valueState:'cached',
  analysis:{refs:[{sheet:'Back',addr:'A1',r1:1,r2:1,c1:1,c2:1}],warnings:[]}},
 {address:'B2',value:'備考',valueType:'Text',valueState:'input'}
];
ctx.backCells=[{address:'A1',value:'42',valueType:'Number',valueState:'input'}];
a.equal(run('beginWorkbookTransfer(transferHeader,80)'),true);
a.equal(run('appendWorkbookCells(79,0,0,[frontCells[0]])'),false);
a.equal(run('appendWorkbookCells(80,0,1,[frontCells[1]])'),false);
a.equal(run('appendWorkbookCells(80,1,0,backCells)'),false);
a.equal(run('appendWorkbookCells(80,0,0,[frontCells[0]])'),true);
a.equal(run('finishWorkbookTransfer(80)'),false);
a.equal(elements.selected.textContent,'集計!B3');
run('cancelWorkbookTransfer(80)');
a.equal(run('appendWorkbookCells(80,0,1,[frontCells[1]])'),false);
a.equal(run('beginWorkbookTransfer(transferHeader,81)'),true);
a.equal(run('appendWorkbookCells(81,0,0,[frontCells[0]])'),true);
a.equal(run('appendWorkbookCells(81,0,1,[frontCells[1]])'),true);
a.equal(run('appendWorkbookCells(81,2,0,backCells)'),true);
a.equal(elements.selected.textContent,'集計!B3');
a.equal(run('finishWorkbookTransfer(81)'),true);
a.equal(elements.selected.textContent,'Front!B1');
a.equal(elements.value.textContent,'42');
a.equal(elements.tabs.children.length,3);
a.equal(run('beginWorkbookTransfer(transferHeader,80)'),false);
sourceRow(0).click();
a.equal(elements.selected.textContent,'Back!A1');
a.equal(elements.value.textContent,'42');
console.log('PASS: streamed workbook keeps previous view until complete; rejects stale, invalid and partial batches; preserves cross-sheet references');

// Pins use the workbook's sheet and address; navigation does not discard them.
run('loadWorkbook(workbook)');
const originalPinnedAddress=elements.selected.textContent;
a.equal(elements['pinned-panel'].hidden,true);
elements['pin-current'].click();
a.equal(elements['pin-current'].attrs['aria-pressed'],'true');
a.equal(elements['pin-current'].attrs['aria-label'],'ピン留めを解除','the icon button says what it does');
a.equal(elements['pin-current'].textContent??'','');
a.equal(elements['pinned-list'].children[0].children[1].title,'ピン留めを解除');
a.equal(elements['pinned-panel'].hidden,false);
a.equal(elements['pinned-list'].children[0].children[0].textContent,originalPinnedAddress);
sourceRow(0).click();
const secondPinnedAddress=elements.selected.textContent;
a.notEqual(secondPinnedAddress,originalPinnedAddress);
a.equal(elements['pin-current'].attrs['aria-pressed'],'false');
a.equal(elements['pin-current'].attrs['aria-label'],'ピン留め');
elements['pin-current'].click();
a.equal(elements['pinned-list'].children.length,2);
elements['pinned-list'].children[0].children[0].click();
a.equal(elements.selected.textContent,originalPinnedAddress);
a.equal(elements['pin-current'].attrs['aria-pressed'],'true');
elements['pinned-list'].children[1].children[1].click();
a.equal(elements['pinned-list'].children.length,1);
elements['pin-current'].click();
a.equal(elements['pinned-panel'].hidden,true);
elements['pin-current'].click();
run('loadWorkbook(workbook)');
a.equal(elements['pinned-panel'].hidden,true);
a.equal(elements['pinned-list'].children.length,0);
a.equal(elements['pin-current'].attrs['aria-pressed'],'false');
console.log('PASS: session pins across sheets, jump, remove, toggle and workbook reset');

run('loadWorkbook(workbook)');
elements.address.value='売上明細!D4';elements.jump.submit({preventDefault(){}});
a.equal(elements.selected.textContent,'売上明細!D4');
// Reading the same file again (F5 / file updated) keeps the sheet and cell; history starts fresh.
a.equal(run('finishWorkbookTransfer(0,true)'),false,'a finish without a transfer is refused');
a.equal(run('loadWorkbook(workbook,book.revision+1,undefined,true)'),true);
a.equal(elements.selected.textContent,'売上明細!D4');
a.equal(run('nav.back.length'),0);
// A sheet removed in the new version falls back to the first sheet.
run(`loadWorkbook({...workbook,sheets:workbook.sheets.filter(s=>s.name!=='売上明細')},book.revision+1,undefined,true)`);
a.equal(elements.selected.textContent,'集計!B3');
run('loadWorkbook(workbook)');
a.equal(elements.selected.textContent,'集計!B3');
console.log('PASS: reloading the same file keeps the selected sheet and cell');

// Copying the selected cell: Excel-ready address, shown value, formula; Ctrl+C on the sheet copies the value.
run("go(state('集計','B3'))");
// The detail panel's コピー button opens a menu of the copy lines, the address shown on its line.
const copyLine=label=>{
 elements['copy-menu'].click();
 a.equal(elements['copy-menu'].attrs['aria-expanded'],'true');
 const line=elements['cell-menu'].children.find(x=>x.textContent.startsWith(label));
 return line;
};
a.deepEqual(elements['cell-menu'].children.length,0);
let line=copyLine('番地をコピー');
a.equal(elements['cell-menu'].children.length,3,'only the copy lines');
a.equal(line.children.at(-1).textContent,'集計!B3','the line shows the address it copies');
line.click();a.equal(clip.at(-1),'集計!B3');
a.equal(elements['cell-menu'].hidden,true);a.equal(elements['copy-menu'].attrs['aria-expanded'],'false');
a.ok(elements['copy-menu'].focused,'the focus goes back to the button');
copyLine('値をコピー');
elements['copy-menu'].mousedown({});documentEvents.mousedown({target:elements['copy-menu']});elements['copy-menu'].click();
a.equal(elements['cell-menu'].hidden,true,'pressing the button again closes the menu');
copyLine('値をコピー').click();a.equal(clip.at(-1),'11,240');
line=copyLine('数式をコピー');a.ok(!line.disabled);line.click();a.match(clip.at(-1),/^=/);
const copiedBefore=clip.length;
elements.grid.keydown({key:'c',ctrlKey:true,altKey:false,metaKey:false,shiftKey:false,preventDefault(){},target:new E()});
a.equal(clip.length,copiedBefore+1);a.equal(clip.at(-1),'11,240');
run("go(state('集計','Z99'))");
a.equal(copyLine('数式をコピー').disabled,true);
run('hideCellMenu(false)');
copyLine('値をコピー').click();a.equal(clip.at(-1),'','a blank cell copies as empty text, not as its label');
a.equal(run("excelReference('Sheet 1','B3')"),"'Sheet 1'!B3");
a.equal(run(`excelReference("O'Brien",'A1')`),"'O''Brien'!A1");
a.equal(run("excelReference('AB12','A1')"),"'AB12'!A1");
a.equal(run("excelReference('2024年','A1')"),"'2024年'!A1");
setTimeout(()=>{
 a.match(elements.status.textContent,/値をコピーしました：（空）/);
 console.log('PASS: copy address, value and formula of the selected cell');

{
 const source={sheet:'Inputs',addr:'B2',r1:2,r2:2,c1:2,c2:2};
 const formulas=Array.from({length:205},(_,i)=>({
  address:'E'+(i+2),formula:i===1?'=SUM(Inputs!B2)':'=Inputs!B2',
  value:'15',valueType:'Number',valueState:i===2?'missingCache':'cached',
  analysis:{refs:[source],warnings:[]}
 }));
 ctx.listBook={fileName:'Inventory.xlsx',sheets:[
  {name:'Inputs',mergedRanges:[],cells:[{address:'B2',value:'15',valueState:'input',valueType:'Number'}]},
  {name:'Orders',mergedRanges:[],cells:[...formulas,{address:'F22',formula:'=3+4',value:'7',valueState:'cached'}],
   reviewFindings:[{address:'E3',kind:'formulaMismatch',expectedFormula:'=Inputs!B2',above:'E2',below:'E4'}]}
 ]};
 run('loadWorkbook(listBook,0,{includeReview:true})');
 const e=key=>elements['formula-list-'+key];
 a.equal(e('panel').hidden,true);
 elements['workbook-view-formulas'].click();
 a.equal(elements['sheet-view'].hidden,true);
 a.equal(e('sheet').value,':current','the list starts on the sheet being viewed');
 a.equal(e('sheet').children.at(0).textContent,'表示中のシート（Inputs・0件）');
 a.equal(e('rows').children.length,0);
 a.match(e('empty').textContent,/^このシートに数式はありません。/);
 a.equal(e('sheet').children.at(1).textContent,'全シート（206件）');
 a.equal(e('sheet').children.find(x=>x.value==='Orders').textContent,'Orders（206件）');
 e('sheet').value='Orders';e('sheet').change();
 a.equal(e('column').children.find(x=>x.value==='5').textContent,'E列（205件・E2:E206）');
 e('column').value='5';e('column').change();
 a.equal(e('rows').children.length,100);
 e('next').click();a.equal(e('count').textContent,'101〜200件 / 205件');
 e('next').click();a.equal(e('rows').children.length,5);
 a.equal(e('count').textContent,'201〜205件 / 205件');
 e('search').value='ＳＵＭ(';e('search').input();
 a.equal(e('rows').children.length,1);
 a.equal(elements.selected.textContent,'Orders!E3');
 a.equal(run('here().sheet+":"+here().addr'),'Inputs:B2','preview must not move the actual sheet');
 a.match(elements['review-detail'].children[0].textContent,/要確認/);
 a.match(sourceRow(0).textContent,/Inputs!B2/);
 e('scroll').scrollTop=35;
 e('open-cell').click();
 a.equal(e('panel').hidden,true);
 a.equal(run('here().sheet+":"+here().addr'),'Orders:E3');
 elements['workbook-view-formulas'].click();
 a.equal(e('search').value,'ＳＵＭ(');
 a.equal(e('scroll').scrollTop,35);
 e('search').value='';e('search').input();
 e('warnings').checked=true;e('warnings').change();
 a.equal(e('rows').children.length,2,'missing result and existing pattern finding');
 const rowButton=e('rows').children[0].children[1].children[0];
 rowButton.keydown({key:'ArrowDown',preventDefault(){}});
 a.equal(elements.selected.textContent,'Orders!E4');
 a.equal(run('here().addr'),'E3');
 e('rows').children[1].children[1].children[0].keydown({key:'Enter',preventDefault(){}});
 a.equal(run('here().addr'),'E4');
 run("loadWorkbook({fileName:'No formulas',sheets:[listBook.sheets[0]]})");
 elements['workbook-view-formulas'].click();
 a.equal(elements['sheet-view'].hidden,false,'outside a report the list opens below the sheet');
 a.equal(elements['formula-dock-splitter'].hidden,false);
 a.equal(e('empty').hidden,false);
 a.equal(e('empty').textContent,'このブックに数式はありません。');
 a.equal(elements['inspector-body'].hidden,false,'below the sheet the detail follows the sheet\'s cell');
 e('expand').click();
 a.equal(elements['sheet-view'].hidden,true);
 a.equal(e('expand').attrs['aria-pressed'],'true');
 a.equal(e('expand').textContent,'表と並べる');
 a.equal(elements['inspector-body'].hidden,true);
 a.equal(e('search').value,'','a replacement workbook resets filters');
 run('loadWorkbook(workbook)');
}
console.log('PASS: workbook and column counts, bounded formula list, review/search, keyboard, preserved filters and explicit sheet jump');

{
 run("loadWorkbook({fileName:'Two.xlsx',sheets:listBook.sheets})");
 const e=key=>elements['formula-list-'+key];
 elements['workbook-view-formulas'].click();
 const wasFull=e('expand').attrs['aria-pressed']==='true';
 if(wasFull) e('expand').click();
 a.equal(elements['sheet-view'].hidden,false);
 a.equal(e('sheet').value,':current');
 a.equal(e('sheet').children[0].textContent,'表示中のシート（Inputs・0件）');
 a.equal(e('rows').children.length,0);
 a.equal(e('pager').hidden,true,'one page needs no pager');
 a.equal(elements['formula-match-nav'].hidden,true,'following the sheet is not a search to step through');
 run("go(state('Orders','E2'))");
 a.equal(e('sheet').children[0].textContent,'表示中のシート（Orders・206件）','the list follows the sheet');
 a.equal(e('rows').children.length,100);
 a.equal(e('count').textContent,'1〜100件 / 206件');
 a.equal(e('table').classList.contains('one-sheet'),true,'one sheet\'s list hides the sheet column');
 a.equal(e('pager').hidden,false,'a second page shows the pager');
 e('sheet').value='';e('sheet').change();
 a.equal(e('table').classList.contains('one-sheet'),false,'全シート shows the sheet column');
 run("go(state('Inputs','B2'))");
 a.equal(e('count').textContent,'1〜100件 / 206件','全シート stays when the sheet changes');
 e('sheet').value='Orders';e('sheet').change();
 run("go(state('Inputs','B2'))");
 a.equal(e('count').textContent,'1〜100件 / 206件','a sheet chosen by name stays too');
 e('sheet').value=':current';e('sheet').change();
 a.equal(e('rows').children.length,0,'back to the sheet being viewed');
 e('close').click();
 run("go(state('Orders','E2'))");
 elements['workbook-view-formulas'].click();
 a.equal(e('sheet').children[0].textContent,'表示中のシート（Orders・206件）','reopening shows the sheet now viewed');
 a.equal(e('rows').children.length,100);
 // The tests after this one open the list in the layout the earlier ones chose.
 if(wasFull) e('expand').click();
 e('close').click();
 run('loadWorkbook(workbook)');
}
console.log('PASS: the list starts on the sheet being viewed and follows it, until a sheet or 全シート is chosen');

{
 const text=(address,value,valueType='Text')=>({address,value,valueType,valueState:'input'});
 // B is wider in Excel and G is hidden there.
 run(`loadWorkbook(${JSON.stringify({fileName:'Spill.xlsx',sheets:[{name:'S',mergedRanges:['E1:F1'],columnWidths:[{firstColumn:2,lastColumn:2,width:20,isHidden:false},{firstColumn:7,lastColumn:7,width:9,isHidden:true}],cells:[
  text('A1','a long heading'),text('C1','next'),text('A2','runs to the merge'),text('A3','12345','Number'),text('A4',''),text('G1','hidden text')
 ]}]})})`);
 const spill=addr=>run(`grid.cells.find(c=>c.label===${JSON.stringify(addr)}).spill`);
 const width=run('defaultColumnWidth');
 const columnB=run("columnWidth(book.sheets.get(norm('S')),2)");
 a.ok(columnB>width,'B keeps its wider Excel width');
 a.equal(spill('A1'),columnB,'text runs over the empty B1, as wide as B is, and stops at C1');
 a.equal(spill('C1'),width,'and C1 runs over D1 up to the merged E1:F1');
 a.equal(spill('A3'),0,'numbers stay in their cells');
 a.equal(spill('A4'),0,'empty text has nothing to run over');
 a.equal(spill('G1'),0,"a hidden column's text does not run over its neighbours");
 a.equal(run("grid.cells.find(c=>c.label==='A1').button.className.includes('spills')"),true);
 run("go(state('S','B1'))");
 a.equal(run("grid.cells.find(c=>c.label==='A1').button.className.includes('spills')"),true,'moving keeps the run-over');
 run('loadWorkbook(workbook)');
}
console.log('PASS: text runs over the empty cells on its right, up to the next cell with content or a merged area');
{
 const styled=(address,style)=>({address,value:address,valueType:'Text',valueState:'input',style});
 run(`loadWorkbook(${JSON.stringify({fileName:'Colours.xlsx',sheets:[{name:'S',mergedRanges:[],
  cellStyles:[{fill:'#FFFF00',bold:true},{fontColor:'#FFFF00'},{fill:'#1F3864'},{fill:'#1F3864',fontColor:'#FFFFFF'},{fill:'#FFF2CC',fontColor:'#FF0000'}],
  cells:[styled('A1',0),styled('A2',1),styled('A3',2),styled('A4',3),styled('A6',4),{address:'A5',value:'plain',valueType:'Text',valueState:'input'}]}]})})`);
 const gridCell=addr=>run(`grid.cells.find(c=>c.label===${JSON.stringify(addr)})`);
 const classes=addr=>gridCell(addr).button.className.split(' ');
 run("go(state('S','B1'))");
 a.equal(gridCell('A1').button.style['--cell-fill'],'#FFFF00','the fill is the cell\'s background');
 a.ok(classes('A1').includes('styled')&&classes('A1').includes('bold'),'Excel\'s fill and bold show');
 a.equal(gridCell('A2').button.style['--cell-ink'],'#000000','yellow text on a plain cell turns black to stay readable');
 a.equal(gridCell('A3').button.style['--cell-ink'],'#ffffff','a dark fill without a font colour gets white text');
 a.equal(gridCell('A4').button.style['--cell-ink'],'#FFFFFF','a readable font colour is kept');
 a.equal(classes('A5').includes('styled'),false,'a plain cell has no look');
 run("go(state('S','A1'))");
 a.equal(classes('A1').includes('styled'),false,'the selection\'s colour takes the place of Excel\'s fill');
 a.ok(classes('A1').includes('bold'),'bold stays under a mark');
 run("go(state('S','A6'))");
 a.ok(!classes('A6').includes('styled')&&classes('A6').includes('inked'),'red text such as a negative number keeps its colour under a mark');
 a.equal(gridCell('A6').button.style['--cell-mark-ink'],'#FF0000');
 run("go(state('S','A2'))");
 a.equal(classes('A2').includes('inked'),false,'text that would not read on the mark\'s light background takes the sheet\'s');
 run(`loadWorkbook(${JSON.stringify({fileName:'Blank.xlsx',sheets:[{name:'S',mergedRanges:[],cellStyles:[{fill:'#FFF2CC'}],
  cells:[{address:'A1',value:'a long heading that runs on',valueType:'Text',valueState:'input'},{address:'B1',valueType:'Blank',valueState:'blank',style:0}]}]})})`);
 run("go(state('S','A3'))");
 a.equal(gridCell('B1').button.style['--cell-fill'],'#FFF2CC','an empty cell shows its fill');
 a.ok(gridCell('A1').spill>0,'text runs over an empty cell even when it is filled, as in Excel');
 run('loadWorkbook(workbook)');
}
console.log('PASS: Excel\'s fill, font colour and bold show, readable, and give way to the marks');
{
 const styled=(address,style)=>({address,value:address,valueType:'Text',valueState:'input',style});
 const thin={width:1,line:'solid',color:'#000000'};
 run(`loadWorkbook(${JSON.stringify({fileName:'Fonts.xlsx',sheets:[{name:'S',mergedRanges:[],
  columnWidths:[{firstColumn:3,lastColumn:3,width:9,isHidden:true}],
  cellStyles:[{italic:true,underline:true,strikethrough:true,fontScale:3},{top:thin,bottom:{width:3,line:'double',color:'#FF0000'}},{left:thin}],
  cells:[styled('A1',0),styled('A2',1),styled('C2',2),{address:'A3',value:'plain',valueType:'Text',valueState:'input'}]}]})})`);
 const gridCell=addr=>run(`grid.cells.find(c=>c.label===${JSON.stringify(addr)})`);
 const classes=addr=>gridCell(addr).button.className.split(' ');
 const cellOf=addr=>elements.grid.all().find(n=>n.tagName==='td'&&n.children.includes(gridCell(addr).button));
 run("go(state('S','B1'))");
 a.ok(['italic','underline','strikethrough','scaled'].every(name=>classes('A1').includes(name)),'italic, underline, strikethrough and size show');
 a.equal(gridCell('A1').button.style['--cell-font-scale'],'2','a font far larger than the row is drawn at twice the usual size');
 a.equal(cellOf('A2').className,'bordered','a cell with borders draws them over its grid lines');
 a.equal(cellOf('A2').style['--border-top'],'1px solid #000000');
 a.equal(cellOf('A2').style['--border-bottom'],'3px double #FF0000');
 a.equal(cellOf('A2').style['--border-left'],undefined,'a side without a border keeps the grid line');
 a.equal(cellOf('C2').className??'','','a hidden column draws no borders');
 a.equal(classes('A3').some(name=>['italic','underline','strikethrough','scaled'].includes(name)),false,'a plain cell keeps the usual font');
 run('loadWorkbook(workbook)');
}
console.log('PASS: Excel\'s italic, underline, strikethrough, font size and borders show');
{
 run(`loadWorkbook(${JSON.stringify({fileName:'Bars.xlsx',sheets:[{name:'S',mergedRanges:[],cellStyles:[{bar:{length:40,color:'#638EC6'}}],
  cells:[{address:'A1',value:'4',valueType:'Number',valueState:'input',style:0},{address:'A2',value:'1',valueType:'Number',valueState:'input'}]}]})})`);
 const gridCell=addr=>run(`grid.cells.find(c=>c.label===${JSON.stringify(addr)})`);
 run("go(state('S','B1'))");
 a.ok(gridCell('A1').button.className.split(' ').includes('barred'),'a data bar shows');
 a.equal(gridCell('A1').button.style['--cell-bar-length'],'40%');
 a.equal(gridCell('A1').button.style['--cell-bar-color'],'#638EC6');
 a.equal(gridCell('A2').button.className.includes('barred'),false);
 run('loadWorkbook(workbook)');
}
console.log('PASS: a conditional format\'s data bar shows its length and colour');
{
 const styled=(address,style)=>({address,value:address,valueType:'Text',valueState:'input',style});
 run(`loadWorkbook(${JSON.stringify({fileName:'Lines.xlsx',sheets:[{name:'S',mergedRanges:[],
  cellStyles:[{diagonalUp:{width:1,line:'solid',color:'#FF0000'},diagonalDown:{width:2,line:'solid',color:'#000000'}},{fontName:'MS Gothic'}],
  cells:[styled('A1',0),styled('A2',1)]}]})})`);
 const gridCell=addr=>run(`grid.cells.find(c=>c.label===${JSON.stringify(addr)})`);
 const cellOf=addr=>elements.grid.all().find(n=>n.tagName==='td'&&n.children.includes(gridCell(addr).button));
 run("go(state('S','B1'))");
 a.equal(cellOf('A1').className,'bordered','diagonal lines are drawn like borders');
 a.match(cellOf('A1').style['--diagonals'],/^linear-gradient\(to top right,.*#000000.*\), linear-gradient\(to bottom right,.*#FF0000/,'both diagonals, the down one towards the top right corner');
 a.ok(gridCell('A2').button.className.split(' ').includes('fonted'));
 a.equal(gridCell('A2').button.style['--cell-font'],'"MS Gothic"');
 run('loadWorkbook(workbook)');
}
console.log('PASS: diagonal lines and fonts other than the usual one show');
// A report saved from a cell opens on it, with the cells it rests on shown a few steps deep.
{
 const bootstrap=fs.readFileSync('CellTrace/Presentation/WebUi/report-bootstrap.js','utf8').replace(/startInteractiveReport\(\);\s*$/,'');
 vm.runInContext(bootstrap,ctx);
 const f=(address,formula,refs)=>({address,formula,value:'1',valueType:'Number',valueState:'cached',analysis:{refs:refs.map(r=>({sheet:'S',addr:r,r1:+r.slice(1),r2:+r.slice(1),c1:1,c2:1})),warnings:[]}});
 run(`loadWorkbook(${JSON.stringify({fileName:'Path.xlsx',sheets:[{name:'S',mergedRanges:[],cells:[f('A1','=A2',['A2']),f('A2','=A3',['A3']),f('A3','=A4',['A4']),f('A4','=A5',['A5']),{address:'A5',value:'1',valueType:'Number',valueState:'input'}]}]})},0,{includeReview:false})`);
 run("openOnCell({sheet:'S',address:'A1'})");
 const selectedCell=()=>run('nav.current.sheet+"!"+nav.current.addr');
 a.equal(selectedCell(),'S!A1');
 a.equal(run('nav.mode'),'src','the sources tree shows');
 const toggles=elements['trace-tree'].all().filter(n=>n.className==='trace-toggle');
 a.deepEqual(toggles.map(t=>t.attrs['aria-expanded']),['true','true','true','false'],'three steps open, the fourth closed');
 run("openOnCell({sheet:'無い',address:'A1'})");
 a.equal(selectedCell(),'S!A1','a sheet the report lacks is ignored');
 run('loadWorkbook(workbook)');
}
console.log('PASS: a report opens on the cell it was saved from');
{
 run(`loadWorkbook(${JSON.stringify({fileName:'Lines.xlsx',sheets:[{name:'S',mergedRanges:[],
  cellStyles:[{fill:'#E2EFDA'},{fill:'#FCE4D6'},{fill:'#FFFF00'}],rowStyles:[{first:2,last:3,style:0}],columnStyles:[{first:2,last:2,style:1}],
  cells:[{address:'A3',value:'own',valueType:'Text',valueState:'input'},{address:'C2',valueType:'Blank',valueState:'blank',style:2}]}]})})`);
 const fill=addr=>run(`grid.cells.find(c=>c.label===${JSON.stringify(addr)})`).button.style['--cell-fill'];
 run("go(state('S','E5'))");
 a.equal(fill('A2'),'#E2EFDA','an empty cell of a formatted row shows the row\'s fill');
 a.equal(fill('B2'),'#E2EFDA','the row\'s format comes before the column\'s');
 a.equal(fill('B5'),'#FCE4D6','an empty cell of a formatted column shows the column\'s fill');
 a.equal(fill('C2'),'#FFFF00','a cell\'s own format comes first');
 a.equal(fill('A3'),undefined,'a cell Excel saved without a format stays plain');
 a.equal(fill('A5'),undefined);
 run('loadWorkbook(workbook)');
}
console.log('PASS: empty cells of whole rows and columns show their format, a row\'s before a column\'s');
{
 const shaped=(address,formula,shape)=>({address,formula,value:'1',valueType:'Number',valueState:'cached',formulaShape:shape});
 run(`loadWorkbook(${JSON.stringify({fileName:'Menu.xlsx',sheets:[{name:'S',mergedRanges:[],cells:[
  {address:'A1',value:'1',valueType:'Number',valueState:'input'},
  shaped('B1','=A1*2',1),shaped('B2','=A2*2',1),shaped('B3','=A3*2',1)
 ]}]})})`);
 const menu=elements['cell-menu'];
 const cellButton=addr=>run(`grid.cells.find(c=>c.label===${JSON.stringify(addr)}).button`);
 const open=(addr,extra={})=>{
  const ev={target:cellButton(addr),button:2,clientX:300,clientY:200,prevented:false,preventDefault(){this.prevented=true},...extra};
  elements.grid.contextmenu(ev);
  return ev;
 };
 const items=()=>menu.children.filter(n=>n.attrs.role==='menuitem');
 const item=label=>items().find(n=>n.textContent===label);
 a.equal(open('B2').prevented,true,'the cell menu replaces the browser\'s');
 a.equal(run('here().addr'),'B2','a right-click selects the cell, as in Excel');
 a.equal(menu.hidden,false);
 a.deepEqual(items().map(n=>n.textContent),['値をコピー','番地をコピー','数式をコピー','ピン留め','参照元を表示','影響先を表示','数式一覧でこの数式を表示','同じ形の数式（B1:B3）を強調']);
 a.equal(items()[0].focused,true,'the first line takes the focus');
 a.equal(menu.style.left,'300px');
 item('数式をコピー').click();
 a.equal(clip.at(-1),'=A2*2');
 a.equal(menu.hidden,true,'a choice closes the menu');
 open('B2');item('ピン留め').click();
 a.equal(run('pinnedCells.has(cellId("S","B2"))'),true);
 a.equal(cellButton('B2').className.split(' ').includes('pinned'),true,'the sheet marks a pinned cell');
 a.ok(cellButton('B2').attrs['aria-label'].includes('（ピン留め）'),'and says so');
 a.equal(cellButton('B1').className.split(' ').includes('pinned'),false);
 open('B2');
 a.ok(item('ピン留めを解除'),'a pinned cell offers to unpin');
 item('ピン留めを解除').click();
 a.equal(cellButton('B2').className.split(' ').includes('pinned'),false,'unpinning takes the mark away');
 open('B2');item('ピン留め').click();
 open('B2');item('影響先を表示').click();
 a.equal(run('nav.mode'),'impact');
 open('B2');item('同じ形の数式（B1:B3）を強調').click();
 a.equal(run('nav.emphasis.addr'),'B1:B3','the filled range is marked');
 open('B3');item('数式一覧でこの数式を表示').click();
 a.equal(run('formulaList.rows[formulaList.selected].addr'),'B3','the list opens on the cell');
 a.equal(run('formulaListIsOpen()||formulaListIsDocked()'),true);
 run('closeFormulaList(); render()');
 open('A1');
 a.equal(item('数式をコピー').disabled,true,'a value has no formula to copy');
 a.equal(item('数式一覧でこの数式を表示').disabled,true);
 a.equal(items().some(n=>n.textContent.startsWith('同じ形')),false);
 menu.keydown({key:'Escape',target:items()[0],preventDefault(){},stopPropagation(){}});
 a.equal(menu.hidden,true,'Escape closes the menu');
 open('A1',{button:0,clientX:0,clientY:0});
 a.deepEqual([menu.style.left,menu.style.top],['49px','56px'],'the menu key opens the menu under the selected cell');
 run('hideCellMenu(false)');
 const page={target:new ctx.HTMLElement(),defaultPrevented:false,preventDefault(){this.defaultPrevented=true}};
 documentEvents.contextmenu(page);
 a.equal(page.defaultPrevented,true,'the app keeps the browser\'s menu away from the page');
 run('pinnedCells.clear(); renderPinnedCells(); loadWorkbook(workbook)');
}
console.log('PASS: a right-click on a cell selects it and opens its menu; elsewhere the browser\'s menu stays away');

{
 const shaped=(address,formula,shape,extra={})=>({address,formula,value:'1',valueType:'Number',valueState:'cached',formulaShape:shape,...extra});
 ctx.groupBook={fileName:'Groups.xlsx',sheets:[{name:'S',mergedRanges:[],cells:[
  shaped('E4','=C4*D4',1),shaped('F4','=D4*E4',1),shaped('E5','=C5*D5',1),
  shaped('E6','=C6*D7',2),
  shaped('E7','=C7*D7',1),shaped('E8','=C8*D8',1,{value:'#DIV/0!',valueType:'Error'}),
  shaped('G10','=SUM(E4:E8)',3),shaped('H10','=1+1')
 ]}]};
 run('loadWorkbook(groupBook)');
 const e=key=>elements['formula-list-'+key];
 const lines=()=>e('rows').children;
 const label=line=>line.children[1].children.find(x=>x.attrs['aria-label']?.endsWith('Enterでシートへ')).textContent;
 elements['workbook-view-formulas'].click();
 a.deepEqual(lines().map(label),['E4 ほか2件','E6','E7:E8','G10','H10'],'a cell breaking the run splits it and stands alone; a cell without a shape stays on its own');
 a.equal(e('count').textContent,'1〜5行 / 5行（数式8件）');
 a.equal(lines()[0].className,'formula-list-group');
 a.equal(lines()[0].children[1].children.at(-1).textContent,'3件');
 a.equal(lines()[0].children[3].textContent,'=C4*D4','the formula follows the value');
 a.equal(lines()[2].children[4].textContent,'数式エラー 1件','a group sums its cells\' issues, at the right end');
 a.equal(lines()[2].children[2].textContent??'','','a group shows no single value');
 const toggle=lines()[2].children[1].children[0];
 a.equal(toggle.attrs['aria-expanded'],'false');
 toggle.click();
 a.deepEqual(lines().map(line=>line.className??''),['formula-list-group','','formula-list-group','formula-list-member','formula-list-member','','']);
 a.deepEqual(lines().slice(3,5).map(label),['E7','E8']);
 a.equal(lines()[4].children[2].textContent,'#DIV/0!');
 lines()[4].click({target:lines()[4]});
 a.equal(elements.selected.textContent,'S!E8');
 lines()[4].children[1].children[0].keydown({key:'ArrowLeft',preventDefault(){}});
 a.equal(lines().length,5,'Left on a cell of an opened group closes it');
 a.equal(elements.selected.textContent,'S!E7','closing selects the group\'s line');
 const groupButton=lines()[0].children[1].children[1];
 groupButton.keydown({key:'ArrowRight',preventDefault(){}});
 a.equal(lines().length,8);
 groupButton.keydown({key:'ArrowDown',preventDefault(){}});
 a.equal(elements.selected.textContent,'S!E4','the first cell of an opened group follows its line');
 lines()[1].children[1].children[0].keydown({key:'ArrowDown',preventDefault(){}});
 a.equal(elements.selected.textContent,'S!F4');
 run('chooseFormulaListRow(4)');
 a.equal(elements.selected.textContent,'S!E7');
 lines()[5].children[1].children[1].keydown({key:'Enter',preventDefault(){}});
 a.equal(run('here().addr'),'E7','Enter on a group opens its first cell');
 a.equal(elements['formula-list-panel'].hidden,true);
 a.deepEqual(run('JSON.stringify(groupFormulaRows([]))'),'[]');
 run('loadWorkbook(workbook)');
}
console.log('PASS: neighbouring formulas of one shape share a line that opens, closes and sums its issues');

{
 const cells=Array.from({length:101},(_,i)=>({address:'B'+(i+1),formula:'=SUM(A'+(i+1)+')',value:'1',valueType:'Number',valueState:'cached'}));
 ctx.matchesBook={fileName:'Matches',sheets:[
  {name:'Start',mergedRanges:[],cells},
  {name:'Next sheet',mergedRanges:[],cells:[{...cells[0],address:'D4'}]}
 ]};
 const click=(id)=>elements[id].click();
 const f3=(shiftKey=false)=>{
  let prevented=false;
  documentEvents.keydown({key:'F3',shiftKey,preventDefault(){prevented=true}});
  return prevented;
 };
 const result=elements['formula-match-position'];
 run('loadWorkbook(matchesBook)');
 a.equal(f3(),false,'do not intercept F3 without a formula search');
 click('workbook-view-formulas');
 a.equal(elements['formula-match-nav'].hidden,true);
 elements['formula-list-sheet'].value='';elements['formula-list-sheet'].change();
 a.equal(elements['formula-match-nav'].hidden,true,'全シート alone is not a search either');
 elements['formula-list-search'].value='SUM(';
 elements['formula-list-search'].input();
 a.equal(result.textContent,'1 / 102件');
 a.equal(elements['formula-match-prev'].disabled,true);
 a.equal(f3(true),true);
 a.equal(result.textContent,'1 / 102件','first result does not wrap');
 click('formula-match-next');
 a.equal(result.textContent,'2 / 102件');
 a.equal(elements.selected.textContent,'Start!B2');
 a.equal(run('here().addr'),'B1','list navigation does not move the sheet cursor');

 run('chooseFormulaListRow(99)');
 a.equal(f3(),true);
 a.equal(result.textContent,'101 / 102件');
 a.equal(elements.selected.textContent,'Start!B101');
 a.equal(elements['formula-list-rows'].children.length,2,'cross the 100-item page boundary');
 click('formula-list-open-cell');
 a.equal(elements['formula-list-panel'].hidden,true);
 a.equal(f3(),true);
 a.equal(run('here().sheet+"!"+here().addr'),'Next sheet!D4','resume on the sheet and cross sheets');
 a.equal(result.textContent,'102 / 102件');
 a.equal(elements['formula-match-next'].disabled,true);
 a.equal(f3(),true);
 a.equal(result.textContent,'102 / 102件','last result does not wrap');
 a.equal(f3(true),true);
 a.equal(run('here().sheet+"!"+here().addr'),'Start!B101');
 click('workbook-view-formulas');
 a.equal(elements['formula-list-search'].value,'SUM(');
 a.equal(elements.selected.textContent,'Start!B101','list restores the result reached from the sheet');
 elements['formula-list-search'].value='nothing here';
 elements['formula-list-search'].input();
 a.equal(result.textContent,'0件');
 a.equal(elements['formula-match-prev'].disabled,true);
 a.equal(elements['formula-match-next'].disabled,true);
 run('loadWorkbook(workbook)');
 a.equal(elements['formula-match-nav'].hidden,true);
 a.equal(f3(),false,'new workbook clears the search session');
}
console.log('PASS: single match stepping, F3 and Shift+F3, page/sheet boundaries, resuming from sheet and no wrap');
{
 const e=key=>elements['formula-list-'+key];
 const lines=()=>e('rows').children;
 const label=line=>line.children[1].children.find(x=>x.attrs['aria-label']?.endsWith('Enterでシートへ')).textContent;
 const marked=()=>lines().filter(line=>line.attrs['data-selected']==='true').map(label);
 run('loadWorkbook(groupBook)');
 elements['workbook-view-formulas'].click();
 a.equal(elements['sheet-view'].hidden,true,'the list opens in the layout last chosen');
 e('expand').click();
 a.equal(elements['sheet-view'].hidden,false);
 a.equal(elements['formula-dock-splitter'].hidden,false);
 a.equal(e('panel').hidden,false);
 a.equal(e('expand').textContent,'一覧を広げる');
 const history=run('nav.back.length');
 lines()[2].click({target:lines()[2]});
 a.equal(run('here().addr'),'E7','a line moves the sheet to its cell');
 a.equal(run('nav.emphasis?.addr'),'E7:E8','a group\'s line marks its range');
 a.equal(run('nav.back.length'),history,'moving through the list adds no history');
 lines()[0].children[1].children[1].keydown({key:'ArrowDown',preventDefault(){}});
 a.equal(run('here().addr'),'E6');
 a.deepEqual(marked(),['E6']);
 run("go(state('S','F4'))");
 a.deepEqual(marked(),['F4'],'the list follows the sheet, opening the group of a cell that is not its first');
 a.equal(lines().length,8);
 lines()[2].children[1].children[0].keydown({key:'ArrowLeft',preventDefault(){}});
 a.equal(lines().length,5,'Left closes the group below the sheet too');
 a.equal(run('here().addr'),'E4','closing moves the sheet to the group\'s first cell');
 a.deepEqual(marked(),['E4 ほか2件']);
 run("go(state('S','A1'))");
 a.deepEqual(marked(),[],'a cell without a formula marks no line');
 e('search').value='E7';e('search').input();
 a.equal(run('here().addr'),'A1','filtering does not move the sheet');
 e('search').value='';e('search').input();
 const splitter=elements['formula-dock-splitter'];
 a.equal(elements.workspace.style['--formula-dock'],'260px');
 splitter.keydown({key:'ArrowUp',preventDefault(){}});
 a.equal(elements.workspace.style['--formula-dock'],'284px');
 a.equal(stored.get('celltrace.formulaDockHeight'),'284','a chosen height is kept');
 splitter.keydown({key:'Home',preventDefault(){}});
 a.equal(elements.workspace.style['--formula-dock'],'120px');
 splitter.dblclick();
 a.equal(elements.workspace.style['--formula-dock'],'260px');
 a.equal(stored.has('celltrace.formulaDockHeight'),false,'a double click goes back to following the window');
 a.equal(run('defaultFormulaDockHeight(1200)'),400,'a tall window gives the list a third');
 a.equal(run('defaultFormulaDockHeight(500)'),260,'a short one keeps the initial height');
 lines()[2].children[1].children[1].keydown({key:'Enter',preventDefault(){}});
 a.equal(run('here().addr'),'E7');
 a.equal(e('panel').hidden,false,'Enter keeps the list below the sheet');
 a.equal(elements['workbook-view-formulas'].hidden,true,'the open list needs no button to open it'); e('close').click();
 a.equal(e('panel').hidden,true);
 a.equal(elements['formula-dock-splitter'].hidden,true);
 a.equal(elements['workbook-view-formulas'].hidden,false,'the button comes back to open the list again');
 elements['workbook-view-formulas'].click();
 a.equal(elements['sheet-view'].hidden,false,'the list reopens below the sheet');
 a.equal(run('formulaList.buttons[formulaList.active%100].focused'),true,'opening moves the focus to the list\'s line');
 e('expand').click();
 a.equal(elements['sheet-view'].hidden,true);
 a.equal(run('here().addr'),'E7');
 e('expand').click();
 a.equal(elements['sheet-view'].hidden,false);
 elements['workbook-view-formulas'].focused=false;
 e('close').click();
 a.equal(e('panel').hidden,true,'the list closes from its own button');
 a.equal(elements['formula-dock-splitter'].hidden,true);
 a.equal(elements['sheet-view'].hidden,false);
 a.equal(elements['workbook-view-formulas'].hidden,false);
 a.equal(elements['workbook-view-formulas'].focused,true,'the focus goes to the button that reopens the list');
 a.equal(run('here().addr'),'E7','closing keeps the sheet\'s cell');
 elements['workbook-view-formulas'].click();
 e('rows').keydown({key:'Escape',preventDefault(){}});
 a.equal(e('panel').hidden,true,'Escape on a line closes the list');
 elements['workbook-view-formulas'].click();
 e('expand').click();
 e('close').click();
 a.equal(e('panel').hidden,true,'the full list closes too');
 a.equal(elements['sheet-view'].hidden,false);
 e('expand').click();
 elements['workbook-view-formulas'].click();
 e('expand').click();
 a.equal(elements['sheet-view'].hidden,false);
 run('loadWorkbook(workbook)');
 a.equal(e('panel').hidden,true);
 a.equal(elements['formula-dock-splitter'].hidden,true);
}
console.log('PASS: the list below the sheet moves the sheet, follows it, resizes and switches with the full list');
{
 const markup=fs.readFileSync('CellTrace/Presentation/WebUi/Viewer.html','utf8');
 a.match(markup,/<details id="formula-preview-help" class="inline-help"><summary>表示ルール<\/summary>/,'formula explanation is opt-in');
 a.match(markup,/<footer[^>]+>読み取り専用 · 再計算なし<\/footer>/);
 a.doesNotMatch(markup,/formula-results|チェック結果/,'the issues are listed in the formula list, not a panel of their own');
 a.doesNotMatch(elements.status.textContent,/矢印|ドラッグ/,'sheet status does not repeat instructions');
}
console.log('PASS: compact sheet status and on-demand explanations');
{
 const html=fs.readFileSync('CellTrace/Presentation/WebUi/Viewer.html','utf8');
 const css=fs.readdirSync('CellTrace/Presentation/WebUi').filter(f=>f.endsWith('.css')).map(f=>fs.readFileSync('CellTrace/Presentation/WebUi/'+f,'utf8')).join('\n');
 for (const [id,glyph] of [['formula-match-prev','match-prev'],['formula-match-next','match-next'],['back','history-back'],['forward','history-forward']]) {
  const tag=html.match(new RegExp('<button(?=[^>]*id="'+id+'")[^>]*></button>'))?.[0];
  a.ok(tag,'icon-only control exists: '+id);
  a.ok(tag.includes('aria-label=') && tag.includes('title='),'icon has readable label and tooltip: '+id);
  a.ok(css.includes('.icon-button.'+glyph+'{--icon:url('),'icon has a mask: '+id);
 }
}
console.log('PASS: named search and history icons and reachable close action');
{
 const css=fs.readdirSync('CellTrace/Presentation/WebUi').filter(f=>f.endsWith('.css')).map(f=>fs.readFileSync('CellTrace/Presentation/WebUi/'+f,'utf8')).join('\n');
 a.match(css,/\.celltrace-report :is\(#sheet-scroll,#formula-list-scroll[^)]*\)\{max-height:none\}/);
 ctx.scrollFixture={
  area:{scrollTop:0,scrollLeft:0,clientHeight:80,clientWidth:100,getBoundingClientRect:()=>({left:0,top:0})},
  grid:{tHead:{offsetHeight:28}},
  button:{getBoundingClientRect:()=>({top:850,bottom:875,left:110,right:190,width:80,height:25})}
 };
 run('document.scrollingElement = {scrollTop:0}; loadWorkbook(workbook,0,{includeReview:false})');
 ctx.scrollFixture.area.scrollTop=0;
 run('keepCellVisible(scrollFixture.area,scrollFixture.grid,scrollFixture.button)');
 a.equal(ctx.scrollFixture.area.scrollTop,0,'export must not scroll a nested vertical container');
 a.ok(ctx.scrollFixture.area.scrollLeft>0,'horizontal scrolling still reveals a wide cell');
 a.ok(run('document.scrollingElement.scrollTop')>0,'document scroll reveals the target below the viewport');
 run('document.scrollingElement = null; loadWorkbook(workbook)');
 run('keepCellVisible(scrollFixture.area,scrollFixture.grid,scrollFixture.button)');
 a.ok(ctx.scrollFixture.area.scrollTop>0,'native viewer retains its internal scroll behavior');
 delete ctx.scrollFixture;
}
console.log('PASS: exported sheet uses page vertical scrolling while the desktop viewer retains its own scroller');
},0);

// Many matches are listed a page at a time; the list is capped at 2,000, but F3 can reach all results.
run(`loadWorkbook({fileName:'list.xlsx',sheets:[{name:'list',mergedRanges:[],cells:Array.from({length:2100},(_,i)=>({address:'A'+(i+1),value:'item '+i,valueType:'Text',valueState:'input'}))}]})`);
elements.address.value='item';elements.jump.submit({preventDefault(){}});
const resultRows=()=>elements['search-results'].children;
a.equal(resultRows().length,81);
a.match(elements['search-summary'].textContent,/2,100件（先頭2,000件まで表示）/);
const more=resultRows().at(-1);
a.equal(more.className,'search-more');
a.match(more.children[0].textContent,/残り1,920件/);
more.children[0].click();
a.equal(resultRows().length,161);
a.equal(resultRows()[0].children[0].children[0].textContent,'list!A2','the search starts after the selected cell, A1, as in Excel');
a.equal(resultRows()[80].children[0].children[0].textContent,'list!A82');
for(let i=0;i<30&&resultRows().at(-1).className==='search-more';i++)resultRows().at(-1).children[0].click();
a.equal(resultRows().length,2000,'the button goes away once the list reaches its display limit');
resultRows()[1999].children[0].click();
a.equal(elements.selected.textContent,'list!A2001');
documentEvents.keydown({key:'F3',preventDefault(){}});
a.equal(elements.selected.textContent,'list!A2002');
a.match(elements['formula-match-position'].textContent,/2,001 \/ 2,100/);
elements['cell-match-clear'].click();
a.ok(elements['formula-match-nav'].hidden);
run('loadWorkbook(workbook)');
console.log('PASS: the sheet search list is paged and F3 reaches matches beyond its display limit');

{
 run(`loadWorkbook({fileName:'Scan.xlsx',sheets:[
  {name:'One',mergedRanges:[],cells:[{address:'A1',value:'other'},{address:'B2',value:'needle'}]},
  {name:'Two',mergedRanges:[],cells:[{address:'C3',value:'needle'},{address:'D4',value:'needle'}]}]})`);
 const f3=shiftKey=>{
  let handled=false;
  documentEvents.keydown({key:'F3',shiftKey,preventDefault(){handled=true}});
  return handled;
 };
 elements.address.value='needle';elements.jump.submit({preventDefault(){}});
 a.equal(elements['match-label'].textContent,'セル検索');
 a.equal(elements.selected.textContent,'One!B2','the search goes to the first match at once, as Excel does');
 a.match(elements['formula-match-position'].textContent,/1 \/ 3/);
 a.equal(elements['cell-search'].hidden,false,'with the list open');
 a.equal(elements['formula-match-prev'].disabled,false,'the search comes round, so back is open too');
 a.ok(f3(false));
 a.equal(elements.selected.textContent,'Two!C3');
 a.ok(elements['cell-search'].hidden,'the list collapses without losing the active query');
 elements['formula-match-next'].click();
 a.equal(elements.selected.textContent,'Two!D4');
 a.equal(elements['formula-match-next'].disabled,false);
 a.ok(f3(false));
 a.equal(elements.selected.textContent,'One!B2','past the last match it comes round to the first');
 a.match(elements.status.textContent,/最初の一致に戻りました/,'and says so');
 a.ok(f3(true));
 a.equal(elements.selected.textContent,'Two!D4','and back the other way');
 a.ok(f3(true));
 a.equal(elements.selected.textContent,'Two!C3');
 elements['cell-match-clear'].click();
 a.equal(f3(false),false);
 elements.address.value='needle';elements.jump.submit({preventDefault(){}});
 a.deepEqual(resultRows().map(r=>r.children[0].children[0].textContent),['Two!D4','One!B2','Two!C3'],'from Two!C3 the search goes on after it, round the workbook, and reaches C3 last');
 resultRows()[1].children[0].click();
 a.ok(f3(true),'continue from the row clicked in the list');
 a.equal(elements.selected.textContent,'Two!D4');
 elements['workbook-view-formulas'].click();
 a.equal(run('activeCellSearch'),null,'switching to the formula list leaves a separate search context');
 run('loadWorkbook(workbook)');
 a.equal(f3(false),false);
}
console.log('PASS: sheet search steps forward and backward across sheets and can be reset');

// Japanese search uses Unicode case folding after NFKC; preserve width and non-ASCII behavior.
for(const input of ['ＡＢＣ','ｶﾀｶﾅ','İSTANBUL','ΟΣ','Straẞe','ﬁLE','単価 １００'])
 a.equal(run('foldSearchText('+JSON.stringify(input)+')'),input.normalize('NFKC').toLocaleLowerCase('ja-JP'));
run(`loadWorkbook({fileName:'Fold.xlsx',sheets:[{name:'Fold',mergedRanges:[],cells:[
 {address:'A1',value:'Ｃａｆé ｶﾀｶﾅ',valueType:'Text'},
 {address:'A2',value:'11240',formattedValue:'11,240',valueType:'Number'},
 {address:'A3',formula:'=SUM(A2)',value:'0',valueType:'Number'}]}]})`);
a.deepEqual(searchAddresses('cAFÉ カタカナ'),['Fold!A1']);
a.deepEqual(searchAddresses('１１２４０'),['Fold!A2']);
a.deepEqual(searchAddresses('ｓｕｍ'),['Fold!A3']);
elements['cell-match-clear'].click();
run('loadWorkbook(workbook)');
console.log('PASS: optimized search preserves Unicode normalization, formatted values and formula matching');

// Formula preview: text and TRUE/FALSE are shown only where the analyzer marked them (compare, join, IF).
{
 ctx.previewCells={
  A1:{address:'A1',value:'済',valueType:'Text',valueState:'input'},
  B1:{address:'B1',value:'True',valueType:'Boolean',valueState:'input'},
  C1:{address:'C1',value:'He said "hi"',valueType:'Text',valueState:'input'},
  D1:{address:'D1',value:'x'.repeat(50),valueType:'Text',valueState:'input'},
  E1:{address:'E1',value:'5',valueType:'Number',valueState:'input'},
 };
 const op=(formula,ref,acceptsText)=>({start:formula.indexOf(ref),length:ref.length,sheet:'S',address:ref,acceptsText});
 const preview=(formula,ops)=>run(`formulaValueParts(${JSON.stringify(formula)},${JSON.stringify(ops)},(s,a)=>previewCells[a]).map(p=>p.text).join('')`);
 const f='=IF(A1="済",B1,C1)';
 a.equal(preview(f,['A1','B1','C1'].map(r=>op(f,r,true))),'=IF("済"="済",TRUE,"He said ""hi""")');
 const g='=SUM(A1,E1)';
 a.equal(preview(g,['A1','E1'].map(r=>op(g,r,false))),'=SUM(A1,5)','text stays a reference where it is not compared');
 const kept=run(`formulaValueParts(${JSON.stringify(g)},${JSON.stringify(['A1','E1'].map(r=>op(g,r,false)))},(s,a)=>previewCells[a])`);
 a.equal(kept.find(part=>part.text==='A1').address,'A1','a reference kept as text still links to its cell');
 const blank=run(`formulaValueParts('=Z9+1',[{start:1,length:2,sheet:'S',address:'Z9'}],()=>undefined)`);
 a.equal(blank[1].address,'Z9','a blank cell links too');
 const h='=D1&"!"';
 a.equal(preview(h,[op(h,'D1',true)]),'="'+'x'.repeat(40)+'…"&"!"');
 const linked=run(`formulaValueParts('=A1',[{start:1,length:2,sheet:'S',address:'A1',acceptsText:true}],(s,a)=>previewCells[a])`);
 a.equal(linked[1].address,'A1','a substituted text value links back to its cell');
}
// The bundled sample shows both cases in the real panel.
run('loadWorkbook(workbook)');
const previewOf=address=>{run(`go(state('集計','${address}'))`);return elements['formula-preview'].children.map(part=>part.textContent).join('');};
a.equal(previewOf('B18'),'=IF("締め済"="締め済",12364,"集計中")');
a.equal(previewOf('B19'),'=IF(TRUE,"税込","税抜")');
// A SUM range keeps its text and links, as a whole, to its first cell.
a.equal(previewOf('B9'),"=SUM('売上明細'!E4:E5,600)",'a single cell is still replaced by its value');
const rangeLinks=elements['formula-preview'].children.filter(part=>part.className==='formula-value-link').map(part=>part.title);
a.deepEqual(rangeLinks,['売上明細!E4:E5','売上明細!E7'],'a range is one link');
elements['formula-preview'].children.find(part=>part.title==='売上明細!E4:E5').click();
a.equal(elements.selected.textContent,'売上明細!E4','a range link goes to its first cell');
a.equal(run('nav.emphasis?.addr'),'E4:E5','and marks the whole range');
// A referenced error is shown as is and links to the cell it comes from.
a.equal(previewOf('B20'),'=IFERROR(#DIV/0!*2,0)');
elements['formula-preview'].children.find(part=>part.textContent==='#DIV/0!').click();
a.equal(elements.selected.textContent,'集計!B15');
run(`go(state('集計','B19'))`);
const trueLink=elements['formula-preview'].children.find(part=>part.textContent==='TRUE');
trueLink.click();a.equal(elements.selected.textContent,'設定!B5','TRUE links back to the cell it came from');
console.log('PASS: formula preview shows text and TRUE/FALSE where they are compared, joined or chosen');

{
 // IFs are read in the sources tree: the condition with saved values (numbers grouped) and the branch estimated.
 run('loadWorkbook(workbook)');
 run("go(state('集計','B17'))");elements.sources.click();
 a.equal(elements['formula-warning'].hidden,true,'ordinary conditional advisories are not unresolved references');
 a.deepEqual(treeText().split('\n'),[
  '集計!B17\t11240',
  '  IF（B3>0）\t真の場合（推定）',
  '    条件\t11,240>0','      集計!B3\t11,240',
  '    真の場合\tB3','      集計!B3\t11,240',
  '    偽の場合\tB4 ［使われない（推定）］']);
 a.equal(elements.notice.textContent,run('ifCaution'),'the caution on estimates replaces the note that some branch may go unused');
 const ifItem=run("book.sheets.get(norm('集計')).map.get('B19').analysis.ifs[0]");
 const estimateOf=item=>run('ifEstimateValue')(item);
 a.equal(estimateOf({...ifItem,test:{op:'VALUE',values:[{literal:'FALSE'}]}}),false);
 a.equal(estimateOf({...ifItem,test:{op:'VALUE',values:[{reference:{...ifItem.test.values[0].reference,addr:'B6',r1:6,r2:6}}]}}),null,'missing formula cache is not treated as false');
 run("go(state('集計','B25'))");
 a.deepEqual(treeText().split('\n').slice(1,3),['  IF（設定!B6）\t分岐は判定不可','    条件\t〔未取得〕'],'an unsaved condition leaves the branch unknown');
 a.ok(!elements['trace-tree'].all().some(n=>n.attrs?.['data-branch']==='unused'),'and neither branch is dimmed');
 run("go(state('集計','B16'))");
 a.equal(elements['formula-warning'].hidden,false);
 a.equal(elements['formula-warning'].textContent,run('indirectEstimated'),'an INDIRECT followed through saved values is estimated, not unknown');
 elements['jump-to-detail'].click();
 a.ok(elements['detail-title'].focused&&elements['detail-title'].scrolled);
 elements['jump-to-grid'].click();
 a.ok(elements.grid.all().find(n=>n.classList.contains('cell')&&n.tabIndex===0).focused);
 run("go(state('集計','B3'))");
 a.equal(elements['formula-warning'].hidden,true);
 a.ok(!elements.notice.textContent.includes(run('ifCaution')),'no IF, no caution');
}console.log('PASS: the sheet list shows, filters and jumps to sheets like Excel');

// INDIRECT: the target is rebuilt from saved values, shown as its value and linked to it.
{
 run('loadWorkbook(workbook)');
 const previewOf=address=>{run(`go(state('集計','${address}'))`);return elements['formula-preview'].children.map(part=>part.textContent).join('');};
 a.equal(previewOf('B16'),'=11240');
 elements['formula-preview'].children.find(part=>part.textContent==='11240').click();
 a.equal(elements.selected.textContent,'集計!B3');
 a.equal(previewOf('B21'),'=3600','the sheet name comes from 設定!B7');
 elements['formula-preview'].children.find(part=>part.textContent==='3600').click();
 a.equal(elements.selected.textContent,'売上明細!E5');
 ctx.indirectCells={'S!A1':{address:'A1',value:'Other',valueType:'Text',valueState:'input'},'S!A2':{address:'A2',value:'#N/A',valueType:'Error',valueState:'cached'},'Other!C3':{address:'C3',value:'7',valueType:'Number',valueState:'input'}};
 const preview=(formula,pieces)=>run(`formulaValueParts(${JSON.stringify(formula)},[{start:1,length:${formula.length-1},indirect:${JSON.stringify(pieces)}}],(s,a)=>indirectCells[s+'!'+a],{sheet:'S',sheetName:n=>['S','Other'].find(x=>x.toLowerCase()===n.toLowerCase())??null})`);
 const text=parts=>parts.map(p=>p.text).join('');
 a.equal(text(preview('=INDIRECT(A1&"!C3")',[{sheet:'S',address:'A1'},{text:'!C3'}])),'=7');
 a.equal(text(preview('=INDIRECT("other!$C$3:D4")',[{text:'other!$C$3:D4'}])),'=Other!C3:D4','a range shows its address');
 a.equal(preview('=INDIRECT("other!$C$3:D4")',[{text:'other!$C$3:D4'}])[1].address,'C3');
 a.equal(text(preview('=INDIRECT("Nope!A1")',[{text:'Nope!A1'}])),'=INDIRECT("Nope!A1")','an unknown sheet stays as written');
 a.equal(text(preview('=INDIRECT(A2)',[{sheet:'S',address:'A2'}])),'=INDIRECT(A2)','an error in the address stays as written');
 a.equal(text(preview('=INDIRECT("B9")',[{text:'B9'}])),'=B9','a blank target shows its address');
 const context = {sheet:'S',sheetName:n=>n};
 const missing = () => ({valueState:'missingCache',valueType:'Blank'});
 const addrParts = [{sheet:'S',address:'A1'},{text:'B2'}];
 a.equal(run('indirectTarget')(addrParts,missing,context),null,'an unsaved value is not a blank address fragment');
 a.equal(run('indirectTarget')(addrParts,()=>undefined,context).address,'B2','a real blank is still empty text');
 a.equal(run('indirectTarget')([{sheet:'excluded',address:'A1'},{text:'B2'}],()=>undefined,{sheet:'S',sheetName:n=>n==='S'?n:null}),null,'an excluded sheet is not blank');
 const f = '=COUNTIF(INDIRECT("B4:B2"),">0")';
 const op = {start:f.indexOf('INDIRECT'),length:'INDIRECT("B4:B2")'.length,linkOnly:true,indirect:[{text:'B4:B2'}]};
 const parts = run('formulaValueParts')(f,[op],()=>undefined,context);
 a.equal(text(parts),f,'a reference-taking function retains the original call');
 a.equal(parts.find(p=>p.sheet).address,'B2','the call links to the top-left of its range');
 a.equal(run('indirectReferences')({operands:[op],refs:[]},()=>undefined,context)[0].addr,'B2:B4');
 const trackedWorkbook=JSON.parse(JSON.stringify(ctx.workbook));
 const trackedFormula='=COUNTIF(INDIRECT("B3:B8"),">0")';
 trackedWorkbook.sheets.find(s=>s.name==='集計').cells.push({
  address:'Z100',formula:trackedFormula,value:'1',valueType:'Number',valueState:'cached',
  analysis:{refs:[],warnings:[],operands:[{
   start:trackedFormula.indexOf('INDIRECT'),length:'INDIRECT("B3:B8")'.length,linkOnly:true,indirect:[{text:'B3:B8'}]
  }]}
 });
 ctx.trackedWorkbook=trackedWorkbook;
 run('loadWorkbook(trackedWorkbook)');
 run("go(state('集計','Z100'))");
 a.ok(run('active().refs').some(r=>r.alias==='INDIRECT（保存値から）'&&r.addr==='B3:B8'));
 a.equal(elements['formula-preview'].children.map(part=>part.textContent).join(''),trackedFormula,'the range argument stays as written');
 run("go(state('集計','B3'))");
 elements.impact.click();
 a.ok(levelOne().some(row=>row.label?.includes('集計!Z100')),'the resolved target contributes to impact results');
}
console.log('PASS: INDIRECT follows saved values in previews and formula indexes without rewriting reference-taking calls');

// Tab counts: 参照元 and 影響先 show how many rows each list has; 0 stays visible, dimmed.
{
 run('loadWorkbook(workbook)');
 run(`go(state('集計','B3'))`);
 const impact=run(`dependentReferences('集計','B3').map(k=>k.addr).join(',')`);
 a.equal(impact,'B4,B5,B16,B17,B22','B16 reaches B3 through INDIRECT("B3")');
 a.equal(elements['sources-count'].textContent,'1');
 a.equal(elements['impact-count'].textContent,'5');
 a.equal(elements.impact.attrs['aria-label'],'影響先（5件）');
 a.equal(elements['impact-count'].className,'tab-count');
 elements.impact.click();
 a.equal(levelOne().length,5,'the tree shows as many as the badge counts');
 elements.sources.click();
 run(`go(state('設定','A3'))`);
 a.equal(elements['sources-count'].textContent,'0');
 a.equal(elements['sources-count'].className,'tab-count zero');
 a.equal(elements.sources.attrs['aria-label'],'参照元（0件）');
}
console.log('PASS: the 参照元 and 影響先 tabs show their counts, 0 dimmed');

// Names and table columns link to their range; INDIRECT targets join the source list, impact and tree.
{
 run('loadWorkbook(workbook)');
 const previewParts=address=>{run(`go(state('集計','${address}'))`);return elements['formula-preview'].children;};
 const name=previewParts('B3').find(p=>p.textContent==='SalesAmounts');
 a.equal(name.title,'売上明細!E4:E6');
 name.click();
 a.equal(elements.selected.textContent,'売上明細!E4');a.equal(run('nav.emphasis?.addr'),'E4:E6');
 const column=previewParts('B10').find(p=>p.textContent==='SalesDetails[小計（円）]');
 a.equal(column.title,'売上明細!E4:E7');
 run(`go(state('集計','B21'))`);
 a.match(levelOne().map(r=>r.label).join('|'),/INDIRECT（保存値から） → 売上明細!E5/);
 a.equal(elements['sources-count'].textContent,'2','設定!B7 and the INDIRECT target');
 a.ok(run(`dependentReferences('売上明細','E5').map(k=>k.sheet+'!'+k.addr)`).includes('集計!B21'),'E5 lists B21 among its dependents');
 a.ok(run(`book.index.get(cellId('集計','B21')).refs.some(r=>r.alias==='INDIRECT（保存値から）')`));
 a.ok(elements['trace-tree'].all().some(n=>/売上明細!E5/.test(n.textContent??'')),'the tree lists the INDIRECT target');
}
console.log('PASS: names and table columns link to their ranges; INDIRECT targets reach sources, impact and the tree');

// Ctrl+G and Ctrl+F move to the address/search box, like Excel's Go To and Find.
{
 const field=elements.address;
 for (const key of ['g','G','f']) {
  field.focused=false;let prevented=false;field.select=()=>{field.selected=true;};
  documentEvents.keydown({key,ctrlKey:true,altKey:false,metaKey:false,shiftKey:false,isComposing:false,preventDefault(){prevented=true}});
  a.ok(field.focused&&prevented&&field.selected,'Ctrl+'+key);
 }
 field.focused=false;
 documentEvents.keydown({key:'g',ctrlKey:false,altKey:false,metaKey:false,shiftKey:false,isComposing:false,preventDefault(){}});
 a.equal(field.focused,false,'plain G is typing, not a shortcut');
}
console.log('PASS: Ctrl+G and Ctrl+F focus the address and search box');

// The shared history dropdown jumps multiple steps without discarding the skipped stops.
{
 const toggle=elements['history-toggle'],panel=elements['history-panel'];
 const items=()=>panel.children.map(group=>group.children.map(child=>child.textContent));
 run(`
  loadWorkbook({fileName:'History.xlsx',sheets:[
   {name:'Summary',mergedRanges:[],cells:[{address:'F27',formula:'=1',value:'1'}]},
   {name:'Detail',mergedRanges:[],cells:[]},
   {name:'Config',mergedRanges:[],cells:[]}]});
 `);
 a.ok(toggle.disabled);
 run(`
  nav.mode='impact';
  go(state('Detail','C12'));
  nav.mode='src';
  go(state('Config','B3'));
 `);
 toggle.click();
 a.equal(toggle.attrs['aria-expanded'],'true');
 a.deepEqual(items(),[['戻る先','Detail!C12','Summary!F27']]);
 a.ok(panel.children[0].children[1].focused);
 panel.children[0].children[2].click();
 a.equal(panel.hidden,true);
 a.equal(run('here().addr'),'F27');
 a.equal(run('nav.mode'),'impact','restores the selected snapshot');
 a.equal(elements.back.disabled,true);
 toggle.click();
 a.deepEqual(items(),[['進む先','Detail!C12','Config!B3']]);
 panel.children[0].children[2].click();
 a.equal(run('here().addr'),'B3');
 elements.back.click();
 a.equal(run('here().addr'),'C12');
 toggle.click();
 a.deepEqual(items(),[['戻る先','Summary!F27'],['進む先','Config!B3']]);
 let prevented=false;
 documentEvents.keydown({key:'Escape',preventDefault(){prevented=true}});
 a.ok(panel.hidden&&toggle.focused&&prevented);
 toggle.click();
 run("go(state('Detail','C13'),{record:false})");
 a.ok(panel.hidden&&elements.forward.disabled);
 toggle.click();
 a.deepEqual(items(),[['戻る先','Summary!F27']]);
 run(`loadWorkbook({fileName:'Next.xlsx',sheets:[{name:'New',mergedRanges:[],cells:[]}]})`);
 a.ok(panel.hidden&&toggle.disabled,'history does not survive a workbook change');
}
console.log('PASS: history menu groups both directions, jumps without losing intermediate entries, restores state, and resets');

// Jump cues are separate from ordinary selection, and do not linger on the old cell.
{
 const marked=()=>elements.grid.all().filter(n=>n.classList.contains('jump-target')).map(n=>n.title.split(':')[0]);
 run(`loadWorkbook({fileName:'Jump.xlsx',sheets:[
  {name:'Summary',mergedRanges:[],cells:[{address:'A1',formula:'=1',value:'1'}]},
  {name:'Detail',mergedRanges:['C12:D13'],cells:[]}]})`);
 a.deepEqual(marked(),[]);
 run("go(state('Detail','D13'),{focusGrid:true})");
 a.deepEqual(marked(),['Detail!C12'],'the merge anchor receives the cue');
 run("go(state('Detail','D14'),{focusGrid:true,record:false})");
 a.deepEqual(marked(),[],'ordinary grid navigation does not trigger or keep the cue');
 elements.back.click();
 a.deepEqual(marked(),['Summary!A1'],'history also identifies the landing cell');
}
console.log('PASS: cell jumps highlight only their destination, including merged cells and history');
// A total that leaves numbers out names them, links to them and suggests the wider range.
run("renderReviewDetail('S',{address:'E7',kind:'sumRangeGap',expectedFormula:'=SUM(E3:E6)',above:'',below:'',cells:['E6']},()=>{})");
const gapText=elements['review-detail'].all().map(e=>e.textContent??'').join('|');
a.ok(gapText.includes('要確認：合計範囲の外に数値')&&gapText.includes('E6')&&gapText.includes('=SUM(E3:E6)'),gapText);
run("renderReviewDetail('S',{address:'E9',kind:'sumIncludesSubtotal',expectedFormula:'',above:'',below:'',cells:['E5','E8']},()=>{})");
const doubleText=elements['review-detail'].all().map(e=>e.textContent??'').join('|');
a.ok(doubleText.includes('要確認：小計を二重に合計')&&doubleText.includes('E5')&&doubleText.includes('E8'),doubleText);
console.log('PASS: a total that leaves numbers out or counts a subtotal twice explains which cells');
{
 // Shift extends the selection to a range; the line under the sheet totals its saved values, as Excel's status bar.
 run('loadWorkbook(workbook)');
 const sheet=ctx.workbook.sheets.find(s=>s.name==='売上明細');
 const column=sheet.cells.filter(c=>/^G\d+$/.test(c.address)&&c.valueType==='Number'&&c.value!=null).map(c=>({r:+c.address.slice(1),v:+c.value})).sort((x,y)=>x.r-y.r);
 const [first,,third]=column;
 run(`go(state('売上明細','G${first.r}'),{record:false})`);
 a.equal(elements['range-summary'].hidden,true,'one cell selected: no totals');
 run(`extendSelection(state('売上明細','G${third.r}'))`);
 const inRange=column.filter(c=>c.r>=first.r&&c.r<=third.r);
 const text=elements['range-summary'].textContent;
 a.equal(elements['range-summary'].hidden,false);
 a.ok(text.includes(`選択 G${first.r}:G${third.r}`),text);
 a.ok(text.includes(`数値の個数 ${inRange.length}`),text);
 a.ok(text.includes('合計 '+new Intl.NumberFormat('ja-JP',{maximumFractionDigits:10}).format(inRange.reduce((s,c)=>s+c.v,0))),text);
 a.ok(elements.grid.all().some(e=>(e.className??'').includes('in-range')),'the range is marked in the grid');
 a.equal(run('clearRangeSelection()'),true);
 a.equal(elements['range-summary'].hidden,true,'Escape drops the range');
 // A moved selection drops the range by itself.
 run(`extendSelection(state('売上明細','G${third.r}'))`);run(`go(state('売上明細','A1'),{record:false})`);
 a.equal(elements['range-summary'].hidden,true);
 // Shown numbers are read as their formats show them, to tell when rounding makes a column look off.
 a.deepEqual(['1,234','¥1,234','(1,234)','△1,234','12.5%','１２３','2024/1/5','abc'].map(s=>run(`shownNumber(${JSON.stringify(s)})`)),[1234,1234,-1234,-1234,0.125,123,null,null]);
 const totals=run(`rangeTotals({cells:[{address:'A1',valueType:'Number',valueState:'input',value:'0.333',formattedValue:'0.3'},{address:'A2',valueType:'Number',valueState:'input',value:'0.333',formattedValue:'0.3'},{address:'A3',valueType:'Number',valueState:'missingCache',value:null,formula:'=X1'},{address:'A4',valueType:'Text',valueState:'input',value:'x'}]},{r1:1,c1:1,r2:4,c2:1})`);
 a.deepEqual({...totals,sum:Math.round(totals.sum*1000)/1000,shownSum:Math.round(totals.shownSum*10)/10},{count:4,numbers:2,sum:0.666,shownSum:0.6,missing:1,errors:0});
}
console.log('PASS: Shift selects a range whose saved and shown totals appear under the sheet');
{
 // The reference tree can follow dependents instead: each level is the formulas that refer to the one above.
 run('loadWorkbook(workbook)');
 const start=[...ctx.workbook.sheets.flatMap(s=>s.cells.map(c=>({sheet:s.name,addr:c.address,c})))].find(x=>!x.c.formula&&run(`dependentReferences(${JSON.stringify(x.sheet)},'${x.addr}')`).some(d=>run(`dependentReferences(${JSON.stringify(d.sheet)},'${run('a1')(d.r1,d.c1)}')`).length));
 a.ok(start,'an input with dependents two levels deep');
 run(`go(state(${JSON.stringify(start.sheet)},'${start.addr}'),{record:false})`);
 elements.impact.click();
 a.equal(elements.impact.attrs['aria-pressed'],'true');
 const links=()=>elements['trace-tree'].all().filter(n=>n.className==='trace-link').map(n=>n.title);
 const first=[...run(`dependentReferences(${JSON.stringify(start.sheet)},'${start.addr}')`).map(d=>run('cellName')(d.sheet,run('a1')(d.r1,d.c1)))];
 a.deepEqual(links(),first,'the root opens on its direct dependents');
 const next=run(`dependentReferences(${JSON.stringify(start.sheet)},'${start.addr}')`).find(d=>run(`dependentReferences(${JSON.stringify(d.sheet)},'${run('a1')(d.r1,d.c1)}')`).length);
 const nextName=run('cellName')(next.sheet,run('a1')(next.r1,next.c1));
 elements['trace-tree'].all().find(n=>n.className==='trace-toggle'&&n.attrs['aria-label']==='参照を展開：'+run('cellId')(next.sheet,run('a1')(next.r1,next.c1)))?.click();
 a.ok(links().length>first.length,'a dependent opens on its own dependents: '+nextName);
 elements.sources.click();
 a.equal(elements.sources.attrs['aria-pressed'],'true');
}
console.log('PASS: the dependents tab follows dependents level by level');
{
 // A result lists the inputs at the ends of its sources, each once, without the formulas on the way.
 run('loadWorkbook(workbook)');
 const inputs=run("traceInputs(state('売上明細','E8'))");
 const names=[...inputs.cells].map(k=>run('cellName')(k.sheet,k.addr));
 a.ok(names.includes('売上明細!C4'),names.join());
 a.ok([...inputs.cells].every(k=>!run(`cell(${JSON.stringify(k.sheet)},'${k.addr}')`)?.formula),'only cells without formulas');
 a.equal(new Set(names).size,names.length,'each input once');
 run("go(state('売上明細','E8'),{record:false})");
 a.equal(elements['trace-inputs'].hidden,false);
 elements['trace-inputs'].open=true;elements['trace-inputs'].toggle();
 a.ok(elements['trace-inputs-count'].textContent.includes(String(names.length)),elements['trace-inputs-count'].textContent);
 a.ok(elements['trace-inputs-body'].all().some(n=>n.textContent==='売上明細!C4'));
 elements['trace-inputs'].open=false;elements['trace-inputs'].toggle();
 run("go(state('売上明細','C4'),{record:false})");
 a.equal(elements['trace-inputs'].hidden,true,'an input has no inputs to list');
 run("setReferenceMode('src')");
}
console.log('PASS: a result lists the input cells it finally comes from');
{
 // A lookup's row is estimated from the saved values and shown as a source with a note.
 const ref=(sheet,addr)=>{const [s,e]=addr.split(':');const p=run('pt')(s),q=run('pt')(e??s);return {sheet,addr,r1:p.r,r2:q.r,c1:p.c,c2:q.c}};
 const arg=x=>typeof x==='string'&&x.includes('!')?{reference:ref(...x.split('!'))}:x&&typeof x==='object'?x:{literal:String(x)};
 const call=(fn,args,whole=true)=>({function:fn,arguments:args.map(arg),whole});
 const formula=(address,value,lookups,refs)=>({address,formula:'=…',value:String(value),valueType:typeof value==='number'?'Number':'Text',analysis:{refs,warnings:[],lookups}});
 const text=(address,value)=>({address,value,valueType:'Text'}),num=(address,value)=>({address,value:String(value),valueType:'Number'});
 run(`loadWorkbook(${JSON.stringify({sheets:[
  {name:'商品',mergedRanges:[],cells:[text('A1','品名'),text('B1','区分'),text('C1','単価'),text('A2','ペン'),text('A3','ノート'),text('A4','消しゴム'),text('A5','ノート'),num('C2',100),num('C3',200),num('C4',60),num('C5',250),num('E2',0),num('E3',1000),num('E4',5000),num('F2',0.01),num('F3',0.02),num('F4',0.03)]},
  {name:'集計',mergedRanges:[],cells:[text('B2','ノート'),num('B3',3200),
   formula('C2',200,[call('VLOOKUP',['集計!B2','商品!A2:C5',3,'FALSE'])],[ref('集計','B2'),ref('商品','A2:C5')]),
   formula('C3',0.02,[call('VLOOKUP',['集計!B3','商品!E2:F4',2,'TRUE'])],[ref('集計','B3'),ref('商品','E2:F4')]),
   formula('C4',250,[call('XLOOKUP',['"ノート','商品!A2:A5','商品!C2:C5','"なし',0,-1])],[ref('商品','A2:A5'),ref('商品','C2:C5')]),
   formula('C5',3,[call('MATCH',['"消*','商品!A2:A5',0])],[ref('商品','A2:A5')]),
   formula('C6',999,[call('VLOOKUP',['"ノート','商品!A2:C5',{call:call('MATCH',['"単価','商品!A1:C1',0],false)},'FALSE'])],[ref('商品','A2:C5'),ref('商品','A1:C1')]),
   formula('C7','x',[call('VLOOKUP',['"鉛筆','商品!A2:C5',3,'FALSE'])],[ref('商品','A2:C5')])]}]})})`);
 const traced=addr=>run(`tracedFormula('集計','${addr}')`);
 const estimated=addr=>[...traced(addr).refs].filter(r=>r.alias?.endsWith('（保存値から）')).map(r=>r.sheet+'!'+r.addr);
 a.deepEqual(estimated('C2'),['商品!C3'],'exact VLOOKUP takes the first ノート');
 a.ok(traced('C2').warnings.some(w=>w.includes('商品!A3')&&w.includes('保存値から推定')),traced('C2').warnings.join());
 a.deepEqual(estimated('C3'),['商品!F3'],'approximate VLOOKUP takes the last row not above the key');
 a.deepEqual(estimated('C4'),['商品!C5'],'XLOOKUP searching from the end takes the last ノート');
 a.deepEqual(estimated('C5'),['商品!A4'],'MATCH with a wildcard');
 a.deepEqual(estimated('C6'),['商品!C3'],'a nested MATCH gives the column');
 a.ok(traced('C6').warnings.some(w=>w.includes('合わない')),'a result that differs from the saved value is pointed out');
 a.ok(!traced('C2').warnings.some(w=>w.includes('合わない')));
 a.deepEqual(estimated('C7'),[]);
 a.ok(traced('C7').warnings.some(w=>w.includes('見つかりません')));
 run("go(state('集計','C2'),{record:false})");
 a.ok(elements['trace-tree'].all().some(n=>n.textContent==='VLOOKUP（保存値から） → 商品!C3'),'the estimated cell is listed among the sources');
 a.ok(elements['trace-tree'].all().some(n=>n.className==='trace-message'&&n.textContent.includes('保存値から推定')),'the estimate is said in the tree');
 run('loadWorkbook(workbook)');
}
console.log('PASS: lookups show the row they used, estimated from saved values');
{
 // A range in the reference tree shows how many cells it holds and the total of their saved numbers.
 run('loadWorkbook(workbook)');
 run("go(state('売上明細','E8'),{record:false})");
 const rangeRow=elements['trace-tree'].all().find(n=>n.className==='trace-value'&&n.textContent.startsWith('範囲 '));
 a.ok(rangeRow,'a range row in the tree');
 a.match(rangeRow.textContent,/^範囲 \d+件 · 合計 [\d,.]+/);
 run("setReferenceMode('src')");
}
console.log('PASS: tree ranges show their count and total');
{
 // INDEX and OFFSET point at a cell worked out from the saved values; their "decided at calculation" note gives way.
 const ref=(sheet,addr)=>{const [s,e]=addr.split(':');const p=run('pt')(s),q=run('pt')(e??s);return {sheet,addr,r1:p.r,r2:q.r,c1:p.c,c2:q.c}};
 const arg=x=>typeof x==='string'&&x.includes('!')?{reference:ref(...x.split('!'))}:x&&typeof x==='object'?x:{literal:String(x)};
 const call=(fn,args,whole=true)=>({function:fn,arguments:args.map(arg),whole});
 const formula=(address,value,lookups,refs,warnings=[])=>({address,formula:'=…',value:String(value),valueType:'Number',analysis:{refs,warnings,unresolvedReferences:warnings.length?warnings:undefined,lookups}});
 const text=(address,value)=>({address,value,valueType:'Text'}),num=(address,value)=>({address,value:String(value),valueType:'Number'});
 const dyn=fn=>fn+': 動的に決まる参照は未確定';
 run(`loadWorkbook(${JSON.stringify({sheets:[
  {name:'表',mergedRanges:[],cells:[text('A2','ペン'),text('A3','ノート'),text('A4','消しゴム'),num('B2',100),num('B3',200),num('B4',60),num('C2',1),num('C3',2),num('C4',3)]},
  {name:'計',mergedRanges:[],cells:[text('B1','ノート'),
   formula('C1',200,[call('INDEX',['表!B2:B4',{call:call('MATCH',['計!B1','表!A2:A4',0],false)}])],[ref('表','B2:B4'),ref('計','B1'),ref('表','A2:A4')],[dyn('INDEX')]),
   formula('C2',3,[call('INDEX',['表!A2:C4',3,3])],[ref('表','A2:C4')],[dyn('INDEX')]),
   formula('C3',360,[call('OFFSET',['表!B1',1,0,3],false)],[ref('表','B1')],[dyn('OFFSET')]),
   formula('C4',0,[call('INDEX',['表!A2:C4',9,1])],[ref('表','A2:C4')],[dyn('INDEX')])]}]})})`);
 const traced=addr=>run(`tracedFormula('計','${addr}')`);
 const estimated=addr=>[...traced(addr).refs].filter(r=>r.alias?.endsWith('（保存値から）')).map(r=>r.sheet+'!'+r.addr);
 a.deepEqual(estimated('C1'),['表!B3'],'INDEX with MATCH');
 a.ok(!traced('C1').warnings.includes(dyn('INDEX')),'the estimate replaces the undecided note');
 a.deepEqual(estimated('C2'),['表!C4']);
 a.deepEqual(estimated('C3'),['表!B2:B4'],'OFFSET with a height');
 a.ok(traced('C3').warnings.some(w=>w.includes('1行・0列ずらした')));
 a.deepEqual(estimated('C4'),[]);
 a.ok(traced('C4').warnings.includes(dyn('INDEX')),'an index outside the range keeps the undecided note');
 a.ok(traced('C4').warnings.some(w=>w.includes('の外です')));
 run('loadWorkbook(workbook)');
}
console.log('PASS: INDEX and OFFSET show where they pointed, estimated from saved values');
{
 // A pinned cell shows how it connects to the selected cell, in either direction.
 run('loadWorkbook(workbook)');
 const path=run("referencePath(state('売上明細','E8'),state('売上明細','C4'))");
 a.ok(Array.isArray(path)&&path.length>=2,'E8 comes from C4');
 a.equal(run('cellName')(path[0].sheet,path[0].addr),'売上明細!C4');
 a.equal(run('cellName')(path.at(-1).sheet,path.at(-1).addr),'売上明細!E8');
 for(let i=1;i<path.length;i++) a.ok(run(`book.index.get(cellId(${JSON.stringify(path[i].sheet)},'${path[i].addr}'))`).refs.some(r=>r.sheet===path[i-1].sheet&&run('includes')(r,run('pt')(path[i-1].addr))),'each cell refers to the one before');
 a.equal(run("referencePath(state('売上明細','C4'),state('売上明細','E8'))"),null,'an input comes from nothing');
 run("togglePinnedCell(state('売上明細','C4'))");
 run("go(state('売上明細','E8'),{record:false})");
 const text=elements['pinned-list'].all().filter(n=>n.className==='pin-path').map(n=>n.all().map(x=>x.textContent??'').join(''));
 a.ok(text.some(t=>t.includes('選択中のセルの参照元')),JSON.stringify(text));
 run("go(state('売上明細','C4'),{record:false})");
 a.equal(elements['pinned-list'].all().filter(n=>n.className==='pin-path').length,0,'the pinned cell itself shows no path');
 run('clearPinnedCells()');
}
console.log('PASS: pinned cells show the reference path to the selected cell');
{
 // The open part of the reference tree copies as indented text with saved values.
 run('loadWorkbook(workbook)');
 run("go(state('売上明細','E8'),{record:false})");
 const before=run("referenceTreeText($('trace-tree'))").split('\n');
 a.match(before[0],/^売上明細!E8\t/,'the root first, with its value');
 a.ok(before.slice(1).every(l=>l.startsWith('  ')),'its sources indented below');
 const toggle=elements['trace-tree'].all().find(n=>n.className==='trace-toggle'&&n.attrs['aria-expanded']==='false');
 toggle.click();
 const after=run("referenceTreeText($('trace-tree'))").split('\n');
 a.ok(after.length>before.length&&after.some(l=>l.startsWith('    ')),'an opened branch adds deeper lines');
 toggle.click();
 a.equal(run("referenceTreeText($('trace-tree'))").split('\n').length,before.length,'a closed branch is left out');
 run("setReferenceMode('src')");
}
console.log('PASS: the reference tree copies as indented text');
{
 // Another workbook's cells are listed by file, sheet and address with the value kept for them.
 const reason='外部ブックの値は、このブックに保存されたものです（外部のファイルは開いていません）';
 const one={book:'売上.xlsx',sheet:'Data',address:'B3',number:1,r1:3,r2:3,c1:2,c2:2,value:'42',valueType:'Number'};
 const range={book:'売上.xlsx',sheet:'Data',address:'C1:C9',number:1,r1:1,r2:9,c1:3,c2:3};
 const kept=(address,value)=>({address,value,valueType:'Number',valueState:'cached'});
 const formula='=[1]Data!$B$3+A1+SUM([1]Data!C1:C9)';
 const external={sheets:[{name:'S',mergedRanges:[],cells:[
  {address:'A1',value:'1',valueType:'Number',valueState:'input'},
  {address:'B1',formula,value:'43',valueType:'Number',valueState:'cached',analysis:{refs:[{sheet:'S',addr:'A1',r1:1,r2:1,c1:1,c2:1}],warnings:[reason],unresolvedReferences:[reason],externals:[one,range],operands:[
   {start:1,length:12,external:one},{start:14,length:2,sheet:'S',address:'A1'},{start:21,length:13,linkOnly:true,external:range}]}}]}],
  externalBooks:[{number:1,name:'売上.xlsx',folder:'C:\\共有',sheets:[{name:'Data',cellsOmitted:false,cells:[kept('C1','10'),kept('C2','20'),kept('D1','99')]}]}]};
 run(`loadWorkbook(${JSON.stringify(external)})`);
 run("go(state('S','B1'),{record:false})");
 const rows=levelOne().map(r=>[r.label,r.value]);
 a.deepEqual(rows.slice(1),[['[売上.xlsx]Data!B3（外部ブック）','42'],['[売上.xlsx]Data!C1:C9（外部ブック）','範囲 2件 · 合計 30']],JSON.stringify(rows));
 const shown=id=>elements[id].children.map(p=>p.textContent).join('');
 a.equal(shown('formula'),'=[売上.xlsx]Data!$B$3+A1+SUM([売上.xlsx]Data!C1:C9)','the formula names the file');
 a.equal(shown('formula-preview'),'=42+1+SUM([売上.xlsx]Data!C1:C9)','the kept value stands in');
 a.equal(run(`cellCopyText('formula','S','B1',cell('S','B1'))`),formula,'the copied formula stays as written');
 const named=elements.formula.children.find(p=>p.className==='formula-external');
 a.ok(named.title.includes('フォルダー: C:\\共有')&&named.title.includes('保存値: 42'),named.title);
 elements['trace-tree'].all().filter(n=>n.className==='trace-toggle').at(-1).click();
 a.ok(treeText().includes('    C1\t10\n    C2\t20'),treeText());a.ok(!treeText().includes('99'),'only the range\'s cells');
 const inputs=run("traceInputs(state('S','B1'))");a.equal(inputs.external,1);a.equal(inputs.unknown,0);
 const text=(original,x)=>run('externalReferenceText')(original,{...one,...x});
 a.equal(text('[1]Data!B3',{book:'売上 2026.xlsx'}),"'[売上 2026.xlsx]Data'!B3");
 a.equal(text("'[1]O''Brien'!B3",{sheet:"O'Brien"}),"'[売上.xlsx]O''Brien'!B3");
 a.equal(text('[2]X!A1',{book:'[2]'}),'[2]X!A1','an unnamed link stays as written');
 a.equal(run(`writtenFormula(${JSON.stringify(formula)},book.index.get(cellId('S','B1')).operands,17,18)`),'SUM([売上.xlsx]Data!C1:C9)','part of a formula, as an IF row shows it');
 a.equal(run(`formulaRows(book.sheets.get(norm('S')))[0].searchText.includes('売上.xlsx')`),true,'the formula list finds the file name');
 const tree=run("referenceTreeText($('trace-tree'))");
 a.ok(tree.includes('[売上.xlsx]Data!B3（外部ブック）\t42'),tree);
 // A report carries neither the folder nor the range's values, and says the values are left out.
 run(`loadWorkbook(${JSON.stringify({...external,externalBooks:undefined})},0,{includeReview:false})`);
 run("go(state('S','B1'),{record:false})");
 a.equal(levelOne().at(-1).value,'範囲（保存値は出力していません）');
 run("setReferenceMode('src')");
 run('loadWorkbook(workbook)');
}
console.log('PASS: other workbooks\' cells show with their kept values');
{
 // The formula list names the files the workbook uses, with the whole workbook's counts, and shows one file's formulas.
 const list=id=>elements['formula-list-'+id];
 const options=()=>list('external').children.map(o=>o.textContent);
 const shown=()=>run("formulaList.rows.map(r=>r.sheet+'!'+r.addr).join(',')");
 const choose=(id,value)=>{list(id).value=value;list(id).change();};
 elements['workbook-view-formulas'].click();
 a.equal(list('external-label').hidden,true,'no other workbooks: nothing to choose');
 const kept='外部ブックの値は、このブックに保存されたものです（外部のファイルは開いていません）';
 const f=(address,externalBooks,reasons=[kept])=>({address,formula:'=X'+address,value:'1',valueType:'Number',valueState:'cached',analysis:{refs:[],warnings:reasons,unresolvedReferences:reasons,externalBooks}});
 const data={sheets:[{name:'S',mergedRanges:[],cells:[f('A1',[1]),f('A2',undefined,[]),f('A3',[1,2])]},
  {name:'T',mergedRanges:[],cells:[f('A1',[3]),f('A2',[1],['外部ブック「売上.xlsx」の名前は未対応'])]}],
  externalBooks:[{number:1,name:'売上.xlsx',folder:'C:\\共有',sheets:[]},{number:2,name:'原価.xlsx',sheets:[]},{number:3,name:'売上.xlsx',folder:'D:\\旧',sheets:[]}]};
 run(`loadWorkbook(${JSON.stringify(data)})`);
 elements['workbook-view-formulas'].click();
 a.equal(list('external-label').hidden,false);
 a.deepEqual([...options()].sort(),['指定なし','すべての外部ブック（4件）','原価.xlsx（1件）','売上.xlsx・C:\\共有（3件）','売上.xlsx・D:\\旧（1件）'].sort());
 a.equal(shown(),'S!A1,S!A2,S!A3','the list still starts on the sheet being viewed');
 choose('external','1');
 a.equal(list('sheet').value,'','choosing a file shows every sheet');a.equal(shown(),'S!A1,S!A3,T!A2');
 a.equal(run('hasFormulaMatchSearch()'),true,'F3 steps through the file\'s formulas');
 choose('sheet','T');a.equal(shown(),'T!A2','the sheet can be narrowed again');a.equal(list('external').value,'1');
 choose('external','any');a.equal(shown(),'S!A1,S!A3,T!A1,T!A2');
 a.deepEqual([...run('formulaList.rows.map(r=>formulaListIssues(r).join())')],['外部ブック','外部ブック','外部ブック','参照未確定']);
 // Without a file the list goes back to the sheet from before, unless another was chosen since.
 choose('sheet',':current');choose('external','1');choose('external','3');a.equal(list('sheet').value,'');
 run("go(state('T','A1'))");
 choose('external','');a.equal(shown(),'T!A1,T!A2','following the sheet again, the one now viewed');
 choose('external','1');choose('sheet','S');choose('external','');a.equal(list('sheet').value,'S','a sheet chosen since stays');
 choose('external','any');
 run("go(state('S','A2'));showCellInFormulaList(state('S','A2'))");
 a.equal(list('external').value,'','a formula the filter would hide clears it');a.ok(shown().includes('S!A2'));
 // A report without folders tells files of one name apart by number.
 run(`loadWorkbook(${JSON.stringify({...data,externalBooks:data.externalBooks.map(({folder,...b})=>b)})},0,{includeReview:false})`);
 elements['workbook-view-formulas'].click();
 a.ok(options().includes('売上.xlsx・[3]（1件）'),options().join());
 run('loadWorkbook(workbook)');
}
console.log('PASS: the formula list finds the formulas that use another workbook');
{
 // Another workbook's cells stand where they are written in an IF; the unused branch is dimmed and closed.
 const f='=IF([1]D!A1="済",[1]D!B1,IF(C1>0,[1]D!B2,[1]D!B3))+[1]D!B4+[1]D!B1';
 const x=(address,value)=>({book:'売上.xlsx',sheet:'D',address,number:1,r1:+address.slice(1),r2:+address.slice(1),c1:address[0]==='A'?1:2,c2:address[0]==='A'?1:2,value,valueType:address[0]==='A'?'Text':'Number'});
 const all=[x('A1','済'),x('B1','10'),x('B2','20'),x('B3','30'),x('B4','40')];
 const operands=[...f.matchAll(/\[1\]D!([AB]\d)/g)].map(m=>({start:m.index,length:m[0].length,external:all.find(e=>e.address===m[1])}));
 const part=text=>{const start=f.indexOf(text),length=text.length;return {start,length,refs:text.includes('C1')?[{sheet:'S',addr:'C1',r1:1,r2:1,c1:3,c2:3}]:[],operands:operands.filter(o=>o.start>=start&&o.start<start+length)};};
 const inner='IF(C1>0,[1]D!B2,[1]D!B3)',outer=f.slice(1,f.indexOf(inner)+inner.length+1);
 const ifs=[{start:1,length:outer.length,condition:part('[1]D!A1="済"'),whenTrue:part('[1]D!B1'),whenFalse:{...part(inner),ownRefs:[]},
   test:{op:'=',values:[{literal:'1'},{literal:'1'}]}},
  {start:f.indexOf(inner),length:inner.length,condition:part('C1>0'),whenTrue:part('[1]D!B2'),whenFalse:part('[1]D!B3')}];
 const c1={sheet:'S',addr:'C1',r1:1,r2:1,c1:3,c2:3};
 run(`loadWorkbook(${JSON.stringify({sheets:[{name:'S',mergedRanges:[],cells:[{address:'C1',value:'5',valueType:'Number',valueState:'input'},
  {address:'A1',formula:f,value:'60',valueType:'Number',valueState:'cached',analysis:{refs:[c1],refsOutsideIfs:[],warnings:[],operands,ifs,externals:[...all,x('B9','90')]}}]}]})})`);
 run("go(state('S','A1'),{record:false})");
 const lines=()=>treeText().split('\n').slice(1).map(l=>l.replace('[売上.xlsx]D!','@').replace('（外部ブック）','').replace(/\t.*/,m=>m.includes('使われない')?' 薄':''));
 const top=lines().filter(l=>/^  \S/.test(l)).map(l=>l.trim());
 a.equal(top[0].startsWith('IF（'),true);
 a.deepEqual(top.slice(1),['@B4','@B1','@B9'],'outside the IF: those written there, and one with no place');
 a.deepEqual(lines().filter(l=>/^ {4,}/.test(l)).map(l=>l.slice(4)),['条件','  @A1','真の場合','  @B1','偽の場合 薄'],treeText());
 elements['trace-tree'].all().filter(n=>n.className==='trace-toggle'&&n.attrs['aria-label']==='参照を展開：偽の場合')[0].click();
 const opened=lines().map(l=>l.trim());
 a.ok(opened.includes('@B2')&&opened.includes('@B3'),treeText());
 a.equal(opened.filter(l=>l==='@B2').length,1,'a nested IF\'s cells are not repeated in the branch around it');
 run('loadWorkbook(workbook)');
}
{
 // A name for another workbook's cell keeps its name, shows the kept value and says which cell it is.
 const named={book:'売上.xlsx',sheet:'Data',address:'B3',number:1,r1:3,r2:3,c1:2,c2:2,value:'120',valueType:'Number',alias:'単価'};
 const operands=[{start:1,length:2,external:named}];
 a.equal(run(`writtenFormula('=単価*2',${JSON.stringify(operands)})`),'=単価*2');
 a.equal(run(`formulaValueParts('=単価*2',${JSON.stringify(operands)},()=>undefined).map(p=>p.text).join('')`),'=120*2');
 run(`loadWorkbook(${JSON.stringify({sheets:[{name:'S',mergedRanges:[],cells:[{address:'A1',formula:'=単価*2',value:'240',valueType:'Number',valueState:'cached',analysis:{refs:[],warnings:[],operands,externals:[named]}}]}]})})`);
 run("go(state('S','A1'),{record:false})");
 a.ok(treeText().includes('単価 → [売上.xlsx]Data!B3（外部ブック）\t120'),treeText());
 run('loadWorkbook(workbook)');
}
console.log('PASS: another workbook\'s cells show in the part of the IF that uses them, also through a name');
{
 // A loop names the other cells in it, on any sheet, and links to them.
 const picked=[];ctx.picked=picked;
 run("renderReviewDetail('集計',{address:'B2',kind:'circularReference',expectedFormula:'',above:'',below:'',cells:['明細!C3','O!Brien!A1']},c=>picked.push(c))");
 const loopText=elements['review-detail'].all().map(e=>e.textContent??'').join('|');
 a.ok(loopText.includes('要確認：循環参照')&&loopText.includes('明細!C3'),loopText);
 elements['review-detail'].all().find(e=>e.tagName==='button'&&e.textContent==='O!Brien!A1').click();
 a.deepEqual({...picked[0]},{sheet:'O!Brien',addr:'A1'},'a sheet name with ! keeps it');
 run("renderReviewDetail('集計',{address:'A1',kind:'circularReference',expectedFormula:'',above:'',below:'',cells:[]},()=>{})");
 a.ok(elements['review-detail'].all().some(e=>e.textContent==='この数式が自分自身を参照しています。'));
 run("renderReviewDetail('集計',undefined,()=>{})");
}
console.log('PASS: a circular reference lists the other cells of its loop');
{
 // "すべて展開" opens every level of cells and ranges; "すべて折りたたむ" goes back to the first level.
 run('loadWorkbook(workbook)');
 run("go(state('集計','B3'),{record:false})");
 const lines=()=>treeText().split('\n');
 const closed=lines().length;
 elements['trace-expand'].click();
 a.ok(lines().length>closed,'more levels open');
 a.equal(run('nav.traceView.openDepth'),Infinity);
 a.ok(!treeText().includes('止めました'),'a small tree opens fully');
 elements['trace-collapse'].click();
 a.equal(lines().length,closed,'back to the direct references');
 elements.impact.click();elements['trace-expand'].click();
 a.equal(run('nav.mode'),'impact','the dependents tree opens the same way');
 elements['trace-collapse'].click();elements.sources.click();
}
console.log('PASS: the tree opens every level or closes to the first with one button');
{
 // Cells reached by many paths: each A_n refers to both B_n and C_n, which both refer to A_(n+1). Opening every
 // level would double the rows at each step, so it stops near the row limit and says so.
 const ref=a=>({sheet:'D',addr:a,r1:+a.slice(1),r2:+a.slice(1),c1:a.charCodeAt(0)-64,c2:a.charCodeAt(0)-64});
 const cells=[];
 for(let n=1;n<=20;n++){
  cells.push({address:'A'+n,formula:'=B'+n+'+C'+n,value:'1',valueType:'Number',analysis:{refs:[ref('B'+n),ref('C'+n)],warnings:[]}});
  for(const c of ['B','C']) cells.push({address:c+n,formula:'=A'+(n+1),value:'1',valueType:'Number',analysis:{refs:[ref('A'+(n+1))],warnings:[]}});
 }
 cells.push({address:'A21',value:'1',valueType:'Number'});
 run(`loadWorkbook(${JSON.stringify({fileName:'Diamond.xlsx',sheets:[{name:'D',mergedRanges:[],cells}]})})`);
 run("go(state('D','A1'),{record:false})");
 elements['trace-expand'].click();
 const shown=elements['trace-tree'].all().filter(n=>n.className==='trace-row').length;
 a.ok(shown>=2000&&shown<2100,'stops near 2,000 rows: '+shown);
 a.match(treeText(),/2,000行を超えたため、そこで止めました/);
 a.ok(elements['trace-tree'].all().some(n=>n.className==='trace-toggle'&&n.attrs['aria-expanded']==='false'),'the rest can still be opened');
 elements['trace-collapse'].click();
 run('loadWorkbook(workbook)');
}
console.log('PASS: opening every level stops at the row limit when cells share many paths');
{
 // An IF's condition tested against the saved values: comparisons in Excel's order, AND/OR/NOT, ISBLANK and so on.
 const n=(address,value)=>({address,value:String(value),valueType:'Number',valueState:'input'});
 run(`loadWorkbook(${JSON.stringify({fileName:'Conditions.xlsx',sheets:[{name:'C',mergedRanges:[],cells:[
  n('A1',120000),{address:'A2',value:'済',valueType:'Text',valueState:'input'},{address:'A3',value:'True',valueType:'Boolean',valueState:'input'},
  {address:'A4',formula:'=1/0',value:'#DIV/0!',valueType:'Error',valueState:'cached'},{address:'A5',formula:'=B1',valueState:'missing'},
  n('A6',0)]}]})})`);
 const ref=addr=>({reference:{sheet:'C',addr,r1:+addr.slice(1),r2:+addr.slice(1),c1:addr.charCodeAt(0)-64,c2:addr.charCodeAt(0)-64}});
 const lit=text=>({literal:text});
 const test=t=>run('conditionResult')(t);
 const cmp=(op,a,b)=>({op,values:[a,b]});
 a.equal(test(cmp('>',ref('A1'),lit('100000'))),true);
 a.equal(test(cmp('<=',ref('A1'),lit('100000'))),false);
 a.equal(test(cmp('=',ref('A2'),lit('"済'))),true);
 a.equal(test(cmp('=',ref('A2'),lit('"ZUMI'))),false);
 a.equal(test(cmp('=',lit('"abc'),lit('"ABC'))),true,'text ignores case');
 a.equal(test(cmp('<',ref('A1'),ref('A2'))),true,'a number sorts before text');
 a.equal(test(cmp('>',ref('A3'),ref('A2'))),true,'TRUE sorts after text');
 a.equal(test(cmp('=',ref('B9'),lit('0'))),true,'an empty cell is 0 next to a number');
 a.equal(test(cmp('=',ref('B9'),lit('"'))),true,'and "" next to text');
 a.equal(test(cmp('<>',ref('B9'),lit('"'))),false);
 a.equal(test(cmp('>',ref('A4'),lit('0'))),null,'an error value is not guessed');
 a.equal(test(cmp('>',ref('A5'),lit('0'))),null,'nor a formula without a saved result');
 a.equal(test({op:'VALUE',values:[ref('A6')]}),false,'0 is FALSE');
 a.equal(test({op:'VALUE',values:[ref('A1')]}),true);
 a.equal(test({op:'VALUE',values:[ref('B9')]}),false,'an empty cell is FALSE');
 a.equal(test({op:'VALUE',values:[ref('A2')]}),null,'text is not TRUE/FALSE');
 a.equal(test({op:'ISBLANK',values:[ref('B9')]}),true);
 a.equal(test({op:'ISBLANK',values:[ref('A5')]}),false,'a formula is never blank, even without a saved result');
 a.equal(test({op:'ISNUMBER',values:[ref('A1')]}),true);
 a.equal(test({op:'ISTEXT',values:[ref('A1')]}),false);
 a.equal(test({op:'ISTEXT',values:[ref('A2')]}),true);
 const unknown=cmp('>',ref('A5'),lit('0'));
 a.equal(test({op:'AND',tests:[cmp('>',ref('A1'),lit('0')),cmp('=',ref('A2'),lit('"済'))]}),true);
 a.equal(test({op:'AND',tests:[unknown,cmp('<',ref('A1'),lit('0'))]}),false,'one FALSE decides AND');
 a.equal(test({op:'AND',tests:[unknown,cmp('>',ref('A1'),lit('0'))]}),null);
 a.equal(test({op:'OR',tests:[unknown,cmp('>',ref('A1'),lit('0'))]}),true,'one TRUE decides OR');
 a.equal(test({op:'OR',tests:[unknown,cmp('<',ref('A1'),lit('0'))]}),null);
 a.equal(test({op:'NOT',tests:[{op:'ISBLANK',values:[ref('B9')]}]}),false);
 a.equal(test({op:'NOT',tests:[unknown]}),null);
 run('loadWorkbook(workbook)');
}
console.log('PASS: an IF condition is tested against saved values: comparisons, blanks, AND/OR/NOT and type tests');
{
 // When the condition cannot be tested, the saved result tells the branch: a branch whose value differs was not taken.
 const r=addr=>({sheet:'R',addr,r1:+addr.slice(1),r2:+addr.slice(1),c1:addr.charCodeAt(0)-64,c2:addr.charCodeAt(0)-64});
 const part=(...addrs)=>({start:0,length:0,refs:addrs.map(r),operands:[]});
 const num=(address,value)=>({address,value:String(value),valueType:'Number',valueState:'input'});
 const iff=(extra)=>({start:0,length:0,condition:part('A1','A2'),whenTrue:part(),whenFalse:part(),...extra});
 const nested='=IF(A1+A2>0,1,IF(A6+0>0,A3,"x"))';
 // Where a piece of the formula is: from its first match to the formula's end for an IF, else as long as the piece.
 const at=(f,piece,skip=0,length)=>{const start=f.indexOf(piece)+skip;const whole=piece.startsWith('IF(');return {start,length:length??(whole?(piece==='IF(A1'?f.length-start:f.indexOf(')',start)+1-start):piece.replace(/,$/,'').length)};};
 const formula=(address,value,valueType,ifs,refs)=>({address,formula:'=IF(...)',value,valueType,valueState:'cached',analysis:{refs:refs.map(r),warnings:[],ifs}});
 run(`loadWorkbook(${JSON.stringify({fileName:'Result.xlsx',sheets:[{name:'R',mergedRanges:[],cells:[
  num('A1',1),num('A2',2),num('A3',5),num('A6',0),
  // =IF(A1+A2>0,A3,0) saved 5
  formula('B1','5','Number',[iff({whole:true,whenTrue:part('A3'),trueValue:{reference:r('A3')},falseValue:{literal:'0'}})],['A1','A2','A3']),
  // =IF(A1+A2>0,A3,5) saved 5: both branches give 5
  formula('B2','5','Number',[iff({whole:true,whenTrue:part('A3'),trueValue:{reference:r('A3')},falseValue:{literal:'5'}})],['A1','A2','A3']),
  // =IF(A1+A2>0,1,IF(A6+0>0,A3,"x")) saved "x"
  {...formula('B3','x','Text',[
   iff({whole:true,...at(nested,'IF(A1'),condition:{...part('A1','A2'),...at(nested,'A1+A2>0')},whenTrue:{...part(),...at(nested,',1,',1,1)},
    whenFalse:{...part('A6','A3'),...at(nested,'IF(A6'),ownRefs:[]},trueValue:{literal:'1'}}),
   iff({parent:0,inTrueBranch:false,...at(nested,'IF(A6'),condition:{...part('A6'),...at(nested,'A6+0>0')},whenTrue:{...part('A3'),...at(nested,'A3,')},
    trueValue:{reference:r('A3')},falseValue:{literal:'"x'}})],['A1','A2','A6','A3']),formula:nested},
  // =IF(A1+A2>0,A3,0)+1 saved 6: the IF's result is not the cell's
  formula('B4','6','Number',[iff({whenTrue:part('A3'),trueValue:{reference:r('A3')},falseValue:{literal:'0'}})],['A1','A2','A3']),
  {address:'B5',formula:'=IF(...)',valueState:'missing',analysis:{refs:[],warnings:[],ifs:[iff({whole:true,trueValue:{literal:'1'},falseValue:{literal:'0'}})]}}
 ]}]})})`);
 const estimates=address=>[...run(`ifBranchEstimates(cell('R','${address}'))`)].map(e=>e.taken===null?null:(e.taken?'真':'偽')+(e.byResult?'(結果)':''));
 a.deepEqual(estimates('B1'),['真(結果)'],'0 differs from the saved 5, so the true branch was taken');
 a.deepEqual(estimates('B2'),[null],'both branches give 5');
 a.deepEqual(estimates('B3'),['偽(結果)','偽(結果)'],'1 differs from "x"; then inside, 5 differs from "x"');
 a.deepEqual(estimates('B4'),[null],'an IF inside a calculation is not the cell\'s value');
 a.deepEqual(estimates('B5'),[null],'no saved result');
 run("go(state('R','B1'),{record:false})");elements.sources.click();
 a.ok(treeText().includes('真の場合（推定・結果の値から）'));
 run("go(state('R','B3'),{record:false})");elements.sources.click();
 const tree=treeText();
 a.equal(tree.split('［使われない（推定）］').length-1,2,'the outer and the inner true branch: '+tree);
 a.ok(!tree.includes('R!A3'),'A3 is only in the inner true branch, which stays closed');
 a.ok(tree.includes('R!A6'),'the inner condition was still read');
 run('loadWorkbook(workbook)');
}
console.log('PASS: the saved result tells an IF\'s branch when its condition cannot be tested, through nested IFs');
{
 // A formula's IFs show in the sources tree as rows: the condition with saved values and the branch taken, then the
 // condition, true and false parts with what each refers to. Nested IFs sit in the part they are written in.
 run('loadWorkbook(workbook)');
 run("go(state('集計','B24'),{record:false})");elements.sources.click();
 const lines=()=>treeText().split('\n');
 a.deepEqual(lines(),[
  '集計!B24\t3600',
  '  IF（設定!B5）\t真の場合（推定）',
  '    条件\tTRUE','      設定!B5\tTRUE',
  "    真の場合\tIF(設定!B8,'売上明細'!E4,'売上明細'!E5)",
  '      IF（設定!B8）\t偽の場合（推定）',
  '        条件\tFALSE','          設定!B8\tFALSE',
  "        真の場合\t'売上明細'!E4 ［使われない（推定）］",
  "        偽の場合\t'売上明細'!E5",'          売上明細!E5\t3,600',
  "    偽の場合\t'売上明細'!E6 ［使われない（推定）］"]);
 const rowNamed=text=>elements['trace-tree'].all().find(n=>n.className==='trace-row'&&n.children.some(c=>c.textContent===text&&c.className!=='trace-value'));
 a.equal(rowNamed('IF（設定!B5）').attrs['data-branch'],undefined);
 const unusedRows=elements['trace-tree'].all().filter(n=>n.attrs?.['data-branch']==='unused');
 a.equal(unusedRows.length,2);
 // An unused branch stays closed with every level open, and opens with its ＋.
 elements['trace-expand'].click();
 a.ok(!treeText().includes('売上明細!E6\t'),'E6 is under the closed false branch');
 const falseToggle=elements['trace-tree'].all().find(n=>n.className==='trace-toggle'&&n.attrs['aria-label']==='参照を展開：偽の場合');
 falseToggle.click();
 a.ok(treeText().includes('売上明細!E6\t'),'the unused branch opens on request');
 elements['trace-collapse'].click();
 // A constant branch shows its text and has nothing to open; an IF without a false part says FALSE（省略）.
 run("go(state('集計','B19'),{record:false})");
 a.ok(lines().includes('    真の場合\t"税込"'));
 a.ok(lines().includes('    偽の場合\t"税抜" ［使われない（推定）］'));
 // The dependents tree has no IF rows.
 run("go(state('設定','B5'),{record:false})");elements.impact.click();
 a.ok(!treeText().includes('IF（'));
 elements.sources.click();
 // References outside the IF stand next to it; the advisory about branches is left to the IF rows.
 run(`loadWorkbook(${JSON.stringify({fileName:'Outside.xlsx',sheets:[{name:'O',mergedRanges:[],cells:[
  {address:'A1',value:'1',valueType:'Number',valueState:'input'},{address:'B1',value:'2',valueType:'Number',valueState:'input'},
  {address:'C1',formula:'=IF(A1>0,B1)+A1',value:'3',valueType:'Number',valueState:'cached',analysis:{
   refs:[{sheet:'O',addr:'A1',r1:1,r2:1,c1:1,c2:1},{sheet:'O',addr:'B1',r1:1,r2:1,c1:2,c2:2}],
   warnings:['分岐によっては使われない参照を含みます'],refsOutsideIfs:[{sheet:'O',addr:'A1',r1:1,r2:1,c1:1,c2:1}],
   ifs:[{start:1,length:11,condition:{start:4,length:4,refs:[{sheet:'O',addr:'A1',r1:1,r2:1,c1:1,c2:1}],operands:[]},
    whenTrue:{start:9,length:2,refs:[{sheet:'O',addr:'B1',r1:1,r2:1,c1:2,c2:2}],operands:[]},whenFalse:{start:0,length:0,refs:[],operands:[]},
    test:{op:'>',values:[{reference:{sheet:'O',addr:'A1',r1:1,r2:1,c1:1,c2:1}},{literal:'0'}]},falseValue:{literal:'FALSE'}}]}}]}]})})`);
 run("go(state('O','C1'),{record:false})");
 a.deepEqual(lines(),['O!C1\t3','  O!A1\t1','  IF（A1>0）\t真の場合（推定）','    条件\tA1>0','      O!A1\t1','    真の場合\tB1','      O!B1\t2','    偽の場合\tFALSE（省略） ［使われない（推定）］']);
 run('loadWorkbook(workbook)');
}
console.log('PASS: the sources tree shows each IF with its condition, branch taken and parts, nested where written');
// Excel's Enter and Tab, Ctrl+[ and Ctrl+], F6 out of the sheet, and dragging across cells to select a range.
{
 const sel=()=>elements.selected.textContent;
 const at=address=>{elements.address.value=address;elements.jump.submit({preventDefault(){}});};
 const key=(k,mods={})=>{const target=elements.grid.all().find(x=>x.attrs.role==='gridcell'&&x.tabIndex===0);let handled=false;elements.grid.keydown({target,key:k,preventDefault(){handled=true},...mods});return handled;};
 const cellButton=name=>elements.grid.all().find(x=>x.attrs.role==='gridcell'&&(x.title===name||x.title?.startsWith(name+':')));
 run('loadWorkbook(workbook)');
 at('集計!B3');
 a.equal(key('Enter'),true);a.equal(sel(),'集計!B4','Enter goes down');
 key('Enter',{shiftKey:true});a.equal(sel(),'集計!B3','Shift+Enter goes up');
 a.equal(key('Tab'),true);a.equal(sel(),'集計!C3','Tab goes right instead of leaving the sheet');
 key('Tab',{shiftKey:true});a.equal(sel(),'集計!B3');
 a.equal(key('['),false,'[ alone is left alone');
 a.equal(key('[',{ctrlKey:true}),true);
 a.equal(sel(),'売上明細!E4','Ctrl+[ goes to the first source');
 a.equal(run('[nav.emphasis.r1,nav.emphasis.r2,nav.emphasis.c1].join()'),'4,6,5','and marks its whole range');
 elements.back.click();a.equal(sel(),'集計!B3','the move is in the history');
 at('売上明細!E4');
 const first=run("dependentReferences('売上明細','E4').find(r=>r.sheet==='売上明細')??dependentReferences('売上明細','E4')[0]");
 key(']',{ctrlKey:true});
 a.equal(sel(),first.sheet+'!'+run(`a1(${first.r1},${first.c1})`),'Ctrl+] goes to the first formula that refers to the cell, on the same sheet first');
 at('集計!A3');
 key('[',{ctrlKey:true});
 a.equal(sel(),'集計!A3','a cell with no sources stays');
 a.equal(elements['status-announcement'].textContent,'参照元はありません');
 key('F6');a.ok(elements['detail-title'].focused,'F6 moves to the details');
 at('集計!B3');
 const from=cellButton('集計!B3');
 elements.grid.pointerdown({button:0,isPrimary:true,target:from});
 elements.grid.pointermove({buttons:1,target:cellButton('集計!C4')});
 elements.grid.pointermove({buttons:1,target:cellButton('集計!C5')});
 a.match(elements['range-summary'].textContent,/^選択 B3:C5/,'dragging selects the range');
 let stopped=false;
 elements.grid.click({target:cellButton('集計!C5'),shiftKey:false,preventDefault(){},stopPropagation(){stopped=true}});
 elements.grid.pointerup({});
 a.ok(stopped,'the release after a drag is not a click');
 a.match(elements['range-summary'].textContent,/^選択 B3:C5/,'so the range stays');
 elements.grid.pointerdown({button:0,isPrimary:true,target:cellButton('集計!B3')});
 elements.grid.pointermove({buttons:0,target:cellButton('集計!B6')});
 a.match(elements['range-summary'].textContent,/^選択 B3:C5/,'moving without the button pressed does not drag');
 elements.grid.pointerup({});
 // Held past the sheet's bottom edge, the drag grows a row at a time, faster further away, as in Excel.
 at('集計!B3');
 elements['sheet-scroll'].getBoundingClientRect=()=>({left:0,top:0,right:600,bottom:400});
 const ticks=[];ctx.setInterval=fn=>{ticks.push(fn);return 7};let cleared=0;ctx.clearInterval=()=>cleared++;
 elements.grid.pointerdown({button:0,isPrimary:true,target:cellButton('集計!B3')});
 documentEvents.pointermove({buttons:1,clientX:100,clientY:410});
 a.match(elements['range-summary'].textContent,/^選択 B3:B4/,'leaving the bottom edge steps one row at once');
 a.equal(ticks.length,1,'and keeps stepping while held there');
 ticks[0]();a.match(elements['range-summary'].textContent,/^選択 B3:B5/);
 documentEvents.pointermove({buttons:1,clientX:100,clientY:490});
 ticks[0]();a.match(elements['range-summary'].textContent,/^選択 B3:B8/,'further away, bigger steps');
 documentEvents.pointermove({buttons:1,clientX:650,clientY:200});
 ticks[0]();a.match(elements['range-summary'].textContent,/^選択 B3:D8/,'past the right edge it grows sideways');
 documentEvents.pointermove({buttons:1,clientX:300,clientY:200});
 a.equal(cleared,1,'back inside the sheet it stops');
 documentEvents.pointerup({});
 a.equal(run('cellDrag.start'),null,'a release outside the sheet ends the drag');
 delete elements['sheet-scroll'].getBoundingClientRect;delete ctx.setInterval;delete ctx.clearInterval;
}
console.log('PASS: Enter and Tab move, Ctrl+[ and Ctrl+] follow references, F6 leaves the sheet, dragging selects a range');
// Excel's frozen panes: 売上明細 keeps rows 1-3 and column A in view. Once the window moves past them they are
// drawn ahead of it, and they stay at the top and left while the sheet scrolls, with Excel's line after them.
{
 const at=address=>{elements.address.value=address;elements.jump.submit({preventDefault(){}});};
 const body=()=>elements.grid.children[2];
 const rowNumbers=()=>body().children.map(tr=>tr.children[0].textContent);
 run('loadWorkbook(workbook)');
 a.equal(run("book.sheets.get(norm('売上明細')).frozenRows+','+book.sheets.get(norm('売上明細')).frozenColumns"),'3,1');
 at('売上明細!C60');
 a.equal(elements.selected.textContent,'売上明細!C60');
 a.deepEqual(rowNumbers().slice(0,4),['1','2','3','55'],'the frozen rows come first, then the window');
 const head=row=>body().children.find(tr=>tr.children[0].textContent===String(row)).children[0];
 a.equal(head(1).attrs['data-frozen'],'row');
 a.equal(head(1).style.top,'28px','the first frozen row sits below the column headings');
 a.equal(head(55).attrs['data-frozen'],undefined,'rows after the frozen ones scroll');
 const title=body().children[0].children[1];
 a.equal(title.attrs['data-frozen'],'both','the title in column A stays at the top and left');
 a.equal(title.colSpan,5,'the merged title keeps its width');
 const heading=body().children[2].children[2];
 a.equal(heading.attrs['data-frozen'],'row');
 a.equal(heading.attrs['data-frozen-edge'],'bottom','the last frozen row draws the line');
 const cellA=body().children[3].children[1];
 a.equal(cellA.attrs['data-frozen'],'column');
 a.equal(cellA.attrs['data-frozen-edge'],'right');
 at('売上明細!Z60');
 const columns=elements.grid.children[1].children[0].children.map(th=>th.textContent);
 a.equal(columns[1],'A','column A is drawn ahead of the window');
 a.notEqual(columns[2],'B','and the window starts further right');
 a.ok(elements.grid.children[1].children[0].children[1].attrs['data-frozen']==='column');
 at('集計!B60');
 a.deepEqual(rowNumbers().slice(0,1),['55'],'a sheet without frozen panes draws only its window');
 a.ok(!elements.grid.all().some(n=>n.attrs?.['data-frozen']));
}
console.log('PASS: frozen panes stay drawn and in view ahead of the window, with Excel\'s line');
// Excel's 完全一致 and Shift+F4: 100 finds the cells whose whole value is 100, not 1,000 or 2,100.
{
 run(`loadWorkbook({fileName:'Exact.xlsx',sheets:[{name:'S',mergedRanges:[],cells:[
  {address:'A1',value:'100',formattedValue:'100',valueType:'Number',valueState:'input'},
  {address:'A2',value:'1000',formattedValue:'1,000',valueType:'Number',valueState:'input'},
  {address:'A3',value:'2100',formattedValue:'2,100',valueType:'Number',valueState:'input'},
  {address:'A4',formula:'=A1',value:'100',formattedValue:'100',valueType:'Number',valueState:'cached'},
  {address:'A5',formula:'=SUM(A1:A3)',value:'3200',formattedValue:'3,200',valueType:'Number',valueState:'cached'},
  {address:'A6',value:'1,000',valueType:'Text',valueState:'input'}]}]})`);
 const listed=()=>elements['search-results'].children.map(r=>r.children[0].children[0].textContent);
 // Each search starts after A1; a search goes to its first match, so the selection is put back first.
 const search=q=>{run("go(state('S','A1'))");elements.address.value=q;elements.jump.submit({preventDefault(){}});};
 const exact=elements['search-exact'];
 exact.checked=false;
 run("go(state('S','A1'))");
 search('100');
 a.deepEqual(listed(),['S!A2','S!A3','S!A4','S!A1'],'partly matching values are found, starting after A1');
 exact.checked=true;exact.change();
 a.deepEqual(listed(),['S!A4','S!A1'],'完全一致 searches again for whole values');
 a.match(elements['search-summary'].textContent,/「100」（完全一致） 2件/);
 search('1,000');
 a.deepEqual(listed(),['S!A2','S!A6'],'the shown value counts as a whole value');
 search('sum(a1:a3)');
 a.deepEqual(listed(),['S!A5'],'a whole formula matches without its = sign');
 search('SUM');
 a.match(elements['search-summary'].textContent,/と完全に一致するセルはありません/);
 exact.checked=false;exact.change();
 a.deepEqual(listed(),['S!A5']);
 const key=(k,mods={})=>{let handled=false;documentEvents.keydown({key:k,shiftKey:false,ctrlKey:false,...mods,preventDefault(){handled=true}});return handled;};
 run("go(state('S','A1'))");
 search('100');
 a.equal(elements.selected.textContent,'S!A2');
 a.equal(key('F4',{shiftKey:true}),true,'Shift+F4 is Excel\'s next match');
 a.equal(elements.selected.textContent,'S!A3');
 key('F4',{shiftKey:true});a.equal(elements.selected.textContent,'S!A4');
 a.equal(key('F4',{shiftKey:true,ctrlKey:true}),true);
 a.equal(elements.selected.textContent,'S!A3','Ctrl+Shift+F4 goes back');
 a.equal(key('F4'),false,'F4 alone is left alone');
 exact.checked=false;
 run('loadWorkbook(workbook)');
 a.equal(key('F4',{shiftKey:true}),false,'without a search Shift+F4 does nothing');
}
console.log('PASS: 完全一致 finds whole values and formulas; Shift+F4 and Ctrl+Shift+F4 step through matches');
// Escape in the address box goes back to the sheet, as Excel's Find box and Name Box do; the search stays for F3.
{
 run('loadWorkbook(workbook)');
 run("go(state('集計','B3'),{focusGrid:true})");
 const esc=(extra={})=>{let stopped=false;elements.address.keydown({key:'Escape',isComposing:false,...extra,preventDefault(){},stopPropagation(){stopped=true}});return stopped;};
 elements.address.value='売上';elements.jump.submit({preventDefault(){}});
 a.equal(elements['cell-search'].hidden,false);
 a.equal(esc({isComposing:true}),false,'Escape while converting Japanese input is left to the IME');
 a.equal(elements['cell-search'].hidden,false);
 a.equal(esc(),true);
 a.equal(elements['cell-search'].hidden,true,'the list closes');
 a.notEqual(elements.selected.textContent,'集計!B3','the search went to its first match');
 const found=elements.selected.textContent;
 a.equal(elements.address.value,found,'the box shows the selected cell again');
 a.ok(run('selectedGridButton()').focused,'the focus is back on the selected cell');
 a.notEqual(run('activeCellSearch'),null,'the search stays');
 documentEvents.keydown({key:'F3',shiftKey:false,ctrlKey:false,preventDefault(){}});
 a.notEqual(elements.selected.textContent,found,'so F3 goes on to the next match');
 elements['cell-match-clear'].click();
 elements.address.value='zz';elements.address.setAttribute('aria-invalid','true');
 esc();
 a.equal(elements.address.value,elements.selected.textContent,'without a search, Escape drops what was typed');
 a.equal(elements.address.attrs['aria-invalid'],undefined);
}
console.log('PASS: Escape in the address box closes the list and goes back to the selected cell, keeping the search');
// The search from the keyboard: ↑↓ go through the list from the box, Enter to the next match, Ctrl+Enter to the
// sheet, Ctrl+F back to the last search, Alt+W for 完全一致.
{
 run(`loadWorkbook({fileName:'Keys.xlsx',sheets:[{name:'S',mergedRanges:[],cells:[
  {address:'A1',value:'start',valueType:'Text',valueState:'input'},
  {address:'A2',value:'abc',valueType:'Text',valueState:'input'},
  {address:'A3',value:'abc',valueType:'Text',valueState:'input'},
  {address:'A4',value:'abcd',valueType:'Text',valueState:'input'}]}]})`);
 run("go(state('S','A1'),{focusGrid:true})");
 const box=elements.address;
 const press=(key,mods={})=>{let handled=false;box.keydown({key,isComposing:false,shiftKey:false,ctrlKey:false,altKey:false,...mods,preventDefault(){handled=true},stopPropagation(){}});return handled;};
 const current=()=>elements['search-results'].children.map(r=>r.children[0]).filter(b=>b.attrs['aria-current']==='true').map(b=>b.dataset.index).join();
 elements['search-exact'].checked=false;
 box.value='abc';
 a.equal(press('Enter'),false,'a new query is searched by the form');
 elements.jump.submit({preventDefault(){}});
 a.equal(elements['search-results'].children.length,3);
 const backBefore=run('nav.back.length');
 a.equal(elements.selected.textContent,'S!A2','the search shows the first match on the sheet at once');
 a.equal(box.value,'abc','the box keeps the query');
 a.equal(elements['cell-search'].hidden,false,'and the list stays open');
 a.equal(current(),'0');
 a.equal(press('ArrowDown'),true);
 a.equal(elements.selected.textContent,'S!A3','↓ shows the next match');a.equal(current(),'1');
 press('ArrowUp');a.equal(elements.selected.textContent,'S!A2');
 press('ArrowUp');a.equal(elements.selected.textContent,'S!A2','↑ stops at the first match');
 a.equal(press('Enter'),true,'Enter with the same query goes to the next match');
 a.equal(elements.selected.textContent,'S!A3');
 press('Enter');a.equal(elements.selected.textContent,'S!A4');
 press('Enter');a.equal(elements.selected.textContent,'S!A2','past the end Enter comes round');
 press('Enter',{shiftKey:true});a.equal(elements.selected.textContent,'S!A4','Shift+Enter goes back round');
 press('Enter',{shiftKey:true});a.equal(elements.selected.textContent,'S!A3');
 a.equal(run('nav.back.length'),backBefore,'going through the list adds no history');
 a.equal(press('Enter',{ctrlKey:true}),true);
 a.equal(elements.selected.textContent,'S!A3');
 a.equal(elements['cell-search'].hidden,true,'Ctrl+Enter leaves the list');
 a.ok(run('selectedGridButton()').focused,'for the sheet');
 a.equal(run('nav.back.length'),backBefore+1,'and the place before the search is one step back');
 a.equal(run('nav.back.at(-1).current.addr'),'A1');
 documentEvents.keydown({key:'f',ctrlKey:true,shiftKey:false,preventDefault(){}});
 a.equal(box.value,'abc','Ctrl+F brings the last search back');
 a.equal(elements['cell-search'].hidden,false);
 a.equal(current(),'1','with its current match marked');
 documentEvents.keydown({key:'g',ctrlKey:true,shiftKey:false,preventDefault(){}});
 a.equal(box.value,'S!A3','Ctrl+G is for an address');
 run('closeCellSearch()');
 a.equal(press('w',{altKey:true}),true);
 a.equal(elements['search-exact'].checked,true,'Alt+W turns 完全一致 on');
 a.equal(elements['search-results'].children.length,2,'and searches again');
 press('w',{altKey:true});
 a.equal(elements['search-exact'].checked,false);
 elements['cell-match-clear'].click();
 run('loadWorkbook(workbook)');
}
console.log('PASS: the search runs from the keyboard: arrows and Enter through the matches, Ctrl+Enter, Ctrl+F, Alt+W');
