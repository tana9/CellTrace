"use strict";
interface ViewerElements {
 [id:string]:HTMLElement;
 address:HTMLInputElement;
 grid:HTMLTableElement;
 back:HTMLButtonElement;
 forward:HTMLButtonElement;
 origin:HTMLButtonElement;
}
function $<K extends string>(id:K):ViewerElements[K]{
 const node=document.getElementById(id);
 if(!node)throw Error('Missing viewer element: '+id);
 return node as ViewerElements[K];
}
function el<K extends keyof HTMLElementTagNameMap>(tag:K,s?:string):HTMLElementTagNameMap[K]{
 const n=document.createElement(tag);if(s!==undefined)n.textContent=s;return n;
}
let sheets:Map<string,ViewerSheet>, index:Map<string,CellKey & FormulaAnalysisDto>;
let current:CellKey, navigationOrigin:CellKey, mode:ReferenceMode, emphasis:EmphasisRange|null, traceView:TraceView;
let reportMode=false;
let gridCapacity={rows:22,columns:10};
let reviewEnabled=false, reviewPending=false, reviewReady=false, workbookRevision=0;
interface FormulaReviewResponse {name:string;findings:FormulaReviewDto[]}
interface ViewerBridge {postMessage(message:string):void}
const sumChecks=new Map<string,string>();
let backHistory:NavigationSnapshot[], forwardHistory:NavigationSnapshot[], lastAddress:Map<string,string>;
const historyLimit = 60;
const impactPageSize = 50;
let impactPage=0;
let impactCache:{key:string; results:CellKey[]}|null=null;
const sheetKey = (s:string) => findSheetName(s, sheets);
function button(s:string,f:()=>void){const b=el('button',s);b.type='button';b.addEventListener('click',f);return b}
function cell(s:string,a:string){return sheets.get(norm(s))?.map.get(a)}
function active():FormulaAnalysisDto{return index.get(id(current.sheet,current.addr))??{refs:[],warnings:[]}}
function display(c:CellDto|undefined){if(!c)return '空白';if(c.valueState==='missingCache')return '未取得';return c.formattedValue??c.value??'空白'}
function state(sheet:string,addr:string):CellKey{return {sheet,addr}}
function newTraceView():TraceView{return {branches:new Map(),pages:new Map(),scroll:{top:0,left:0}}}
function readScroll(element:Element|null):ScrollPosition{return {top:element?.scrollTop??0,left:element?.scrollLeft??0}}
function setScroll(element:Element|null,pos:ScrollPosition){if(element){element.scrollTop=pos.top;element.scrollLeft=pos.left}}
function saveTraceScroll(){if(mode==='trace')traceView.scroll=readScroll($('trace-tree'))}
function snapshot():NavigationSnapshot{
 saveTraceScroll();
 return {current,navigationOrigin,mode,emphasis,traceView,impactPage,grid:readScroll($('sheet-scroll')),page:readScroll(document.scrollingElement)};
}
function pushHistory(stack:NavigationSnapshot[],entry:NavigationSnapshot){stack.push(entry);if(stack.length>historyLimit)stack.shift()}
function go(next:CellKey,{range=null,setOrigin=false,focusGrid=false,record=true}:GoOptions={}){
 const name=sheetKey(next.sheet);
 if(!name)return;
 const sheet=sheets.get(norm(name))!;
 next=state(name,selectionAddress(next.addr,sheet.merges));
 const changed=id(next.sheet,next.addr)!==id(current.sheet,current.addr);
 const rangeChanged=(range?.addr??null)!==(emphasis?.addr??null);
 const addHistory=record&&(changed||rangeChanged);
 if(addHistory)pushHistory(backHistory,snapshot());
 else saveTraceScroll();
 // Grid clicks and arrow moves don't add entries, but can still fork the journey.
 if(changed||addHistory)forwardHistory=[];
 if(setOrigin)navigationOrigin=next;
 if(changed){traceView=newTraceView();impactPage=0;impactCache=null}
 current=next;emphasis=range;closeCellSearch();render(focusGrid);
}
function navigateHistory(from:NavigationSnapshot[],to:NavigationSnapshot[]){
 const target=from.pop();if(!target)return;
 pushHistory(to,snapshot());
 ({current,navigationOrigin,mode,emphasis,traceView,impactPage}=target);
 closeCellSearch();render(true,target);
}
function setReferenceMode(next:ReferenceMode){
 if(mode===next)return;
 saveTraceScroll();
 mode=next;
 render();
}
function loadWorkbook(data:WorkbookDto, revision=0, report?:{includeReview:boolean}){
 if(!Array.isArray(data?.sheets)||data.sheets.length===0)throw Error('表示できるワークシートがありません。');
 const wb=data;
 reportMode=report!==undefined;
 reviewEnabled=reviewReady=report?.includeReview===true;
 reviewPending=false;
 $('open-sum-check').hidden=reportMode;
 $('formula-result-sum').hidden=reportMode;
 $('formula-result-pattern').hidden=reportMode&&!reviewEnabled;
 const reviewOption=$('review-enabled');
 if(reviewOption.parentElement)reviewOption.parentElement.hidden=reportMode;
 workbookRevision=revision;
 ($('review-enabled') as HTMLInputElement).checked=false;
 $('check-status').textContent='';
 $('check-menu').removeAttribute('open');
 sumChecks.clear();
 impactPage=0;
 impactCache=null;
 pinnedCells.clear();
 renderPinnedCells();
 formulaResults.reset();
 $('sum-check').removeAttribute('open');
 closeCellSearch();sheets=new Map(wb.sheets.map(s=>[norm(s.name),{...s,map:new Map(s.cells.map(c=>[c.address,c])),merges:s.mergedRanges.map(r=>rect(split(r)[1])).filter((range): range is NonNullable<typeof range>=>range!==null), widths:new Map<number,number>(), reviewByAddress:new Map<string,FormulaReviewDto>((report?.includeReview?s.reviewFindings??[]:[]).map(finding=>[finding.address,finding]))}]));
 if(!sheets.size)throw Error('表示できるワークシートがありません。');
 index=new Map();for(const s of wb.sheets)for(const c of s.cells)if(c.analysis)index.set(id(s.name,c.address),{sheet:s.name,addr:c.address,...c.analysis});
 const first=sheets.values().next().value!;
 const firstAddress=first.cells.find(c=>c.formula)?.address??first.cells[0]?.address??'A1';
 current=navigationOrigin=state(first.name,selectionAddress(firstAddress,first.merges));backHistory=[];forwardHistory=[];lastAddress=new Map();traceView=newTraceView();mode='src';emphasis=null;$('welcome').hidden=true;$('workspace').hidden=false;$('drop-cue-text').textContent='ここに .xlsx をドロップして切り替え';if(reviewReady)updateCheckStatus();render();return true;
}
function render(focusGrid=false,viewport:NavigationSnapshot|null=null){
 const {sheet,addr}=current;
 lastAddress.set(sheet,addr);
 const point=pt(addr), sheetData=sheets.get(norm(sheet));
 if(!point||!sheetData)return;
 const relationship=active();
 renderSelection(sheet,addr,cell(sheet,addr),relationship.refs);
 renderReviewDetail(sheet,reviewEnabled?sheetData.reviewByAddress.get(addr):undefined,openReviewCell);
 const sumTarget=reportMode?null:sumCheckTarget(cell(sheet,addr));
 ($('open-sum-check') as HTMLButtonElement).disabled=!sumTarget;
 renderSumCheck(current,sumTarget,sumChecks,sheets,sheetKey,target=>
  go(state(target.sheet,ab(target.c1)+target.r1),{focusGrid:true,range:target}), result=>formulaResults.recordSum(current,result));
 const selection = drawCurrentGrid(sheetData,point,relationship);
 if(focusGrid&&selection){
  selection.focus({preventScroll:true});
  if(!viewport)keepCellVisible($('sheet-scroll'),$('grid'),selection);
 }
 renderReferences(sheet,point,relationship);
 if(viewport){setScroll($('sheet-scroll'),viewport.grid);setScroll(document.scrollingElement,viewport.page);}
}
function openSheet(sheet:SheetDto,focusGrid=false){
 go(state(sheet.name,lastAddress.get(sheet.name)??sheet.cells[0]?.address??'A1'),{focusGrid});
}
function switchSheet(step:number){
 if(!current||![-1,1].includes(step))return false;
 const ordered=[...sheets.values()];
 const position=ordered.findIndex(sheet=>sheet.name===current.sheet)+step;
 const target=ordered[position];
 if(!target)return false;
 openSheet(target,true);
 return true;
}
document.addEventListener('keydown',e=>{
 if(!current||!e.ctrlKey||e.altKey||e.metaKey||e.shiftKey||e.isComposing)return;
 if(e.key!=='PageUp'&&e.key!=='PageDown')return;
 e.preventDefault();
 switchSheet(e.key==='PageUp'?-1:1);
},true);
const pinnedCells=new Map<string,CellKey>();

function renderPinButton(){
 const pinButton=$('pin-current');
 const pinned=pinnedCells.has(id(current.sheet,current.addr));
 pinButton.textContent=pinned?'ピン留めを解除':'ピン留め';
 pinButton.setAttribute('aria-pressed',String(pinned));
}

function renderPinnedCells(){
 $('pinned-panel').hidden=pinnedCells.size===0;
 $('pinned-count').textContent=`ピン留めしたセル（${pinnedCells.size}件）`;
 $('pinned-list').replaceChildren(...Array.from(pinnedCells,([key,target])=>{
  const row=el('li');
  const jump=button(key,()=>go(target,{focusGrid:true}));
  jump.className='pin-jump';
  jump.title=key;
  const remove=button('解除',()=>{
   pinnedCells.delete(key);
   renderPinnedCells();
   renderPinButton();
   $('pin-current').focus({preventScroll:true});
  });
  remove.setAttribute('aria-label',`${key}のピン留めを解除`);
  row.append(jump,remove);
  return row;
 }));
}

$('pin-current').addEventListener('click',()=>{
 const key=id(current.sheet,current.addr);
 if(!pinnedCells.delete(key))pinnedCells.set(key,current);
 renderPinnedCells();
 renderPinButton();
});
const sourcePreview=new SourcePreview(cell,display);
function renderSelection(sheet:string,addr:string,c:CellDto|undefined,refs:readonly FormulaReferenceDto[]){
 sourcePreview.clear();
 renderPinButton();
 $('sheet-title').textContent=sheet;$('summary').setAttribute('data-state',c?.valueState??'blank');$('address').value=id(sheet,addr);$('address').removeAttribute('aria-invalid');$('selected').textContent=id(sheet,addr);$('value').textContent=display(c);$('formula').textContent=c?.formula??'なし';
 $('formula-preview-panel').hidden=!c?.formula;
 renderFormulaValueLinks(c);
 renderAnnotations(c?.annotations);
 $('vstatus').textContent=!c||c.valueState==='blank'?'空白セル':c.valueState==='cached'?'保存済み計算結果（再計算未確認）':c.valueState==='missingCache'?'計算結果が未保存または取得不可':'入力値';
 $('back').disabled=!backHistory.length;$('forward').disabled=!forwardHistory.length;$('origin').disabled=id(sheet,addr)===id(navigationOrigin.sheet,navigationOrigin.addr);
 $('sources').setAttribute('aria-pressed',String(mode==='src'));$('trace').setAttribute('aria-pressed',String(mode==='trace'));$('impact').setAttribute('aria-pressed',String(mode==='impact'));
 const linkedSheets=new Set(refs.filter(r=>r.sheet&&r.sheet!==sheet).map(r=>r.sheet));
 $('tabs').replaceChildren(...[...sheets.values()].map(x=>{
   const b=button(x.name+(reportMode&&x.isHidden?'（非表示）':''),()=>openSheet(x));
   b.setAttribute('aria-current',String(x.name===sheet));
   if(linkedSheets.has(x.name)){
     b.className='has-reference';
     b.title='選択セルがこのシートを参照しています。右の参照元から該当範囲へ移動できます。';
     b.setAttribute('aria-label',x.name+'（参照元あり）');
   }
   return b;
 }));
}
function renderFormulaValueLinks(cellSnapshot:CellDto|undefined){
 const parts=cellSnapshot?.formula?formulaValueParts(cellSnapshot.formula,cellSnapshot.analysis?.operands,cell):[];
 $('formula-preview').replaceChildren(...parts.map(part=>{
  if(!part.sheet||!part.address)return el('span',part.text);
  const name=id(part.sheet,part.address);
  const {sheet,address}=part;
  const link=button(part.text,()=>go(state(sheet,address),{focusGrid:true}));
  link.className='formula-value-link';
  link.title=name;
  link.setAttribute('aria-label',part.text+'：'+name+'へ移動');
  sourcePreview.bind(link,{sheet,addr:address},current.sheet);
  return link;
 }));
}
function renderAnnotations(annotations:CellDto['annotations']){
 $('annotations-panel').hidden=!annotations?.length;
 $('annotations-list').replaceChildren(...(annotations??[]).map(annotation=>{
  const entry=el('article');entry.className=annotation.isReply?'annotation reply':'annotation';
  const type=annotation.kind==='note'?'メモ':annotation.isReply?'返信':'コメント';
  const head=el('div',type+(annotation.author?' · '+annotation.author:''));head.className='annotation-label';
  const body=el('p',annotation.text);body.className='annotation-text';
  entry.append(head,body);return entry;
 }));
}
function getGridCapacity(){
 const scroll=$('sheet-scroll');
 const height=typeof getComputedStyle==='function'?parseFloat(getComputedStyle(scroll).maxHeight):NaN;
 // Keep the usual window at 22 × 10; show more cells when there is space without making the DOM unbounded.
 return {
  rows:Number.isFinite(height)?Math.min(60,Math.max(22,Math.ceil((height-28)/28))):22,
  columns:Math.min(32,Math.max(10,Math.ceil((scroll.clientWidth-rowHeadingWidth)/defaultColumnWidth)||10))
 };
}
function drawCurrentGrid(sheet:ViewerSheet,point:CellPosition,relationship:FormulaAnalysisDto){
 gridCapacity=getGridCapacity();
 return renderSheetGrid(sheet,point,current.sheet,current.addr,
  relationship.refs.filter((r):r is SheetRange=>r.literal==null&&r.sheet===current.sheet));
}

function resizeCurrentGrid(){
 if(!current)return;
 const capacity=getGridCapacity();
 if(capacity.rows===gridCapacity.rows&&capacity.columns===gridCapacity.columns)return;
 const sheet=sheets.get(norm(current.sheet)), point=pt(current.addr);
 if(!sheet||!point)return;
 const grid=$('grid'), scroll=$('sheet-scroll');
 const focused=grid.contains(document.activeElement);
 const position=readScroll(scroll);
 const selection=drawCurrentGrid(sheet,point,active());
 setScroll(scroll,position);
 if(focused&&selection){
  selection.focus({preventScroll:true});
  keepCellVisible(scroll,grid,selection);
 }
}

function renderSheetGrid(s:ViewerSheet,p:CellPosition,sheet:string,addr:string,refs:readonly Bounds[]){
 const {rows,columns:columnCount}=gridCapacity;
 const r0=p.r<=rows?1:Math.min(1048577-rows,p.r-5);
 const c0=p.c<=columnCount?1:Math.min(16385-columnCount,p.c-3);
 const rN=r0+rows-1,cN=c0+columnCount-1;
 const grid=$('grid'), scroll=$('sheet-scroll');
 $('status').textContent=sheet+' ｜ 表示 '+ab(c0)+r0+'〜'+ab(cN)+rN+' ｜ 矢印キーで移動・列見出しの境界をドラッグで調整';
 const {columns,head}=renderColumnHeaders(s.widths,c0,cN,p.c,grid,scroll);
 const body=el('tbody');let selection:HTMLButtonElement|null=null;
 for(let i=r0;i<=rN;i++){const tr=el('tr');const th=el('th',String(i));th.scope='row';if(i===p.r)th.className='active-head';tr.append(th);for(let j=c0;j<=cN;j++){
   const m=s.merges.find(x=>includes(x,{r:i,c:j}));let ra=i,ca=j;
   if(m){if(i!==Math.max(r0,m.r1)||j!==Math.max(c0,m.c1))continue;ra=m.r1;ca=m.c1}
   const label=ab(ca)+ra, item=cell(sheet,label),td=el('td');
   if(m){td.colSpan=Math.min(cN,m.c2)-j+1;td.rowSpan=Math.min(rN,m.r2)-i+1;td.className='merged'}
   else if(item?.formula)td.className='sum';
   const b=button(item?display(item):'',()=>go(state(sheet,label),{focusGrid:true,record:false}));b.title=id(sheet,label)+(item?': '+display(item):'');
   const highlighted=isHighlightedCell(i,j,m,refs,emphasis);
   const selected=label===addr||Boolean(m&&includes(m,p));
   b.className='cell'+(item?.valueType==='Number'?' number':'')+(selected?' selected':'')+(highlighted?' ref':'');
   if(item?.annotations?.length){b.className+=' has-annotation';b.title+='（メモ・コメントあり）';b.setAttribute('aria-label',b.title)}
   if(reviewEnabled&&s.reviewByAddress.has(label)){b.className+=' needs-review';b.title+='（数式の要確認候補）';b.setAttribute('aria-label',b.title)}
   b.tabIndex=selected?0:-1;
   b.setAttribute('aria-current',String(selected));
   if(selected)selection=b;
   if(highlighted){
      b.title+='（参照元または移動先の範囲）';
      b.setAttribute('aria-label',b.title);
   }
   td.append(b);tr.append(td)
 }body.append(tr)}
 grid.replaceChildren(columns,head,body);
 return selection;
}
function renderColumnHeaders(widths:Map<number,number>,first:number,last:number,activeColumn:number,grid:HTMLTableElement,scroll:HTMLElement){
 const columns=el('colgroup'),gutter=el('col');
 gutter.style.width=rowHeadingWidth+'px';
 columns.append(gutter);
 const head=el('thead'),top=el('tr');
 top.append(el('th',''));
 const width=(column:number)=>widths.get(column)??defaultColumnWidth;
 const updateGridWidth=()=>{
  let total=rowHeadingWidth;
  for(let column=first;column<=last;column++)total+=width(column);
  grid.style.width=total+'px';
 };
 for(let column=first;column<=last;column++){
  const col=el('col'),th=el('th',ab(column)),handle=el('span');
  col.style.width=width(column)+'px';
  columns.append(col);
  th.scope='col';
  if(column===activeColumn)th.className='active-head';
  handle.className='column-resizer';
  handle.title=ab(column)+'列の幅を調整（ダブルクリックでリセット）';
  handle.setAttribute('aria-hidden','true');
  attachColumnResizer(handle,()=>width(column),pixels=>{
   widths.set(column,pixels);
   col.style.width=pixels+'px';
   updateGridWidth();
  },scroll);
  th.append(handle);
  top.append(th);
 }
 head.append(top);
 updateGridWidth();
 return {columns,head};
}

$('grid').addEventListener('keydown',e=>{
 const step=arrowSteps.get(e.key);
 if(!step||!(e.target instanceof HTMLElement)||!e.target.classList.contains('cell')||e.altKey||e.ctrlKey||e.metaKey||e.shiftKey)return;
 e.preventDefault();
 const sheet=sheets.get(norm(current.sheet));
 const point=pt(current.addr);
 if(!point||!sheet)return;
 const address=nextGridAddress(point,step,sheet.merges);
 if(address)go(state(current.sheet,address),{focusGrid:true,record:false});
});

function isHighlightedCell(r:number,c:number,merge:Bounds|undefined,refs:readonly Bounds[],jumpedRange:Bounds|null){
 const bounds=merge??{r1:r,r2:r,c1:c,c2:c};
 const intersects=(range:Bounds)=>range.r1<=bounds.r2&&range.r2>=bounds.r1&&range.c1<=bounds.c2&&range.c2>=bounds.c1;
 return Boolean(jumpedRange&&intersects(jumpedRange))||refs.some(intersects);
}
function renderReferences(sheet:string,p:CellPosition,a:FormulaAnalysisDto){
 const trace=mode==='trace';
 $('trace-panel').hidden=!trace;
 $('links-table').hidden=trace;
 if(mode!=='impact')$('impact-pager').hidden=true;
 if(trace){
  $('trace-tree').replaceChildren(createReferenceTree(current,{
   lookup:cell, display,
   sheet:name=>sheets.get(norm(name)),
   preview:(link,target)=>sourcePreview.bind(link,target,sheet),
   unavailableLabel:reportMode?'出力対象外':undefined,
   open:ref=>go(state(ref.sheet,ref.c1&&ref.r1?ab(ref.c1)+ref.r1:ref.addr),{range:hasBounds(ref)?ref:null,focusGrid:true})
  },traceView));
  setScroll($('trace-tree'),traceView.scroll);
  $('notice').textContent='静的に特定できた参照を表示します。動的な参照先や実際に使われた分岐は確定しません。';
  return;
 }
 $('trace-tree').replaceChildren();
 if(mode==='impact'){
  const key=id(sheet,p.addr);
  if(impactCache?.key!==key){
   const results:CellKey[]=[];
   for(const candidate of index.values())
    if(candidate.refs.some(r=>r.literal==null&&r.sheet===sheet&&includes(r,p)))results.push(candidate);
   impactCache={key,results};
  }
  renderImpactPage(impactCache.results);
  $('notice').textContent='数式に書かれた直接の参照関係のみ。動的参照や条件分岐の実行結果は保証しません。';
 }else{
  renderReferenceRows(a.refs,a.warnings.length?'確定できた参照元なし':'検出した参照元なし',sheet);
  $('notice').textContent=a.warnings.join(' ／ ');
 }
}
function renderReferenceRows(links:readonly FormulaReferenceDto[],emptyText:string,previewFrom?:string){
 $('links').replaceChildren(...links.map(r=>{const tr=el('tr'),td=el('td');if(r.literal!=null){td.textContent=r.alias+'（名前付き定数）';tr.append(td,el('td',r.literal));return tr}
  const label=(r.alias?r.alias+' → ':'')+id(r.sheet,r.addr);
  if(reportMode&&!sheetKey(r.sheet)){
   tr.append(el('td',label),el('td','出力対象外'));
   return tr;
  }
  const link=button(label,()=>go(state(r.sheet,ab(r.c1)+r.r1),{range:r,focusGrid:true}));
  if(previewFrom!==undefined)sourcePreview.bind(link,r,previewFrom);
  td.append(link);
  tr.append(td,el('td',r.r1===r.r2&&r.c1===r.c2?display(cell(r.sheet,ab(r.c1)+r.r1)):'範囲'));return tr}));
 if(!links.length){const tr=el('tr'),td=el('td',emptyText);td.colSpan=2;tr.append(td);$('links').append(tr)}
}
function renderImpactPage(results:readonly CellKey[]){
 const total=results.length;
 const lastPage=Math.max(0,Math.ceil(total/impactPageSize)-1);
 impactPage=Math.max(0,Math.min(impactPage,lastPage));
 const start=impactPage*impactPageSize,end=Math.min(total,start+impactPageSize);
 const range=results.slice(start,end).flatMap(x=>{
  const bounds=rect(x.addr);
  return bounds?[{sheet:x.sheet,...bounds}]:[];
 });
 renderReferenceRows(range,'静的に特定できた影響先なし');
 const number=(value:number)=>value.toLocaleString('ja-JP');
 $('impact-pager').hidden=total===0;
 $('impact-page-status').textContent=total?`${number(start+1)}〜${number(end)}件 / 全${number(total)}件`:'';
 $('impact-page-controls').hidden=lastPage===0;
 ($('impact-prev') as HTMLButtonElement).disabled=impactPage===0;
 ($('impact-next') as HTMLButtonElement).disabled=impactPage===lastPage;
}
function moveImpactPage(step:number,trigger:HTMLButtonElement){
 if(mode!=='impact'||!impactCache||trigger.disabled)return;
 impactPage+=step;
 renderImpactPage(impactCache.results);
 if(trigger.disabled)$('impact-page-status').focus({preventScroll:true});
}
for(const [id,step] of [['impact-prev',-1],['impact-next',1]] as const){
 const pageButton=$(id) as HTMLButtonElement;
 pageButton.addEventListener('click',()=>moveImpactPage(step,pageButton));
}
function openReviewCell(target:CellKey){go(target,{focusGrid:true})}
const formulaResults=new FormulaResultsPanel(target=>go(state(target.sheet,target.addr),{focusGrid:true,range:target.range}));
$('formula-results-open').addEventListener('click',()=>{if(sheets)formulaResults.open(sheets.values())});
$('review-enabled').addEventListener('change',()=>setFormulaReview(($('review-enabled') as HTMLInputElement).checked));
$('open-sum-check').addEventListener('click',()=>{
 if($('sum-check').hidden)return;
 $('check-menu').removeAttribute('open');
 $('sum-check').setAttribute('open','');
 $('sum-expected').focus();
});

function setFormulaReview(enabled:boolean):void{
 if(reportMode)return;
 reviewEnabled=enabled;
 if(enabled&&!reviewReady&&!reviewPending){
  reviewPending=true;
  const bridge=typeof window==='undefined'?undefined:
   (window as unknown as {chrome?:{webview?:ViewerBridge}}).chrome?.webview;
  if(bridge)bridge.postMessage('celltrace:formula-review');
  else {receiveFormulaReview(workbookRevision,null);return}
 }
 updateCheckStatus();
 render();
}

function receiveFormulaReview(revision:number,response:FormulaReviewResponse[]|null):void{
 if(revision!==workbookRevision||!reviewPending)return;
 reviewPending=false;
 if(response===null){
  reviewEnabled=false;
  formulaResults.updatePatterns(sheets.values(),false,false);
  ($('review-enabled') as HTMLInputElement).checked=false;
  $('check-status').textContent='チェックできませんでした。もう一度お試しください。';
 }else{
  for(const {name,findings} of response){
   const marks=sheets.get(norm(name))?.reviewByAddress;
   for(const finding of findings)marks?.set(finding.address,finding);
  }
  reviewReady=true;
  updateCheckStatus();
 }
 render();
}

function updateCheckStatus():void{
 formulaResults.updatePatterns(sheets.values(),reviewEnabled,reviewReady);
 const count=reviewReady?[...sheets.values()].reduce((n,s)=>n+s.reviewByAddress.size,0):0;
 $('check-status').textContent=!reviewEnabled?'':reviewPending?'チェック中…':
  count?'要確認 '+count+'件':'数式のずれの候補はありません。';
}
function hasBounds(ref:TraceTarget):ref is TraceTarget & Bounds {
 return ref.r1!==undefined&&ref.r2!==undefined&&ref.c1!==undefined&&ref.c2!==undefined;
}
installPanelSplitter($('workspace'),$('panel-splitter'),$('detail-panel'));
if(typeof ResizeObserver!=='undefined'){
 let pendingFrame=0;
 const scheduleGridResize=()=>{
  if(pendingFrame)return;
  pendingFrame=requestAnimationFrame(()=>{pendingFrame=0;resizeCurrentGrid()});
 };
 const gridObserver=new ResizeObserver(scheduleGridResize);
 gridObserver.observe($('sheet-scroll'));
 window.addEventListener('resize',scheduleGridResize);
}
$('jump').addEventListener('submit',e=>{
 e.preventDefault();
 const query=$('address').value.trim();
 if(!query)return;
 const [sh,rest]=split(query.replace('！','!'));
 const sheet=sh?sheetKey(sh):current.sheet;
 const addr=pt(rest.trim().normalize('NFKC'));
 $('address').removeAttribute('aria-invalid');
 if(sheet&&addr){go(state(sheet,addr.addr),{setOrigin:true,focusGrid:true});return}
 if(sh&&addr){
  closeCellSearch();
  $('address').setAttribute('aria-invalid','true');
  $('status').textContent='シートが見つかりません：'+sh;
  return;
 }
 const result=searchWorkbookCells(query,sheets.values(),current.sheet,display);
 renderCellSearch(query,result,match=>go(state(match.sheet,match.addr),{focusGrid:true}));
});
$('close-search').addEventListener('click',()=>{closeCellSearch();$('address').focus()});
$('address').addEventListener('input',()=>{closeCellSearch();$('address').removeAttribute('aria-invalid')});
$('address').addEventListener('keydown',e=>{
 if(e.key==='Escape'&&!$('cell-search').hidden){e.preventDefault();closeCellSearch()}
});
$('sources').addEventListener('click',()=>setReferenceMode('src'));
$('trace').addEventListener('click',()=>setReferenceMode('trace'));
$('impact').addEventListener('click',()=>setReferenceMode('impact'));
$('origin').addEventListener('click',()=>go(navigationOrigin,{focusGrid:true}));
$('back').addEventListener('click',()=>navigateHistory(backHistory,forwardHistory));
$('forward').addEventListener('click',()=>navigateHistory(forwardHistory,backHistory));
