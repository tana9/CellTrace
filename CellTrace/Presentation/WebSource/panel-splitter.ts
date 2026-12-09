"use strict";

function installPanelSplitter(layout:HTMLElement, handle:HTMLElement, detail:HTMLElement) {
 const initialWidth=330, minWidth=260, maxWidth=720, minSheetWidth=345, gutter=16;
 let preferred=initialWidth;
 let drag:{id:number;x:number;width:number}|null=null;
 const limit=()=>Math.max(minWidth,Math.min(maxWidth,layout.clientWidth-gutter-minSheetWidth));
 const bound=(value:number)=>Math.max(minWidth,Math.min(limit(),Math.round(value)));
 function setWidth(value:number) {
  preferred=bound(value);
  layout.style.setProperty('--detail-width',preferred+'px');
  refreshAria();
 }
 function refreshAria(){
  handle.setAttribute('aria-valuemax',String(limit()));
  handle.setAttribute('aria-valuenow',String(bound(preferred)));
 }
 handle.addEventListener('pointerdown',e=>{
  if(e.button!==0||!e.isPrimary)return;
  e.preventDefault();
  handle.focus({preventScroll:true});
  handle.setPointerCapture(e.pointerId);
  drag={id:e.pointerId,x:e.clientX,width:detail.getBoundingClientRect().width};
  layout.classList.add('resizing');
 });
 handle.addEventListener('pointermove',e=>{
  if(e.pointerId===drag?.id)setWidth(drag.width+drag.x-e.clientX);
 });
 for(const event of ['pointerup','pointercancel','lostpointercapture'] as const)handle.addEventListener(event,e=>{
  if(e.pointerId!==drag?.id)return;
  drag=null;
  layout.classList.remove('resizing');
 });
 handle.addEventListener('dblclick',()=>setWidth(initialWidth));
 handle.addEventListener('keydown',e=>{
  const width=detail.getBoundingClientRect().width;
  const keyWidths:Partial<Record<string,number>>={ArrowLeft:width+24,ArrowRight:width-24,Home:minWidth,End:limit()};
  const next=keyWidths[e.key];
  if(next===undefined)return;
  e.preventDefault();
  setWidth(next);
 });
 globalThis.addEventListener?.('resize',refreshAria);
}
