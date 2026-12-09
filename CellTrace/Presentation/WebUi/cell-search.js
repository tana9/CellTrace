"use strict";

const cellSearchLimit = 80;
const foldSearchText = text => String(text??'').normalize('NFKC').toLocaleLowerCase('ja-JP');

function searchWorkbookCells(query, orderedSheets, preferredSheet, showValue) {
 const needle=foldSearchText(query).trim();
 if(!needle)return {matches:[],count:0};
 const order=[...orderedSheets];
 const first=order.findIndex(sheet=>sheet.name===preferredSheet);
 if(first>0)order.unshift(...order.splice(first,1));
 const matches=[];
 let count=0;
 for(const sheet of order)for(const cell of sheet.cells) {
  const text=cell.valueType==='Text'?showValue(cell):'';
  if(!text||!foldSearchText(text).includes(needle))continue;
  count++;
  if(matches.length<cellSearchLimit)matches.push({sheet:sheet.name,addr:cell.address,text});
 }
 return {matches,count};
}

function renderCellSearch(query, result, select) {
 const {matches,count}=result;
 $('search-summary').textContent=count
  ? '「'+query+'」 '+count.toLocaleString('ja-JP')+'件'+(count>matches.length?'（先頭'+matches.length+'件）':'')
  : '「'+query+'」に一致するセルはありません。';
 $('search-results').replaceChildren(...matches.map(match=>{
  const row=el('li');
  const selectButton=button('',()=>select(match));
  selectButton.className='search-result';
  const snippet=el('span',match.text);
  snippet.title=match.text;
  selectButton.append(el('strong',id(match.sheet,match.addr)),snippet);
  row.append(selectButton);
  return row;
 }));
 $('cell-search').hidden=false;
}

function closeCellSearch() {
 $('cell-search').hidden=true;
 $('search-results').replaceChildren();
}
