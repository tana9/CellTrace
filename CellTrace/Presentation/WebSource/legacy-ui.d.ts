// Signatures of small, standalone browser scripts not included in this migration.
declare const rowHeadingWidth:number, defaultColumnWidth:number;
declare const arrowSteps:Map<string,readonly [number,number]>;
declare function nextGridAddress(point:CellPosition, step:readonly [number,number], merges:Bounds[]):string|null;
declare function keepCellVisible(scroller:HTMLElement, grid:HTMLTableElement, button:HTMLButtonElement):void;
declare function attachColumnResizer(handle:HTMLElement, width:()=>number, applyWidth:(v:number)=>void, scroll:HTMLElement):void;
declare function formulaValueParts(formula:string, operands:FormulaAnalysisDto['operands'],
 lookup:(sheet:string,addr:string)=>CellDto|undefined):{text:string;sheet?:string|null;address?:string|null}[];
declare function closeCellSearch():void;
interface SearchMatch extends CellKey {text:string}
interface SearchResult {matches:SearchMatch[];count:number}
declare function searchWorkbookCells(query:string, sheets:Iterable<SheetDto>, preferredSheet:string, display:(cell:CellDto|undefined)=>string):SearchResult;
declare function renderCellSearch(query:string, result:SearchResult, select:(match:SearchMatch)=>void):void;
declare function installPanelSplitter(layout:HTMLElement, handle:HTMLElement, detail:HTMLElement):void;
