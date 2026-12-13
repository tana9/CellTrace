'use strict';

interface SearchMatch extends CellKey {
  text: string;
  // True when only the formula matched, so the formula is shown instead of the value.
  inFormula: boolean;
}
interface SearchResult {
  matches: SearchMatch[];
  count: number;
  formulaCount: number;
}

// Bound the list in the DOM, but allow keyboard navigation through every match in the open workbook.
const cellSearchPage = 80;
const cellSearchListLimit = 2000;
let activeCellSearch: {
  query: string;
  result: SearchResult;
  index: number;
  from?: CellKey;
  /** Where the selection was before going through the list from the box, kept for the back history. */
  home?: NavigationSnapshot;
} | null = null;
/** True while the box goes through the matches: the list stays open and the box keeps the query. */
let cellSearchBrowsing = false;
/** Shows the next page of the list; false once every listed match is shown. */
let showMoreSearchResults: (() => boolean) | null = null;
const foldSearchText = (text: string) => text.normalize('NFKC').toLowerCase();

interface CellSearchOptions {
  /** Only cells whose whole value (or whole formula) is the query, as Excel's "セル内容が完全に同一". */
  exact?: boolean;
  /** Start after this cell, as Excel does, coming round to it last. */
  from?: CellKey;
}
function searchWorkbookCells(
  query: string,
  orderedSheets: Iterable<SheetDto>,
  preferredSheet: string,
  showValue: (cell: CellDto) => string,
  options: CellSearchOptions = {},
): SearchResult {
  const needle = foldSearchText(query).trim();
  if (!needle) return { matches: [], count: 0, formulaCount: 0 };
  const found = options.exact ? exactText(needle) : (text: string) => text.includes(needle);
  const matches: SearchMatch[] = [];
  let formulaCount = 0;
  for (const sheet of preferredSheetFirst(orderedSheets, preferredSheet))
    for (const cell of sheetCellsInOrder(sheet)) {
      const inValue = valueMatches(cell, found, showValue);
      // Formulas match their text, so "VLOOKUP" or a sheet or defined name finds the cells that use it.
      const inFormula = !inValue && !!cell.formula && found(foldSearchText(cell.formula));
      if (!inValue && !inFormula) continue;
      if (inFormula) formulaCount++;
      matches.push({
        sheet: sheet.name,
        addr: cell.address,
        text: inFormula ? cell.formula! : showValue(cell),
        inFormula,
      });
    }
  const start = options.from ? firstAfter(matches, options.from) : 0;
  return { matches: [...matches.slice(start), ...matches.slice(0, start)], count: matches.length, formulaCount };
}
/** A whole text that is the query; a formula is also the query without its = sign. */
function exactText(needle: string) {
  return (text: string) => text.trim() === needle || (text.startsWith('=') && text.slice(1).trim() === needle);
}
/** A sheet's cells row by row, left to right in each, as Excel searches by rows. */
const cellsInOrder = new WeakMap<SheetDto, readonly CellDto[]>();
function sheetCellsInOrder(sheet: SheetDto): readonly CellDto[] {
  let cells = cellsInOrder.get(sheet);
  if (!cells) {
    const key = (cell: CellDto) => {
      const p = pt(cell.address);
      return p ? (p.r - 1) * 16384 + p.c : Number.MAX_SAFE_INTEGER;
    };
    cells = [...sheet.cells].sort((a, b) => key(a) - key(b));
    cellsInOrder.set(sheet, cells);
  }
  return cells;
}
/**
 * Where the search starts: the first match after the cell on its sheet, by rows. Matches on the cell's sheet come
 * first, so after the last of them the search goes on to the next sheets and comes round to the earlier ones.
 */
function firstAfter(matches: readonly SearchMatch[], from: CellKey): number {
  const at = pt(from.addr);
  if (!at) return 0;
  const index = matches.findIndex(match => {
    if (match.sheet !== from.sheet) return true;
    const p = pt(match.addr);
    return !!p && (p.r > at.r || (p.r === at.r && p.c > at.c));
  });
  return index < 0 ? 0 : index;
}

/** The sheets in workbook order, but starting with the current one. */
function preferredSheetFirst(sheets: Iterable<SheetDto>, preferred: string): SheetDto[] {
  const order = [...sheets];
  const first = order.findIndex(sheet => sheet.name === preferred);
  if (first > 0) order.unshift(...order.splice(first, 1));
  return order;
}

function valueMatches(cell: CellDto, found: (text: string) => boolean, showValue: (cell: CellDto) => string) {
  if (cell.value == null || cell.valueState === 'missingCache') return false;
  const shown = showValue(cell);
  if (found(foldSearchText(shown))) return true;
  // Numbers and dates also match their saved value ("11240" as well as the shown "11,240").
  return cell.valueType !== 'Text' && cell.value !== shown && found(foldSearchText(cell.value));
}

/** Shows a search's results; from is the cell it started after, which searching again with 完全一致 keeps. */
function startCellSearch(query: string, result: SearchResult, from?: CellKey) {
  settleSearchBrowse();
  activeCellSearch = { query, result, index: -1, from };
  renderCellSearch(query, result);
  searchNavigation.render();
}

function cellSearchSummary(query: string, { count, formulaCount }: SearchResult, listed: number): string {
  if (!count) return '「' + query + '」' + (exactSearch() ? 'と完全に一致する' : 'に一致する') + 'セルはありません。';
  const kept = count > listed ? '先頭' + listed.toLocaleString('ja-JP') + '件まで表示' : '';
  const inFormula = formulaCount ? 'うち数式 ' + formulaCount.toLocaleString('ja-JP') + '件' : '';
  const details = [inFormula, kept].filter(Boolean).join('、');
  return (
    '「' +
    query +
    '」' +
    (exactSearch() ? '（完全一致）' : '') +
    ' ' +
    count.toLocaleString('ja-JP') +
    '件' +
    (details ? '（' + details + '）' : '')
  );
}
function exactSearch(): boolean {
  return ($('search-exact') as HTMLInputElement).checked;
}

function renderCellSearch(query: string, result: SearchResult) {
  const matches = result.matches.slice(0, cellSearchListLimit);
  $('search-summary').textContent = cellSearchSummary(query, result, matches.length);

  const rows: HTMLLIElement[] = [];
  const moreRow = el('li');
  moreRow.className = 'search-more';
  const moreButton = button('', () => {
    const first = rows.length;
    showPage();
    // Keep keyboard users in the list: move to the first newly shown result.
    rows[first]?.querySelector?.('button')?.focus();
  });
  moreRow.append(moreButton);
  function showPage() {
    const start = rows.length;
    rows.push(
      ...matches.slice(start, start + cellSearchPage).map((match, offset) => searchResultRow(match, start + offset)),
    );
    const rest = matches.length - rows.length;
    moreButton.textContent = `さらに表示（残り${rest.toLocaleString('ja-JP')}件）`;
    $('search-results').replaceChildren(...rows, ...(rest > 0 ? [moreRow] : []));
  }
  showPage();
  showMoreSearchResults = () => {
    if (rows.length >= matches.length) return false;
    showPage();
    return true;
  };
  $('cell-search').hidden = false;
  markCurrentSearchRow();
}

function searchResultRow(match: SearchMatch, index: number) {
  const row = el('li');
  const selectButton = button('', () => selectCellSearchMatch(index));
  selectButton.className = 'search-result';
  selectButton.dataset.index = String(index);
  const snippet = el('span', match.text);
  snippet.title = match.text;
  selectButton.append(el('strong', cellName(match.sheet, match.addr)));
  if (match.inFormula) {
    const kind = el('span', '数式');
    kind.className = 'search-kind';
    selectButton.append(kind);
    snippet.className = 'search-formula';
  }
  selectButton.append(snippet);
  row.append(selectButton);
  return row;
}

function selectCellSearchMatch(index: number) {
  const search = activeCellSearch;
  const match = search?.result.matches[index];
  if (!search || !match) return false;
  search.index = index;
  searchNavigation.render();
  // After going through the list from the box, the place before it is the history's step back.
  const settled = settleSearchBrowse();
  go(state(match.sheet, match.addr), { focusGrid: true, record: !settled });
  return true;
}

/**
 * Goes to a match from the box (↑↓, Enter): the sheet shows it while the list stays open and the focus and the query
 * stay in the box. These moves are not history; the place before them is, once the search is left.
 */
function browseCellSearchMatch(index: number): boolean {
  const search = activeCellSearch;
  const match = search?.result.matches[index];
  if (!search || !match) return false;
  search.home ??= snapshot();
  search.index = index;
  cellSearchBrowsing = true;
  try {
    go(state(match.sheet, match.addr), { record: false });
  } finally {
    cellSearchBrowsing = false;
  }
  markCurrentSearchRow();
  searchNavigation.render();
  return true;
}
/** Puts the place before going through the list into the back history; true when it did. */
function settleSearchBrowse(): boolean {
  const home = activeCellSearch?.home;
  if (!home) return false;
  activeCellSearch!.home = undefined;
  if (cellId(home.current.sheet, home.current.addr) === cellId(here().sheet, here().addr)) return false;
  pushHistory(nav.back, home);
  return true;
}
/** Marks the list's row of the current match, showing more of the list when it is further down. */
function markCurrentSearchRow() {
  const index = activeCellSearch?.index ?? -1;
  const rows = () => [...$('search-results').children].map(row => row.children[0] as HTMLElement | undefined);
  if (index >= 0)
    while (!rows().some(b => b?.dataset?.index === String(index)) && showMoreSearchResults?.()) {
      // Shows the next page.
    }
  for (const b of rows()) {
    if (b?.dataset?.index === undefined) continue;
    const current = b.dataset.index === String(index);
    b.setAttribute('aria-current', String(current));
    if (current) b.scrollIntoView?.({ block: 'nearest' });
  }
}
/** Ctrl+F with a search kept: the box gets its query back and the list opens again. */
function reopenCellSearch(): boolean {
  const search = activeCellSearch;
  if (!search) return false;
  $('address').value = search.query;
  renderCellSearch(search.query, search.result);
  return true;
}

function clearCellSearch() {
  activeCellSearch = null;
  closeCellSearch();
  searchNavigation.render();
}

// Internal grid jumps hide the list, but keep its results and position available for F3.
function closeCellSearch() {
  $('cell-search').hidden = true;
  $('search-results').replaceChildren();
}

function cellSearchNavigation(): SearchNavigationState | null {
  const search = activeCellSearch;
  if (!search) return null;
  return {
    kind: 'cell',
    query: search.query,
    index: search.index,
    total: search.result.count,
    wraps: true,
    move: step => stepCellSearch(step, selectCellSearchMatch),
  };
}

/**
 * Goes to the match after or before the current one. Past the last it comes round to the first, as Excel's Find Next
 * does, and says so once there; before the first it comes round to the last.
 */
function stepCellSearch(step: -1 | 1, goTo: (index: number) => boolean): boolean {
  const search = activeCellSearch;
  const total = search?.result.matches.length ?? 0;
  if (!search || !total) return false;
  const from = search.index;
  const next = from < 0 ? (step > 0 ? 0 : total - 1) : (from + step + total) % total;
  if (!goTo(next)) return false;
  if (from >= 0 && total > 1 && (step > 0 ? next < from : next > from))
    reportStatus(step > 0 ? '最後の一致の次は、最初の一致に戻りました' : '最初の一致の前は、最後の一致に戻りました');
  return true;
}
