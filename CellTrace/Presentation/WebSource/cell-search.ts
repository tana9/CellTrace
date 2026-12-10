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
let activeCellSearch: { query: string; result: SearchResult; index: number } | null = null;
const foldSearchText = (text: string) => text.normalize('NFKC').toLowerCase();

function searchWorkbookCells(
  query: string,
  orderedSheets: Iterable<SheetDto>,
  preferredSheet: string,
  showValue: (cell: CellDto) => string,
): SearchResult {
  const needle = foldSearchText(query).trim();
  if (!needle) return { matches: [], count: 0, formulaCount: 0 };
  const matches: SearchMatch[] = [];
  let formulaCount = 0;
  for (const sheet of preferredSheetFirst(orderedSheets, preferredSheet))
    for (const cell of sheet.cells) {
      const inValue = valueMatches(cell, needle, showValue);
      // Formulas match their text, so "VLOOKUP" or a sheet or defined name finds the cells that use it.
      const inFormula = !inValue && !!cell.formula && foldSearchText(cell.formula).includes(needle);
      if (!inValue && !inFormula) continue;
      if (inFormula) formulaCount++;
      matches.push({
        sheet: sheet.name,
        addr: cell.address,
        text: inFormula ? cell.formula! : showValue(cell),
        inFormula,
      });
    }
  return { matches, count: matches.length, formulaCount };
}

/** The sheets in workbook order, but starting with the current one. */
function preferredSheetFirst(sheets: Iterable<SheetDto>, preferred: string): SheetDto[] {
  const order = [...sheets];
  const first = order.findIndex(sheet => sheet.name === preferred);
  if (first > 0) order.unshift(...order.splice(first, 1));
  return order;
}

function valueMatches(cell: CellDto, needle: string, showValue: (cell: CellDto) => string) {
  if (cell.value == null || cell.valueState === 'missingCache') return false;
  const shown = showValue(cell);
  if (foldSearchText(shown).includes(needle)) return true;
  // Numbers and dates also match their saved value ("11240" as well as the shown "11,240").
  return cell.valueType !== 'Text' && cell.value !== shown && foldSearchText(cell.value).includes(needle);
}

function startCellSearch(query: string, result: SearchResult) {
  activeCellSearch = { query, result, index: -1 };
  renderCellSearch(query, result);
  searchNavigation.render();
}

function cellSearchSummary(query: string, { count, formulaCount }: SearchResult, listed: number): string {
  if (!count) return '「' + query + '」に一致するセルはありません。';
  const kept = count > listed ? '先頭' + listed.toLocaleString('ja-JP') + '件まで表示' : '';
  const inFormula = formulaCount ? 'うち数式 ' + formulaCount.toLocaleString('ja-JP') + '件' : '';
  const details = [inFormula, kept].filter(Boolean).join('、');
  return '「' + query + '」 ' + count.toLocaleString('ja-JP') + '件' + (details ? '（' + details + '）' : '');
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
  $('cell-search').hidden = false;
}

function searchResultRow(match: SearchMatch, index: number) {
  const row = el('li');
  const selectButton = button('', () => selectCellSearchMatch(index));
  selectButton.className = 'search-result';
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
  go(state(match.sheet, match.addr), { focusGrid: true });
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
    move: step => selectCellSearchMatch(search.index + step),
  };
}
