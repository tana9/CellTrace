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

// Results are listed a page at a time; at most cellSearchLimit are kept, while all matches are counted.
const cellSearchPage = 80;
const cellSearchLimit = 2000;
const foldSearchText = (text: string) =>
  String(text ?? '')
    .normalize('NFKC')
    .toLocaleLowerCase('ja-JP');

function searchWorkbookCells(
  query: string,
  orderedSheets: Iterable<SheetDto>,
  preferredSheet: string,
  showValue: (cell: CellDto) => string,
): SearchResult {
  const needle = foldSearchText(query).trim();
  if (!needle) return { matches: [], count: 0, formulaCount: 0 };
  const order = [...orderedSheets];
  const first = order.findIndex(sheet => sheet.name === preferredSheet);
  if (first > 0) order.unshift(...order.splice(first, 1));
  const matches: SearchMatch[] = [];
  let count = 0,
    formulaCount = 0;
  for (const sheet of order)
    for (const cell of sheet.cells) {
      const inValue = valueMatches(cell, needle, showValue);
      // Formulas match their text, so "VLOOKUP" or a sheet or defined name finds the cells that use it.
      const inFormula = !inValue && !!cell.formula && foldSearchText(cell.formula).includes(needle);
      if (!inValue && !inFormula) continue;
      count++;
      if (inFormula) formulaCount++;
      if (matches.length < cellSearchLimit)
        matches.push({
          sheet: sheet.name,
          addr: cell.address,
          text: inFormula ? cell.formula! : showValue(cell),
          inFormula,
        });
    }
  return { matches, count, formulaCount };
}

function valueMatches(cell: CellDto, needle: string, showValue: (cell: CellDto) => string) {
  if (cell.value == null || cell.valueState === 'missingCache') return false;
  if (foldSearchText(showValue(cell)).includes(needle)) return true;
  // Numbers and dates also match their saved value ("11240" as well as the shown "11,240").
  return cell.valueType !== 'Text' && foldSearchText(cell.value).includes(needle);
}

function renderCellSearch(query: string, result: SearchResult, select: (match: SearchMatch) => void) {
  const { matches, count, formulaCount } = result;
  const kept = count > matches.length ? '先頭' + matches.length.toLocaleString('ja-JP') + '件まで表示' : '';
  const inFormula = formulaCount ? 'うち数式 ' + formulaCount.toLocaleString('ja-JP') + '件' : '';
  const details = [inFormula, kept].filter(Boolean).join('、');
  $('search-summary').textContent = count
    ? '「' + query + '」 ' + count.toLocaleString('ja-JP') + '件' + (details ? '（' + details + '）' : '')
    : '「' + query + '」に一致するセルはありません。';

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
    rows.push(...matches.slice(rows.length, rows.length + cellSearchPage).map(match => searchResultRow(match, select)));
    const rest = matches.length - rows.length;
    moreButton.textContent = `さらに表示（残り${rest.toLocaleString('ja-JP')}件）`;
    $('search-results').replaceChildren(...rows, ...(rest > 0 ? [moreRow] : []));
  }
  showPage();
  $('cell-search').hidden = false;
}

function searchResultRow(match: SearchMatch, select: (match: SearchMatch) => void) {
  const row = el('li');
  const selectButton = button('', () => select(match));
  selectButton.className = 'search-result';
  const snippet = el('span', match.text);
  snippet.title = match.text;
  selectButton.append(el('strong', id(match.sheet, match.addr)));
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

function closeCellSearch() {
  $('cell-search').hidden = true;
  $('search-results').replaceChildren();
}
