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

const cellSearchLimit = 80;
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
  const shown = count > matches.length ? '先頭' + matches.length + '件' : '';
  const inFormula = formulaCount ? 'うち数式 ' + formulaCount.toLocaleString('ja-JP') + '件' : '';
  const details = [inFormula, shown].filter(Boolean).join('、');
  $('search-summary').textContent = count
    ? '「' + query + '」 ' + count.toLocaleString('ja-JP') + '件' + (details ? '（' + details + '）' : '')
    : '「' + query + '」に一致するセルはありません。';
  $('search-results').replaceChildren(
    ...matches.map(match => {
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
    }),
  );
  $('cell-search').hidden = false;
}

function closeCellSearch() {
  $('cell-search').hidden = true;
  $('search-results').replaceChildren();
}
