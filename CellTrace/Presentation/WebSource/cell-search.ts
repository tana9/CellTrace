'use strict';

interface SearchMatch extends CellKey {
  text: string;
}
interface SearchResult {
  matches: SearchMatch[];
  count: number;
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
  if (!needle) return { matches: [], count: 0 };
  const order = [...orderedSheets];
  const first = order.findIndex(sheet => sheet.name === preferredSheet);
  if (first > 0) order.unshift(...order.splice(first, 1));
  const matches: SearchMatch[] = [];
  let count = 0;
  for (const sheet of order)
    for (const cell of sheet.cells) {
      if (cell.value == null || cell.valueState === 'missingCache') continue;
      const text = showValue(cell);
      // Numbers and dates match their shown form ("11,240") and their saved value ("11240").
      const raw = cell.valueType === 'Text' ? '' : cell.value;
      if (!foldSearchText(text).includes(needle) && !(raw && foldSearchText(raw).includes(needle))) continue;
      count++;
      if (matches.length < cellSearchLimit) matches.push({ sheet: sheet.name, addr: cell.address, text });
    }
  return { matches, count };
}

function renderCellSearch(query: string, result: SearchResult, select: (match: SearchMatch) => void) {
  const { matches, count } = result;
  $('search-summary').textContent = count
    ? '「' +
      query +
      '」 ' +
      count.toLocaleString('ja-JP') +
      '件' +
      (count > matches.length ? '（先頭' + matches.length + '件）' : '')
    : '「' + query + '」に一致するセルはありません。';
  $('search-results').replaceChildren(
    ...matches.map(match => {
      const row = el('li');
      const selectButton = button('', () => select(match));
      selectButton.className = 'search-result';
      const snippet = el('span', match.text);
      snippet.title = match.text;
      selectButton.append(el('strong', id(match.sheet, match.addr)), snippet);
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
