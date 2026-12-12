'use strict';

/** Names the workbook in the tab and in a banner above the viewer. */
function showReportTitle(name: string, welcome: HTMLElement) {
  document.title = name + ' | CellTrace';
  const banner = el('header');
  banner.className = 'report-banner';
  banner.append(el('strong', name), el('span', 'CellTrace · 閲覧用HTML'));
  welcome.before(banner);
}

/** How many steps of the reference tree a report chosen to open on a cell shows at first. */
const reportOpenDepth = 3;
/** Opens the report on the cell it was saved from, with the cells it rests on shown a few steps deep. */
function openOnCell(cell: ReportStartCell) {
  if (!book.sheets.has(norm(cell.sheet))) return;
  go(state(cell.sheet, cell.address), { setOrigin: true, record: false });
  nav.traceView.openDepth = reportOpenDepth;
  nav.mode = 'trace';
  render();
}

function startInteractiveReport() {
  const data = $('celltrace-report-data');
  const welcome = $('welcome');
  const message = el('p', '操作できるHTMLを読み込めませんでした。');
  try {
    const payload = JSON.parse(data.textContent ?? '') as InteractiveReportPayload;
    data.remove();
    showReportTitle(payload.workbook.fileName, welcome);
    loadWorkbook(payload.workbook, 0, { includeReview: payload.includeReview });
    if (payload.startCell) openOnCell(payload.startCell);
  } catch {
    $('workspace').hidden = true;
    welcome.replaceChildren(message);
    welcome.hidden = false;
  }
}

startInteractiveReport();
