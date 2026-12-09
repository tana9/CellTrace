'use strict';

interface InteractiveReportPayload {
  workbook: WorkbookDto;
  includeReview: boolean;
}

function startInteractiveReport() {
  const data = $('celltrace-report-data');
  const welcome = $('welcome');
  const message = el('p', '操作できるHTMLを読み込めませんでした。');
  try {
    const payload = JSON.parse(data.textContent ?? '') as InteractiveReportPayload;
    data.remove();
    const name = payload.workbook.fileName;
    document.title = name + ' | CellTrace';
    const banner = el('header');
    banner.className = 'report-banner';
    banner.append(el('strong', name), el('span', 'CellTrace · 閲覧用HTML'));
    welcome.before(banner);
    loadWorkbook(payload.workbook, 0, { includeReview: payload.includeReview });
  } catch {
    $('workspace').hidden = true;
    welcome.replaceChildren(message);
    welcome.hidden = false;
  }
}

startInteractiveReport();
