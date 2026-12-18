'use strict';

/** Names the workbook in the tab and in a banner above the viewer, which says too what the app window's header says. */
function showReportTitle(name: string, welcome: HTMLElement) {
  document.title = name + ' | CellTrace';
  const banner = el('header');
  banner.className = 'report-banner';
  const note = el('span', 'CellTrace · 閲覧用HTML · 読み取り専用 · 再計算なし');
  note.title = 'Excelの起動、数式の再計算、外部参照の更新は行いません。';
  banner.append(el('strong', name), note);
  welcome.before(banner);
}

function startInteractiveReport() {
  const data = $('celltrace-report-data');
  const welcome = $('welcome');
  const message = el('p', '操作できるHTMLを読み込めませんでした。');
  try {
    const payload = JSON.parse(data.textContent ?? '') as InteractiveReportPayload;
    data.remove();
    showReportTitle(payload.workbook.fileName, welcome);
    loadWorkbook(payload.workbook, 0, true);
  } catch {
    $('workspace').hidden = true;
    welcome.replaceChildren(message);
    welcome.hidden = false;
  }
}

startInteractiveReport();
