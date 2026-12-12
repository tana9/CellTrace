'use strict';
// The opt-in formula pattern review: turning it on, asking the app to scan, and receiving the findings.

const formulaResults = new FormulaResultsPanel(target => go(state(target.sheet, target.addr), { focusGrid: true }));

/** A new workbook starts with the review off, or on with its findings already in hand, as a report saved with them. */
function resetReview(withFindings: boolean) {
  review.enabled = review.ready = withFindings;
  review.pending = false;
}
function openReviewCell(target: CellKey) {
  go(target, { focusGrid: true });
}
function setFormulaReview(enabled: boolean): void {
  if (book.reportMode) return;
  review.enabled = enabled;
  if (enabled && !review.ready && !review.pending) {
    review.pending = true;
    if (!requestFormulaReview()) {
      receiveFormulaReview(book.revision, null);
      return;
    }
  }
  updateCheckStatus();
  refreshFormulaListReview();
  render();
}
/** Asks the app to scan the workbook; false when the page runs outside the app. */
function requestFormulaReview(): boolean {
  const bridge =
    typeof window === 'undefined'
      ? undefined
      : (window as unknown as { chrome?: { webview?: ViewerBridge } }).chrome?.webview;
  bridge?.postMessage(ViewerCommand.FormulaReview);
  return bridge !== undefined;
}
/** The app's answer to the review request; null when the scan failed. */
function receiveFormulaReview(revision: number, response: readonly FormulaReviewResponse[] | null): void {
  if (revision !== book.revision || !review.pending) return;
  review.pending = false;
  if (response === null) showFormulaReviewFailed();
  else {
    storeFormulaReview(response);
    review.ready = true;
    updateCheckStatus();
  }
  refreshFormulaListReview();
  render();
}
function storeFormulaReview(response: readonly FormulaReviewResponse[]) {
  for (const { name, findings } of response) {
    const marks = book.sheets.get(norm(name))?.reviewByAddress;
    for (const finding of findings) marks?.set(finding.address, finding);
  }
}
function showFormulaReviewFailed() {
  review.enabled = false;
  formulaResults.updatePatterns(book.sheets.values(), false, false);
  ($('review-enabled') as HTMLInputElement).checked = false;
  $('check-status').textContent = 'チェックできませんでした。もう一度お試しください。';
}
function updateCheckStatus(): void {
  formulaResults.updatePatterns(book.sheets.values(), review.enabled, review.ready);
  const count = review.ready ? [...book.sheets.values()].reduce((n, s) => n + s.reviewByAddress.size, 0) : 0;
  $('check-status').textContent = !review.enabled
    ? ''
    : review.pending
      ? 'チェック中…'
      : count
        ? '要確認 ' + count + '件'
        : '数式のずれの候補はありません。';
}
$('formula-results-open').addEventListener('click', () => {
  if (nav.current) formulaResults.toggle(book.sheets.values());
});
$('review-enabled').addEventListener('change', () =>
  setFormulaReview(($('review-enabled') as HTMLInputElement).checked),
);
