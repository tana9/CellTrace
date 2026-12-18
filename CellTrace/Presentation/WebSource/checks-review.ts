'use strict';
// The opt-in formula pattern review: turning it on from the formula list, asking the app to scan, and receiving
// the findings.

/** A new workbook starts with the review off, as the app shows it; a report has its findings in hand already. */
function resetReview(withFindings: boolean) {
  review.enabled = false;
  review.ready = withFindings;
  review.pending = review.failed = false;
}
function openReviewCell(target: CellKey) {
  go(target, { focusGrid: true });
}
function setFormulaReview(enabled: boolean): void {
  // A report cannot scan again: it shows the findings it was saved with.
  if (book.reportMode && !review.ready) return;
  review.enabled = enabled;
  review.failed = false;
  if (enabled && !review.ready && !review.pending) {
    review.pending = true;
    if (!requestFormulaReview()) {
      receiveFormulaReview(book.revision, null);
      return;
    }
  }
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
  if (response === null) {
    review.enabled = false;
    review.failed = true;
  } else {
    storeFormulaReview(response);
    review.ready = true;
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
$('review-enabled').addEventListener('change', () =>
  setFormulaReview(($('review-enabled') as HTMLInputElement).checked),
);
