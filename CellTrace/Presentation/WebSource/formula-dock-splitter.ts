'use strict';
// The boundary between the sheet and the formula list below it: dragging it or its keys set the list's height.

const formulaDockHeights = { initial: 260, min: 120, step: 24 };

/** The height a dock splitter key asks for, or undefined for other keys. Up raises the list. */
function dockSplitterKeyHeight(key: string, height: number, limit: number): number | undefined {
  const keyHeights: Partial<Record<string, number>> = {
    ArrowUp: height + formulaDockHeights.step,
    ArrowDown: height - formulaDockHeights.step,
    Home: formulaDockHeights.min,
    End: limit,
  };
  return keyHeights[key];
}

/**
 * The list's height until one is chosen: a third of what the sheet and the list share, so a tall window shows
 * more lines, and never less than the initial height.
 */
function defaultFormulaDockHeight(shared: number): number {
  return Math.max(formulaDockHeights.initial, Math.round(shared / 3));
}

/** Sizes the list below the sheet again once it is shown; set by installFormulaDockSplitter. */
let refreshFormulaDock = () => {};

/**
 * The boundary between the sheet and the formula list below it. Dragging it up gives the list more rows;
 * the sheet keeps at least a few. A chosen height is kept between visits; until then, and after a double
 * click, the list follows the window's height.
 */
function installFormulaDockSplitter(layout: HTMLElement, handle: HTMLElement) {
  const { min } = formulaDockHeights,
    minSheetHeight = 160,
    // Before the page is laid out: the page around the sheet and the list, from header to the list's filters.
    chrome = 275;
  const setting = localSetting('celltrace.formulaDockHeight');
  // The sheet and the list share the height left to them, which they fill to the window's bottom edge.
  const shared = () => {
    const measured = layout.classList.contains('formula-docked')
      ? $('sheet-scroll').clientHeight + $('formula-list-scroll').clientHeight
      : 0;
    return measured > 0 ? measured : (globalThis.innerHeight ?? 900) - chrome;
  };
  const limit = () => Math.max(min, shared() - minSheetHeight);
  const bound = (value: number) => Math.max(min, Math.min(limit(), Math.round(value)));
  const saved = Number(setting.load() ?? NaN);
  let chosen: number | null = Number.isFinite(saved) && saved >= min ? saved : null;
  const height = () => bound(chosen ?? defaultFormulaDockHeight(shared()));
  let drag: { id: number; y: number; height: number } | null = null;
  function apply() {
    layout.style.setProperty('--formula-dock', height() + 'px');
    handle.setAttribute('aria-valuemax', String(limit()));
    handle.setAttribute('aria-valuenow', String(height()));
    // The sheet above gives up or takes the height: it draws as many rows as now fit.
    if (layout.classList.contains('formula-docked')) resizeCurrentGrid();
  }
  refreshFormulaDock = apply;
  function setHeight(value: number) {
    chosen = bound(value);
    apply();
    if (!drag) setting.save(String(chosen));
  }
  handle.addEventListener('pointerdown', e => {
    if (e.button !== 0 || !e.isPrimary) return;
    e.preventDefault();
    handle.focus({ preventScroll: true });
    handle.setPointerCapture(e.pointerId);
    drag = { id: e.pointerId, y: e.clientY, height: height() };
    layout.classList.add('resizing-dock');
  });
  handle.addEventListener('pointermove', e => {
    if (e.pointerId === drag?.id) setHeight(drag.height + drag.y - e.clientY);
  });
  for (const event of ['pointerup', 'pointercancel', 'lostpointercapture'] as const)
    handle.addEventListener(event, e => {
      if (e.pointerId !== drag?.id) return;
      drag = null;
      if (chosen !== null) setting.save(String(chosen));
      layout.classList.remove('resizing-dock');
    });
  // Back to following the window.
  handle.addEventListener('dblclick', () => {
    chosen = null;
    setting.clear();
    apply();
  });
  handle.addEventListener('keydown', e => {
    const next = dockSplitterKeyHeight(e.key, height(), limit());
    if (next === undefined) return;
    e.preventDefault();
    setHeight(next);
  });
  globalThis.addEventListener?.('resize', apply);
  apply();
}
