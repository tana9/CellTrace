'use strict';

/** The detail panel's width kept between visits; NaN when none is saved. */
function detailWidthStore() {
  const setting = localSetting('celltrace.detailWidth');
  return {
    load: () => Number(setting.load() ?? NaN),
    save: (width: number) => setting.save(String(width)),
  };
}

const detailWidths = { initial: 330, min: 260, max: 720 };

// The saved width when it is usable, capped at the maximum; otherwise the initial width.
function startingDetailWidth(saved: number) {
  return Number.isFinite(saved) && saved >= detailWidths.min ? Math.min(saved, detailWidths.max) : detailWidths.initial;
}

// The width a splitter key asks for, or undefined for other keys. Left widens the detail panel.
function splitterKeyWidth(key: string, width: number, limit: number): number | undefined {
  const keyWidths: Partial<Record<string, number>> = {
    ArrowLeft: width + 24,
    ArrowRight: width - 24,
    Home: detailWidths.min,
    End: limit,
  };
  return keyWidths[key];
}

function installPanelSplitter(layout: HTMLElement, handle: HTMLElement, detail: HTMLElement) {
  const { initial: initialWidth, min: minWidth, max: maxWidth } = detailWidths,
    minSheetWidth = 345,
    gutter = 16;
  const store = detailWidthStore();
  let preferred = startingDetailWidth(store.load());
  // The stylesheet also clamps the width to the window, so a saved width can be applied before layout.
  if (preferred !== initialWidth) layout.style.setProperty('--detail-width', preferred + 'px');
  let drag: { id: number; x: number; width: number } | null = null;
  const limit = () => Math.max(minWidth, Math.min(maxWidth, layout.clientWidth - gutter - minSheetWidth));
  const bound = (value: number) => Math.max(minWidth, Math.min(limit(), Math.round(value)));
  function setWidth(value: number) {
    preferred = bound(value);
    layout.style.setProperty('--detail-width', preferred + 'px');
    refreshAria();
    if (!drag) save();
  }
  function save() {
    store.save(preferred);
  }
  function refreshAria() {
    handle.setAttribute('aria-valuemax', String(limit()));
    handle.setAttribute('aria-valuenow', String(bound(preferred)));
  }
  handle.addEventListener('pointerdown', e => {
    if (e.button !== 0 || !e.isPrimary) return;
    e.preventDefault();
    handle.focus({ preventScroll: true });
    handle.setPointerCapture(e.pointerId);
    drag = { id: e.pointerId, x: e.clientX, width: detail.getBoundingClientRect().width };
    layout.classList.add('resizing');
  });
  handle.addEventListener('pointermove', e => {
    if (e.pointerId === drag?.id) setWidth(drag.width + drag.x - e.clientX);
  });
  for (const event of ['pointerup', 'pointercancel', 'lostpointercapture'] as const)
    handle.addEventListener(event, e => {
      if (e.pointerId !== drag?.id) return;
      drag = null;
      save();
      layout.classList.remove('resizing');
    });
  handle.addEventListener('dblclick', () => setWidth(initialWidth));
  handle.addEventListener('keydown', e => {
    const next = splitterKeyWidth(e.key, detail.getBoundingClientRect().width, limit());
    if (next === undefined) return;
    e.preventDefault();
    setWidth(next);
  });
  globalThis.addEventListener?.('resize', refreshAria);
}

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
