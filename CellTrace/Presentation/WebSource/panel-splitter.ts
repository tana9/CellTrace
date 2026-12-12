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
 * The boundary between the sheet and the formula list below it. Dragging it up gives the list more rows;
 * the sheet keeps at least a few. The height is kept between visits.
 */
function installFormulaDockSplitter(layout: HTMLElement, handle: HTMLElement) {
  const { initial, min } = formulaDockHeights,
    minSheetHeight = 160,
    // The page around the sheet and the list: toolbar, sheet bar and tabs, the list's filters and pager.
    chrome = 385;
  const setting = localSetting('celltrace.formulaDockHeight');
  const limit = () => Math.max(min, (globalThis.innerHeight ?? 900) - chrome - minSheetHeight);
  const bound = (value: number) => Math.max(min, Math.min(limit(), Math.round(value)));
  const saved = Number(setting.load() ?? NaN);
  let height = Number.isFinite(saved) && saved >= min ? saved : initial;
  let drag: { id: number; y: number; height: number } | null = null;
  function apply() {
    layout.style.setProperty('--formula-dock', bound(height) + 'px');
    handle.setAttribute('aria-valuemax', String(limit()));
    handle.setAttribute('aria-valuenow', String(bound(height)));
  }
  function setHeight(value: number) {
    height = bound(value);
    apply();
    if (!drag) setting.save(String(height));
  }
  handle.addEventListener('pointerdown', e => {
    if (e.button !== 0 || !e.isPrimary) return;
    e.preventDefault();
    handle.focus({ preventScroll: true });
    handle.setPointerCapture(e.pointerId);
    drag = { id: e.pointerId, y: e.clientY, height: bound(height) };
    layout.classList.add('resizing-dock');
  });
  handle.addEventListener('pointermove', e => {
    if (e.pointerId === drag?.id) setHeight(drag.height + drag.y - e.clientY);
  });
  for (const event of ['pointerup', 'pointercancel', 'lostpointercapture'] as const)
    handle.addEventListener(event, e => {
      if (e.pointerId !== drag?.id) return;
      drag = null;
      setting.save(String(height));
      layout.classList.remove('resizing-dock');
    });
  handle.addEventListener('dblclick', () => setHeight(initial));
  handle.addEventListener('keydown', e => {
    const next = dockSplitterKeyHeight(e.key, bound(height), limit());
    if (next === undefined) return;
    e.preventDefault();
    setHeight(next);
  });
  globalThis.addEventListener?.('resize', apply);
  apply();
}
