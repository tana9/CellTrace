'use strict';
// The boundary between the sheet and the detail panel: dragging it or its keys set the panel's width.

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
  const limit = () => Math.max(minWidth, Math.min(maxWidth, layout.clientWidth - gutter - minSheetWidth));
  const bound = (value: number) => Math.max(minWidth, Math.min(limit(), Math.round(value)));
  function setWidth(value: number) {
    preferred = bound(value);
    layout.style.setProperty('--detail-width', preferred + 'px');
    refreshAria();
    if (!dragging()) save();
  }
  function save() {
    store.save(preferred);
  }
  function refreshAria() {
    handle.setAttribute('aria-valuemax', String(limit()));
    handle.setAttribute('aria-valuenow', String(bound(preferred)));
  }
  const dragging = trackHandleDrag(
    handle,
    { element: layout, className: 'resizing' },
    e => ({ x: e.clientX, width: detail.getBoundingClientRect().width }),
    (e, from) => setWidth(from.width + from.x - e.clientX),
    save,
  );
  handle.addEventListener('dblclick', () => setWidth(initialWidth));
  handle.addEventListener('keydown', e => {
    const next = splitterKeyWidth(e.key, detail.getBoundingClientRect().width, limit());
    if (next === undefined) return;
    e.preventDefault();
    setWidth(next);
  });
  globalThis.addEventListener?.('resize', refreshAria);
}
