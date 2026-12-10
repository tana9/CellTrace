'use strict';

/**
 * The detail panel's width kept between visits. Storage can be missing or blocked (a saved report opened from
 * a file); the width then just resets.
 */
function detailWidthStore() {
  const storageKey = 'celltrace.detailWidth';
  const storage = (() => {
    try {
      return globalThis.localStorage ?? null;
    } catch {
      return null;
    }
  })();
  return {
    load: () => Number(storage?.getItem(storageKey)),
    save(width: number) {
      try {
        storage?.setItem(storageKey, String(width));
      } catch {
        /* full or blocked storage: keep the width for this session only */
      }
    },
  };
}

function installPanelSplitter(layout: HTMLElement, handle: HTMLElement, detail: HTMLElement) {
  const initialWidth = 330,
    minWidth = 260,
    maxWidth = 720,
    minSheetWidth = 345,
    gutter = 16;
  const store = detailWidthStore();
  const saved = store.load();
  let preferred = Number.isFinite(saved) && saved >= minWidth ? Math.min(saved, maxWidth) : initialWidth;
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
    const width = detail.getBoundingClientRect().width;
    const keyWidths: Partial<Record<string, number>> = {
      ArrowLeft: width + 24,
      ArrowRight: width - 24,
      Home: minWidth,
      End: limit(),
    };
    const next = keyWidths[e.key];
    if (next === undefined) return;
    e.preventDefault();
    setWidth(next);
  });
  globalThis.addEventListener?.('resize', refreshAria);
}
