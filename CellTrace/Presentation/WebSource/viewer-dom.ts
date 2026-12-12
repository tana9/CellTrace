'use strict';
// Small DOM helpers shared by the viewer scripts: finding elements, creating them and reading scroll positions.

interface ViewerElements {
  [id: string]: HTMLElement;
  address: HTMLInputElement;
  grid: HTMLTableElement;
  back: HTMLButtonElement;
  forward: HTMLButtonElement;
  'history-toggle': HTMLButtonElement;
  origin: HTMLButtonElement;
}
function $<K extends string>(id: K): ViewerElements[K] {
  const node = document.getElementById(id);
  if (!node) throw Error('Missing viewer element: ' + id);
  return node as ViewerElements[K];
}
function el<K extends keyof HTMLElementTagNameMap>(tag: K, s?: string): HTMLElementTagNameMap[K] {
  const n = document.createElement(tag);
  if (s !== undefined) n.textContent = s;
  return n;
}
function button(s: string, f: () => void) {
  const b = el('button', s);
  b.type = 'button';
  b.addEventListener('click', f);
  return b;
}

/**
 * Shows a message in the status line and has screen readers read it. The status line also shows the grid's
 * visible range, which is written there directly so it is not read out on every move.
 */
function reportStatus(message: string) {
  $('status').textContent = message;
  $('status-announcement').textContent = message;
}

/**
 * A setting kept between visits. Storage can be missing or blocked (a saved report opened from a file); the
 * setting then lasts for this session only.
 */
function localSetting(key: string) {
  const storage = (() => {
    try {
      return globalThis.localStorage ?? null;
    } catch {
      return null;
    }
  })();
  return {
    load: (): string | null => storage?.getItem(key) ?? null,
    save(value: string) {
      try {
        storage?.setItem(key, value);
      } catch {
        /* full or blocked storage: keep the value for this session only */
      }
    },
    clear() {
      try {
        storage?.removeItem?.(key);
      } catch {
        /* blocked storage: nothing was kept */
      }
    },
  };
}

function readScroll(element: Element | null): ScrollPosition {
  return { top: element?.scrollTop ?? 0, left: element?.scrollLeft ?? 0 };
}
function setScroll(element: Element | null, pos: ScrollPosition) {
  if (element) {
    element.scrollTop = pos.top;
    element.scrollLeft = pos.left;
  }
}

/**
 * Follows one pointer dragging a handle: start notes where the drag began, move gets each position after it, and
 * end runs once it lets go. While it drags, the marked element carries the class, so the page can show it.
 * Returns whether a drag is under way.
 */
function trackHandleDrag<T>(
  handle: HTMLElement,
  marked: { element: HTMLElement; className: string },
  start: (e: PointerEvent) => T,
  move: (e: PointerEvent, from: T) => void,
  end: () => void = () => {},
): () => boolean {
  let drag: { id: number; from: T } | null = null;
  handle.addEventListener('pointerdown', e => {
    if (e.button !== 0 || !e.isPrimary) return;
    e.preventDefault();
    handle.focus({ preventScroll: true });
    handle.setPointerCapture(e.pointerId);
    drag = { id: e.pointerId, from: start(e) };
    marked.element.classList.add(marked.className);
  });
  handle.addEventListener('pointermove', e => {
    if (e.pointerId === drag?.id) move(e, drag.from);
  });
  for (const event of ['pointerup', 'pointercancel', 'lostpointercapture'] as const)
    handle.addEventListener(event, e => {
      if (e.pointerId !== drag?.id) return;
      drag = null;
      marked.element.classList.remove(marked.className);
      end();
    });
  return () => drag !== null;
}
