'use strict';
// The chain of references between the selected cell and a pinned cell, in whichever direction it runs.

const pathSearchLimit = 5_000;

/** The formula cells a reference covers: the cell itself, or a range's cells that hold formulas. */
function* formulaCellsIn(ref: SheetRange): Generator<CellKey, void, undefined> {
  if (ref.r1 === ref.r2 && ref.c1 === ref.c2) {
    const addr = a1(ref.r1, ref.c1);
    if (book.index.has(cellId(ref.sheet, addr))) yield state(ref.sheet, addr);
    return;
  }
  const sheet = book.sheets.get(norm(ref.sheet));
  for (const item of rangeValueCells(sheet, ref)) if (item.formula) yield state(sheet!.name, item.address);
}

/**
 * The shortest chain from `source` to `result`, each cell referred to by the next; null when the result does not
 * come from the source, and 'limit' when the search stopped before it could tell.
 */
function referencePath(result: CellKey, source: CellKey): CellKey[] | null | 'limit' {
  const target = pt(source.addr);
  if (!target) return null;
  const targetSheet = norm(source.sheet);
  const previous = new Map<CellId, CellKey | null>([[cellId(result.sheet, result.addr), null]]);
  let level: CellKey[] = [result];
  while (level.length) {
    const next: CellKey[] = [];
    for (const key of level) {
      for (const ref of book.index.get(cellId(key.sheet, key.addr))?.refs ?? []) {
        if (ref.literal != null) continue;
        if (norm(ref.sheet) === targetSheet && includes(ref, target)) return chainFrom(source, key, previous);
        for (const child of formulaCellsIn(ref)) {
          const id = cellId(child.sheet, child.addr);
          if (previous.has(id)) continue;
          previous.set(id, key);
          if (previous.size > pathSearchLimit) return 'limit';
          next.push(child);
        }
      }
    }
    level = next;
  }
  return null;
}
function chainFrom(source: CellKey, last: CellKey, previous: ReadonlyMap<CellId, CellKey | null>): CellKey[] {
  const chain = [source];
  for (let key: CellKey | null | undefined = last; key; key = previous.get(cellId(key.sheet, key.addr)))
    chain.push(key);
  return chain;
}

/** How the pinned cell and the selected cell are connected, with each cell on the way as a link. */
function pinnedPath(pinned: CellKey, current: CellKey): HTMLElement | null {
  if (pinned.sheet === current.sheet && pinned.addr === current.addr) return null;
  const toCurrent = referencePath(current, pinned);
  const fromCurrent = Array.isArray(toCurrent) ? null : referencePath(pinned, current);
  const box = el('div');
  box.className = 'pin-path';
  const chain = Array.isArray(toCurrent) ? toCurrent : Array.isArray(fromCurrent) ? fromCurrent : null;
  if (!chain) {
    box.textContent =
      toCurrent === 'limit' || fromCurrent === 'limit'
        ? '参照が多いため、選択中のセルとの経路を探しきれませんでした'
        : '選択中のセルと参照のつながりなし';
    return box;
  }
  const steps = chain.length - 1;
  box.append(el('span', (chain === toCurrent ? '選択中のセルの参照元' : '選択中のセルの影響先') + `（${steps}段）: `));
  chain.forEach((key, i) => {
    if (i) box.append(el('span', ' → '));
    const name = cellName(key.sheet, key.addr);
    const isCurrent = key.sheet === current.sheet && key.addr === current.addr;
    box.append(isCurrent ? el('span', name) : button(name, () => go(key, { focusGrid: true })));
  });
  return box;
}
