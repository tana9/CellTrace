'use strict';
// The reverse index of references: which formulas refer to a given cell.

// Store each distinct rectangle once, no matter how many columns it spans. The row tree puts a rectangle
// at the first midpoint it crosses, so a point query only visits one branch. Equal rectangles share owners.
interface DependentEntry {
  range: Bounds;
  owners: IndexedFormula[];
}
interface DependentRowNode {
  left?: DependentRowNode;
  right?: DependentRowNode;
  entries?: DependentEntry[];
}
type DependentIndex = Map<string, DependentRowNode>;
const lastExcelRow = 1_048_576;
const lastExcelColumn = 16_384;

function addDependent(node: DependentRowNode, entry: DependentEntry, low = 1, high = lastExcelRow): void {
  const middle = (low + high) >>> 1;
  if (entry.range.r2 < middle) addDependent((node.left ??= {}), entry, low, middle - 1);
  else if (entry.range.r1 > middle) addDependent((node.right ??= {}), entry, middle + 1, high);
  else (node.entries ??= []).push(entry);
}

/** The index of the open workbook, built on first use. */
function dependentIndex(): DependentIndex {
  return (book.dependents ??= buildDependentIndex(book.index.values()));
}

function buildDependentIndex(formulas: Iterable<IndexedFormula>): DependentIndex {
  const index: DependentIndex = new Map();
  for (const [sheet, entries] of groupDependents(formulas)) {
    const root: DependentRowNode = {};
    for (const entry of entries.values()) addDependent(root, entry);
    index.set(sheet, root);
  }
  return index;
}

/** Each sheet's distinct referenced rectangles, with the formulas that refer to each. */
function groupDependents(formulas: Iterable<IndexedFormula>): Map<string, Map<string, DependentEntry>> {
  const sheets = new Map<string, Map<string, DependentEntry>>();
  for (const owner of formulas)
    for (const ref of owner.refs) {
      if (ref.literal != null || ref.r1 < 1 || ref.r2 > lastExcelRow || ref.r1 > ref.r2) continue;
      let entries = sheets.get(ref.sheet);
      if (!entries) sheets.set(ref.sheet, (entries = new Map()));
      const geometry = ref.r1 + ':' + ref.r2 + ':' + ref.c1 + ':' + ref.c2;
      const entry = entries.get(geometry);
      if (!entry) entries.set(geometry, { range: ref, owners: [owner] });
      else if (entry.owners.at(-1) !== owner) entry.owners.push(owner);
    }
  return sheets;
}

function matchingOwners(sheet: string, p: CellPosition): readonly IndexedFormula[] {
  let node = dependentIndex().get(sheet);
  let first: readonly IndexedFormula[] = [];
  let unique: Set<IndexedFormula> | undefined;
  for (let low = 1, high = lastExcelRow; node;) {
    const middle = (low + high) >>> 1;
    for (const { range, owners } of node.entries ?? []) {
      if (!includes(range, p)) continue;
      if (!first.length) first = owners;
      else {
        unique ??= new Set(first);
        for (const owner of owners) unique.add(owner);
      }
    }
    if (p.r === middle) break;
    if (p.r < middle) {
      high = middle - 1;
      node = node.left;
    } else {
      low = middle + 1;
      node = node.right;
    }
  }
  return unique ? [...unique] : first;
}
