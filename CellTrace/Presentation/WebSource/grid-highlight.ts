'use strict';
// What the grid highlights for the selected cell: its direct sources and the formulas that depend on it, each in
// its own style. The legend turns each kind on and off; a range reached from a link still shows.

interface GridHighlight {
  /** The highlighted areas on the selected cell's sheet; empty while that kind is turned off. */
  sources: readonly Bounds[];
  dependents: readonly Bounds[];
  /** Other sheets holding sources or dependents, marked on the sheet tabs; empty while that kind is off. */
  sourceSheets: ReadonlySet<string>;
  dependentSheets: ReadonlySet<string>;
}

interface DependentCells {
  cells: readonly Bounds[];
  sheets: ReadonlySet<string>;
}

type HighlightKind = 'sources' | 'dependents';

const highlightSettings = {
  sources: localSetting('celltrace.highlightSources'),
  dependents: localSetting('celltrace.highlightDependents'),
};
/** Which kinds the grid and the sheet tabs mark; both start on. */
const highlightShown: Record<HighlightKind, boolean> = {
  sources: highlightSettings.sources.load() !== 'off',
  dependents: highlightSettings.dependents.load() !== 'off',
};

function setHighlightShown(kind: HighlightKind, on: boolean) {
  highlightShown[kind] = on;
  highlightSettings[kind].save(on ? 'on' : 'off');
}

/**
 * The highlight for the selected cell. Dependents come from the impact count: in a large workbook they appear
 * once that count has run, so selecting a cell never waits for the reverse index.
 */
function currentGridHighlight(): GridHighlight {
  const { sheet, addr } = here();
  const ranges = active().refs.filter((r): r is SheetRange => r.literal == null);
  const match = nav.impactCache?.key === cellId(sheet, addr) ? nav.impactCache : null;
  const dependents = match && highlightShown.dependents ? dependentCells(match, sheet) : null;
  const sources = highlightShown.sources ? ranges : [];
  return {
    sources: sources.filter(r => r.sheet === sheet),
    dependents: dependents?.cells ?? [],
    sourceSheets: new Set(sources.filter(r => r.sheet && r.sheet !== sheet).map(r => r.sheet)),
    dependentSheets: dependents?.sheets ?? new Set(),
  };
}

/** Kept with the impact match, so moving within the grid does not look the cells up again. */
function dependentCells(match: NonNullable<typeof nav.impactCache>, sheet: string): DependentCells {
  if (match.highlight) return match.highlight;
  const cells: Bounds[] = [];
  const sheets = new Set<string>();
  for (const owner of match.owners) {
    if (owner.sheet !== sheet) {
      sheets.add(owner.sheet);
      continue;
    }
    const at = pt(owner.addr);
    if (at) cells.push({ r1: at.r, r2: at.r, c1: at.c, c2: at.c });
  }
  return (match.highlight = { cells, sheets });
}

/** Marks the dependents found after the grid was drawn, without redrawing the rest of the page. */
function refreshGridHighlight() {
  const target = inspectedCell();
  const point = target && pt(target.addr);
  if (!grid || !point || formulaListIsOpen()) return;
  decorateGrid(grid, point, target.addr, currentGridHighlight());
  renderSheetTabs(target.sheet);
}

/** The legend rows that turn each kind on and off. */
function renderHighlightToggles() {
  for (const kind of ['sources', 'dependents'] as const)
    $('legend-' + kind).setAttribute('aria-pressed', String(highlightShown[kind]));
}
