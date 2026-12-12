'use strict';
// Excel's cell colours, font and borders on the sheet: kept readable. Where a mark colours the cell, the fill gives way to it,
// and the text keeps its colour only if it reads on the mark's light background.

/** The colours a cell is drawn with; an absent one leaves the sheet's own. */
interface CellLook {
  fill?: string;
  ink?: string;
  /** Excel's text colour under a mark: the font's own colour when it reads on a light background. */
  markInk?: string;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strikethrough: boolean;
  /** The font's size against the sheet's usual size, kept within what a row can show. */
  fontScale?: number;
  /** The CSS border of each side, such as `2px solid #000000`; an absent side keeps the grid line. */
  borders?: CellBorders;
  /** A conditional format's data bar: its length in percent of the cell and its colour. */
  bar?: { length: number; color: string };
  /** The CSS font-family of a font other than the workbook's usual one; the browser's font stands in if it is missing. */
  font?: string;
}
interface CellBorders {
  top?: string;
  right?: string;
  bottom?: string;
  left?: string;
  /** The CSS background drawing the cell's diagonal lines, corner to corner. */
  diagonals?: string;
}

/** The sheet's text colour (--ink) and background, for cells that set only one of the two. */
const sheetInk = '#172d28';
const sheetPaper = '#ffffff';
/** Font sizes beyond these shares of the usual size are drawn at the share: rows are too short for more. */
const smallestFontScale = 0.6;
const largestFontScale = 2;
/** Below this contrast the text would be hard to read on its fill, so it turns black or white. */
const minimumCellContrast = 3;

/** Excel's look made readable: text that would fade into its fill becomes black or white. */
function cellLook(style: DeepReadonly<WireCellStyle>): CellLook {
  const fill = style.fill;
  let ink = style.fontColor;
  const background = fill ?? sheetPaper;
  if (contrastRatio(background, ink ?? sheetInk) < minimumCellContrast)
    ink = contrastRatio(background, '#000000') >= contrastRatio(background, '#ffffff') ? '#000000' : '#ffffff';
  const markInk =
    style.fontColor && contrastRatio(sheetPaper, style.fontColor) >= minimumCellContrast ? style.fontColor : undefined;
  const fontScale =
    style.fontScale === undefined
      ? undefined
      : Math.min(largestFontScale, Math.max(smallestFontScale, style.fontScale));
  return {
    fill,
    ink,
    markInk,
    bold: style.bold === true,
    italic: style.italic === true,
    underline: style.underline === true,
    strikethrough: style.strikethrough === true,
    fontScale,
    borders: cellBorders(style),
    bar: style.bar && { length: style.bar.length, color: style.bar.color },
    font: style.fontName && '"' + style.fontName.replaceAll('\\', '\\\\').replaceAll('"', '\\"') + '"',
  };
}
function cellBorders(style: DeepReadonly<WireCellStyle>): CellBorders | undefined {
  const css = (side: DeepReadonly<WireCellBorder> | undefined) =>
    side && side.width + 'px ' + side.line + ' ' + side.color;
  const borders = {
    top: css(style.top),
    right: css(style.right),
    bottom: css(style.bottom),
    left: css(style.left),
    diagonals: cellDiagonals(style),
  };
  return Object.values(borders).some(Boolean) ? borders : undefined;
}
/**
 * The cell's diagonal lines as gradients: a line along one diagonal is the middle band of a gradient towards the other
 * corner. Dashed and double lines are drawn solid.
 */
function cellDiagonals(style: DeepReadonly<WireCellStyle>): string | undefined {
  const line = (side: DeepReadonly<WireCellBorder> | undefined, direction: string) => {
    if (!side) return undefined;
    const half = side.width / 2 + 'px';
    return `linear-gradient(to ${direction}, transparent calc(50% - ${half}), ${side.color} calc(50% - ${half}), ${side.color} calc(50% + ${half}), transparent calc(50% + ${half}))`;
  };
  const lines = [line(style.diagonalDown, 'top right'), line(style.diagonalUp, 'bottom right')].filter(Boolean);
  return lines.length ? lines.join(', ') : undefined;
}
/**
 * Puts the look's colours on the cell. The sheet shows them through the `styled` class, and under a mark through the
 * `inked` class.
 */
function applyCellLook(button: HTMLElement, look: CellLook | undefined) {
  if (look?.fill) button.style.setProperty('--cell-fill', look.fill);
  if (look?.ink) button.style.setProperty('--cell-ink', look.ink);
  if (look?.markInk) button.style.setProperty('--cell-mark-ink', look.markInk);
  if (look?.fontScale) button.style.setProperty('--cell-font-scale', String(look.fontScale));
  if (look?.font) button.style.setProperty('--cell-font', look.font);
  if (look?.bar) {
    button.style.setProperty('--cell-bar-color', look.bar.color);
    button.style.setProperty('--cell-bar-length', look.bar.length + '%');
  }
}
/**
 * The look a grid cell shows: its own, or for a cell Excel saved nothing for, its row's look and otherwise its
 * column's, as Excel draws empty cells of a formatted row or column.
 */
function cellLookAt(sheet: ViewerSheet, gridCell: Pick<GridCell, 'r' | 'c' | 'item'>): CellLook | undefined {
  if (gridCell.item) return gridCell.item.style === undefined ? undefined : sheet.looks[gridCell.item.style];
  const line = (runs: readonly DeepReadonly<WireStyleRun>[] | undefined, at: number) =>
    runs &&
    sortedRunAt(
      runs,
      at,
      run => run.first,
      run => run.last,
    )?.style;
  const style = line(sheet.rowStyles, gridCell.r) ?? line(sheet.columnStyles, gridCell.c);
  return style === undefined ? undefined : sheet.looks[style];
}
/**
 * Draws the cell's borders over the grid lines around it. Each side lies on the line it shares with the neighbouring
 * cell, so a border either cell sets shows the same way.
 */
function applyCellBorders(td: HTMLElement, look: CellLook | undefined) {
  const borders = look?.borders;
  if (!borders) return;
  td.className = td.className ? td.className + ' bordered' : 'bordered';
  for (const side of ['top', 'right', 'bottom', 'left'] as const)
    if (borders[side]) td.style.setProperty('--border-' + side, borders[side]);
  if (borders.diagonals) td.style.setProperty('--diagonals', borders.diagonals);
}
/** The classes of the look's font (bold, italic, underline, strikethrough and its size) and of its data bar. */
function cellFontClasses(look: CellLook | undefined): string {
  if (!look) return '';
  return (
    (look.bold ? ' bold' : '') +
    (look.italic ? ' italic' : '') +
    (look.underline ? ' underline' : '') +
    (look.strikethrough ? ' strikethrough' : '') +
    (look.fontScale ? ' scaled' : '') +
    (look.bar ? ' barred' : '') +
    (look.font ? ' fonted' : '')
  );
}
/** WCAG's contrast ratio of two #RRGGBB colours, from 1 to 21. */
function contrastRatio(a: string, b: string): number {
  const [light, dark] = [relativeLuminance(a), relativeLuminance(b)].sort((x, y) => y - x);
  return (light + 0.05) / (dark + 0.05);
}
function relativeLuminance(hex: string): number {
  const channel = (offset: number) => {
    const value = parseInt(hex.slice(offset, offset + 2), 16) / 255;
    return value <= 0.04045 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4;
  };
  return 0.2126 * channel(1) + 0.7152 * channel(3) + 0.0722 * channel(5);
}
