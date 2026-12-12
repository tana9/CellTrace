'use strict';
// Excel's cell colours and bold on the sheet: kept readable, and set aside wherever a mark colours the cell.

/** The colours a cell is drawn with; an absent one leaves the sheet's own. */
interface CellLook {
  fill?: string;
  ink?: string;
  bold: boolean;
}

/** The sheet's text colour (--ink) and background, for cells that set only one of the two. */
const sheetInk = '#172d28';
const sheetPaper = '#ffffff';
/** Below this contrast the text would be hard to read on its fill, so it turns black or white. */
const minimumCellContrast = 3;

/** Excel's look made readable: text that would fade into its fill becomes black or white. */
function cellLook(style: DeepReadonly<WireCellStyle>): CellLook {
  const fill = style.fill;
  let ink = style.fontColor;
  const background = fill ?? sheetPaper;
  if (contrastRatio(background, ink ?? sheetInk) < minimumCellContrast)
    ink = contrastRatio(background, '#000000') >= contrastRatio(background, '#ffffff') ? '#000000' : '#ffffff';
  return { fill, ink, bold: style.bold === true };
}
/** Puts the look's colours on the cell. The sheet shows them through the `styled` class, which marks remove. */
function applyCellLook(button: HTMLElement, look: CellLook | undefined) {
  if (look?.fill) button.style.setProperty('--cell-fill', look.fill);
  if (look?.ink) button.style.setProperty('--cell-ink', look.ink);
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
