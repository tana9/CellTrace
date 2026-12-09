'use strict';

const sourcePreviewRows = 5,
  sourcePreviewColumns = 3;

function sourceAnchor(target: TraceTarget): CellPosition | null {
  if (
    target.r1 !== undefined &&
    target.c1 !== undefined &&
    Number.isInteger(target.r1) &&
    Number.isInteger(target.c1) &&
    target.r1 >= 1 &&
    target.r1 <= 1048576 &&
    target.c1 >= 1 &&
    target.c1 <= 16384
  )
    return pt(ab(target.c1) + target.r1);
  return pt(target.addr);
}

function sourcePreviewViewport(anchor: CellPosition): Bounds {
  const r1 = Math.max(1, Math.min(1048576 - sourcePreviewRows + 1, anchor.r - 2));
  const c1 = Math.max(1, Math.min(16384 - sourcePreviewColumns + 1, anchor.c - 1));
  return { r1, r2: r1 + sourcePreviewRows - 1, c1, c2: c1 + sourcePreviewColumns - 1 };
}

class SourcePreview {
  private hovered: HTMLButtonElement | null = null;
  private focused: HTMLButtonElement | null = null;
  private shown: HTMLButtonElement | null = null;
  private readonly links = new WeakMap<HTMLButtonElement, TraceTarget>();

  constructor(
    private readonly read: (sheet: string, address: string) => CellDto | undefined,
    private readonly value: (cell: CellDto | undefined) => string,
  ) {}

  bind(button: HTMLButtonElement, target: TraceTarget, ownerSheet: string): void {
    if (target.sheet === ownerSheet || !sourceAnchor(target)) return;
    this.links.set(button, target);
    button.setAttribute('data-source-preview', '');
    button.setAttribute('aria-describedby', 'source-preview-instructions');
    button.addEventListener('pointerenter', e => {
      if (e.pointerType === 'touch') return;
      this.hovered = button;
      this.update();
    });
    button.addEventListener('pointerleave', () => {
      if (this.hovered === button) this.hovered = null;
      this.update();
    });
    button.addEventListener('focus', () => {
      this.focused = button;
      this.update();
    });
    button.addEventListener('blur', () => {
      if (this.focused === button) this.focused = null;
      this.update();
    });
    button.addEventListener('keydown', e => {
      if (e.key === 'Escape' && this.shown) {
        this.clear();
        e.preventDefault();
        e.stopPropagation();
      }
    });
  }

  clear(): void {
    this.hovered = this.focused = this.shown = null;
    $('source-preview').hidden = true;
    $('source-preview-announcement').textContent = '';
  }

  private update(): void {
    const trigger = this.hovered ?? this.focused;
    if (trigger === this.shown && trigger) {
      $('source-preview-announcement').textContent =
        this.focused === trigger
          ? $('source-preview-target').textContent +
            '、' +
            $('source-preview-value').textContent +
            '。Enterで移動します。'
          : '';
      return;
    }
    const target = trigger && this.links.get(trigger);
    const anchor = target && sourceAnchor(target);
    if (!trigger || !target || !anchor) {
      this.clear();
      return;
    }

    this.shown = trigger;
    const bounds = sourcePreviewViewport(anchor);
    const cellValue = this.read(target.sheet, anchor.addr);
    const saved = this.value(cellValue);
    const title = id(target.sheet, target.addr);
    const isRange = anchor.addr !== target.addr;
    $('source-preview-target').textContent = title;
    $('source-preview-value').textContent = (isRange ? anchor.addr + '（範囲の先頭）: ' : '保存値: ') + saved;
    const label = $('source-preview-announcement');
    label.textContent =
      this.focused === trigger ? title + '、' + (isRange ? '範囲の先頭、' : '') + saved + '。Enterで移動します。' : '';

    const table = $('source-preview-grid');
    const header = el('thead'),
      headings = el('tr');
    headings.append(el('th', ''));
    for (let c = bounds.c1; c <= bounds.c2; c++) {
      const col = el('th', ab(c));
      col.scope = 'col';
      headings.append(col);
    }
    header.append(headings);
    const tbody = el('tbody');
    for (let r = bounds.r1; r <= bounds.r2; r++) {
      const row = el('tr'),
        rowHead = el('th', String(r));
      rowHead.scope = 'row';
      row.append(rowHead);
      for (let c = bounds.c1; c <= bounds.c2; c++) {
        const addr = ab(c) + r,
          item = this.read(target.sheet, addr);
        const text = item ? this.value(item) : '';
        const td = el('td', text);
        td.title = text;
        if (addr === anchor.addr) td.className = 'source-preview-anchor';
        else if (
          target.r1 !== undefined &&
          target.r2 !== undefined &&
          target.c1 !== undefined &&
          target.c2 !== undefined &&
          r >= target.r1 &&
          r <= target.r2 &&
          c >= target.c1 &&
          c <= target.c2
        )
          td.className = 'source-preview-range';
        row.append(td);
      }
      tbody.append(row);
    }
    table.replaceChildren(header, tbody);
    const card = $('source-preview');
    card.hidden = false;
    this.place(card, trigger);
  }

  private place(card: HTMLElement, trigger: HTMLElement): void {
    const at = trigger.getBoundingClientRect();
    const size = card.getBoundingClientRect();
    const viewportWidth = document.documentElement.clientWidth,
      viewportHeight = document.documentElement.clientHeight;
    const pad = 8;
    const canPlaceLeft = at.left - size.width - pad >= pad;
    const canPlaceRight = at.right + size.width + pad <= viewportWidth - pad;
    const left = canPlaceLeft ? at.left - size.width - pad : canPlaceRight ? at.right + pad : at.left;
    const top =
      canPlaceLeft || canPlaceRight
        ? at.top
        : at.bottom + size.height + pad <= viewportHeight - pad
          ? at.bottom + pad
          : at.top - size.height - pad;
    card.style.left = Math.max(pad, Math.min(viewportWidth - size.width - pad, left)) + 'px';
    card.style.top = Math.max(pad, Math.min(viewportHeight - size.height - pad, top)) + 'px';
  }
}
