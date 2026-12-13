'use strict';

// One toolbar for two independent search sessions. Each session owns its result order and movement.
interface SearchNavigationState {
  readonly kind: 'cell' | 'formula';
  readonly query: string;
  readonly index: number;
  readonly total: number;
  /** Steps past either end come round to the other, as the sheet search does; the formula list's stop. */
  readonly wraps?: boolean;
  move(step: -1 | 1): boolean;
}

class SearchNavigation {
  private readonly previous = $('formula-match-prev') as HTMLButtonElement;
  private readonly next = $('formula-match-next') as HTMLButtonElement;
  private readonly position = $('formula-match-position');
  private readonly format = new Intl.NumberFormat('ja-JP');

  constructor(private readonly current: () => SearchNavigationState | null) {
    this.previous.addEventListener('click', () => this.moveFromButton(-1, this.previous));
    this.next.addEventListener('click', () => this.moveFromButton(1, this.next));
  }

  get active(): boolean {
    return this.current() !== null;
  }

  render(): void {
    const state = this.current();
    $('formula-match-nav').hidden = !state;
    $('cell-match-clear').hidden = state?.kind !== 'cell';
    if (!state) return;

    const { kind, query, index, total } = state;
    $('match-label').textContent = kind === 'cell' ? 'セル検索' : '数式検索';
    $('formula-match-query').textContent = query;
    $('formula-match-query').title = query;
    this.position.textContent = total
      ? (index < 0 ? '–' : this.format.format(index + 1)) + ' / ' + this.format.format(total) + '件'
      : '0件';
    const onlyHere = total === 0 || (total === 1 && index === 0);
    this.previous.disabled = state.wraps ? onlyHere : index <= 0;
    this.next.disabled = state.wraps ? onlyHere : index >= total - 1;
  }

  move(step: -1 | 1): boolean {
    return this.current()?.move(step) ?? false;
  }

  private moveFromButton(step: -1 | 1, trigger: HTMLButtonElement): void {
    if (trigger.disabled || !this.move(step)) return;
    (trigger.disabled ? this.position : trigger).focus({ preventScroll: true });
  }
}
