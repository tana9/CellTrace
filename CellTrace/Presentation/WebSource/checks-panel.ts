// The check results panel: saved errors, missing results, unresolved references and pattern findings, by sheet.
type FormulaResultKind = 'error' | 'missing' | 'unresolved';
type CheckKind = FormulaResultKind | 'pattern';
interface FormulaResultEntry extends CellKey {
  reason: string;
}
type FormulaResultFindings = Record<FormulaResultKind, FormulaResultEntry[]>;

function collectFormulaResults(sheets: Iterable<SheetDto>): FormulaResultFindings {
  const found: FormulaResultFindings = { error: [], missing: [], unresolved: [] };
  for (const sheet of sheets) {
    for (const cell of sheet.cells) {
      if (!cell.formula) continue;
      const location = { sheet: sheet.name, addr: cell.address };
      if (cell.valueState === 'cached' && cell.valueType === 'Error')
        found.error.push({ ...location, reason: cell.value ?? 'エラー' });
      else if (cell.valueState === 'missingCache')
        found.missing.push({ ...location, reason: '保存結果を取得できません' });
      const unresolved = cell.analysis?.unresolvedReferences;
      if (unresolved?.length) found.unresolved.push({ ...location, reason: unresolved.join(' ／ ') });
    }
  }
  for (const kind of ['error', 'missing', 'unresolved'] as const)
    found[kind].sort((a, b) => addressOrder(a.addr) - addressOrder(b.addr));
  return found;
}

function addressOrder(address: string): number {
  const point = pt(address);
  return point ? (point.r - 1) * 16384 + point.c : Number.MAX_SAFE_INTEGER;
}

const checkKinds: readonly CheckKind[] = ['error', 'unresolved', 'missing', 'pattern'];
const checkLabels: Record<CheckKind, string> = {
  error: '数式エラー',
  missing: '未取得',
  unresolved: '参照未確定',
  pattern: '数式のずれ',
};
const checkButtons: Record<CheckKind | 'all', string> = {
  all: 'formula-result-all',
  error: 'formula-result-errors',
  missing: 'formula-result-missing',
  unresolved: 'formula-result-unresolved',
  pattern: 'formula-result-pattern',
};
const checkPageSize = 50;

class FormulaResultsPanel {
  private findings: FormulaResultFindings | null = null;
  private patterns: FormulaResultEntry[] = [];
  private patternChecked = false;
  private kind: CheckKind | 'all' = 'all';
  private sheet = '';
  private shown = checkPageSize;

  constructor(private readonly selectCell: (target: FormulaResultEntry) => void) {
    for (const kind of ['all', ...checkKinds] as const)
      $(checkButtons[kind]).addEventListener('click', () => this.setKind(kind));
    $('formula-result-sheet').addEventListener('change', () => {
      this.sheet = ($('formula-result-sheet') as HTMLSelectElement).value;
      this.shown = checkPageSize;
      this.render();
    });
    $('formula-result-more').addEventListener('click', () => this.showMore());
    $('formula-results-close').addEventListener('click', () => this.close());
  }

  reset(): void {
    this.findings = null;
    this.patterns = [];
    this.patternChecked = false;
    this.kind = 'all';
    this.sheet = '';
    this.shown = checkPageSize;
    $('formula-results-panel').hidden = true;
    $('formula-results-open').setAttribute('aria-expanded', 'false');
    $('formula-result-groups').replaceChildren();
    $('formula-result-help').removeAttribute('open');
  }

  toggle(sheets: Iterable<SheetDto>): void {
    if ($('formula-results-panel').hidden) this.open(sheets);
    else this.close();
  }

  private open(sheets: Iterable<SheetDto>): void {
    if (!this.findings) {
      const all = [...sheets];
      this.findings = collectFormulaResults(all);
      this.renderSheetOptions(all);
    }
    $('formula-results-panel').hidden = false;
    $('formula-results-open').setAttribute('aria-expanded', 'true');
    this.render();
    $('formula-results-title').focus();
  }

  updatePatterns(sheets: Iterable<ViewerSheet>, enabled: boolean, ready: boolean): void {
    this.patternChecked = enabled && ready;
    this.patterns = this.patternChecked
      ? [...sheets].flatMap(sheet =>
          [...sheet.reviewByAddress.values()].map(finding => ({
            sheet: sheet.name,
            addr: finding.address,
            reason: reviewKind(finding),
          })),
        )
      : [];
    this.render();
  }

  private close(): void {
    $('formula-results-panel').hidden = true;
    $('formula-results-open').setAttribute('aria-expanded', 'false');
    $('formula-results-open').focus();
  }

  private setKind(kind: CheckKind | 'all'): void {
    this.kind = kind;
    this.shown = checkPageSize;
    this.render();
  }

  private showMore(): void {
    this.shown += checkPageSize;
    this.render();
    if ($('formula-result-more').hidden) $('formula-results-title').focus();
  }

  private renderSheetOptions(sheets: readonly SheetDto[]): void {
    const option = (name: string, value: string) => {
      const element = el('option', name);
      element.value = value;
      return element;
    };
    const select = $('formula-result-sheet') as HTMLSelectElement;
    select.replaceChildren(option('すべてのシート', ''), ...sheets.map(s => option(s.name, s.name)));
    select.value = this.sheet;
  }

  private render(): void {
    if (!this.findings || $('formula-results-panel').hidden) return;
    const entries = { ...this.findings, pattern: this.patterns };
    const total = this.renderKindButtons(entries);
    const { groups, shown } = this.visibleGroups(entries);
    this.renderNote();
    const matching =
      this.kind === 'all' ? total : entries[this.kind].filter(e => !this.sheet || e.sheet === this.sheet).length;
    $('formula-result-count').textContent = matching
      ? shown.toLocaleString('ja-JP') + ' / ' + matching.toLocaleString('ja-JP') + '件を表示'
      : '該当する結果はありません。';
    this.renderGroups(groups);
    $('formula-result-more').hidden = shown >= matching;
  }

  /** Each kind's button with its count in the chosen sheet; returns the count of all kinds. */
  private renderKindButtons(entries: Record<CheckKind, FormulaResultEntry[]>): number {
    const total = checkKinds.reduce((count, kind) => {
      const countForSheet = this.sheet
        ? entries[kind].filter(row => row.sheet === this.sheet).length
        : entries[kind].length;
      $(checkButtons[kind]).textContent = checkLabels[kind] + ' ' + countForSheet.toLocaleString('ja-JP');
      $(checkButtons[kind]).setAttribute('aria-pressed', String(kind === this.kind));
      return count + countForSheet;
    }, 0);
    $(checkButtons.all).textContent = 'すべて ' + total.toLocaleString('ja-JP');
    $(checkButtons.all).setAttribute('aria-pressed', String(this.kind === 'all'));
    return total;
  }

  /** The entries to show, up to the shown count, grouped by sheet. */
  private visibleGroups(entries: Record<CheckKind, FormulaResultEntry[]>) {
    const active = this.kind === 'all' ? checkKinds : [this.kind];
    const groups = new Map<string, { entry: FormulaResultEntry; kind: CheckKind }[]>();
    let shown = 0;
    for (const kind of active) {
      for (const entry of entries[kind]) {
        if (this.sheet && entry.sheet !== this.sheet) continue;
        if (shown >= this.shown) break;
        const group = groups.get(entry.sheet) ?? [];
        if (!groups.has(entry.sheet)) groups.set(entry.sheet, group);
        group.push({ entry, kind });
        shown++;
      }
    }
    return { groups, shown };
  }

  /** Explains what the chosen kind means. */
  private renderNote(): void {
    const notes: Record<CheckKind | 'all', string> = {
      all: '数式のずれはオンにしたときに追加されます。',
      error: 'ファイルにエラーが保存された数式です。再計算はしていません。',
      missing: '数式はありますが、保存結果を取得できません。0や数式エラーとは別です。',
      unresolved:
        'CellTraceで参照先の一部または全部を特定できない数式です。保存値があっても、参照先を確認できたとは限りません。',
      pattern: this.patternChecked
        ? '前後の数式と比較した候補です。'
        : '「数式のずれをチェック」をオンにすると調べられます。',
    };
    $('formula-result-help').hidden = this.kind === 'all';
    $('formula-result-note').textContent = notes[this.kind];
  }

  private renderGroups(groups: Map<string, { entry: FormulaResultEntry; kind: CheckKind }[]>): void {
    $('formula-result-groups').replaceChildren(
      ...[...groups].map(([sheet, rows]) => {
        const group = el('section'),
          list = el('ul');
        group.append(el('h3', sheet), list);
        for (const { entry, kind } of rows) {
          const line = el('li');
          const action = button(entry.addr, () => this.selectCell(entry));
          action.setAttribute('aria-label', cellName(entry.sheet, entry.addr) + ' へ移動');
          line.append(action, el('span', (this.kind === 'all' ? checkLabels[kind] + '：' : '') + entry.reason));
          list.append(line);
        }
        return group;
      }),
    );
  }
}
