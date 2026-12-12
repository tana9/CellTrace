'use strict';
// The back and forward history's controls: the buttons' state and the list of places they lead to.

function renderHistoryControls() {
  $('back').disabled = !nav.back.length;
  $('forward').disabled = !nav.forward.length;
  $('history-toggle').disabled = !nav.back.length && !nav.forward.length;
}

function closeNavigationHistory(restoreFocus = false) {
  const panel = $('history-panel');
  if (panel.hidden) return;
  panel.hidden = true;
  $('history-toggle').setAttribute('aria-expanded', 'false');
  if (restoreFocus) $('history-toggle').focus({ preventScroll: true });
  panel.replaceChildren();
}

function historyGroup(label: string, from: NavigationSnapshot[], to: NavigationSnapshot[]) {
  const group = el('div');
  group.className = 'history-section';
  group.setAttribute('role', 'group');
  group.setAttribute('aria-label', label);
  const heading = el('p', label);
  heading.setAttribute('aria-hidden', 'true');
  const entries = Array.from(from)
    .reverse()
    .map((entry, index) => {
      const name = cellName(entry.current.sheet, entry.emphasis?.addr ?? entry.current.addr);
      const item = button(name, () => navigateHistory(from, to, index + 1));
      item.title = name;
      return item;
    });
  group.append(heading, ...entries);
  return { group, first: entries[0] };
}

$('history-toggle').addEventListener('click', () => {
  if (!$('history-panel').hidden) closeNavigationHistory(true);
  else openNavigationHistory();
});

/** Lists where back and forward lead, nearest first, and focuses the first entry. */
function openNavigationHistory() {
  const panel = $('history-panel');
  if (!nav.back.length && !nav.forward.length) return;
  const groups = [
    ...(nav.back.length ? [historyGroup('戻る先', nav.back, nav.forward)] : []),
    ...(nav.forward.length ? [historyGroup('進む先', nav.forward, nav.back)] : []),
  ];
  panel.replaceChildren(...groups.map(entry => entry.group));
  panel.hidden = false;
  $('history-toggle').setAttribute('aria-expanded', 'true');
  groups[0]?.first?.focus({ preventScroll: true });
}

function dismissHistoryOutside(target: EventTarget | null) {
  if (!$('history-panel').hidden && target instanceof HTMLElement && !$('history-controls').contains(target)) {
    closeNavigationHistory();
  }
}

document.addEventListener('pointerdown', e => dismissHistoryOutside(e.target));
document.addEventListener('focusin', e => dismissHistoryOutside(e.target));
