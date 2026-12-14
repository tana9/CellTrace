'use strict';

const guide = document.getElementById('guide');
const search = document.getElementById('help-search');
const status = document.getElementById('search-status');
const results = document.getElementById('search-results');
const list = document.getElementById('result-list');
const normalize = text => text.normalize('NFKC').toLocaleLowerCase('ja-JP');
const headings = [...guide.querySelectorAll('h1, h2, h3, h4, h5, h6')];
const sections = headings.map((heading, index) => {
  const range = document.createRange();
  range.setStartBefore(heading);
  if (headings[index + 1]) range.setEndBefore(headings[index + 1]);
  else range.setEndAfter(guide.lastChild);
  return { heading, text: range.toString() };
});

function goTo(heading) {
  search.value = '';
  updateSearch();
  heading.scrollIntoView();
  heading.setAttribute('tabindex', '-1');
  heading.focus({ preventScroll: true });
}

document.querySelector('.sidebar').addEventListener('click', event => {
  const link = event.target.closest('a');
  if (!link) return;
  const heading = document.getElementById(link.getAttribute('href').slice(1));
  if (!heading) return;
  event.preventDefault();
  goTo(heading);
});

function updateSearch() {
  const query = normalize(search.value.trim());
  list.replaceChildren();
  results.hidden = !query;
  guide.hidden = !!query;
  if (!query) {
    status.textContent = '';
    return;
  }
  const matches = sections.filter(section => normalize(section.text).includes(query));
  status.textContent = matches.length ? `${matches.length}件の項目が見つかりました` : '一致する項目はありません';
  for (const section of matches) {
    const item = document.createElement('li');
    const button = document.createElement('button');
    const snippet = document.createElement('p');
    const text = section.text.replace(/\s+/g, ' ').trim();
    const position = normalize(text).indexOf(query);
    const start = Math.max(0, position - 35);
    button.type = 'button';
    button.className = 'result-link';
    button.textContent = section.heading.textContent;
    button.addEventListener('click', () => goTo(section.heading));
    snippet.className = 'result-snippet';
    snippet.textContent = (start ? '…' : '') + text.slice(start, start + 140) + (text.length > start + 140 ? '…' : '');
    item.append(button, snippet);
    list.append(item);
  }
}

search.addEventListener('input', updateSearch);
