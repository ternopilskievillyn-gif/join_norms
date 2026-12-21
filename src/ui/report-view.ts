import type { Report, ReportItem } from '../core/types';
import { icon } from './icons';

function group(title: string, kind: ReportItem['kind'], items: ReportItem[]): HTMLElement {
  const section = document.createElement('section');
  section.className = `report-group report-group--${kind}`;
  const h = document.createElement('h3');
  h.append(icon(kind === 'fixed' ? 'check' : 'alert'), title);
  const ul = document.createElement('ul');
  for (const item of items) {
    const li = document.createElement('li');
    const text = document.createElement('span');
    text.className = 'report-text';
    text.textContent = item.message;
    li.appendChild(text);
    if (item.count && item.count > 1) {
      const c = document.createElement('span');
      c.className = 'count';
      c.textContent = `${item.count}×`;
      li.append(' ', c);
    }
    ul.appendChild(li);
  }
  section.append(h, ul);
  return section;
}

export function renderReport(report: Report, container: HTMLElement): void {
  container.replaceChildren();
  const fixed = report.items.filter((i) => i.kind === 'fixed');
  const attention = report.items.filter((i) => i.kind === 'attention');
  if (fixed.length) container.appendChild(group('Corrigido automaticamente', 'fixed', fixed));
  if (attention.length) container.appendChild(group('Precisa da sua atenção', 'attention', attention));
  if (!fixed.length && !attention.length) {
    const p = document.createElement('p');
    p.className = 'report-empty';
    p.textContent = 'Nada precisou ser corrigido: o documento já estava dentro das regras verificadas.';
    container.appendChild(p);
  }
}
