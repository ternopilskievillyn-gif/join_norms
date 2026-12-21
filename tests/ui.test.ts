import { describe, it, expect } from 'vitest';
import { errorMessage } from '../src/ui/messages';
import { renderReport } from '../src/ui/report-view';
import { ERROR_CODES, Report } from '../src/core/types';

describe('errorMessage', () => {
  it.each(ERROR_CODES)('has a Portuguese message for %s', (code) => {
    expect(errorMessage(code).length).toBeGreaterThan(10);
  });
});

describe('renderReport', () => {
  it('renders fixed and attention groups with their titles and counts', () => {
    const r = new Report();
    r.fixed('font', 'Fonte ajustada', 12);
    r.attention('missing-sumario', 'Não encontrei sumário');
    const c = document.createElement('div');
    renderReport(r, c);
    const titles = Array.from(c.querySelectorAll('h3')).map((h) => h.textContent);
    expect(titles).toEqual(['Corrigido automaticamente', 'Precisa da sua atenção']);
    const lists = c.querySelectorAll('ul');
    expect(lists.length).toBe(2);
    expect(lists[0].textContent).toContain('Fonte ajustada');
    expect(lists[0].textContent).toContain('12');
    expect(lists[1].textContent).toContain('Não encontrei sumário');
  });
  it('shows a message when there is nothing to report', () => {
    const c = document.createElement('div');
    renderReport(new Report(), c);
    expect(c.textContent!.length).toBeGreaterThan(0);
    expect(c.querySelectorAll('ul').length).toBe(0);
  });
  it('uses textContent, so markup in a message never becomes an element', () => {
    const r = new Report();
    r.attention('x', '<img src=x onerror=alert(1)>');
    const c = document.createElement('div');
    renderReport(r, c);
    expect(c.querySelector('img')).toBeNull();
    expect(c.textContent).toContain('<img src=x onerror=alert(1)>');
  });
});
