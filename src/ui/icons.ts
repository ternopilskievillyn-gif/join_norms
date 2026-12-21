const SVG_NS = 'http://www.w3.org/2000/svg';

export type IconName = 'check' | 'alert' | 'download' | 'refresh' | 'file' | 'shield' | 'ruler' | 'type' | 'list' | 'upload' | 'cap' | 'book' | 'clipboard';

/** An icon from the sprite declared at the top of index.html. Decorative: hidden from screen readers. */
export function icon(name: IconName): SVGSVGElement {
  const svg = document.createElementNS(SVG_NS, 'svg');
  svg.setAttribute('class', 'icon');
  svg.setAttribute('aria-hidden', 'true');
  svg.setAttribute('focusable', 'false');
  const use = document.createElementNS(SVG_NS, 'use');
  use.setAttribute('href', `#i-${name}`);
  svg.appendChild(use);
  return svg;
}
