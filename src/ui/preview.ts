import { renderAsync } from 'docx-preview';

/** Scale the rendered pages down (never up) so they fit the container width. */
export function fitPreview(container: HTMLElement): void {
  const wrapper = container.querySelector<HTMLElement>('.docx-wrapper');
  const page = container.querySelector<HTMLElement>('section.docx');
  if (!wrapper || !page) return;
  wrapper.style.zoom = '1';
  const available = container.clientWidth - 24;
  const zoom = Math.min(1, available / page.offsetWidth);
  wrapper.style.zoom = String(zoom > 0 ? zoom : 1);
}

export async function renderPreview(data: Uint8Array, container: HTMLElement): Promise<void> {
  container.replaceChildren();
  try {
    await renderAsync(data, container, undefined, {
      className: 'docx',
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      breakPages: true,
      renderHeaders: true,
      renderFooters: true,
      renderFootnotes: true,
    });
    fitPreview(container);
  } catch {
    const p = document.createElement('p');
    p.className = 'preview-error';
    p.textContent = 'Não foi possível mostrar a pré-visualização, mas o arquivo convertido pode ser baixado normalmente.';
    container.replaceChildren(p);
  }
}
