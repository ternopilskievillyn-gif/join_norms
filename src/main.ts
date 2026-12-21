import './styles.css';
import '@fontsource-variable/bricolage-grotesque';
import '@fontsource-variable/instrument-sans';
import { convertDocx } from './core/convert';
import { canvasMeasurer } from './core/layout/measure';
import { outputName } from './core/filename';
import { DocxError, type ConvertOptions, type DocType, type FontFamily } from './core/types';
import { errorMessage, UNKNOWN_ERROR } from './ui/messages';
import { renderReport } from './ui/report-view';
import { fitPreview, renderPreview } from './ui/preview';

function safeMeasurer() {
  try { return canvasMeasurer(); } catch { return undefined; }
}

const $ = <T extends HTMLElement>(id: string): T => document.getElementById(id) as T;
const input = $<HTMLInputElement>('file-input');
const dropzone = $('dropzone');
const status = $('status');
const result = $('result');
const download = $<HTMLButtonElement>('download');

const BASE_TITLE = document.title;

let current: { name: string; data: Uint8Array } | null = null;
let output: Uint8Array | null = null;
let ticket = 0;

const checked = (name: string): string => document.querySelector<HTMLInputElement>(`input[name="${name}"]:checked`)!.value;

const options = (): ConvertOptions => ({
  docType: checked('doc-type') as DocType,
  font: checked('font') as FontFamily,
  insertToc: $<HTMLInputElement>('insert-toc').checked,
});

const plural = (n: number, one: string, many: string): string => `${n} ${n === 1 ? one : many}`;

function setStatus(text: string, kind: 'info' | 'error' = 'info'): void {
  status.hidden = !text;
  status.textContent = text;
  status.className = `status status--${kind}`;
  status.setAttribute('role', kind === 'error' ? 'alert' : 'status');
}

/** One place for everything that changes between "waiting for a file" and "showing a result". */
function setView(state: 'idle' | 'busy' | 'done'): void {
  document.body.classList.toggle('has-result', state === 'done' || (state === 'busy' && output !== null));
  dropzone.classList.toggle('is-busy', state === 'busy');
  const name = current ? outputName(current.name) : '';
  document.title = state === 'busy' ? `Convertendo… – Join Norms` : state === 'done' ? `${name} pronto – Join Norms` : BASE_TITLE;
}

async function run(): Promise<void> {
  if (!current) return;
  const mine = ++ticket;
  setStatus('Convertendo…');
  setView('busy');
  try {
    const { output: out, report } = await convertDocx(current.data, options(), { measure: safeMeasurer() });
    if (mine !== ticket) return;
    output = out;
    renderReport(report, $('report'));
    $('file-name').textContent = outputName(current.name);
    const fixed = report.items.filter((i) => i.kind === 'fixed').length;
    const attention = report.items.filter((i) => i.kind === 'attention').length;
    $('count-fixed').textContent = plural(fixed, 'ajuste aplicado', 'ajustes aplicados');
    $('count-attention').textContent = attention ? plural(attention, 'ponto para conferir', 'pontos para conferir') : 'Nada para conferir';
    $('summary').classList.toggle('summary--clean', attention === 0);
    result.hidden = false;
    setStatus('');
    setView('done');
    await renderPreview(out, $('preview'));
  } catch (e) {
    if (mine !== ticket) return;
    output = null;
    result.hidden = true;
    setView('idle');
    setStatus(e instanceof DocxError ? errorMessage(e.code) : UNKNOWN_ERROR, 'error');
  }
}

async function onFile(file: File | undefined): Promise<void> {
  if (!file) return;
  current = { name: file.name, data: new Uint8Array(await file.arrayBuffer()) };
  await run();
}

input.addEventListener('change', async () => {
  await onFile(input.files?.[0]);
  input.value = '';
});

for (const ev of ['dragenter', 'dragover'] as const) {
  dropzone.addEventListener(ev, (e) => { e.preventDefault(); dropzone.classList.add('is-over'); });
}
for (const ev of ['dragleave', 'drop'] as const) {
  dropzone.addEventListener(ev, () => dropzone.classList.remove('is-over'));
}
dropzone.addEventListener('drop', (e) => { e.preventDefault(); void onFile(e.dataTransfer?.files[0]); });

const form = $<HTMLFormElement>('options');
form.addEventListener('submit', (e) => e.preventDefault());
form.addEventListener('change', () => void run());

download.addEventListener('click', () => {
  if (!output || !current) return;
  const blob = new Blob([output as BlobPart], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = outputName(current.name);
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
});

window.addEventListener('resize', () => fitPreview($('preview')));
