import { openDocx, saveDocx } from './docx-package';
import { classifyDocument } from './classify';
import { Report, type ConvertOptions } from './types';
import { applyPageLayout, applyFonts, applyBodyParagraphs } from './rules/layout';
import { applyHeadings } from './rules/headings';
import { applyBlocks } from './rules/blocks';
import { applyPageNumbers } from './rules/pagenumber';
import { checkCompleteness } from './rules/checks';
import { insertToc } from './rules/toc';
import { removeBlankSpacers } from './rules/blanks';
import { updateTocPages } from './rules/tocpages';
import type { Measurer } from './layout/measure';

export async function convertDocx(
  input: ArrayBuffer | Uint8Array,
  options: ConvertOptions,
  env: { measure?: Measurer } = {},
): Promise<{ output: Uint8Array; report: Report }> {
  const pkg = await openDocx(input);
  const report = new Report();
  let paras = classifyDocument(pkg);
  if (await insertToc(pkg, paras, options, report)) paras = classifyDocument(pkg);
  if (removeBlankSpacers(pkg, paras, options, report) > 0) paras = classifyDocument(pkg);

  applyPageLayout(pkg, paras, options, report);
  applyFonts(pkg, paras, options, report);
  applyBodyParagraphs(pkg, paras, options, report);
  applyHeadings(pkg, paras, options, report);
  applyBlocks(pkg, paras, options, report);
  await applyPageNumbers(pkg, paras, options, report);
  checkCompleteness(pkg, paras, options, report);
  if (env.measure) updateTocPages(pkg, paras, env.measure, report);

  return { output: await saveDocx(pkg), report };
}
