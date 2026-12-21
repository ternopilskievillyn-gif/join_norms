export interface FontSpec {
  family: string;
  /** Points. */
  size: number;
  bold: boolean;
  italic: boolean;
}

/** Width of `text` in points. */
export type Measurer = (text: string, font: FontSpec) => number;

/**
 * Height of one single-spaced line per point of font size, as Word lays it out
 * (ascent + descent + line gap, fitted against Word's own output for the fonts the converter offers).
 */
export function lineFactor(family: string): number {
  const f = family.toLowerCase();
  if (f.includes('arial') || f.includes('helvetica') || f.includes('liberation sans')) return 1.158;
  if (f.includes('times') || f.includes('liberation serif')) return 1.149;
  if (f.includes('calibri')) return 1.22;
  if (f.includes('cambria')) return 1.172;
  return 1.15;
}

/** Browser measurer based on canvas text metrics (same fonts the user's Word uses on Windows and Mac). */
export function canvasMeasurer(): Measurer {
  const ctx = document.createElement('canvas').getContext('2d');
  if (!ctx) throw new Error('canvas unavailable');
  const SCALE = 20; // measure big, divide back: avoids rounding at small sizes
  const cache = new Map<string, number>();
  return (text, f) => {
    const key = `${f.italic ? 'i' : ''}${f.bold ? 'b' : ''}|${f.size}|${f.family}|${text}`;
    const hit = cache.get(key);
    if (hit !== undefined) return hit;
    ctx.font = `${f.italic ? 'italic ' : ''}${f.bold ? 'bold ' : ''}${f.size * SCALE}px "${f.family}"`;
    const w = ctx.measureText(text).width / SCALE;
    cache.set(key, w);
    return w;
  };
}
