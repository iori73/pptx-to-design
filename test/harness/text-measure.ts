/**
 * Deterministic text measurement / wrapping shared between the figma mock
 * (textAutoResize='HEIGHT' height simulation) and the SVG renderer, so the two
 * always agree on line breaks. This is an APPROXIMATION of Figma's real layout
 * engine — good enough to detect layout drift, not pixel-perfect.
 */

export const LINE_HEIGHT_FACTOR = 1.2;

/** Approximate advance width of a single character at a given font size. */
function charWidth(ch: string, fontSize: number): number {
  const code = ch.codePointAt(0) ?? 0;
  // CJK / full-width ranges render roughly square.
  const isWide =
    (code >= 0x1100 && code <= 0x115f) || // Hangul Jamo
    (code >= 0x2e80 && code <= 0xa4cf) || // CJK radicals .. Yi
    (code >= 0xac00 && code <= 0xd7a3) || // Hangul syllables
    (code >= 0xf900 && code <= 0xfaff) || // CJK compat ideographs
    (code >= 0xfe30 && code <= 0xfe4f) || // CJK compat forms
    (code >= 0xff00 && code <= 0xff60) || // Fullwidth forms
    (code >= 0xffe0 && code <= 0xffe6);
  if (isWide) return fontSize * 1.0;
  if (ch === ' ') return fontSize * 0.28;
  if (ch === 'i' || ch === 'l' || ch === '.' || ch === ',' || ch === "'") return fontSize * 0.28;
  if (ch === 'm' || ch === 'w' || ch === 'W' || ch === 'M') return fontSize * 0.82;
  return fontSize * 0.52; // average latin glyph
}

/** Width of a string segment with no wrapping. */
export function measureLine(text: string, fontSize: number): number {
  let w = 0;
  for (const ch of text) w += charWidth(ch, fontSize);
  return w;
}

/**
 * Wrap text into display lines for a fixed box width. Honors explicit "\n".
 * Wraps on spaces where possible, falls back to per-character for long /
 * space-less runs (e.g. CJK).
 */
export function wrapText(text: string, fontSize: number, boxWidth: number): string[] {
  const out: string[] = [];
  const maxW = Math.max(1, boxWidth);
  for (const para of text.split('\n')) {
    if (para.length === 0) {
      out.push('');
      continue;
    }
    let line = '';
    let lineW = 0;
    let wordStart = 0;
    const flush = () => {
      out.push(line);
      line = '';
      lineW = 0;
    };
    // Tokenize keeping spaces attached to preceding word.
    const tokens = para.match(/\S+\s*|\s+/g) ?? [para];
    for (const token of tokens) {
      const tokenW = measureLine(token, fontSize);
      if (lineW > 0 && lineW + tokenW > maxW) {
        flush();
      }
      if (tokenW > maxW) {
        // Token itself too wide — break per character.
        for (const ch of token) {
          const cw = charWidth(ch, fontSize);
          if (lineW > 0 && lineW + cw > maxW) flush();
          line += ch;
          lineW += cw;
        }
      } else {
        line += token;
        lineW += tokenW;
      }
    }
    flush();
    void wordStart;
  }
  return out;
}

/** Simulated height of an auto-height text box. */
export function measureHeight(text: string, fontSize: number, boxWidth: number): number {
  const lines = wrapText(text, fontSize, boxWidth);
  return Math.max(1, lines.length) * fontSize * LINE_HEIGHT_FACTOR;
}
