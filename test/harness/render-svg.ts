/**
 * Render a serialized slide scene-graph to SVG. Approximation of Figma display
 * (see trust-boundary note in the plan). Shares text wrapping with the mock.
 */
import { SceneNode, SceneFill, SceneRun } from './serialize';
import { imageRegistry } from './figma-mock';
import { wrapText, measureLine, LINE_HEIGHT_FACTOR } from './text-measure';

function clamp255(n: number): number {
  return Math.max(0, Math.min(255, Math.round(n)));
}
function rgbCss(c?: { r: number; g: number; b: number }): string {
  if (!c) return '#000000';
  return `rgb(${clamp255(c.r * 255)},${clamp255(c.g * 255)},${clamp255(c.b * 255)})`;
}
function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function sniffMime(bytes: Uint8Array): string {
  if (bytes.length >= 4 && bytes[0] === 0x89 && bytes[1] === 0x50) return 'image/png';
  if (bytes.length >= 3 && bytes[0] === 0xff && bytes[1] === 0xd8) return 'image/jpeg';
  if (bytes.length >= 4 && bytes[0] === 0x47 && bytes[1] === 0x49) return 'image/gif';
  if (bytes.length >= 12 && bytes[8] === 0x57 && bytes[9] === 0x45) return 'image/webp';
  return 'image/png';
}

let gradId = 0;

function fillToSvg(fill: SceneFill | undefined, defs: string[], box: { w: number; h: number }): { attr: string; extraOpacity: number } {
  if (!fill) return { attr: 'none', extraOpacity: 1 };
  if (fill.type === 'SOLID') {
    return { attr: rgbCss(fill.color), extraOpacity: fill.opacity ?? 1 };
  }
  if (fill.type === 'IMAGE' && fill.imageHash) {
    const rec = imageRegistry.get(fill.imageHash);
    if (rec) {
      const mime = rec.mime || sniffMime(rec.bytes);
      const b64 = Buffer.from(rec.bytes).toString('base64');
      const id = `img${gradId++}`;
      // preserveAspectRatio: FILL=slice, FIT=meet.
      const par = fill.scaleMode === 'FIT' ? 'xMidYMid meet' : 'xMidYMid slice';
      defs.push(
        `<pattern id="${id}" patternUnits="userSpaceOnUse" width="${box.w}" height="${box.h}">` +
        `<image href="data:${mime};base64,${b64}" x="0" y="0" width="${box.w}" height="${box.h}" preserveAspectRatio="${par}"/></pattern>`
      );
      return { attr: `url(#${id})`, extraOpacity: 1 };
    }
    return { attr: 'rgb(230,230,230)', extraOpacity: 1 };
  }
  if ((fill.type === 'GRADIENT_LINEAR' || fill.type === 'GRADIENT_RADIAL') && fill.gradientStops) {
    const id = `grad${gradId++}`;
    const stops = fill.gradientStops
      .map((s) => `<stop offset="${Math.max(0, Math.min(1, s.position)) * 100}%" stop-color="${rgbCss(s.color)}" stop-opacity="${s.color.a ?? 1}"/>`)
      .join('');
    if (fill.type === 'GRADIENT_RADIAL') {
      defs.push(`<radialGradient id="${id}">${stops}</radialGradient>`);
    } else {
      // Derive angle from gradientTransform first row, fallback horizontal.
      let x1 = 0, y1 = 0, x2 = 1, y2 = 0;
      const gt = fill.gradientTransform;
      if (gt && gt[0]) {
        const angle = Math.atan2(gt[1]?.[0] ?? 0, gt[0]?.[0] ?? 1);
        x2 = Math.cos(angle);
        y2 = Math.sin(angle);
      }
      defs.push(`<linearGradient id="${id}" x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}">${stops}</linearGradient>`);
    }
    return { attr: `url(#${id})`, extraOpacity: 1 };
  }
  return { attr: 'none', extraOpacity: 1 };
}

function polygonPoints(cx: number, cy: number, w: number, h: number, n: number): string {
  const pts: string[] = [];
  for (let i = 0; i < n; i++) {
    const a = -Math.PI / 2 + (i * 2 * Math.PI) / n;
    pts.push(`${cx + (w / 2) * Math.cos(a)},${cy + (h / 2) * Math.sin(a)}`);
  }
  return pts.join(' ');
}
function starPoints(cx: number, cy: number, w: number, h: number, n: number, inner: number): string {
  const pts: string[] = [];
  for (let i = 0; i < n * 2; i++) {
    const r = i % 2 === 0 ? 1 : inner;
    const a = -Math.PI / 2 + (i * Math.PI) / n;
    pts.push(`${cx + (w / 2) * r * Math.cos(a)},${cy + (h / 2) * r * Math.sin(a)}`);
  }
  return pts.join(' ');
}

/** Wrap text while tracking the original char index that starts each line. */
function layoutLines(characters: string, fontSize: number, boxWidth: number): Array<{ text: string; startIndex: number }> {
  const result: Array<{ text: string; startIndex: number }> = [];
  let globalIndex = 0;
  const paras = characters.split('\n');
  for (let p = 0; p < paras.length; p++) {
    const para = paras[p];
    const lines = wrapText(para, fontSize, boxWidth);
    let consumed = 0;
    for (const ln of lines) {
      result.push({ text: ln, startIndex: globalIndex + consumed });
      consumed += ln.length;
    }
    globalIndex += para.length + 1; // +1 for the '\n'
  }
  return result;
}

function runAt(runs: SceneRun[] | undefined, idx: number): SceneRun | undefined {
  if (!runs) return undefined;
  for (const r of runs) if (idx >= r.start && idx < r.end) return r;
  return runs[0];
}

function renderNode(node: SceneNode, defs: string[], scale: number): string {
  const x = node.x * scale;
  const y = node.y * scale;
  const w = node.width * scale;
  const h = node.height * scale;
  const parts: string[] = [];

  let transform = '';
  if (node.rotation) {
    // Figma rotation is CCW-positive; SVG rotate() is CW-positive.
    transform = ` transform="rotate(${-node.rotation} ${x + w / 2} ${y + h / 2})"`;
  }

  if (node.type === 'TEXT') {
    parts.push(renderText(node, scale));
  } else if (node.type === 'LINE') {
    const stroke = node.strokes[0];
    const col = stroke ? rgbCss(stroke.color) : '#000000';
    const sw = (node.strokeWeight || 1) * scale;
    const dash = node.dashPattern.length ? ` stroke-dasharray="${node.dashPattern.map((d) => d * scale).join(',')}"` : '';
    parts.push(`<line x1="${x}" y1="${y}" x2="${x + w}" y2="${y + h}" stroke="${col}" stroke-width="${sw}"${dash}${transform}/>`);
  } else {
    const fill = fillToSvg(node.fills[0], defs, { w, h });
    const stroke = node.strokes[0];
    const strokeAttr = stroke
      ? ` stroke="${rgbCss(stroke.color)}" stroke-width="${(node.strokeWeight || 1) * scale}"`
      : '';
    const dash = node.dashPattern.length ? ` stroke-dasharray="${node.dashPattern.map((d) => d * scale).join(',')}"` : '';
    const op = (node.opacity ?? 1) * fill.extraOpacity;
    const opAttr = op < 1 ? ` fill-opacity="${op}"` : '';

    if (node.type === 'VECTOR') {
      const d = ((node as any).vectorPaths || []).map((p: any) => p.data).join(' ');
      const fillAttr = node.fills.length ? fill.attr : 'none';
      // Vector path coords are node-local; node origin sits at (x, y).
      parts.push(`<path d="${d}" fill="${fillAttr}"${opAttr}${strokeAttr}${dash} transform="translate(${x} ${y}) scale(${scale})"/>`);
    } else if (node.type === 'ELLIPSE') {
      const arc = (node as any).arcData;
      const full = !arc || (Math.abs((arc.endingAngle - arc.startingAngle)) >= Math.PI * 2 - 0.001 && (arc.innerRadius ?? 0) === 0);
      if (full) {
        parts.push(`<ellipse cx="${x + w / 2}" cy="${y + h / 2}" rx="${w / 2}" ry="${h / 2}" fill="${fill.attr}"${opAttr}${strokeAttr}${dash}${transform}/>`);
      } else {
        parts.push(`<path d="${arcPath(x + w / 2, y + h / 2, w / 2, h / 2, arc.startingAngle, arc.endingAngle, arc.innerRadius ?? 0)}" fill="${fill.attr}"${opAttr}${strokeAttr}${dash}${transform}/>`);
      }
    } else if (node.type === 'POLYGON') {
      parts.push(`<polygon points="${polygonPoints(x + w / 2, y + h / 2, w, h, node.pointCount || 3)}" fill="${fill.attr}"${opAttr}${strokeAttr}${dash}${transform}/>`);
    } else if (node.type === 'STAR') {
      parts.push(`<polygon points="${starPoints(x + w / 2, y + h / 2, w, h, node.pointCount || 5, node.innerRadius ?? 0.5)}" fill="${fill.attr}"${opAttr}${strokeAttr}${dash}${transform}/>`);
    } else if (node.type === 'GROUP' || node.type === 'PAGE') {
      // container: nothing of its own
    } else {
      // FRAME / RECTANGLE
      const rx = node.cornerRadius ? ` rx="${node.cornerRadius * scale}"` : '';
      const fillAttr = node.fills.length ? fill.attr : 'none';
      parts.push(`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="${fillAttr}"${opAttr}${rx}${strokeAttr}${dash}${transform}/>`);
    }
  }

  for (const child of node.children) parts.push(renderNode(child, defs, scale));
  return parts.join('\n');
}

/** Build an SVG path for a (possibly doughnut) pie slice. Angles in radians. */
function arcPath(cx: number, cy: number, rx: number, ry: number, a0: number, a1: number, innerRatio: number): string {
  const large = (a1 - a0) % (Math.PI * 2) > Math.PI ? 1 : 0;
  const ox = (a: number, r: number) => cx + Math.cos(a) * rx * r;
  const oy = (a: number, r: number) => cy + Math.sin(a) * ry * r;
  if (innerRatio > 0) {
    return [
      `M ${ox(a0, 1)} ${oy(a0, 1)}`,
      `A ${rx} ${ry} 0 ${large} 1 ${ox(a1, 1)} ${oy(a1, 1)}`,
      `L ${ox(a1, innerRatio)} ${oy(a1, innerRatio)}`,
      `A ${rx * innerRatio} ${ry * innerRatio} 0 ${large} 0 ${ox(a0, innerRatio)} ${oy(a0, innerRatio)}`,
      'Z',
    ].join(' ');
  }
  return [
    `M ${cx} ${cy}`,
    `L ${ox(a0, 1)} ${oy(a0, 1)}`,
    `A ${rx} ${ry} 0 ${large} 1 ${ox(a1, 1)} ${oy(a1, 1)}`,
    'Z',
  ].join(' ');
}

function renderText(node: SceneNode, scale: number): string {
  const chars = node.characters ?? '';
  if (!chars.trim()) return '';
  const runs = node.runs ?? [];
  const baseSize = runs.length ? mostCommonSize(runs) : 12;
  const boxW = node.width;
  const lines = layoutLines(chars, baseSize, boxW);
  const lineH = baseSize * LINE_HEIGHT_FACTOR;
  const totalH = lines.length * lineH;

  let startY = node.y;
  if (node.textAlignVertical === 'CENTER') startY = node.y + (node.height - totalH) / 2;
  else if (node.textAlignVertical === 'BOTTOM') startY = node.y + (node.height - totalH);

  const out: string[] = [];
  let i = 0;
  for (const line of lines) {
    const style = runAt(runs, line.startIndex);
    const size = (style?.fontSize ?? baseSize);
    const fontW = (style?.fontStyle || '').toLowerCase().includes('bold') ? 'bold' : 'normal';
    const fontI = (style?.fontStyle || '').toLowerCase().includes('italic') ? 'italic' : 'normal';
    const fam = style?.fontFamily || 'sans-serif';
    const col = rgbCss(style?.color);
    const deco = style?.decoration === 'UNDERLINE' ? ' text-decoration="underline"' : style?.decoration === 'STRIKETHROUGH' ? ' text-decoration="line-through"' : '';
    const lineW = measureLine(line.text, size);
    let tx = node.x;
    let anchor = 'start';
    if (node.textAlignHorizontal === 'CENTER') { tx = node.x + node.width / 2; anchor = 'middle'; }
    else if (node.textAlignHorizontal === 'RIGHT') { tx = node.x + node.width; anchor = 'end'; }
    const baseY = startY + i * lineH + size * 0.8; // baseline approximation
    out.push(
      `<text x="${tx * scale}" y="${baseY * scale}" font-family="${esc(fam)}, sans-serif" font-size="${size * scale}" ` +
      `font-weight="${fontW}" font-style="${fontI}" fill="${col}" text-anchor="${anchor}"${deco}>${esc(line.text)}</text>`
    );
    void lineW;
    i++;
  }
  return out.join('\n');
}

function mostCommonSize(runs: SceneRun[]): number {
  const counts = new Map<number, number>();
  for (const r of runs) counts.set(r.fontSize, (counts.get(r.fontSize) ?? 0) + (r.end - r.start));
  let best = 12, bestN = -1;
  for (const [sz, n] of counts) if (n > bestN) { bestN = n; best = sz; }
  return best;
}

export function renderSlideSVG(root: SceneNode, slideWidth: number, slideHeight: number, scale = 2): string {
  gradId = 0;
  const defs: string[] = [];
  const body = renderNode(root, defs, scale);
  const W = Math.round(slideWidth * scale);
  const H = Math.round(slideHeight * scale);
  return (
    `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">` +
    `<rect x="0" y="0" width="${W}" height="${H}" fill="#ffffff"/>` +
    `<defs>${defs.join('')}</defs>` +
    body +
    `</svg>`
  );
}
