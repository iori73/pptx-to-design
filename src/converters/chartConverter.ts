import { PPTXChartElement, PPTXChartSeries } from '../types/pptx';

/**
 * IMPORTANT positioning note: Figma's appendChild preserves a node's *absolute*
 * position and recomputes its local x/y. So a child's x/y must be set AFTER it
 * is appended to its parent, otherwise the values are reinterpreted as absolute
 * coordinates and the child lands in the wrong place when the chart frame is not
 * at the origin. Every add* helper below appends first, then positions.
 */

/** Fallback palette when a series/slice has no explicit color. */
const PALETTE: RGB[] = [
  { r: 0.27, g: 0.45, b: 0.77 },
  { r: 0.85, g: 0.37, b: 0.31 },
  { r: 0.36, g: 0.68, b: 0.43 },
  { r: 0.93, g: 0.69, b: 0.27 },
  { r: 0.55, g: 0.42, b: 0.74 },
  { r: 0.30, g: 0.69, b: 0.78 },
];

const AXIS: RGB = { r: 0.78, g: 0.78, b: 0.78 };
const GRID: RGB = { r: 0.9, g: 0.9, b: 0.9 };
const LABEL: RGB = { r: 0.4, g: 0.4, b: 0.4 };

let fontsLoaded = false;
async function ensureFonts(): Promise<void> {
  if (fontsLoaded) return;
  await Promise.all([
    figma.loadFontAsync({ family: 'Inter', style: 'Regular' }),
    figma.loadFontAsync({ family: 'Inter', style: 'Medium' }),
  ]);
  fontsLoaded = true;
}

/**
 * Convert a PPTX chart element into Figma. Column/bar/line/pie/doughnut/area
 * are rendered natively from the parsed series data; anything else (or a render
 * error) falls back to a labelled placeholder.
 */
export async function convertChartElement(
  element: PPTXChartElement,
  parent: FrameNode | GroupNode
): Promise<FrameNode> {
  if (element.imageData) {
    return await createChartFromImage(element, parent);
  }

  const frame = figma.createFrame();
  frame.name = element.name || `Chart (${element.chartType})`;
  frame.resize(Math.max(element.width, 1), Math.max(element.height, 1));
  frame.fills = [{ type: 'SOLID', color: { r: 1, g: 1, b: 1 } }];
  frame.clipsContent = true;
  parent.appendChild(frame);
  frame.x = element.x;
  frame.y = element.y;
  if (element.rotation) frame.rotation = -element.rotation;

  const W = frame.width;
  const hasData =
    element.series.length > 0 && element.series.some((s) => s.values.length > 0);

  try {
    await ensureFonts();
    const PAD = 10;
    let top = PAD;

    if (element.title) {
      const t = addText(frame, element.title, 12, 'Medium', LABEL, PAD, top, Math.max(W - PAD * 2, 1), 'CENTER');
      top += t.height + 6;
    }

    if (!hasData || element.chartType === 'unsupported') {
      renderUnsupported(frame, element, top);
    } else if (element.chartType === 'pie' || element.chartType === 'doughnut') {
      renderPie(frame, element, top);
    } else {
      renderCartesian(frame, element, top);
    }
  } catch (e) {
    console.warn('Chart render failed, using placeholder:', e);
    for (const c of [...frame.children]) c.remove();
    frame.fills = [{ type: 'SOLID', color: { r: 0.97, g: 0.97, b: 0.97 } }];
    frame.strokes = [{ type: 'SOLID', color: { r: 0.85, g: 0.85, b: 0.85 } }];
    frame.strokeWeight = 1;
  }

  return frame;
}

/** Cartesian charts: column, bar (horizontal), line, area. */
function renderCartesian(frame: FrameNode, el: PPTXChartElement, top: number): void {
  const PAD = 10;
  const W = frame.width;
  const H = frame.height;
  const cats = el.categories;
  const series = el.series;
  const horizontal = el.chartType === 'bar';

  // Legend (only with named series).
  const named = series.filter((s) => s.name);
  const legendH = named.length > 0 ? 20 : 0;
  if (legendH) {
    drawLegend(frame, named.map((s) => ({ label: s.name!, color: seriesColor(s, series.indexOf(s)) })), H - PAD - 14, W);
  }

  // Max value (stacked => per-category sums).
  const maxVal = niceMax(computeMax(series, cats.length, !!el.stacked));
  const valTicks = 4;

  const catLabelSpace = horizontal ? 70 : 18;
  const valLabelSpace = horizontal ? 18 : 40;

  const plot = horizontal
    ? { x: PAD + catLabelSpace, y: top, w: W - PAD * 2 - catLabelSpace, h: H - top - PAD - legendH - valLabelSpace }
    : { x: PAD + valLabelSpace, y: top, w: W - PAD * 2 - valLabelSpace, h: H - top - PAD - legendH - catLabelSpace };
  if (plot.w < 8 || plot.h < 8) return;

  // Value gridlines + labels.
  for (let t = 0; t <= valTicks; t++) {
    const frac = t / valTicks;
    const value = maxVal * frac;
    if (horizontal) {
      const x = plot.x + plot.w * frac;
      addLine(frame, x, plot.y, x, plot.y + plot.h, t === 0 ? AXIS : GRID);
      addText(frame, fmtNum(value), 8, 'Regular', LABEL, x - 20, plot.y + plot.h + 3, 40, 'CENTER');
    } else {
      const y = plot.y + plot.h - plot.h * frac;
      addLine(frame, plot.x, y, plot.x + plot.w, y, t === 0 ? AXIS : GRID);
      addText(frame, fmtNum(value), 8, 'Regular', LABEL, PAD - 4, y - 6, valLabelSpace - 2, 'RIGHT');
    }
  }

  const n = cats.length || 1;
  const slot = (horizontal ? plot.h : plot.w) / n;

  if (el.chartType === 'column' || el.chartType === 'bar') {
    const s = series.length || 1;
    const groupSize = slot * 0.7;
    const barSize = el.stacked ? groupSize : groupSize / s;

    for (let ci = 0; ci < n; ci++) {
      let stackAcc = 0;
      for (let si = 0; si < series.length; si++) {
        const val = series[si].values[ci] ?? 0;
        const len = (Math.abs(val) / maxVal) * (horizontal ? plot.w : plot.h);
        const color = seriesColor(series[si], si);
        if (horizontal) {
          const thickness = Math.max(barSize * 0.9, 1);
          const y = plot.y + ci * slot + (slot - groupSize) / 2 + (el.stacked ? 0 : si * barSize);
          addRect(frame, plot.x + (el.stacked ? stackAcc : 0), y, Math.max(len, 1), thickness, color);
        } else {
          const thickness = Math.max(barSize * 0.9, 1);
          const x = plot.x + ci * slot + (slot - groupSize) / 2 + (el.stacked ? 0 : si * barSize);
          addRect(frame, x, plot.y + plot.h - len - (el.stacked ? stackAcc : 0), thickness, Math.max(len, 1), color);
        }
        stackAcc += len;
      }
      addCatLabel(frame, cats[ci], plot, slot, ci, horizontal, catLabelSpace, PAD);
    }
  } else if (el.chartType === 'line' || el.chartType === 'area') {
    for (let si = 0; si < series.length; si++) {
      const color = seriesColor(series[si], si);
      const pts: { x: number; y: number }[] = [];
      for (let ci = 0; ci < n; ci++) {
        const val = series[si].values[ci] ?? 0;
        pts.push({ x: plot.x + (ci + 0.5) * slot, y: plot.y + plot.h - (val / maxVal) * plot.h });
      }
      if (el.chartType === 'area') drawArea(frame, pts, plot.y + plot.h, color);
      drawPolyline(frame, pts, color);
    }
    for (let ci = 0; ci < n; ci++) {
      addCatLabel(frame, cats[ci], plot, slot, ci, horizontal, catLabelSpace, PAD);
    }
  }
}

/** Pie / doughnut. */
function renderPie(frame: FrameNode, el: PPTXChartElement, top: number): void {
  const PAD = 10;
  const W = frame.width;
  const H = frame.height;
  const ser = el.series[0];
  if (!ser) return;
  const values = ser.values;
  const total = values.reduce((a, b) => a + Math.abs(b), 0);
  if (total <= 0) return;

  const legendH = el.categories.length > 0 ? 20 : 0;
  const avail = { w: W - PAD * 2, h: H - top - PAD - legendH };
  const d = Math.max(Math.min(avail.w, avail.h), 1);
  const cx = PAD + (avail.w - d) / 2;
  const cy = top + (avail.h - d) / 2;
  const innerRadius =
    el.chartType === 'doughnut' ? Math.min(Math.max((el.holeSize ?? 50) / 100, 0), 0.9) : 0;

  let angle = -Math.PI / 2; // start at 12 o'clock
  for (let i = 0; i < values.length; i++) {
    const sweep = (Math.abs(values[i]) / total) * Math.PI * 2;
    const slice = figma.createEllipse();
    slice.resize(d, d);
    slice.fills = [{ type: 'SOLID', color: PALETTE[i % PALETTE.length] }];
    frame.appendChild(slice);
    slice.x = cx;
    slice.y = cy;
    slice.arcData = { startingAngle: angle, endingAngle: angle + sweep, innerRadius };
    angle += sweep;
  }

  if (legendH) {
    drawLegend(frame, el.categories.map((c, i) => ({ label: c, color: PALETTE[i % PALETTE.length] })), H - PAD - 14, W);
  }
}

/** Placeholder for unsupported chart types (scatter, funnel, treemap, …). */
function renderUnsupported(frame: FrameNode, el: PPTXChartElement, top: number): void {
  const PAD = 10;
  frame.fills = [{ type: 'SOLID', color: { r: 0.96, g: 0.96, b: 0.97 } }];
  frame.strokes = [{ type: 'SOLID', color: { r: 0.85, g: 0.85, b: 0.85 } }];
  frame.strokeWeight = 1;
  const label = el.unsupportedLabel ? `[${capitalize(el.unsupportedLabel)} chart]` : '[Chart]';
  const y = Math.max(top, (frame.height - 14) / 2);
  addText(frame, label, 11, 'Regular', LABEL, PAD, y, Math.max(frame.width - PAD * 2, 1), 'CENTER');
}

// ---- primitives (append first, then position) ------------------------------

function addRect(frame: FrameNode, x: number, y: number, w: number, h: number, color: RGB): void {
  const rect = figma.createRectangle();
  rect.resize(Math.max(w, 0.01), Math.max(h, 0.01));
  rect.fills = [{ type: 'SOLID', color }];
  frame.appendChild(rect);
  rect.x = x;
  rect.y = y;
}

function addLine(frame: FrameNode, x1: number, y1: number, x2: number, y2: number, color: RGB): void {
  const line = figma.createLine();
  const dx = x2 - x1, dy = y2 - y1;
  line.resize(Math.max(Math.sqrt(dx * dx + dy * dy), 0.01), 0);
  line.strokes = [{ type: 'SOLID', color }];
  line.strokeWeight = 1;
  frame.appendChild(line);
  line.x = x1;
  line.y = y1;
  line.rotation = -(Math.atan2(dy, dx) * 180) / Math.PI;
}

function addText(
  frame: FrameNode, characters: string, size: number, style: 'Regular' | 'Medium',
  color: RGB, x: number, y: number, w?: number, align?: 'LEFT' | 'CENTER' | 'RIGHT'
): TextNode {
  const t = figma.createText();
  t.fontName = { family: 'Inter', style };
  t.characters = characters;
  t.fontSize = size;
  t.fills = [{ type: 'SOLID', color }];
  if (w !== undefined) t.resize(Math.max(w, 1), t.height);
  if (align) t.textAlignHorizontal = align;
  frame.appendChild(t);
  t.x = x;
  t.y = y;
  return t;
}

function addCatLabel(
  frame: FrameNode, text: string, plot: { x: number; y: number; w: number; h: number },
  slot: number, ci: number, horizontal: boolean, catLabelSpace: number, pad: number
): void {
  if (horizontal) {
    addText(frame, text, 8, 'Regular', LABEL, pad - 4, plot.y + ci * slot + slot / 2 - 6, catLabelSpace - 2, 'RIGHT');
  } else {
    addText(frame, text, 8, 'Regular', LABEL, plot.x + ci * slot, plot.y + plot.h + 3, slot, 'CENTER');
  }
}

function drawLegend(
  frame: FrameNode, items: { label: string; color: RGB }[], y: number, frameW: number
): void {
  const swatch = 10, gap = 6, itemGap = 14;
  const widths = items.map((it) => swatch + gap + estTextWidth(it.label, 9));
  const totalW = widths.reduce((a, b) => a + b, 0) + itemGap * Math.max(items.length - 1, 0);
  let x = Math.max((frameW - totalW) / 2, 6);
  items.forEach((it, i) => {
    addRect(frame, x, y, swatch, swatch, it.color);
    // Give the label a generous width so it stays on one line (no per-char wrap).
    addText(frame, it.label, 9, 'Regular', LABEL, x + swatch + gap, y - 1, estTextWidth(it.label, 9) + 4, 'LEFT');
    x += widths[i] + itemGap;
  });
}

function drawPolyline(frame: FrameNode, pts: { x: number; y: number }[], color: RGB): void {
  if (pts.length < 2) {
    if (pts.length === 1) dot(frame, pts[0], color);
    return;
  }
  const v = figma.createVector();
  v.vectorPaths = [{ windingRule: 'NONE', data: 'M ' + pts.map((p) => `${round(p.x)} ${round(p.y)}`).join(' L ') }];
  v.strokes = [{ type: 'SOLID', color }];
  v.strokeWeight = 2;
  v.strokeCap = 'ROUND';
  v.strokeJoin = 'ROUND';
  v.fills = [];
  frame.appendChild(v);
  v.x = 0;
  v.y = 0;
}

function drawArea(frame: FrameNode, pts: { x: number; y: number }[], baseline: number, color: RGB): void {
  if (pts.length < 2) return;
  const v = figma.createVector();
  v.vectorPaths = [{
    windingRule: 'NONZERO',
    data:
      `M ${round(pts[0].x)} ${round(baseline)} ` +
      pts.map((p) => `L ${round(p.x)} ${round(p.y)}`).join(' ') +
      ` L ${round(pts[pts.length - 1].x)} ${round(baseline)} Z`,
  }];
  v.fills = [{ type: 'SOLID', color, opacity: 0.25 }];
  v.strokes = [];
  frame.appendChild(v);
  v.x = 0;
  v.y = 0;
}

function dot(frame: FrameNode, p: { x: number; y: number }, color: RGB): void {
  const e = figma.createEllipse();
  e.resize(4, 4);
  e.fills = [{ type: 'SOLID', color }];
  frame.appendChild(e);
  e.x = p.x - 2;
  e.y = p.y - 2;
}

// ---- math / utils ----------------------------------------------------------

function computeMax(series: PPTXChartSeries[], catCount: number, stacked: boolean): number {
  let max = 0;
  if (stacked) {
    for (let ci = 0; ci < catCount; ci++) {
      let sum = 0;
      for (const s of series) sum += Math.abs(s.values[ci] ?? 0);
      if (sum > max) max = sum;
    }
  } else {
    for (const s of series) for (const v of s.values) if (Math.abs(v) > max) max = Math.abs(v);
  }
  return max;
}

/** Round a max value up to a clean axis bound. */
function niceMax(v: number): number {
  if (v <= 0) return 1;
  const exp = Math.floor(Math.log10(v));
  const base = Math.pow(10, exp);
  const frac = v / base;
  const niceFrac = frac <= 1 ? 1 : frac <= 2 ? 2 : frac <= 2.5 ? 2.5 : frac <= 5 ? 5 : 10;
  return niceFrac * base;
}

function fmtNum(v: number): string {
  if (v >= 10000) return Math.round(v).toLocaleString();
  if (Number.isInteger(v)) return String(v);
  return String(Math.round(v * 10) / 10);
}

function seriesColor(s: PPTXChartSeries, index: number): RGB {
  return s.color ? hexToRgb(s.color) : PALETTE[index % PALETTE.length];
}

function estTextWidth(text: string, size: number): number {
  return text.length * size * 0.62;
}

function round(n: number): number {
  return Math.round(n * 100) / 100;
}

function capitalize(s: string): string {
  return s.charAt(0).toUpperCase() + s.slice(1);
}

function hexToRgb(hex: string): RGB {
  const c = hex.replace('#', '');
  return {
    r: parseInt(c.substring(0, 2), 16) / 255,
    g: parseInt(c.substring(2, 4), 16) / 255,
    b: parseInt(c.substring(4, 6), 16) / 255,
  };
}

/** Legacy path: render a chart that was pre-rasterized to an image. */
async function createChartFromImage(
  element: PPTXChartElement,
  parent: FrameNode | GroupNode
): Promise<FrameNode> {
  const frame = figma.createFrame();
  frame.name = element.name || `Chart (${element.chartType})`;
  frame.resize(Math.max(element.width, 1), Math.max(element.height, 1));
  try {
    const image = figma.createImage(element.imageData!);
    frame.fills = [{ type: 'IMAGE', imageHash: image.hash, scaleMode: 'FILL' }];
  } catch (error) {
    console.error('Error creating chart image:', error);
    frame.fills = [{ type: 'SOLID', color: { r: 0.97, g: 0.97, b: 0.97 } }];
  }
  parent.appendChild(frame);
  frame.x = element.x;
  frame.y = element.y;
  if (element.rotation) frame.rotation = -element.rotation;
  return frame;
}
