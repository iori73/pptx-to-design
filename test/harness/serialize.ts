/**
 * Serialize the mock Figma page into a plain scene-graph (absolute coords,
 * resolved text runs) for rendering and per-element diffing.
 */
import { MockNode, TextNode } from './figma-mock';

export interface SceneFill {
  type: string;
  color?: { r: number; g: number; b: number; a?: number };
  opacity?: number;
  imageHash?: string;
  scaleMode?: string;
  gradientStops?: Array<{ color: { r: number; g: number; b: number; a?: number }; position: number }>;
  gradientTransform?: number[][];
}

export interface SceneRun {
  start: number;
  end: number;
  text: string;
  fontFamily: string;
  fontStyle: string;
  fontSize: number;
  color: { r: number; g: number; b: number; a?: number };
  decoration: string;
}

export interface SceneNode {
  id: string;
  type: string;
  name: string;
  x: number; // absolute
  y: number;
  width: number;
  height: number;
  rotation: number;
  opacity: number;
  fills: SceneFill[];
  strokes: SceneFill[];
  strokeWeight: number;
  dashPattern: number[];
  cornerRadius: number;
  pointCount?: number;
  innerRadius?: number;
  arcData?: any;
  vectorPaths?: Array<{ windingRule: string; data: string }>;
  // text
  characters?: string;
  textAlignHorizontal?: string;
  textAlignVertical?: string;
  runs?: SceneRun[];
  children: SceneNode[];
}

function normFills(fills: any): SceneFill[] {
  if (!Array.isArray(fills)) return [];
  return fills.map((f) => ({
    type: f.type,
    color: f.color,
    opacity: f.opacity,
    imageHash: f.imageHash,
    scaleMode: f.scaleMode,
    gradientStops: f.gradientStops,
    gradientTransform: f.gradientTransform,
  }));
}

function pick<T>(ranges: Array<{ start: number; end: number; value: T }>, pos: number): T | undefined {
  // Last matching range wins (later setRange calls override).
  for (let i = ranges.length - 1; i >= 0; i--) {
    if (pos >= ranges[i].start && pos < ranges[i].end) return ranges[i].value;
  }
  return undefined;
}

function buildRuns(t: TextNode): SceneRun[] {
  const chars = [...t.characters];
  const runs: SceneRun[] = [];
  let cur: SceneRun | null = null;
  for (let i = 0; i < chars.length; i++) {
    const font = pick(t.rangeFont, i) ?? t.fontName;
    const size = pick(t.rangeSize, i) ?? t.fontSize;
    const fill = pick(t.rangeFill, i);
    const deco = pick(t.rangeDeco, i) ?? 'NONE';
    const color = (fill && fill[0] && fill[0].color) || (t.fills[0] && t.fills[0].color) || { r: 0, g: 0, b: 0 };
    const sig = `${font.family}|${font.style}|${size}|${color.r},${color.g},${color.b}|${deco}`;
    if (cur && (cur as any)._sig === sig) {
      cur.text += chars[i];
      cur.end = i + 1;
    } else {
      cur = {
        start: i,
        end: i + 1,
        text: chars[i],
        fontFamily: font.family,
        fontStyle: font.style,
        fontSize: size,
        color,
        decoration: deco,
      };
      (cur as any)._sig = sig;
      runs.push(cur);
    }
  }
  for (const r of runs) delete (r as any)._sig;
  return runs;
}

export function serializeNode(node: MockNode): SceneNode {
  const isText = node.type === 'TEXT';
  const t = node as unknown as TextNode;
  const height = isText ? t.computedHeight : node.height;
  const out: SceneNode = {
    id: node.id,
    type: node.type,
    name: node.name,
    x: node.absoluteX,
    y: node.absoluteY,
    width: node.width,
    height,
    rotation: node.rotation || 0,
    opacity: node.opacity ?? 1,
    fills: normFills(node.fills),
    strokes: normFills(node.strokes),
    strokeWeight: node.strokeWeight || 0,
    dashPattern: node.dashPattern || [],
    cornerRadius: typeof node.cornerRadius === 'number' ? node.cornerRadius : 0,
    children: node.children.map(serializeNode),
  };
  if (node.type === 'POLYGON') out.pointCount = (node as any).pointCount;
  if (node.type === 'STAR') { out.pointCount = (node as any).pointCount; out.innerRadius = (node as any).innerRadius; }
  if (node.type === 'ELLIPSE') out.arcData = (node as any).arcData;
  if (node.type === 'VECTOR') out.vectorPaths = (node as any).vectorPaths;
  if (isText) {
    out.characters = t.characters;
    out.textAlignHorizontal = t.textAlignHorizontal;
    out.textAlignVertical = t.textAlignVertical;
    out.runs = buildRuns(t);
  }
  return out;
}

export interface SlideScene {
  index: number;
  width: number;
  height: number;
  root: SceneNode;
}
