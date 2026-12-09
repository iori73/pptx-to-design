/**
 * "Auto Layout" for inferred containers (cards).
 *
 * Turns a container Frame whose children form a top-to-bottom stack into a
 * vertical Auto Layout frame, so the card reflows when its text is edited.
 * Works from the original PPTX boxes and only applies when the predicted
 * positions stay within MAX_DRIFT px of the originals; otherwise the card is
 * left with exact absolute positions (the caller keeps it as is).
 *
 * Rules:
 *  - Children are sorted by top edge. Children whose vertical extents overlap
 *    (e.g. an avatar circle and its photo) become one absolutely-positioned
 *    "cluster" frame, which is a single stack item.
 *  - Items spanning (nearly) the full content width fill the width (STRETCH).
 *    Narrower items are wrapped in a full-width row that keeps their
 *    alignment (left offset, centered or right).
 *  - One item spacing for the whole stack. Where a gap differs, a text item
 *    absorbs the difference through minHeight (its PPTX box height) and a
 *    wrapper through paddingBottom; anything left over counts as drift.
 *  - A border "Background" layer stays absolutely positioned behind the stack.
 */

export interface StackEntry {
  node: SceneNode;
  /** Original PPTX box relative to the container frame. */
  box: { x: number; y: number; w: number; h: number };
}

/** Largest allowed movement of any item (px) before we keep exact positions. */
export const MAX_DRIFT = 3;
/** An item is "full width" when both edges are within this of the content edges. */
const STRETCH_SLACK = 4;
const EPS = 0.5;

type Align = 'STRETCH' | 'MIN' | 'CENTER' | 'MAX' | 'OFFSET';

interface PlanItem {
  entries: StackEntry[];
  box: { x: number; y: number; w: number; h: number };
  isText: boolean;
  align: Align;
  /** Height the item occupies in the stack (box height, before absorption). */
  h: number;
  /** Extra height absorbed below this item (minHeight / paddingBottom). */
  extra: number;
  /** Smallest height a text item can be squeezed to (its rendered height). */
  minContentH: number;
}

export interface StackPlan {
  items: PlanItem[];
  paddingTop: number;
  paddingLeft: number;
  paddingRight: number;
  spacing: number;
  contentL: number;
  contentR: number;
  maxDrift: number;
}

/**
 * Plan a vertical stack, or return null when the children are not a clean
 * stack (rotation, overlaps that can't be clustered, drift too large).
 */
/** Why the last planVerticalStack call returned null (for tests/debugging). */
export let lastRejectReason = '';

export function planVerticalStack(frameW: number, frameH: number, entries: StackEntry[]): StackPlan | null {
  lastRejectReason = '';
  const reject = (why: string) => { lastRejectReason = why; return null; };
  if (entries.length < 2) return reject('fewer than 2 children');
  if (entries.some((e) => (e.node as any).rotation)) return reject('rotated child');

  // 1. Sort by top edge and cluster vertically-overlapping entries.
  const sorted = [...entries].sort((a, b) => a.box.y - b.box.y || a.box.x - b.box.x);
  const clusters: StackEntry[][] = [];
  let bottom = -Infinity;
  for (const e of sorted) {
    if (clusters.length && e.box.y < bottom - EPS) {
      clusters[clusters.length - 1].push(e);
      bottom = Math.max(bottom, e.box.y + e.box.h);
    } else {
      clusters.push([e]);
      bottom = e.box.y + e.box.h;
    }
  }
  if (clusters.length < 2) return reject('children overlap into one cluster');

  const items: PlanItem[] = clusters.map((group) => {
    const x0 = Math.min(...group.map((e) => e.box.x));
    const y0 = Math.min(...group.map((e) => e.box.y));
    const x1 = Math.max(...group.map((e) => e.box.x + e.box.w));
    const y1 = Math.max(...group.map((e) => e.box.y + e.box.h));
    const single = group.length === 1 ? group[0] : null;
    const isText = !!single && single.node.type === 'TEXT';
    return {
      entries: group,
      box: { x: x0, y: y0, w: x1 - x0, h: y1 - y0 },
      isText,
      align: 'MIN',
      h: y1 - y0,
      extra: 0,
      minContentH: isText ? Math.min(y1 - y0, (single!.node as any).height ?? 0) : y1 - y0,
    };
  });

  // 2. Horizontal: content edges from full-width candidates (median), then
  //    classify each item.
  const lefts = items.map((i) => i.box.x);
  const rights = items.map((i) => i.box.x + i.box.w);
  const minL = Math.min(...lefts);
  const maxR = Math.max(...rights);
  const wide = items.filter((i) => i.box.x - minL <= STRETCH_SLACK && maxR - (i.box.x + i.box.w) <= STRETCH_SLACK);
  const contentL = wide.length ? median(wide.map((i) => i.box.x)) : minL;
  const contentR = wide.length ? median(wide.map((i) => i.box.x + i.box.w)) : maxR;
  const contentW = contentR - contentL;
  for (const it of items) {
    const l = it.box.x - contentL;
    const r = contentR - (it.box.x + it.box.w);
    if (Math.abs(l) <= STRETCH_SLACK && Math.abs(r) <= STRETCH_SLACK) it.align = 'STRETCH';
    else if (Math.abs(l - r) <= 2 && it.box.w < contentW) it.align = 'CENTER';
    else if (Math.abs(l) <= 1) it.align = 'MIN';
    else if (Math.abs(r) <= 1) it.align = 'MAX';
    else it.align = 'OFFSET';
    if (it.box.x < contentL - STRETCH_SLACK || it.box.x + it.box.w > contentR + STRETCH_SLACK) return reject('item outside content edges: ' + it.entries[0].node.name);
  }

  // 3. Vertical: one spacing, gaps absorbed where possible.
  const gaps = items.slice(1).map((it, i) => it.box.y - (items[i].box.y + items[i].h));
  // Text grows via minHeight, clusters/rows via their own height; a bare
  // full-width shape (e.g. a divider line) cannot absorb a gap.
  const absorbable = (i: number) => items[i].isText || items[i].entries.length > 1 || items[i].align !== 'STRETCH';
  const fixedGaps = gaps.filter((_, i) => !absorbable(i));
  let spacing = fixedGaps.length ? median(fixedGaps) : Math.min(...gaps);
  spacing = Math.round(Math.max(0, spacing) * 10) / 10;

  for (let i = 0; i < gaps.length; i++) {
    const diff = gaps[i] - spacing;
    const it = items[i];
    if (!absorbable(i)) continue;
    if (it.isText) {
      it.extra = Math.max(diff, it.minContentH - it.h);
    } else if (diff > 0) {
      it.extra = diff;
    }
  }

  // 4. Predict positions and measure drift.
  const paddingTop = items[0].box.y;
  let y = paddingTop;
  let maxDrift = 0;
  for (const it of items) {
    maxDrift = Math.max(maxDrift, Math.abs(y - it.box.y));
    if (it.align === 'STRETCH') maxDrift = Math.max(maxDrift, Math.abs(it.box.x - contentL), Math.abs(contentR - (it.box.x + it.box.w)));
    y += it.h + it.extra + spacing;
  }
  if (y - spacing > frameH + MAX_DRIFT) return reject('stack taller than frame: ' + (y - spacing).toFixed(1));
  if (maxDrift > MAX_DRIFT) return reject('drift ' + maxDrift.toFixed(1) + 'px');

  return {
    items,
    paddingTop,
    paddingLeft: contentL,
    paddingRight: frameW - contentR,
    spacing,
    contentL,
    contentR,
    maxDrift,
  };
}

/**
 * Apply a plan to the container frame. `background` (if any) stays absolutely
 * positioned at the back. Children must already be inside `frame` at their
 * exact positions.
 */
export function applyVerticalStack(frame: FrameNode, plan: StackPlan, background: SceneNode | null): void {
  // Turning Auto Layout on can make Figma hug the content before the sizing
  // modes below apply, so put the card's size back afterwards.
  const width = frame.width;
  const height = frame.height;
  frame.layoutMode = 'VERTICAL';
  frame.primaryAxisSizingMode = 'FIXED';
  frame.counterAxisSizingMode = 'FIXED';
  frame.resize(width, height);
  frame.primaryAxisAlignItems = 'MIN';
  frame.counterAxisAlignItems = 'MIN';
  frame.itemSpacing = plan.spacing;
  frame.paddingTop = plan.paddingTop;
  frame.paddingBottom = 0;
  frame.paddingLeft = plan.paddingLeft;
  frame.paddingRight = plan.paddingRight;

  if (background) {
    frame.insertChild(0, background);
    (background as FrameNode).layoutPositioning = 'ABSOLUTE';
    background.x = 0;
    background.y = 0;
  }

  const contentW = plan.contentR - plan.contentL;
  for (const it of plan.items) {
    if (it.entries.length > 1) {
      // Overlapping pieces: one full-width frame holding them at their
      // offsets, kept in place horizontally by constraints.
      const cluster = makeCluster(frame, it, plan.contentL, contentW);
      cluster.layoutAlign = 'STRETCH';
      continue;
    }
    const node = it.entries[0].node;

    if (it.align === 'STRETCH') {
      frame.appendChild(node);
      (node as FrameNode).layoutAlign = 'STRETCH';
      if (it.isText) {
        (node as TextNode).minHeight = Math.max(0, it.h + it.extra);
      }
    } else if (it.align === 'MIN' && !it.extra) {
      frame.appendChild(node);
    } else {
      // Full-width row that keeps the item's horizontal position.
      const row = figma.createFrame();
      row.name = node.name;
      row.fills = [];
      row.clipsContent = false;
      row.resize(Math.max(1, contentW), Math.max(1, it.h));
      frame.appendChild(row);
      row.layoutMode = 'HORIZONTAL';
      row.primaryAxisSizingMode = 'FIXED';
      row.counterAxisSizingMode = 'AUTO';
      row.counterAxisAlignItems = 'MIN';
      row.itemSpacing = 0;
      row.paddingTop = 0;
      row.paddingLeft = 0;
      row.paddingRight = 0;
      row.paddingBottom = Math.max(0, it.extra);
      if (it.align === 'CENTER') row.primaryAxisAlignItems = 'CENTER';
      else if (it.align === 'MAX') row.primaryAxisAlignItems = 'MAX';
      else {
        row.primaryAxisAlignItems = 'MIN';
        row.paddingLeft = Math.max(0, it.box.x - plan.contentL);
      }
      row.layoutAlign = 'STRETCH';
      row.appendChild(node);
    }
  }
}

/**
 * Overlapping entries -> one full-width, fixed-height frame (content width x
 * item height + absorbed gap) holding them at their original offsets. Each
 * piece keeps its horizontal alignment through constraints, so a centered
 * avatar stays centered when the card is resized.
 */
function makeCluster(frame: FrameNode, it: PlanItem, contentL: number, contentW: number): FrameNode {
  const cluster = figma.createFrame();
  cluster.name = clusterName(it);
  cluster.fills = [];
  cluster.clipsContent = false;
  cluster.resize(Math.max(1, contentW), Math.max(1, it.h + Math.max(0, it.extra)));
  // Keep the original z-order inside the cluster (read before moving).
  const inZOrder = [...it.entries].sort((a, b) => frame.children.indexOf(a.node) - frame.children.indexOf(b.node));
  frame.appendChild(cluster);
  const horizontal: 'MIN' | 'CENTER' | 'MAX' =
    it.align === 'CENTER' ? 'CENTER' : it.align === 'MAX' ? 'MAX' : 'MIN';
  for (const e of inZOrder) {
    // Lines position from their own geometry: carry the node's offset from
    // its box over instead of using the box itself.
    const offX = e.node.x - e.box.x;
    const offY = e.node.y - e.box.y;
    cluster.appendChild(e.node);
    e.node.x = e.box.x - contentL + offX;
    e.node.y = e.box.y - it.box.y + offY;
    if ('constraints' in e.node) {
      (e.node as FrameNode).constraints = { horizontal, vertical: 'MIN' };
    }
  }
  return cluster;
}

/** "Avatar" for a photo in a circle, else the first non-text piece's name. */
function clusterName(it: PlanItem): string {
  const nodes = it.entries.map((e) => e.node);
  const hasEllipse = nodes.some((n) => n.type === 'ELLIPSE');
  const hasImage = nodes.some((n) => 'fills' in n && Array.isArray((n as GeometryMixin).fills) &&
    ((n as GeometryMixin).fills as Paint[]).some((p) => p.type === 'IMAGE'));
  if (hasEllipse && hasImage) return 'Avatar';
  return (nodes.find((n) => n.type !== 'TEXT') || nodes[0]).name;
}

function median(values: number[]): number {
  const s = [...values].sort((a, b) => a - b);
  const m = Math.floor(s.length / 2);
  return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
}
