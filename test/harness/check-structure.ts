/**
 * "Organize layers" assertions on a synthetic flat slide (no fixture needed).
 * Usage: tsx test/harness/check-structure.ts
 *
 * Checks that cards become Frames holding their contents with text-derived
 * names, that z-order-unsafe and background elements stay flat, and that the
 * rendered slide is pixel-identical with the option off and on.
 */
import './figma-mock'; // installs globalThis.figma — MUST be first
import { Resvg } from '@resvg/resvg-js';
import { createSlideFrame } from '../../src/converters/slideConverter';
import { PPTXElement, PPTXSlide, PPTXShapeElement, PPTXTextElement } from '../../src/types/pptx';
import { resetFigma } from './figma-mock';
import { serializeNode } from './serialize';
import { renderSlideSVG } from './render-svg';

const W = 960;
const H = 540;

function rect(name: string, x: number, y: number, w: number, h: number, extra: Partial<PPTXShapeElement> = {}): PPTXShapeElement {
  return { type: 'shape', shapeType: 'rect', name, x, y, width: w, height: h, fill: { type: 'solid', color: '#F1EEF6' }, ...extra };
}
function text(name: string, s: string, x: number, y: number, w = 180, h = 24): PPTXTextElement {
  return { type: 'text', name, x, y, width: w, height: h, paragraphs: [{ runs: [{ text: s, fontSize: 12, color: '#222222' }] }] };
}

const elements: PPTXElement[] = [
  rect('Rectangle 1', 0, 0, W, H, { fill: { type: 'solid', color: '#FFFFFF' } }),               // slide background: stays flat
  rect('Rectangle 2', 100, 100, 200, 300, { stroke: { color: '#2F80ED', width: 2 } }),        // card A (bordered)
  { type: 'shape', shapeType: 'ellipse', name: 'Oval 3', x: 150, y: 110, width: 100, height: 100, fill: { type: 'solid', color: '#CCCCCC' } },
  text('TextBox 4', 'TO（11）さん', 110, 220),
  text('TextBox 5', '家族・就業', 110, 260),
  text('TextBox 6', '夫、子3人（3歳・1歳・0歳）', 110, 290),
  rect('Rectangle 7', 400, 100, 200, 300, { shapeType: 'roundRect', cornerRadius: 8 }),        // card B (plain fill)
  text('TextBox 8', 'MI（07）さん', 410, 220),
  { type: 'shape', shapeType: 'ellipse', name: 'Badge', x: 280, y: 150, width: 60, height: 60, fill: { type: 'solid', color: '#7B1FA2' } },
  text('TextBox 10', 'Hidden', 285, 160, 10, 10),                                              // inside A, but Badge sits between: stays flat
  text('TextBox 11', 'Footer note', 700, 500, 200, 20),
];

const slide: PPTXSlide = { index: 1, width: W, height: H, elements };

let failures = 0;
function check(cond: boolean, msg: string) {
  console.log(`${cond ? '✓' : '✗'} ${msg}`);
  if (!cond) failures++;
}

async function build(organizeLayers: boolean) {
  resetFigma();
  const frame = await createSlideFrame(slide, W, H, { separateFrames: false, preserveNames: true, organizeLayers }, 0);
  const root = serializeNode(frame as any);
  const svg = renderSlideSVG(root, W, H, 1);
  const png = new Resvg(svg, { background: 'white' }).render().asPng();
  return { root, png, frame: frame as any };
}

async function main() {
  const off = await build(false);
  const on = await build(true);

  const offNames = off.root.children.map((c: any) => c.name);
  check(offNames.length === elements.length, `option off: flat (${offNames.length} top-level layers)`);

  const top = on.root.children as any[];
  const names = top.map((c) => c.name);
  console.log('  top-level:', names.join(' | '));

  const cardA = top.find((c) => c.name === 'TO（11）さん');
  check(!!cardA && cardA.type === 'FRAME', 'card A becomes a Frame named from its top text');
  if (cardA) {
    const kids = cardA.children.map((c: any) => c.name);
    check(JSON.stringify(kids) === JSON.stringify(['Background', 'Oval 3', 'TO（11）さん', '家族・就業', '夫、子3人（3歳・1歳・0歳）']),
      `card A holds border background, avatar and texts in z-order (${kids.join(', ')})`);
    check(cardA.x === 100 && cardA.y === 100 && cardA.width === 200 && cardA.height === 300, 'card A frame sits exactly on the card');
    const liveA = on.frame.children.find((c: any) => c.name === 'TO（11）さん');
    check(cardA.fills.length === 0 && liveA.clipsContent === false, 'bordered card keeps its border on a background layer, frame does not clip');
  }

  const cardB = top.find((c) => c.name === 'MI（07）さん');
  check(!!cardB && cardB.type === 'FRAME' && cardB.children.length === 1, 'card B becomes a Frame holding its text');
  if (cardB) check(cardB.fills.length === 1 && cardB.cornerRadius === 8, 'plain card: fill and radius move onto the frame');

  check(names[0] === 'Rectangle 1', 'full-slide background stays flat');
  check(names.includes('Badge') && names.includes('Hidden'), 'element under an overlapping outsider stays flat (z-order safe)');
  check(names.includes('Footer note'), 'generic TextBox renamed from its text');
  check(top.length === 6, `top level has 6 layers (got ${top.length})`);

  check(Buffer.compare(Buffer.from(off.png), Buffer.from(on.png)) === 0, 'rendered slide is pixel-identical with the option off and on');

  if (failures) {
    console.error(`\n${failures} check(s) failed`);
    process.exit(1);
  }
  console.log('\nAll structure checks passed');
}

main().catch((e) => { console.error(e); process.exit(1); });
