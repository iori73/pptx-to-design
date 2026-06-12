/**
 * Fast parser-level assertions (no rendering). Surfaces parser bugs directly on
 * the PPTXSlide tree. Usage: tsx test/harness/check-parse.ts <fixtureName>
 */
import './figma-mock'; // some src modules expect figma global at import time
import * as fs from 'fs';
import * as path from 'path';
import { parsePPTX } from '../../src/parser/pptxParser';
import { PPTXElement } from '../../src/types/pptx';

function findPptx(dir: string, fixture: string): string {
  for (const c of [path.join(dir, `${fixture}.pptx`), path.join(dir, 'input.pptx')]) if (fs.existsSync(c)) return c;
  const f = fs.readdirSync(dir).find((x) => x.toLowerCase().endsWith('.pptx'));
  if (f) return path.join(dir, f);
  throw new Error(`No .pptx in ${dir}`);
}

function walk(els: PPTXElement[], fn: (e: PPTXElement) => void) {
  for (const e of els) { fn(e); if ((e as any).children) walk((e as any).children, fn); }
}

async function main() {
  const fixture = process.argv[2];
  const dir = path.resolve(__dirname, '../fixtures', fixture);
  const buf = fs.readFileSync(findPptx(dir, fixture));
  const ab = buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
  const r = await parsePPTX(ab as ArrayBuffer);

  const counts = { total: 0, text: 0, shape: 0, image: 0, table: 0, chart: 0, group: 0 };
  let emptyImages = 0, runsWithFont = 0, runsTotal = 0, gradientFills = 0, gradientSingleColor = 0;

  for (const slide of r.slides) {
    walk(slide.elements, (e: any) => {
      counts.total++;
      (counts as any)[e.type] = ((counts as any)[e.type] ?? 0) + 1;
      if (e.type === 'image') { if (!e.imageData || e.imageData.length === 0) emptyImages++; }
      if (e.type === 'text') for (const p of e.paragraphs) for (const run of p.runs) { runsTotal++; if (run.fontFamily) runsWithFont++; }
      if (e.fill?.type === 'gradient') { gradientFills++; if (!e.fill.gradientStops || e.fill.gradientStops.length < 2) gradientSingleColor++; }
    });
  }

  const report = {
    fixture, slides: r.slides.length, slidePx: { w: Math.round(r.slideWidth), h: Math.round(r.slideHeight) },
    counts, emptyImages, runsTotal, runsWithFont, gradientFills, gradientSingleColor,
  };
  console.log(JSON.stringify(report, null, 2));

  const problems: string[] = [];
  if (r.slides.length === 0) problems.push('no slides parsed');
  if (emptyImages > 0) problems.push(`${emptyImages} image element(s) have empty imageData (media path mismatch)`);
  if (gradientSingleColor > 0) problems.push(`${gradientSingleColor}/${gradientFills} gradient fills collapsed to <2 stops`);
  if (runsTotal > 0 && runsWithFont / runsTotal < 0.5) problems.push(`only ${runsWithFont}/${runsTotal} text runs carry a font family`);

  if (problems.length) { console.log('\n⚠ PARSE ISSUES:\n - ' + problems.join('\n - ')); }
  else console.log('\n✓ parse checks passed');
}

main().catch((e) => { console.error(e); process.exit(1); });
