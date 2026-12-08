/**
 * Generate ground-truth per-slide PNGs from the original .pptx.
 *
 * Mode A (default): LibreOffice headless → PDF → pdftoppm PNG, normalized to
 *   exactly slidePx*scale dimensions.
 * Mode B (fallback): if LibreOffice is unavailable but the user dropped reference
 *   PNGs into out/ground-truth-src/, just normalize those.
 *
 * Usage: tsx test/harness/run-groundtruth.ts <fixtureName>
 */
import * as fs from 'fs';
import * as path from 'path';
import { execFileSync } from 'child_process';
import JSZip from 'jszip';
import { loadConfig } from './config';

const EMU_TO_PX = 72 / 914400;

async function slideSizePx(pptxPath: string): Promise<{ w: number; h: number }> {
  const zip = await JSZip.loadAsync(fs.readFileSync(pptxPath));
  const xml = await zip.file('ppt/presentation.xml')?.async('string');
  let cx = 9144000, cy = 6858000;
  if (xml) {
    const m = xml.match(/<p:sldSz[^>]*cx="(\d+)"[^>]*cy="(\d+)"/) || xml.match(/<p:sldSz[^>]*cy="(\d+)"[^>]*cx="(\d+)"/);
    if (m) {
      if (xml.indexOf('cx=') < xml.indexOf('cy=')) { cx = +m[1]; cy = +m[2]; }
      else { cy = +m[1]; cx = +m[2]; }
    }
  }
  return { w: cx * EMU_TO_PX, h: cy * EMU_TO_PX };
}

function findPptx(dir: string, fixture: string): string {
  for (const c of [path.join(dir, `${fixture}.pptx`), path.join(dir, 'input.pptx')]) {
    if (fs.existsSync(c)) return c;
  }
  const f = fs.readdirSync(dir).find((x) => x.toLowerCase().endsWith('.pptx'));
  if (f) return path.join(dir, f);
  throw new Error(`No .pptx found in ${dir}`);
}

async function main() {
  const fixture = process.argv[2];
  if (!fixture) { console.error('Usage: tsx run-groundtruth.ts <fixture>'); process.exit(1); }
  const cfg = loadConfig();
  const fixtureDir = path.resolve(__dirname, '../fixtures', fixture);
  const pptxPath = findPptx(fixtureDir, fixture);
  const gtDir = path.join(fixtureDir, 'out', 'ground-truth');
  fs.mkdirSync(gtDir, { recursive: true });

  const { w, h } = await slideSizePx(pptxPath);
  const targetW = Math.round(w * cfg.scale);
  const targetH = Math.round(h * cfg.scale);
  const dpi = Math.round(72 * cfg.scale);

  const userPngDir = path.join(fixtureDir, 'out', 'ground-truth-src');
  const hasUserPngs = fs.existsSync(userPngDir) && fs.readdirSync(userPngDir).some((f) => f.endsWith('.png'));

  let rawPngs: string[] = [];

  if (fs.existsSync(cfg.soffice) && !hasUserPngs) {
    console.log('Mode A: LibreOffice render');
    const profile = path.join(fixtureDir, 'out', '.lo_profile');
    // Include hidden slides so the PDF page count matches the plugin (which
    // imports every slide). Filter options are passed as JSON to --convert-to.
    const filter = 'pdf:impress_pdf_Export:{"ExportHiddenSlides":{"type":"boolean","value":"true"}}';
    execFileSync(cfg.soffice, [
      '--headless', '--convert-to', filter, '--outdir', gtDir, pptxPath,
      `-env:UserInstallation=file://${profile}`,
    ], { stdio: 'inherit' });
    const pdf = path.join(gtDir, path.basename(pptxPath).replace(/\.pptx$/i, '.pdf'));
    if (!fs.existsSync(pdf)) throw new Error(`LibreOffice did not produce ${pdf}`);
    execFileSync('pdftoppm', ['-png', '-r', String(dpi), pdf, path.join(gtDir, 'raw')], { stdio: 'inherit' });
    rawPngs = fs.readdirSync(gtDir).filter((f) => /^raw-?\d+\.png$/.test(f)).map((f) => path.join(gtDir, f)).sort(sortNumeric);
  } else if (hasUserPngs) {
    console.log('Mode B: user-provided reference PNGs');
    rawPngs = fs.readdirSync(userPngDir).filter((f) => f.endsWith('.png')).map((f) => path.join(userPngDir, f)).sort(sortNumeric);
  } else {
    throw new Error(`LibreOffice not found at ${cfg.soffice} and no reference PNGs in ${userPngDir}`);
  }

  rawPngs.forEach((raw, i) => {
    const n = String(i + 1).padStart(2, '0');
    const out = path.join(gtDir, `slide-${n}.png`);
    execFileSync('magick', [raw, '-resize', `${targetW}x${targetH}!`, '-background', 'white', '-flatten', out], { stdio: 'inherit' });
  });
  // Clean up raw intermediates.
  for (const raw of rawPngs) if (path.dirname(raw) === gtDir && /raw/.test(path.basename(raw))) fs.unlinkSync(raw);

  console.log(`✓ Ground truth: ${rawPngs.length} slide(s) at ${targetW}x${targetH} → ${gtDir}`);
}

function sortNumeric(a: string, b: string): number {
  const na = +(a.match(/(\d+)/)?.[1] ?? 0);
  const nb = +(b.match(/(\d+)/)?.[1] ?? 0);
  return na - nb;
}

main().catch((e) => { console.error(e); process.exit(1); });
