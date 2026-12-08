/**
 * Compare harness PNGs vs ground-truth PNGs, build composites + an HTML/JSON
 * report. Usage: tsx test/harness/diff.ts <fixtureName>
 */
import * as fs from 'fs';
import * as path from 'path';
import { execFileSync } from 'child_process';
import { loadConfig } from './config';

function metric(metricName: string, gt: string, harness: string, diffOut: string): number {
  try {
    // `compare` writes the metric to stderr and exits non-zero when images differ.
    execFileSync('magick', ['compare', '-metric', metricName, gt, harness, diffOut], { stdio: ['ignore', 'ignore', 'pipe'] });
    return 0;
  } catch (e: any) {
    const err = (e.stderr ? e.stderr.toString() : '').trim();
    // RMSE prints like "0.123 (0.0123)" — take the normalized value in parens if present.
    const paren = err.match(/\(([\d.eE+-]+)\)/);
    if (paren) return parseFloat(paren[1]);
    const num = parseFloat(err.split(/\s+/)[0]);
    return isNaN(num) ? NaN : num;
  }
}

function main() {
  const fixture = process.argv[2];
  if (!fixture) { console.error('Usage: tsx diff.ts <fixture>'); process.exit(1); }
  const cfg = loadConfig();
  const base = path.resolve(__dirname, '../fixtures', fixture, 'out');
  const gtDir = path.join(base, 'ground-truth');
  const hDir = path.join(base, 'harness');
  const diffDir = path.join(base, 'diff');
  fs.mkdirSync(diffDir, { recursive: true });

  const gtSlides = fs.existsSync(gtDir) ? fs.readdirSync(gtDir).filter((f) => /^slide-\d+\.png$/.test(f)).sort() : [];
  const results: any[] = [];

  for (const file of gtSlides) {
    const gt = path.join(gtDir, file);
    const harness = path.join(hDir, file);
    if (!fs.existsSync(harness)) { results.push({ slide: file, error: 'missing harness render' }); continue; }
    const diffPng = path.join(diffDir, file.replace('.png', '-diff.png'));
    const rmse = metric('RMSE', gt, harness, diffPng);
    const ae = metric('AE', gt, harness, path.join(diffDir, file.replace('.png', '-ae.png')));
    // Side-by-side composite: GT | harness | diff
    const composite = path.join(diffDir, file.replace('.png', '-composite.png'));
    try {
      execFileSync('magick', [gt, harness, diffPng, '+append', composite], { stdio: 'ignore' });
    } catch { /* ignore */ }
    const pass = (isFinite(rmse) && rmse <= cfg.maxRMSE);
    results.push({ slide: file, rmse: round(rmse), ae, pass, composite: path.relative(base, composite) });
  }

  const summary = {
    fixture,
    slideCount: results.length,
    passed: results.filter((r) => r.pass).length,
    avgRMSE: round(avg(results.map((r) => r.rmse).filter((x) => isFinite(x)))),
    worst: [...results].filter((r) => isFinite(r.rmse)).sort((a, b) => b.rmse - a.rmse).slice(0, 5).map((r) => ({ slide: r.slide, rmse: r.rmse })),
    results,
  };
  fs.writeFileSync(path.join(base, 'report.json'), JSON.stringify(summary, null, 2));
  fs.writeFileSync(path.join(base, 'report.html'), html(summary, base));

  console.log(`\nDiff report for "${fixture}":`);
  console.log(`  slides: ${summary.slideCount}  passed(<=${cfg.maxRMSE}): ${summary.passed}  avgRMSE: ${summary.avgRMSE}`);
  console.log(`  worst: ${summary.worst.map((w: any) => `${w.slide}=${w.rmse}`).join('  ')}`);
  console.log(`  → ${path.join(base, 'report.html')}`);
}

function round(n: number): number { return isFinite(n) ? Math.round(n * 10000) / 10000 : n; }
function avg(a: number[]): number { return a.length ? a.reduce((s, x) => s + x, 0) / a.length : 0; }

function html(summary: any, base: string): string {
  const rows = summary.results.map((r: any) => `
    <div class="slide ${r.pass ? 'pass' : 'fail'}">
      <h3>${r.slide} — RMSE ${r.rmse} ${r.pass ? '✅' : '❌'}</h3>
      ${r.composite ? `<img src="${r.composite}" />` : '<p>(no composite)</p>'}
    </div>`).join('\n');
  return `<!doctype html><meta charset="utf-8"><title>${summary.fixture} diff</title>
<style>body{font:14px system-ui;margin:20px;background:#111;color:#eee}
.slide{margin:24px 0;border-bottom:1px solid #333;padding-bottom:16px}
.slide img{max-width:100%;border:1px solid #444}
.pass h3{color:#7fdd7f}.fail h3{color:#ff8080}
.head{position:sticky;top:0;background:#111;padding:8px 0}</style>
<div class="head"><h1>${summary.fixture}</h1>
<p>slides ${summary.slideCount} · passed ${summary.passed} · avg RMSE ${summary.avgRMSE}</p>
<p>Each row: <b>ground truth | harness render | diff</b></p></div>
${rows}`;
}

main();
