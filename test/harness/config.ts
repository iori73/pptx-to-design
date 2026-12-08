import * as fs from 'fs';
import * as path from 'path';

export interface HarnessConfig {
  /** Supersampling scale: harness PNG and ground-truth PNG are both rendered at slidePx * scale. */
  scale: number;
  /** LibreOffice executable path. */
  soffice: string;
  /** Pass thresholds. */
  maxRMSE: number;
  maxDiffFraction: number;
}

const DEFAULTS: HarnessConfig = {
  scale: 2,
  soffice: '/Applications/LibreOffice.app/Contents/MacOS/soffice',
  maxRMSE: 0.05,
  maxDiffFraction: 0.02,
};

export function loadConfig(): HarnessConfig {
  const p = path.resolve(__dirname, 'config.json');
  if (fs.existsSync(p)) {
    try {
      return { ...DEFAULTS, ...JSON.parse(fs.readFileSync(p, 'utf8')) };
    } catch {
      /* ignore */
    }
  }
  return DEFAULTS;
}
