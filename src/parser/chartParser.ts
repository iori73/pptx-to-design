import { ConversionContext, PPTXChartElement, PPTXChartSeries } from '../types/pptx';
import {
  ParsedElement,
  parseXML,
  getChildByLocalName,
  getChildrenByLocalName,
  getElementByLocalName,
  getAttribute,
  getAttributeAsNumber,
  getTextContent,
  parseColor,
} from './xmlUtils';

type Position = { x: number; y: number; width: number; height: number };

/** Maps a DrawingML chart element local name to our chartType. */
const NATIVE_CHART_TAGS: Record<string, PPTXChartElement['chartType']> = {
  lineChart: 'line',
  pieChart: 'pie',
  doughnutChart: 'doughnut',
  areaChart: 'area',
};

/**
 * Parse a chart part (chartN.xml / chartExN.xml) into a structured
 * PPTXChartElement. Supported types (column/bar/line/pie/doughnut/area) carry
 * full series data; everything else returns chartType 'unsupported' with a
 * label so the converter can render a clear placeholder.
 */
export function parseChart(
  chartXml: string,
  position: Position,
  context: ConversionContext,
  name?: string,
): PPTXChartElement {
  const base: PPTXChartElement = {
    type: 'chart',
    ...position,
    name,
    chartType: 'unsupported',
    categories: [],
    series: [],
  };

  let doc: ParsedElement;
  try {
    doc = parseXML(chartXml);
  } catch {
    return base;
  }

  // chartEx (funnel/treemap/waterfall/etc.) uses a different schema we don't
  // render natively — surface a labelled placeholder.
  const plotAreaRegion = getElementByLocalName(doc, 'plotAreaRegion');
  if (plotAreaRegion) {
    const series = getElementByLocalName(plotAreaRegion, 'series');
    const layoutId = series ? getAttribute(series, 'layoutId') : null;
    base.unsupportedLabel = layoutId || 'Chart';
    base.title = extractChartTitle(doc);
    return base;
  }

  const themeColors = context.theme?.colors;
  const plotArea = getElementByLocalName(doc, 'plotArea');
  if (!plotArea) return base;

  // Find the plotted chart node (first recognized type wins).
  let chartTypeTag: string | null = null;
  let chartNode: ParsedElement | null = null;
  for (const tag of ['barChart', 'lineChart', 'pieChart', 'doughnutChart', 'areaChart',
    'scatterChart', 'radarChart', 'bubbleChart', 'ofPieChart', 'stockChart']) {
    const node = getChildByLocalName(plotArea, tag);
    if (node) { chartTypeTag = tag; chartNode = node; break; }
  }
  if (!chartNode || !chartTypeTag) return base;

  base.title = extractChartTitle(doc);

  // Resolve chartType.
  if (chartTypeTag === 'barChart') {
    const barDir = getChildByLocalName(chartNode, 'barDir');
    const dir = barDir ? getAttribute(barDir, 'val') : 'col';
    base.chartType = dir === 'bar' ? 'bar' : 'column';
  } else if (NATIVE_CHART_TAGS[chartTypeTag]) {
    base.chartType = NATIVE_CHART_TAGS[chartTypeTag];
  } else {
    // Recognized container but not natively rendered (scatter/radar/bubble/...).
    base.chartType = 'unsupported';
    base.unsupportedLabel = chartTypeTag.replace(/Chart$/, '');
  }

  // Stacked grouping (bar/area/line).
  const grouping = getChildByLocalName(chartNode, 'grouping');
  const groupingVal = grouping ? getAttribute(grouping, 'val') : null;
  base.stacked = groupingVal === 'stacked' || groupingVal === 'percentStacked';

  // Doughnut hole size.
  if (base.chartType === 'doughnut') {
    const hole = getChildByLocalName(chartNode, 'holeSize');
    base.holeSize = hole ? getAttributeAsNumber(hole, 'val', 50) : 50;
  }

  // Parse series.
  const serElements = getChildrenByLocalName(chartNode, 'ser');
  let categories: string[] = [];
  for (const ser of serElements) {
    const series: PPTXChartSeries = { values: [] };

    // Series name: ser > tx > strRef > strCache > pt > v  (or ser > tx > v).
    const tx = getChildByLocalName(ser, 'tx');
    if (tx) {
      const txPts = parseCachePoints(tx);
      if (txPts.length) series.name = txPts[0];
      else series.name = getTextContent(getChildByLocalName(tx, 'v') || tx) || undefined;
    }

    // Series color: ser > spPr > solidFill.
    const spPr = getChildByLocalName(ser, 'spPr');
    if (spPr) {
      const solidFill = getChildByLocalName(spPr, 'solidFill');
      if (solidFill) series.color = parseColor(solidFill, themeColors);
    }

    // Values: ser > val > (numRef|numLit) > numCache > pt.
    const valEl = getChildByLocalName(ser, 'val');
    if (valEl) {
      series.values = parseCachePoints(valEl).map((v) => {
        const n = parseFloat(v);
        return isFinite(n) ? n : 0;
      });
    }

    // Categories come from the first series that defines them.
    if (categories.length === 0) {
      const catEl = getChildByLocalName(ser, 'cat');
      if (catEl) categories = parseCachePoints(catEl);
    }

    base.series.push(series);
  }

  // Default category labels when none are provided.
  if (categories.length === 0 && base.series.length > 0) {
    const n = Math.max(...base.series.map((s) => s.values.length), 0);
    categories = Array.from({ length: n }, (_, i) => String(i + 1));
  }
  base.categories = categories;

  return base;
}

/**
 * Extract ordered cache point values from a wrapper element that contains a
 * <c:strRef>/<c:numRef> (or literal) with a <c:strCache>/<c:numCache>. Points
 * are placed at their idx so gaps become empty strings.
 */
function parseCachePoints(wrapper: ParsedElement): string[] {
  // Look for a cache element anywhere beneath the wrapper.
  const cache =
    getElementByLocalName(wrapper, 'numCache') ||
    getElementByLocalName(wrapper, 'strCache') ||
    getElementByLocalName(wrapper, 'numLit') ||
    getElementByLocalName(wrapper, 'strLit');
  if (!cache) return [];

  const ptCountEl = getChildByLocalName(cache, 'ptCount');
  const ptCount = ptCountEl ? getAttributeAsNumber(ptCountEl, 'val', 0) : 0;
  const pts = getChildrenByLocalName(cache, 'pt');

  const out: string[] = new Array(ptCount).fill('');
  for (const pt of pts) {
    const idx = getAttributeAsNumber(pt, 'idx', -1);
    const vEl = getChildByLocalName(pt, 'v');
    const v = vEl ? getTextContent(vEl) : '';
    if (idx >= 0) {
      if (idx >= out.length) out.length = idx + 1;
      out[idx] = v;
    } else {
      out.push(v);
    }
  }
  return out;
}

/** Pull the chart title text from <c:chart><c:title> (rich text runs). */
function extractChartTitle(doc: ParsedElement): string | undefined {
  const title = getElementByLocalName(doc, 'title');
  if (!title) return undefined;
  const tx = getChildByLocalName(title, 'tx');
  const root = tx || title;
  const runs = collectLocalName(root, 't');
  const text = runs.map((r) => getTextContent(r)).join('').trim();
  return text || undefined;
}

/** Collect all descendant elements with the given local name (depth-first). */
function collectLocalName(element: ParsedElement, localName: string): ParsedElement[] {
  const result: ParsedElement[] = [];
  if (!element || typeof element !== 'object') return result;
  for (const key of Object.keys(element)) {
    if (key.startsWith('@_') || key === '#text') continue;
    const value = (element as Record<string, unknown>)[key];
    const items = Array.isArray(value) ? value : [value];
    for (const item of items) {
      if (item && typeof item === 'object') {
        if (key === localName || key.endsWith(`:${localName}`)) result.push(item as ParsedElement);
        result.push(...collectLocalName(item as ParsedElement, localName));
      } else if ((key === localName || key.endsWith(`:${localName}`)) && item !== undefined) {
        // Leaf text node stored directly (e.g. <a:t>text</a:t> parsed to string).
        result.push({ '#text': item } as ParsedElement);
      }
    }
  }
  return result;
}
