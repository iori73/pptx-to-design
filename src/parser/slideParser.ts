import {
  PPTXSlide,
  PPTXElement,
  PPTXTextElement,
  PPTXShapeElement,
  PPTXImageElement,
  PPTXTableElement,
  PPTXGroupElement,
  PPTXParagraph,
  PPTXTextRun,
  PPTXTableRow,
  PPTXTableCell,
  PPTXShapeType,
  PPTXFill,
  PPTXStroke,
  PPTXBackground,
  PlaceholderDef,
  TextStyleDef,
  emuToPixels,
  ConversionContext,
} from '../types/pptx';
import {
  parseXML,
  ParsedElement,
  getElementsByLocalName,
  getElementByLocalName,
  getChildByLocalName,
  getChildrenByLocalName,
  getChildren,
  getAttribute,
  getAttributeAsNumber,
  getTextContent,
  parseColor,
  parseLineProperties,
  parseFillProperties,
  resolveThemeFont,
} from './xmlUtils';
import { parseBackground } from './layoutParser';
import { parseChart } from './chartParser';

/**
 * Parse a slide XML content.
 * Merges layout decoration elements and resolves background via inheritance chain.
 */
export function parseSlide(
  slideXml: string,
  slideIndex: number,
  context: ConversionContext
): PPTXSlide {
  const doc = parseXML(slideXml);
  const elements: PPTXElement[] = [];

  // 1. Add layout decoration elements first (behind slide content)
  if (context.layout?.elements) {
    elements.push(...context.layout.elements);
  }

  // 2. Parse slide-specific elements (on top of layout elements)
  const spTree = getElementByLocalName(doc, 'spTree');
  if (spTree) {
    parseShapeTree(spTree, elements, context);
  }

  // 3. Resolve background via inheritance: slide → layout → master
  const slideBackground = parseBackground(
    doc, context.relationships, context.mediaFiles, context.theme
  );
  const background = slideBackground
    || context.layout?.background
    || context.master?.background;

  return {
    index: slideIndex,
    width: context.slideWidth,
    height: context.slideHeight,
    elements,
    background,
  };
}

/**
 * Parse shape tree and extract all elements
 */
function parseShapeTree(
  spTree: ParsedElement,
  elements: PPTXElement[],
  context: ConversionContext
): void {
  const children = getChildren(spTree);
  for (const { name, element } of children) {
    const parsed = parseElement(name, element, context);
    if (parsed) {
      elements.push(parsed);
    }
  }
}

/**
 * Parse a single element
 */
function parseElement(
  elementName: string,
  element: ParsedElement,
  context: ConversionContext
): PPTXElement | null {
  // Get local name (remove namespace prefix)
  const localName = elementName.includes(':') ? elementName.split(':')[1] : elementName;

  switch (localName) {
    case 'sp': // Shape
      return parseShape(element, context);
    case 'pic': // Picture
      return parsePicture(element, context);
    case 'graphicFrame': // Table, Chart, etc.
      return parseGraphicFrame(element, context);
    case 'grpSp': // Group
      return parseGroup(element, context);
    case 'cxnSp': // Connector
      return parseConnector(element, context);
    default:
      return null;
  }
}

/**
 * Parse shape element with placeholder resolution.
 * If the shape is a placeholder (has <p:ph>), falls back to the layout for position/style.
 */
function parseShape(
  shapeElement: ParsedElement,
  context: ConversionContext
): PPTXTextElement | PPTXShapeElement | null {
  const spPr = getChildByLocalName(shapeElement, 'spPr');

  // Check for placeholder
  const nvSpPr = getChildByLocalName(shapeElement, 'nvSpPr');
  const nvPr = nvSpPr ? getChildByLocalName(nvSpPr, 'nvPr') : null;
  const ph = nvPr ? getChildByLocalName(nvPr, 'ph') : null;

  // Try to get position from slide's spPr
  let position: { x: number; y: number; width: number; height: number; rotation?: number } | null = null;
  let defaultTextStyle: TextStyleDef | undefined;

  const xfrm = spPr ? getChildByLocalName(spPr, 'xfrm') : null;
  if (xfrm) {
    position = parseTransform(xfrm);
  }

  // Resolve the matching layout placeholder (used for position fallback AND for
  // default text style — even when the slide supplies its own position, the
  // text styling is still inherited from the layout/master placeholder chain).
  let layoutPhStyle: TextStyleDef | undefined;
  if (ph) {
    const phType = getAttribute(ph, 'type') || undefined;
    const phIdx = getAttributeAsNumber(ph, 'idx', -1);

    if (context.layout) {
      const layoutPh = findPlaceholder(context.layout.placeholders, phType, phIdx >= 0 ? phIdx : undefined);
      if (layoutPh) {
        if (!position) {
          position = { x: layoutPh.x, y: layoutPh.y, width: layoutPh.width, height: layoutPh.height };
        }
        layoutPhStyle = layoutPh.defaultTextStyle;
      }
    }

    // Build the inherited default text style: master placeholder style as the
    // base, layout placeholder style overriding it.
    const masterStyle = resolveMasterPlaceholderStyle(phType, phIdx, context.master);
    defaultTextStyle = mergeTextStyles(masterStyle, layoutPhStyle);
  }

  // If still no position, skip this element
  if (!position) return null;
  // Also skip if spPr is completely missing (not just empty)
  if (!spPr && !ph) return null;

  const cNvPr = nvSpPr ? getChildByLocalName(nvSpPr, 'cNvPr') : null;
  const name = cNvPr ? getAttribute(cNvPr, 'name') || undefined : undefined;

  const txBody = getChildByLocalName(shapeElement, 'txBody');
  const prstGeom = spPr ? getChildByLocalName(spPr, 'prstGeom') : null;
  const prst = prstGeom ? getAttribute(prstGeom, 'prst') : null;

  // Parse fill and stroke from slide's spPr (may be empty for placeholders)
  let fill = spPr ? parseFillFromSpPr(spPr, context) : undefined;
  let stroke = spPr ? parseStrokeFromSpPr(spPr, context) : undefined;

  // Resolve theme style references (<p:style> fillRef / lnRef). Very common:
  // PowerPoint shapes often carry no explicit fill in spPr and instead reference
  // a theme fill/line style. Without this, such shapes render invisible.
  const styleRefs = parseStyleRefs(shapeElement, context);
  if (!fill && styleRefs.fill) fill = styleRefs.fill;
  if (!stroke && styleRefs.stroke) stroke = styleRefs.stroke;

  // A shape's <p:style> fontRef sets the default text color (e.g. white text on
  // a colored shape). Apply it when the runs don't specify their own color.
  if (styleRefs.fontColor && !defaultTextStyle?.color) {
    defaultTextStyle = { ...(defaultTextStyle || {}), color: styleRefs.fontColor };
  }

  if (txBody) {
    const paragraphs = parseTxBody(txBody, context, defaultTextStyle);
    const hasVisibleShape = fill?.type !== 'none' || stroke !== undefined;
    const isTextBox = prst === 'rect' && !hasVisibleShape;

    if (isTextBox || prst === null) {
      const textElement: PPTXTextElement = {
        type: 'text',
        ...position,
        name,
        paragraphs,
        backgroundColor: fill?.type === 'solid' ? fill.color : undefined,
      };
      return textElement;
    } else {
      const shapeType = mapPresetGeometry(prst || 'rect');
      const shapeResult: PPTXShapeElement = {
        type: 'shape',
        ...position,
        name,
        shapeType,
        fill,
        stroke,
        text: paragraphs,
        cornerRadius: parseCornerRadius(prstGeom),
      };
      return shapeResult;
    }
  }

  const shapeType = mapPresetGeometry(prst || 'rect');
  return {
    type: 'shape',
    ...position,
    name,
    shapeType,
    fill,
    stroke,
    cornerRadius: parseCornerRadius(prstGeom),
  };
}

/**
 * Resolve the master text style for a placeholder type/idx (title vs body level).
 */
function resolveMasterPlaceholderStyle(
  phType: string | undefined,
  phIdx: number,
  master?: ConversionContext['master'],
): TextStyleDef | undefined {
  if (!master?.textStyles) return undefined;
  if (phType === 'title' || phType === 'ctrTitle') {
    return master.textStyles.titleStyle?.[0];
  }
  // body, subTitle, or any other placeholder falls back to the body styles.
  const level = phIdx >= 0 ? phIdx : 0;
  const body = master.textStyles.bodyStyle;
  if (body && body.length > 0) {
    return body[Math.min(level, body.length - 1)];
  }
  return undefined;
}

/** Merge two text styles; defined keys in `over` win over `base`. */
function mergeTextStyles(base?: TextStyleDef, over?: TextStyleDef): TextStyleDef | undefined {
  if (!base) return over;
  if (!over) return base;
  const merged: TextStyleDef = { ...base };
  if (over.fontSize !== undefined) merged.fontSize = over.fontSize;
  if (over.fontWeight !== undefined) merged.fontWeight = over.fontWeight;
  if (over.fontStyle !== undefined) merged.fontStyle = over.fontStyle;
  if (over.fontFamily !== undefined) merged.fontFamily = over.fontFamily;
  if (over.color !== undefined) merged.color = over.color;
  return merged;
}

/**
 * Find a matching placeholder definition from the layout.
 * Matches by type first, then by idx if type doesn't match.
 */
function findPlaceholder(
  placeholders: PlaceholderDef[],
  phType?: string,
  phIdx?: number,
): PlaceholderDef | undefined {
  // First try exact match on type + idx
  if (phType && phIdx !== undefined) {
    const exact = placeholders.find(p => p.type === phType && p.idx === phIdx);
    if (exact) return exact;
  }

  // Then try matching by type only
  if (phType) {
    const byType = placeholders.find(p => p.type === phType);
    if (byType) return byType;
  }

  // Then try matching by idx only
  if (phIdx !== undefined) {
    const byIdx = placeholders.find(p => p.idx === phIdx);
    if (byIdx) return byIdx;
  }

  return undefined;
}

/**
 * Parse transform element to get position and size
 */
function parseTransform(
  xfrm: ParsedElement
): { x: number; y: number; width: number; height: number; rotation?: number; flipH?: boolean; flipV?: boolean } | null {
  const off = getChildByLocalName(xfrm, 'off');
  const ext = getChildByLocalName(xfrm, 'ext');

  if (!off || !ext) return null;

  const x = emuToPixels(getAttributeAsNumber(off, 'x'));
  const y = emuToPixels(getAttributeAsNumber(off, 'y'));
  const width = emuToPixels(getAttributeAsNumber(ext, 'cx'));
  const height = emuToPixels(getAttributeAsNumber(ext, 'cy'));

  // Get rotation (in 60000ths of a degree)
  const rot = getAttributeAsNumber(xfrm, 'rot', 0);
  const rotation = rot !== 0 ? rot / 60000 : undefined;

  const flipH = getAttribute(xfrm, 'flipH') === '1' || getAttribute(xfrm, 'flipH') === 'true';
  const flipV = getAttribute(xfrm, 'flipV') === '1' || getAttribute(xfrm, 'flipV') === 'true';

  return { x, y, width, height, rotation, flipH: flipH || undefined, flipV: flipV || undefined };
}

/**
 * Parse fill from shape properties
 */
function parseFillFromSpPr(spPr: ParsedElement, context: ConversionContext): PPTXFill | undefined {
  const fillResult = parseFillProperties(spPr, context.theme?.colors);
  if (!fillResult) return undefined;

  return {
    type: fillResult.type,
    color: fillResult.color,
    opacity: fillResult.opacity,
  };
}

/**
 * Resolve theme style references from a shape's <p:style> element.
 * fillRef/lnRef carry an idx into the theme format scheme plus a color override;
 * we approximate the effective fill/stroke using that color.
 */
function parseStyleRefs(
  shapeElement: ParsedElement,
  context: ConversionContext,
): { fill?: PPTXFill; stroke?: PPTXStroke; fontColor?: string } {
  const style = getChildByLocalName(shapeElement, 'style');
  if (!style) return {};

  const result: { fill?: PPTXFill; stroke?: PPTXStroke; fontColor?: string } = {};

  const fontRef = getChildByLocalName(style, 'fontRef');
  if (fontRef) {
    const color = parseColor(fontRef, context.theme?.colors);
    if (color) result.fontColor = color;
  }

  const fillRef = getChildByLocalName(style, 'fillRef');
  if (fillRef) {
    const idx = getAttribute(fillRef, 'idx');
    if (idx === '0') {
      result.fill = { type: 'none' };
    } else {
      const color = parseColor(fillRef, context.theme?.colors);
      if (color) result.fill = { type: 'solid', color, opacity: 1 };
    }
  }

  const lnRef = getChildByLocalName(style, 'lnRef');
  if (lnRef) {
    const idx = getAttribute(lnRef, 'idx');
    // lnRef/@idx="0" means "no outline" in OOXML (mirrors the fillRef idx="0"
    // case above). Treating it as a stroke produces phantom borders on shapes
    // that the source deck intends to have no border.
    if (idx !== '0') {
      const color = parseColor(lnRef, context.theme?.colors);
      if (color) {
        const idxNum = parseInt(idx ?? '', 10) || 1;
        // Theme line widths grow with idx (~0.5/1/1.5pt). Approximate.
        result.stroke = { color, width: Math.max(0.75, idxNum * 0.75), opacity: 1, dashPattern: 'solid' };
      }
    }
  }

  return result;
}

/**
 * Parse stroke from shape properties
 */
function parseStrokeFromSpPr(spPr: ParsedElement, context: ConversionContext): PPTXStroke | undefined {
  const ln = getChildByLocalName(spPr, 'ln');
  const lineProps = parseLineProperties(ln, context.theme?.colors);
  if (!lineProps) return undefined;

  return {
    color: lineProps.color,
    width: lineProps.width,
    opacity: 1,
    dashPattern: 'solid',
  };
}

/**
 * Parse corner radius from preset geometry
 */
function parseCornerRadius(prstGeom: ParsedElement | null): number | undefined {
  if (!prstGeom) return undefined;

  const avLst = getChildByLocalName(prstGeom, 'avLst');
  if (!avLst) return undefined;

  const gd = getChildByLocalName(avLst, 'gd');
  if (!gd) return undefined;

  const name = getAttribute(gd, 'name');
  const fmla = getAttribute(gd, 'fmla');

  if (name === 'adj' && fmla) {
    const match = fmla.match(/val\s+(\d+)/);
    if (match) {
      // Convert from 100000ths to percentage then to pixels
      const value = parseInt(match[1], 10);
      return (value / 100000) * 50; // Rough approximation
    }
  }

  return undefined;
}

/**
 * Parse text body, applying inherited default text style for placeholders.
 */
function parseTxBody(
  txBody: ParsedElement,
  context: ConversionContext,
  defaultTextStyle?: TextStyleDef,
): PPTXParagraph[] {
  const paragraphs: PPTXParagraph[] = [];
  const pElements = getChildrenByLocalName(txBody, 'p');

  for (const pElement of pElements) {
    const paragraph = parseParagraph(pElement, context, defaultTextStyle);
    if (paragraph.runs.length > 0 || paragraphs.length === 0) {
      paragraphs.push(paragraph);
    }
  }

  return paragraphs;
}

/**
 * Parse a paragraph, applying inherited default text style for placeholders.
 */
function parseParagraph(
  pElement: ParsedElement,
  context: ConversionContext,
  defaultTextStyle?: TextStyleDef,
): PPTXParagraph {
  const runs: PPTXTextRun[] = [];

  const pPr = getChildByLocalName(pElement, 'pPr');
  let alignment: 'left' | 'center' | 'right' | 'justify' = 'left';
  let bulletType: 'none' | 'bullet' | 'number' = 'none';
  let indentLevel = 0;

  if (pPr) {
    const algn = getAttribute(pPr, 'algn');
    if (algn) {
      alignment = mapAlignment(algn);
    }

    indentLevel = getAttributeAsNumber(pPr, 'lvl', 0);

    const buNone = getChildByLocalName(pPr, 'buNone');
    const buChar = getChildByLocalName(pPr, 'buChar');
    const buAutoNum = getChildByLocalName(pPr, 'buAutoNum');

    if (buChar) {
      bulletType = 'bullet';
    } else if (buAutoNum) {
      bulletType = 'number';
    }
  }

  const children = getChildren(pElement);
  for (const { name, element } of children) {
    const localName = name.includes(':') ? name.split(':')[1] : name;
    
    if (localName === 'r') {
      const run = parseTextRun(element, context, defaultTextStyle);
      if (run) {
        runs.push(run);
      }
    } else if (localName === 'br') {
      if (runs.length > 0) {
        runs[runs.length - 1].text += '\n';
      }
    } else if (localName === 'fld') {
      const run = parseTextRun(element, context, defaultTextStyle);
      if (run) {
        runs.push(run);
      }
    }
  }

  return {
    runs,
    alignment,
    bulletType,
    indentLevel,
  };
}

/**
 * Parse a text run with optional inherited style from layout/master.
 */
function parseTextRun(
  rElement: ParsedElement,
  context: ConversionContext,
  defaultTextStyle?: TextStyleDef,
): PPTXTextRun | null {
  let text = '';
  
  const tElement = getChildByLocalName(rElement, 't');
  if (tElement) {
    text = getTextContent(tElement);
  }
  
  if (!text && rElement['#text'] !== undefined) {
    text = String(rElement['#text']);
  }
  if (!text && typeof rElement['t'] === 'string') {
    text = rElement['t'];
  }
  if (!text && typeof rElement['t'] === 'number') {
    text = String(rElement['t']);
  }
  if (!text && typeof rElement === 'string') {
    text = rElement;
  }
  if (!text && typeof rElement === 'number') {
    text = String(rElement);
  }
  
  if (text === '') return null;

  const rPr = getChildByLocalName(rElement, 'rPr');

  let fontFamily: string | undefined;
  let fontSize: number | undefined;
  let fontWeight: 'normal' | 'bold' = 'normal';
  let fontStyle: 'normal' | 'italic' = 'normal';
  let textDecoration: 'none' | 'underline' | 'strikethrough' = 'none';
  let color: string | undefined;

  if (rPr) {
    const sz = getAttributeAsNumber(rPr, 'sz', 0);
    if (sz > 0) {
      fontSize = sz / 100;
    }

    const b = getAttribute(rPr, 'b');
    if (b === '1' || b === 'true') {
      fontWeight = 'bold';
    }

    const i = getAttribute(rPr, 'i');
    if (i === '1' || i === 'true') {
      fontStyle = 'italic';
    }

    const u = getAttribute(rPr, 'u');
    if (u && u !== 'none') {
      textDecoration = 'underline';
    }

    const strike = getAttribute(rPr, 'strike');
    if (strike && strike !== 'noStrike') {
      textDecoration = 'strikethrough';
    }

    const latin = getChildByLocalName(rPr, 'latin');
    if (latin) {
      fontFamily = resolveThemeFont(getAttribute(latin, 'typeface'), context.theme?.fonts);
    }
    if (!fontFamily) {
      const ea = getChildByLocalName(rPr, 'ea');
      if (ea) {
        fontFamily = resolveThemeFont(getAttribute(ea, 'typeface'), context.theme?.fonts);
      }
    }

    const solidFill = getChildByLocalName(rPr, 'solidFill');
    if (solidFill) {
      color = parseColor(solidFill, context.theme?.colors);
    }
  }

  // Apply inherited defaults from layout/master for properties not set on the run
  if (defaultTextStyle) {
    if (!fontSize && defaultTextStyle.fontSize) fontSize = defaultTextStyle.fontSize;
    if (fontWeight === 'normal' && defaultTextStyle.fontWeight) fontWeight = defaultTextStyle.fontWeight;
    if (fontStyle === 'normal' && defaultTextStyle.fontStyle) fontStyle = defaultTextStyle.fontStyle;
    if (!fontFamily && defaultTextStyle.fontFamily) fontFamily = defaultTextStyle.fontFamily;
    if (!color && defaultTextStyle.color) color = defaultTextStyle.color;
  }

  return {
    text,
    fontFamily,
    fontSize,
    fontWeight,
    fontStyle,
    textDecoration,
    color,
  };
}

/**
 * Map PowerPoint alignment to standard values
 */
function mapAlignment(algn: string): 'left' | 'center' | 'right' | 'justify' {
  switch (algn) {
    case 'l':
      return 'left';
    case 'ctr':
      return 'center';
    case 'r':
      return 'right';
    case 'just':
      return 'justify';
    default:
      return 'left';
  }
}

/**
 * Parse picture element
 */
function parsePicture(
  picElement: ParsedElement,
  context: ConversionContext
): PPTXImageElement | null {
  // Get shape properties
  const spPr = getChildByLocalName(picElement, 'spPr');
  if (!spPr) return null;

  // Get transform
  const xfrm = getChildByLocalName(spPr, 'xfrm');
  if (!xfrm) return null;

  const position = parseTransform(xfrm);
  if (!position) return null;

  // Get non-visual properties
  const nvPicPr = getChildByLocalName(picElement, 'nvPicPr');
  const cNvPr = nvPicPr ? getChildByLocalName(nvPicPr, 'cNvPr') : null;
  const name = cNvPr ? getAttribute(cNvPr, 'name') || undefined : undefined;

  // Get image reference
  const blipFill = getChildByLocalName(picElement, 'blipFill');
  if (!blipFill) return null;

  const blip = getChildByLocalName(blipFill, 'blip');
  if (!blip) return null;

  // Get relationship ID
  const rEmbed = getAttribute(blip, 'embed', 'r');
  if (!rEmbed) return null;

  // Get image data from context
  const imagePath = context.relationships.get(rEmbed);
  if (!imagePath) return null;

  const imageData = context.mediaFiles.get(imagePath);
  if (!imageData) return null;

  // Determine MIME type from extension
  const ext = imagePath.split('.').pop()?.toLowerCase() || 'png';
  const mimeType = getMimeType(ext);

  return {
    type: 'image',
    ...position,
    name,
    imageData,
    mimeType,
  };
}

/**
 * Get MIME type from extension
 */
function getMimeType(ext: string): string {
  const mimeTypes: Record<string, string> = {
    png: 'image/png',
    jpg: 'image/jpeg',
    jpeg: 'image/jpeg',
    gif: 'image/gif',
    bmp: 'image/bmp',
    svg: 'image/svg+xml',
    webp: 'image/webp',
    emf: 'image/emf',
    wmf: 'image/wmf',
  };
  return mimeTypes[ext] || 'image/png';
}

/**
 * Parse graphic frame (table, chart, etc.)
 */
function parseGraphicFrame(
  frameElement: ParsedElement,
  context: ConversionContext
): PPTXTableElement | PPTXElement | null {
  // Get transform
  const xfrm = getElementByLocalName(frameElement, 'xfrm');
  if (!xfrm) return null;

  const position = parseTransform(xfrm);
  if (!position) return null;

  // Check for table
  const tbl = getElementByLocalName(frameElement, 'tbl');
  if (tbl) {
    return parseTable(tbl, position, context);
  }

  // Check for chart
  const chart = getElementByLocalName(frameElement, 'chart');
  if (chart) {
    const rId = getAttribute(chart, 'id', 'r');
    const chartXml = rId ? context.chartFiles?.get(context.relationships.get(rId) ?? '') : undefined;
    if (chartXml) {
      // Pull the frame name for the chart element.
      const nvGraphicFramePr = getChildByLocalName(frameElement, 'nvGraphicFramePr');
      const cNvPr = nvGraphicFramePr ? getChildByLocalName(nvGraphicFramePr, 'cNvPr') : null;
      const name = cNvPr ? getAttribute(cNvPr, 'name') || undefined : undefined;
      return parseChart(chartXml, position, context, name);
    }
    // No resolvable chart data — fall back to a simple placeholder.
    return {
      type: 'shape',
      ...position,
      shapeType: 'rect',
      fill: { type: 'solid', color: '#E0E0E0' },
      text: [{ runs: [{ text: '[Chart]' }], alignment: 'center' }],
    } as PPTXShapeElement;
  }

  return null;
}

/**
 * Parse table element
 */
function parseTable(
  tblElement: ParsedElement,
  position: { x: number; y: number; width: number; height: number },
  context: ConversionContext
): PPTXTableElement {
  const rows: PPTXTableRow[] = [];
  const columnWidths: number[] = [];

  // Parse grid columns
  const tblGrid = getChildByLocalName(tblElement, 'tblGrid');
  if (tblGrid) {
    const gridCols = getChildrenByLocalName(tblGrid, 'gridCol');
    for (const gridCol of gridCols) {
      const w = getAttributeAsNumber(gridCol, 'w', 0);
      columnWidths.push(emuToPixels(w));
    }
  }

  // Parse rows
  const trElements = getChildrenByLocalName(tblElement, 'tr');
  for (const tr of trElements) {
    const row = parseTableRow(tr, context);
    rows.push(row);
  }

  return {
    type: 'table',
    ...position,
    rows,
    columnWidths,
  };
}

/**
 * Parse table row
 */
function parseTableRow(trElement: ParsedElement, context: ConversionContext): PPTXTableRow {
  const cells: PPTXTableCell[] = [];
  const height = emuToPixels(getAttributeAsNumber(trElement, 'h', 0));

  const tcElements = getChildrenByLocalName(trElement, 'tc');
  for (const tc of tcElements) {
    const cell = parseTableCell(tc, context);
    cells.push(cell);
  }

  return { height, cells };
}

/**
 * Parse table cell
 */
function parseTableCell(tcElement: ParsedElement, context: ConversionContext): PPTXTableCell {
  const content: PPTXParagraph[] = [];

  // Parse cell text content
  const txBody = getChildByLocalName(tcElement, 'txBody');
  if (txBody) {
    const paragraphs = parseTxBody(txBody, context);
    content.push(...paragraphs);
  }

  // Parse cell properties
  const tcPr = getChildByLocalName(tcElement, 'tcPr');
  let backgroundColor: string | undefined;
  let verticalAlign: 'top' | 'middle' | 'bottom' = 'top';

  if (tcPr) {
    // Background color
    const solidFill = getChildByLocalName(tcPr, 'solidFill');
    backgroundColor = parseColor(solidFill, context.theme?.colors);

    // Vertical alignment
    const anchor = getAttribute(tcPr, 'anchor');
    if (anchor === 'ctr') {
      verticalAlign = 'middle';
    } else if (anchor === 'b') {
      verticalAlign = 'bottom';
    }
  }

  // Get span / merge info
  const rowSpan = getAttributeAsNumber(tcElement, 'rowSpan', 1);
  const gridSpan = getAttributeAsNumber(tcElement, 'gridSpan', 1);
  const hMerge = getAttribute(tcElement, 'hMerge') === '1' || getAttribute(tcElement, 'hMerge') === 'true';
  const vMerge = getAttribute(tcElement, 'vMerge') === '1' || getAttribute(tcElement, 'vMerge') === 'true';

  return {
    content,
    rowSpan: rowSpan > 1 ? rowSpan : undefined,
    colSpan: gridSpan > 1 ? gridSpan : undefined,
    hMerge: hMerge || undefined,
    vMerge: vMerge || undefined,
    backgroundColor,
    verticalAlign,
  };
}

/**
 * Parse group element
 */
function parseGroup(
  grpElement: ParsedElement,
  context: ConversionContext
): PPTXGroupElement | null {
  // Get group shape properties
  const grpSpPr = getChildByLocalName(grpElement, 'grpSpPr');
  if (!grpSpPr) return null;

  // Get transform
  const xfrm = getChildByLocalName(grpSpPr, 'xfrm');
  if (!xfrm) return null;

  const position = parseTransform(xfrm);
  if (!position) return null;

  // Get non-visual properties
  const nvGrpSpPr = getChildByLocalName(grpElement, 'nvGrpSpPr');
  const cNvPr = nvGrpSpPr ? getChildByLocalName(nvGrpSpPr, 'cNvPr') : null;
  const name = cNvPr ? getAttribute(cNvPr, 'name') || undefined : undefined;

  // Parse children
  const children: PPTXElement[] = [];
  const childElements = getChildren(grpElement);

  for (const { name: childName, element } of childElements) {
    const localName = childName.includes(':') ? childName.split(':')[1] : childName;
    // Skip property elements
    if (localName === 'nvGrpSpPr' || localName === 'grpSpPr') {
      continue;
    }
    const parsed = parseElement(childName, element, context);
    if (parsed) {
      children.push(parsed);
    }
  }

  // Map child coordinate space (chOff/chExt) into the group's parent space.
  // Children are parsed in the group's CHILD coordinate system; PowerPoint maps
  // a child point P to parent space as: off + (P - chOff) * (ext / chExt).
  const affine = computeGroupAffine(xfrm, position);
  for (const child of children) {
    applyAffineToElement(child, affine);
  }

  return {
    type: 'group',
    ...position,
    name,
    children,
  };
}

interface GroupAffine {
  ox: number; oy: number; // parent-space origin (off, px)
  cx: number; cy: number; // child-space origin (chOff, px)
  sx: number; sy: number; // scale (ext / chExt)
}

/** Build the child-space → parent-space affine for a group's xfrm. */
function computeGroupAffine(
  xfrm: ParsedElement,
  position: { x: number; y: number; width: number; height: number },
): GroupAffine {
  const chOff = getChildByLocalName(xfrm, 'chOff');
  const chExt = getChildByLocalName(xfrm, 'chExt');
  const cx = chOff ? emuToPixels(getAttributeAsNumber(chOff, 'x')) : 0;
  const cy = chOff ? emuToPixels(getAttributeAsNumber(chOff, 'y')) : 0;
  const chW = chExt ? emuToPixels(getAttributeAsNumber(chExt, 'cx')) : 0;
  const chH = chExt ? emuToPixels(getAttributeAsNumber(chExt, 'cy')) : 0;
  const sx = chW > 0 ? position.width / chW : 1;
  const sy = chH > 0 ? position.height / chH : 1;
  return { ox: position.x, oy: position.y, cx, cy, sx, sy };
}

/** Apply a group affine to an element (and its descendants) in place. */
function applyAffineToElement(el: PPTXElement, a: GroupAffine): void {
  const e = el as any;
  e.x = a.ox + (e.x - a.cx) * a.sx;
  e.y = a.oy + (e.y - a.cy) * a.sy;
  e.width = e.width * a.sx;
  e.height = e.height * a.sy;

  // Scale text and stroke metrics with the group so they stay proportional.
  const fontScale = Math.sqrt(Math.abs(a.sx * a.sy)) || 1;
  if (Math.abs(fontScale - 1) > 0.001) {
    scaleTextFontSizes(e.paragraphs, fontScale);
    scaleTextFontSizes(e.text, fontScale);
    if (e.stroke && typeof e.stroke.width === 'number') e.stroke.width *= fontScale;
    if (typeof e.cornerRadius === 'number') e.cornerRadius *= fontScale;
  }

  // Recurse: descendants are expressed in this same child space and already had
  // their own (inner) group transform applied, so the outer affine composes.
  if (Array.isArray(e.children)) {
    for (const child of e.children) applyAffineToElement(child, a);
  }
}

function scaleTextFontSizes(paragraphs: PPTXParagraph[] | undefined, scale: number): void {
  if (!Array.isArray(paragraphs)) return;
  for (const p of paragraphs) {
    for (const run of p.runs) {
      if (typeof run.fontSize === 'number') run.fontSize *= scale;
    }
  }
}

/**
 * Parse connector shape
 */
function parseConnector(
  cxnElement: ParsedElement,
  context: ConversionContext
): PPTXShapeElement | null {
  const spPr = getChildByLocalName(cxnElement, 'spPr');
  if (!spPr) return null;

  const xfrm = getChildByLocalName(spPr, 'xfrm');
  if (!xfrm) return null;

  const position = parseTransform(xfrm);
  if (!position) return null;

  const stroke = parseStrokeFromSpPr(spPr, context);

  return {
    type: 'shape',
    ...position,
    shapeType: 'line',
    fill: { type: 'none' },
    stroke: stroke || { color: '#000000', width: 1 },
  };
}

/**
 * Map PowerPoint preset geometry to shape type
 */
function mapPresetGeometry(prst: string): PPTXShapeType {
  const mapping: Record<string, PPTXShapeType> = {
    rect: 'rect',
    roundRect: 'roundRect',
    ellipse: 'ellipse',
    triangle: 'triangle',
    rtTriangle: 'triangle',
    diamond: 'diamond',
    pentagon: 'pentagon',
    hexagon: 'hexagon',
    star4: 'star',
    star5: 'star',
    star6: 'star',
    star8: 'star',
    star10: 'star',
    star12: 'star',
    star16: 'star',
    star24: 'star',
    star32: 'star',
    rightArrow: 'arrow',
    leftArrow: 'arrow',
    upArrow: 'arrow',
    downArrow: 'arrow',
    line: 'line',
    straightConnector1: 'connector',
    bentConnector2: 'connector',
    bentConnector3: 'connector',
    bentConnector4: 'connector',
    bentConnector5: 'connector',
    curvedConnector2: 'connector',
    curvedConnector3: 'connector',
    curvedConnector4: 'connector',
    curvedConnector5: 'connector',
  };

  return mapping[prst] || 'rect';
}
