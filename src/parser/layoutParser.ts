import {
  PPTXBackground,
  PPTXElement,
  PPTXTheme,
  SlideLayoutInfo,
  SlideMasterInfo,
  MasterTextStyles,
  PlaceholderDef,
  TextStyleDef,
  ConversionContext,
  emuToPixels,
} from '../types/pptx';
import {
  parseXML,
  ParsedElement,
  getElementByLocalName,
  getChildByLocalName,
  getChildrenByLocalName,
  getChildren,
  getAttribute,
  getAttributeAsNumber,
  parseColor,
  resolveThemeFont,
} from './xmlUtils';

/**
 * Parse a slide layout XML into SlideLayoutInfo.
 * Extracts background, placeholder definitions, and userDrawn decoration elements.
 */
export function parseSlideLayout(
  xml: string,
  relationships: Map<string, string>,
  mediaFiles: Map<string, Uint8Array>,
  theme?: PPTXTheme,
): SlideLayoutInfo {
  const doc = parseXML(xml);
  const cSld = getElementByLocalName(doc, 'cSld');
  const layoutName = cSld ? (getAttribute(cSld, 'name') || 'Layout') : 'Layout';

  // Parse background
  const background = parseBackground(doc, relationships, mediaFiles, theme);

  // Parse spTree for placeholders and userDrawn elements
  const placeholders: PlaceholderDef[] = [];
  const userDrawnElements: PPTXElement[] = [];

  const spTree = getElementByLocalName(doc, 'spTree');
  if (spTree) {
    const children = getChildren(spTree);
    for (const { name, element } of children) {
      const localName = name.includes(':') ? name.split(':')[1] : name;
      if (localName === 'nvGrpSpPr' || localName === 'grpSpPr') continue;

      if (localName === 'sp') {
        processLayoutShape(element, placeholders, userDrawnElements, relationships, mediaFiles, theme);
      } else if (localName === 'pic') {
        processLayoutPicture(element, userDrawnElements, relationships, mediaFiles);
      } else if (localName === 'grpSp') {
        processLayoutGroup(element, userDrawnElements, relationships, mediaFiles, theme);
      }
    }
  }

  return {
    name: layoutName,
    background,
    elements: userDrawnElements,
    placeholders,
    relationships,
    mediaFiles,
  };
}

/**
 * Process a shape element in the layout.
 * If it's a placeholder, extract its definition.
 * If it's a userDrawn element, parse it as a renderable element.
 */
function processLayoutShape(
  shapeElement: ParsedElement,
  placeholders: PlaceholderDef[],
  userDrawnElements: PPTXElement[],
  relationships: Map<string, string>,
  mediaFiles: Map<string, Uint8Array>,
  theme?: PPTXTheme,
): void {
  const nvSpPr = getChildByLocalName(shapeElement, 'nvSpPr');
  if (!nvSpPr) return;

  const nvPr = getChildByLocalName(nvSpPr, 'nvPr');
  const ph = nvPr ? getChildByLocalName(nvPr, 'ph') : null;
  const isUserDrawn = nvPr ? getAttribute(nvPr, 'userDrawn') === '1' : false;

  const spPr = getChildByLocalName(shapeElement, 'spPr');
  const xfrm = spPr ? getChildByLocalName(spPr, 'xfrm') : null;

  if (ph && xfrm) {
    // Placeholder definition with position
    const phDef = extractPlaceholderDef(ph, xfrm, shapeElement, theme);
    if (phDef) {
      placeholders.push(phDef);
    }
  }

  if (isUserDrawn && xfrm) {
    // userDrawn decoration element - parse as renderable element using a temporary context
    const tempContext = createTempContext(relationships, mediaFiles, theme);
    const parsed = parseLayoutElementAsSlideElement(shapeElement, tempContext);
    if (parsed) {
      userDrawnElements.push(parsed);
    }
  } else if (!ph && !isUserDrawn && xfrm) {
    // Non-placeholder, non-userDrawn layout elements (e.g. static decorations)
    // These also need to be rendered
    const tempContext = createTempContext(relationships, mediaFiles, theme);
    const parsed = parseLayoutElementAsSlideElement(shapeElement, tempContext);
    if (parsed) {
      userDrawnElements.push(parsed);
    }
  }
}

/**
 * Process a picture element in the layout as a userDrawn element.
 */
function processLayoutPicture(
  picElement: ParsedElement,
  userDrawnElements: PPTXElement[],
  relationships: Map<string, string>,
  mediaFiles: Map<string, Uint8Array>,
): void {
  const nvPicPr = getChildByLocalName(picElement, 'nvPicPr');
  const nvPr = nvPicPr ? getChildByLocalName(nvPicPr, 'nvPr') : null;
  const isUserDrawn = nvPr ? getAttribute(nvPr, 'userDrawn') === '1' : false;
  if (!isUserDrawn) return;

  const spPr = getChildByLocalName(picElement, 'spPr');
  const xfrm = spPr ? getChildByLocalName(spPr, 'xfrm') : null;
  if (!xfrm) return;

  const position = parseTransformBasic(xfrm);
  if (!position) return;

  const blipFill = getChildByLocalName(picElement, 'blipFill');
  if (!blipFill) return;
  const blip = getChildByLocalName(blipFill, 'blip');
  if (!blip) return;

  const rEmbed = getAttribute(blip, 'embed', 'r');
  if (!rEmbed) return;

  const imagePath = relationships.get(rEmbed);
  if (!imagePath) return;
  const imageData = mediaFiles.get(imagePath);
  if (!imageData) return;

  const ext = imagePath.split('.').pop()?.toLowerCase() || 'png';
  const mimeTypes: Record<string, string> = {
    png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg',
    gif: 'image/gif', svg: 'image/svg+xml', emf: 'image/emf',
  };

  const cNvPr = nvPicPr ? getChildByLocalName(nvPicPr, 'cNvPr') : null;
  const name = cNvPr ? getAttribute(cNvPr, 'name') || undefined : undefined;

  userDrawnElements.push({
    type: 'image',
    ...position,
    name,
    imageData,
    mimeType: mimeTypes[ext] || 'image/png',
  });
}

/**
 * Process a group element in the layout.
 */
function processLayoutGroup(
  grpElement: ParsedElement,
  userDrawnElements: PPTXElement[],
  relationships: Map<string, string>,
  mediaFiles: Map<string, Uint8Array>,
  theme?: PPTXTheme,
): void {
  const nvGrpSpPr = getChildByLocalName(grpElement, 'nvGrpSpPr');
  const nvPr = nvGrpSpPr ? getChildByLocalName(nvGrpSpPr, 'nvPr') : null;
  const isUserDrawn = nvPr ? getAttribute(nvPr, 'userDrawn') === '1' : false;
  if (!isUserDrawn) return;

  const tempContext = createTempContext(relationships, mediaFiles, theme);
  const parsed = parseLayoutElementAsSlideElement(grpElement, tempContext);
  if (parsed) {
    userDrawnElements.push(parsed);
  }
}

/**
 * Extract a placeholder definition from a layout shape.
 */
function extractPlaceholderDef(
  ph: ParsedElement,
  xfrm: ParsedElement,
  shapeElement: ParsedElement,
  theme?: PPTXTheme,
): PlaceholderDef | null {
  const position = parseTransformBasic(xfrm);
  if (!position) return null;

  const phType = getAttribute(ph, 'type') || undefined;
  const phIdx = getAttributeAsNumber(ph, 'idx', -1);

  // Extract default text style from layout's lstStyle or txBody defaults
  const defaultTextStyle = extractDefaultTextStyle(shapeElement, theme);

  return {
    type: phType,
    idx: phIdx >= 0 ? phIdx : undefined,
    ...position,
    defaultTextStyle,
  };
}

/**
 * Extract default text style from a layout shape element.
 */
function extractDefaultTextStyle(shapeElement: ParsedElement, theme?: PPTXTheme): TextStyleDef | undefined {
  const txBody = getChildByLocalName(shapeElement, 'txBody');
  if (!txBody) return undefined;

  const lstStyle = getChildByLocalName(txBody, 'lstStyle');
  if (!lstStyle) return undefined;

  const lvl1pPr = getChildByLocalName(lstStyle, 'lvl1pPr');
  if (!lvl1pPr) return undefined;

  const defRPr = getChildByLocalName(lvl1pPr, 'defRPr');
  if (!defRPr) return undefined;

  return parseTextStyleFromRPr(defRPr, theme);
}

/**
 * Parse text style from a run properties element (defRPr or rPr).
 */
function parseTextStyleFromRPr(rPr: ParsedElement, theme?: PPTXTheme): TextStyleDef {
  const style: TextStyleDef = {};

  const sz = getAttributeAsNumber(rPr, 'sz', 0);
  if (sz > 0) {
    style.fontSize = sz / 100;
  }

  const b = getAttribute(rPr, 'b');
  if (b === '1' || b === 'true') {
    style.fontWeight = 'bold';
  }

  const i = getAttribute(rPr, 'i');
  if (i === '1' || i === 'true') {
    style.fontStyle = 'italic';
  }

  const latin = getChildByLocalName(rPr, 'latin');
  if (latin) {
    style.fontFamily = resolveThemeFont(getAttribute(latin, 'typeface'), theme?.fonts);
  }
  if (!style.fontFamily) {
    const ea = getChildByLocalName(rPr, 'ea');
    if (ea) {
      style.fontFamily = resolveThemeFont(getAttribute(ea, 'typeface'), theme?.fonts);
    }
  }

  const solidFill = getChildByLocalName(rPr, 'solidFill');
  if (solidFill) {
    style.color = parseColor(solidFill, theme?.colors);
  }

  return style;
}

/**
 * Parse a slide master XML into SlideMasterInfo.
 */
export function parseSlideMaster(
  xml: string,
  theme?: PPTXTheme,
): SlideMasterInfo {
  const doc = parseXML(xml);

  // Parse background
  const bgElement = getElementByLocalName(doc, 'bg');
  let background: PPTXBackground | undefined;
  if (bgElement) {
    const bgPr = getChildByLocalName(bgElement, 'bgPr');
    if (bgPr) {
      background = parseBgPrAsBackground(bgPr, new Map(), new Map(), theme);
    }
  }

  // Parse text styles
  const textStyles = parseMasterTextStyles(doc, theme);

  return {
    background,
    textStyles,
    colors: theme?.colors || new Map(),
  };
}

/**
 * Parse master text styles (titleStyle, bodyStyle) from slideMaster XML.
 */
function parseMasterTextStyles(doc: ParsedElement, theme?: PPTXTheme): MasterTextStyles {
  const txStyles = getElementByLocalName(doc, 'txStyles');
  if (!txStyles) return {};

  const result: MasterTextStyles = {};

  const titleStyle = getChildByLocalName(txStyles, 'titleStyle');
  if (titleStyle) {
    result.titleStyle = parseLevelStyles(titleStyle, theme);
  }

  const bodyStyle = getChildByLocalName(txStyles, 'bodyStyle');
  if (bodyStyle) {
    result.bodyStyle = parseLevelStyles(bodyStyle, theme);
  }

  return result;
}

/**
 * Parse level-based text styles (lvl1pPr through lvl9pPr).
 */
function parseLevelStyles(styleElement: ParsedElement, theme?: PPTXTheme): TextStyleDef[] {
  const styles: TextStyleDef[] = [];

  for (let level = 1; level <= 9; level++) {
    const lvlPPr = getChildByLocalName(styleElement, `lvl${level}pPr`);
    if (!lvlPPr) {
      styles.push({});
      continue;
    }

    const defRPr = getChildByLocalName(lvlPPr, 'defRPr');
    if (defRPr) {
      styles.push(parseTextStyleFromRPr(defRPr, theme));
    } else {
      styles.push({});
    }
  }

  return styles;
}

/**
 * Parse background from a document (slide, layout, or master).
 */
export function parseBackground(
  doc: ParsedElement,
  relationships: Map<string, string>,
  mediaFiles: Map<string, Uint8Array>,
  theme?: PPTXTheme,
): PPTXBackground | undefined {
  const bg = getElementByLocalName(doc, 'bg');
  if (!bg) return undefined;

  // Check for bgPr (background properties with explicit fill)
  const bgPr = getChildByLocalName(bg, 'bgPr');
  if (bgPr) {
    return parseBgPrAsBackground(bgPr, relationships, mediaFiles, theme);
  }

  // Check for bgRef (reference to theme background fill)
  const bgRef = getChildByLocalName(bg, 'bgRef');
  if (bgRef) {
    const color = parseColor(bgRef, theme?.colors);
    if (color) {
      return { type: 'solid', color };
    }
  }

  return undefined;
}

/**
 * Parse background properties element into PPTXBackground.
 * Supports solidFill, gradFill, and blipFill (image background).
 */
function parseBgPrAsBackground(
  bgPr: ParsedElement,
  relationships: Map<string, string>,
  mediaFiles: Map<string, Uint8Array>,
  theme?: PPTXTheme,
): PPTXBackground | undefined {
  // Image background (blipFill)
  const blipFill = getChildByLocalName(bgPr, 'blipFill');
  if (blipFill) {
    const blip = getChildByLocalName(blipFill, 'blip');
    if (blip) {
      const rEmbed = getAttribute(blip, 'embed', 'r');
      if (rEmbed) {
        const imagePath = relationships.get(rEmbed);
        if (imagePath) {
          const imageData = mediaFiles.get(imagePath);
          if (imageData) {
            return { type: 'image', imageData };
          }
        }
      }
    }
  }

  // Solid fill
  const solidFill = getChildByLocalName(bgPr, 'solidFill');
  if (solidFill) {
    const color = parseColor(solidFill, theme?.colors);
    if (color) {
      return { type: 'solid', color };
    }
  }

  // Gradient fill
  const gradFill = getChildByLocalName(bgPr, 'gradFill');
  if (gradFill) {
    const gsLst = getChildByLocalName(gradFill, 'gsLst');
    if (gsLst) {
      const gsElements = getChildrenByLocalName(gsLst, 'gs');
      const stops = gsElements.map((gs) => {
        const pos = getAttributeAsNumber(gs, 'pos', 0) / 1000;
        const color = parseColor(gs, theme?.colors) || '#000000';
        return { color, position: pos / 100 };
      });
      if (stops.length > 0) {
        return { type: 'gradient', gradientStops: stops };
      }
    }
  }

  return undefined;
}

/**
 * Parse basic transform (position and size) from xfrm element.
 */
function parseTransformBasic(
  xfrm: ParsedElement,
): { x: number; y: number; width: number; height: number } | null {
  const off = getChildByLocalName(xfrm, 'off');
  const ext = getChildByLocalName(xfrm, 'ext');
  if (!off || !ext) return null;

  return {
    x: emuToPixels(getAttributeAsNumber(off, 'x')),
    y: emuToPixels(getAttributeAsNumber(off, 'y')),
    width: emuToPixels(getAttributeAsNumber(ext, 'cx')),
    height: emuToPixels(getAttributeAsNumber(ext, 'cy')),
  };
}

/**
 * Create a temporary ConversionContext for parsing layout elements
 * using the existing slideParser infrastructure.
 */
function createTempContext(
  relationships: Map<string, string>,
  mediaFiles: Map<string, Uint8Array>,
  theme?: PPTXTheme,
): ConversionContext {
  return {
    slideWidth: 0,
    slideHeight: 0,
    theme,
    mediaFiles,
    relationships,
  };
}

/**
 * Re-use the slideParser's parseSlide to parse a single layout shape element.
 * We wrap it in a minimal spTree and parse it as a slide.
 * 
 * Since we can't easily import internal functions from slideParser,
 * we do a direct parse here for common element types.
 */
function parseLayoutElementAsSlideElement(
  element: ParsedElement,
  context: ConversionContext,
): PPTXElement | null {
  // Use the parseSlide utility by constructing a minimal XML-like structure.
  // Instead, we manually extract common element data here.
  return parseLayoutShapeDirectly(element, context);
}

/**
 * Directly parse a layout shape into a PPTXElement (text or shape).
 */
function parseLayoutShapeDirectly(
  shapeElement: ParsedElement,
  context: ConversionContext,
): PPTXElement | null {
  const spPr = getChildByLocalName(shapeElement, 'spPr');
  if (!spPr) return null;

  const xfrm = getChildByLocalName(spPr, 'xfrm');
  if (!xfrm) return null;

  const position = parseTransformBasic(xfrm);
  if (!position) return null;

  const nvSpPr = getChildByLocalName(shapeElement, 'nvSpPr');
  const cNvPr = nvSpPr ? getChildByLocalName(nvSpPr, 'cNvPr') : null;
  const name = cNvPr ? getAttribute(cNvPr, 'name') || undefined : undefined;

  const txBody = getChildByLocalName(shapeElement, 'txBody');
  const prstGeom = getChildByLocalName(spPr, 'prstGeom');

  // Parse text content if present
  if (txBody) {
    const paragraphs = parseLayoutTxBody(txBody, context);
    if (paragraphs.length > 0) {
      return {
        type: 'text' as const,
        ...position,
        name,
        paragraphs,
      };
    }
  }

  // Otherwise return as a shape
  const prst = prstGeom ? getAttribute(prstGeom, 'prst') : 'rect';
  return {
    type: 'shape' as const,
    ...position,
    name,
    shapeType: 'rect' as const,
    fill: parseSimpleFill(spPr, context.theme?.colors),
  };
}

/**
 * Parse text body from a layout element.
 */
function parseLayoutTxBody(
  txBody: ParsedElement,
  context: ConversionContext,
): Array<{
  runs: Array<{
    text: string;
    fontFamily?: string;
    fontSize?: number;
    fontWeight?: 'normal' | 'bold';
    fontStyle?: 'normal' | 'italic';
    textDecoration?: 'none' | 'underline' | 'strikethrough';
    color?: string;
  }>;
  alignment?: 'left' | 'center' | 'right' | 'justify';
}> {
  const paragraphs: Array<{
    runs: Array<{
      text: string;
      fontFamily?: string;
      fontSize?: number;
      fontWeight?: 'normal' | 'bold';
      fontStyle?: 'normal' | 'italic';
      textDecoration?: 'none' | 'underline' | 'strikethrough';
      color?: string;
    }>;
    alignment?: 'left' | 'center' | 'right' | 'justify';
  }> = [];

  const pElements = getChildrenByLocalName(txBody, 'p');
  for (const pElement of pElements) {
    const runs: Array<{
      text: string;
      fontFamily?: string;
      fontSize?: number;
      fontWeight?: 'normal' | 'bold';
      fontStyle?: 'normal' | 'italic';
      textDecoration?: 'none' | 'underline' | 'strikethrough';
      color?: string;
    }> = [];

    const pPr = getChildByLocalName(pElement, 'pPr');
    let alignment: 'left' | 'center' | 'right' | 'justify' | undefined;
    if (pPr) {
      const algn = getAttribute(pPr, 'algn');
      if (algn === 'ctr') alignment = 'center';
      else if (algn === 'r') alignment = 'right';
      else if (algn === 'just') alignment = 'justify';
      else alignment = 'left';
    }

    const children = getChildren(pElement);
    for (const { name: childName, element: childEl } of children) {
      const localName = childName.includes(':') ? childName.split(':')[1] : childName;
      if (localName === 'r') {
        const run = parseLayoutTextRun(childEl, context);
        if (run) runs.push(run);
      }
    }

    if (runs.length > 0) {
      paragraphs.push({ runs, alignment });
    }
  }

  return paragraphs;
}

/**
 * Parse a single text run from a layout element.
 */
function parseLayoutTextRun(
  rElement: ParsedElement,
  context: ConversionContext,
): {
  text: string;
  fontFamily?: string;
  fontSize?: number;
  fontWeight?: 'normal' | 'bold';
  fontStyle?: 'normal' | 'italic';
  textDecoration?: 'none' | 'underline' | 'strikethrough';
  color?: string;
} | null {
  const tElement = getChildByLocalName(rElement, 't');
  let text = '';
  if (tElement) {
    if (typeof tElement === 'string') text = tElement;
    else if (typeof tElement === 'number') text = String(tElement);
    else if (tElement['#text'] !== undefined) text = String(tElement['#text']);
  }
  if (!text) return null;

  const rPr = getChildByLocalName(rElement, 'rPr');
  const style = rPr ? parseTextStyleFromRPr(rPr, context.theme) : {};

  return {
    text,
    ...style,
  };
}

/**
 * Simple fill parser for layout elements.
 */
function parseSimpleFill(
  spPr: ParsedElement,
  themeColors?: Map<string, string>,
): { type: 'solid' | 'none'; color?: string } {
  if (getChildByLocalName(spPr, 'noFill') !== null) {
    return { type: 'none' };
  }
  const solidFill = getChildByLocalName(spPr, 'solidFill');
  if (solidFill !== null) {
    return { type: 'solid', color: parseColor(solidFill, themeColors) };
  }
  return { type: 'none' };
}
