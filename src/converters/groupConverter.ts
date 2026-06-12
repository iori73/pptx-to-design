import { PPTXGroupElement, PPTXElement } from '../types/pptx';
import { convertTextElement } from './textConverter';
import { convertShapeElement } from './shapeConverter';
import { convertImageElement } from './imageConverter';
import { convertTableElement } from './tableConverter';
import { convertChartElement } from './chartConverter';

/**
 * Convert PPTX group element to Figma group
 */
export async function convertGroupElement(
  element: PPTXGroupElement,
  parent: FrameNode | GroupNode,
  progressCallback?: (message: string) => void
): Promise<GroupNode | FrameNode | null> {
  // Children already carry absolute slide coordinates (the parser maps group
  // child-coordinate space chOff/chExt → parent space). Convert them directly
  // into the parent, then group — Figma's group fits its own bounding box, so we
  // must NOT reassign group.x/y afterwards (that was the offset bug).
  const children: SceneNode[] = [];
  for (const child of element.children) {
    const childNode = await convertElement(child, parent, progressCallback);
    if (childNode) {
      children.push(childNode);
    }
  }

  if (children.length === 0) {
    return null;
  }

  const group = figma.group(children, parent);
  group.name = element.name || 'Group';

  // Group rotation rotates all children about the group center (matches PPTX).
  if (element.rotation) {
    group.rotation = -element.rotation;
  }

  return group;
}

/**
 * Convert a single element (used for recursive group conversion)
 */
export async function convertElement(
  element: PPTXElement,
  parent: FrameNode | GroupNode,
  progressCallback?: (message: string) => void
): Promise<SceneNode | null> {
  try {
    switch (element.type) {
      case 'text':
        return await convertTextElement(element, parent);
      case 'shape':
        return await convertShapeElement(element, parent);
      case 'image':
        return await convertImageElement(element, parent);
      case 'table':
        return await convertTableElement(element, parent);
      case 'chart':
        return await convertChartElement(element, parent);
      case 'group':
        return await convertGroupElement(element, parent, progressCallback);
      default:
        console.warn('Unknown element type:', (element as any).type);
        return null;
    }
  } catch (error) {
    console.error('Error converting element:', error);
    return null;
  }
}

/**
 * Convert all elements on a slide
 */
export async function convertSlideElements(
  elements: PPTXElement[],
  parent: FrameNode,
  progressCallback?: (current: number, total: number, message: string) => void
): Promise<void> {
  const total = elements.length;
  
  for (let i = 0; i < elements.length; i++) {
    const element = elements[i];
    
    if (progressCallback) {
      progressCallback(i + 1, total, `Converting element ${i + 1}/${total}`);
    }
    
    await convertElement(element, parent);
  }
}

