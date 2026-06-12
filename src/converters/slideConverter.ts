import { PPTXSlide } from '../types/pptx';
import { convertSlideElements } from './groupConverter';

export interface ImportOptions {
  separateFrames: boolean;
  preserveNames: boolean;
}

/**
 * Create a Figma frame for a slide (background + all elements).
 * Extracted from code.ts so the verification harness can exercise the real
 * slide-assembly logic in Node.
 */
export async function createSlideFrame(
  slide: PPTXSlide,
  width: number,
  height: number,
  options: ImportOptions,
  slideIndex: number
): Promise<FrameNode> {
  const frame = figma.createFrame();
  frame.name = options.preserveNames ? `Slide ${slide.index}` : `Slide ${slideIndex + 1}`;
  frame.resize(width, height);

  // Set background (resolved via inheritance: slide → layout → master)
  if (slide.background) {
    if (slide.background.type === 'image' && slide.background.imageData) {
      try {
        const image = figma.createImage(slide.background.imageData);
        frame.fills = [{
          type: 'IMAGE',
          imageHash: image.hash,
          scaleMode: 'FILL',
        }];
      } catch {
        frame.fills = [{ type: 'SOLID', color: { r: 1, g: 1, b: 1 } }];
      }
    } else if (slide.background.type === 'solid' && slide.background.color) {
      frame.fills = [{
        type: 'SOLID',
        color: hexToRgb(slide.background.color),
      }];
    } else if (slide.background.type === 'gradient' && slide.background.gradientStops) {
      const stops: ColorStop[] = slide.background.gradientStops.map((stop) => ({
        color: { ...hexToRgb(stop.color), a: 1 },
        position: stop.position,
      }));
      frame.fills = [{
        type: 'GRADIENT_LINEAR',
        gradientTransform: [[1, 0, 0], [0, 1, 0]],
        gradientStops: stops,
      }];
    }
  } else {
    frame.fills = [{
      type: 'SOLID',
      color: { r: 1, g: 1, b: 1 },
    }];
  }

  // Convert all elements
  await convertSlideElements(slide.elements, frame, () => {
    // Optional: more granular progress updates
  });

  return frame;
}

/**
 * Convert hex color to RGB
 */
export function hexToRgb(hex: string): RGB {
  const cleanHex = hex.replace('#', '');
  const r = parseInt(cleanHex.substring(0, 2), 16) / 255;
  const g = parseInt(cleanHex.substring(2, 4), 16) / 255;
  const b = parseInt(cleanHex.substring(4, 6), 16) / 255;
  return { r, g, b };
}
