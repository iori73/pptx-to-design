// Polyfill for setImmediate (required by JSZip in browser environments)
declare global {
  interface Window {
    setImmediate: (callback: (...args: any[]) => void, ...args: any[]) => number;
    clearImmediate: (handle: number) => void;
  }
}

if (typeof setImmediate === 'undefined') {
  (globalThis as any).setImmediate = (fn: (...args: any[]) => void, ...args: any[]) => {
    return setTimeout(() => fn(...args), 0) as unknown as number;
  };
  (globalThis as any).clearImmediate = (id: number) => {
    clearTimeout(id);
  };
}

import { parsePPTX, PPTXParseResult } from './parser/pptxParser';
import { createSlideFrame, createSlideNode, ImportOptions } from './converters/slideConverter';
import { PPTXSlide } from './types/pptx';

// Show UI
figma.showUI(__html__, {
  width: 440,
  height: 580,
  themeColors: true,
});

// Chunked file transfer state
interface ChunkedTransfer {
  totalSize: number;
  totalChunks: number;
  receivedChunks: Map<number, Uint8Array>;
  options: ImportOptions;
}

const pendingTransfers = new Map<string, ChunkedTransfer>();

// Handle messages from UI
figma.ui.onmessage = async (msg) => {
  if (msg.type === 'import-pptx') {
    // Direct transfer for small files
    await handleImportFromArray(msg.data, msg.options);
  } else if (msg.type === 'import-pptx-start') {
    // Start chunked transfer
    pendingTransfers.set(msg.fileId, {
      totalSize: msg.totalSize,
      totalChunks: msg.totalChunks,
      receivedChunks: new Map(),
      options: msg.options,
    });
    sendProgress(5, `Receiving file (${formatFileSize(msg.totalSize)})...`);
  } else if (msg.type === 'import-pptx-chunk') {
    // Receive a chunk - immediately convert to Uint8Array to save memory
    const transfer = pendingTransfers.get(msg.fileId);
    if (transfer) {
      transfer.receivedChunks.set(msg.chunkIndex, new Uint8Array(msg.data));
      const received = transfer.receivedChunks.size;
      const percent = 5 + Math.floor((received / transfer.totalChunks) * 10);
      sendProgress(percent, `Received chunk ${received}/${transfer.totalChunks}...`);
    }
  } else if (msg.type === 'import-pptx-end') {
    // Complete chunked transfer
    const transfer = pendingTransfers.get(msg.fileId);
    if (transfer) {
      sendProgress(15, 'Assembling file...');
      
      // Assemble chunks directly into a single Uint8Array
      const assembledData = new Uint8Array(transfer.totalSize);
      let offset = 0;
      
      for (let i = 0; i < transfer.totalChunks; i++) {
        const chunk = transfer.receivedChunks.get(i);
        if (chunk) {
          assembledData.set(chunk, offset);
          offset += chunk.length;
        }
      }
      
      // Clean up to free memory
      pendingTransfers.delete(msg.fileId);
      
      // Process the assembled file
      await handleImportFromBuffer(assembledData.buffer, transfer.options);
    }
  }
};

function formatFileSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

/**
 * Handle import from number array (small files)
 */
async function handleImportFromArray(data: number[], options: ImportOptions): Promise<void> {
  const arrayBuffer = new Uint8Array(data).buffer;
  await handleImportFromBuffer(arrayBuffer, options);
}

/**
 * Handle import from ArrayBuffer (large files via chunked transfer)
 */
async function handleImportFromBuffer(arrayBuffer: ArrayBuffer, options: ImportOptions): Promise<void> {
  await handleImport(arrayBuffer, options);
}

/**
 * Handle the PPTX import
 */
async function handleImport(arrayBuffer: ArrayBuffer, options: ImportOptions): Promise<void> {
  try {
    // Update progress
    sendProgress(15, 'Parsing PowerPoint file...');

    // Parse the PPTX file
    let parseResult: PPTXParseResult;
    try {
      parseResult = await parsePPTX(arrayBuffer);
    } catch (error) {
      throw new Error(`Failed to parse PPTX file: ${error}`);
    }

    if (parseResult.slides.length === 0) {
      throw new Error('No slides found in the PowerPoint file');
    }

    sendProgress(30, `Found ${parseResult.slides.length} slide(s). Creating Figma elements...`);

    const totalSlides = parseResult.slides.length;

    if (figma.editorType === 'slides') {
      // Figma Slides editor: build a SlideNode per slide. The deck handles
      // layout/positioning automatically, so no row layout is needed.
      const createdSlides: SlideNode[] = [];
      for (let i = 0; i < totalSlides; i++) {
        const slide = parseResult.slides[i];
        const progressPercent = 30 + Math.floor((i / totalSlides) * 60);
        sendProgress(progressPercent, `Converting slide ${i + 1}/${totalSlides}...`);

        const slideNode = await createSlideNode(
          slide,
          parseResult.slideWidth,
          parseResult.slideHeight,
          options,
          i
        );
        createdSlides.push(slideNode);
      }

      // Focus the first created slide. Selection/viewport APIs behave
      // differently in the Slides editor, so guard against failures — the
      // import itself has already succeeded by this point.
      try {
        if (createdSlides.length > 0) {
          figma.currentPage.selection = [createdSlides[0]];
          figma.viewport.scrollAndZoomIntoView([createdSlides[0]]);
        }
      } catch (e) {
        console.warn('Could not focus created slide:', e);
      }
    } else {
      // Figma Design editor: build a Frame per slide and lay them out in a row.
      const createdFrames: FrameNode[] = [];
      for (let i = 0; i < totalSlides; i++) {
        const slide = parseResult.slides[i];
        const progressPercent = 30 + Math.floor((i / totalSlides) * 60);
        sendProgress(progressPercent, `Converting slide ${i + 1}/${totalSlides}...`);

        const frame = await createSlideFrame(
          slide,
          parseResult.slideWidth,
          parseResult.slideHeight,
          options,
          i
        );

        createdFrames.push(frame);
      }

      // Position frames in a row
      if (options.separateFrames && createdFrames.length > 1) {
        let offsetX = 0;
        for (const frame of createdFrames) {
          frame.x = offsetX;
          frame.y = 0;
          offsetX += frame.width + 50; // 50px gap between slides
        }
      }

      // Select the created frames
      figma.currentPage.selection = createdFrames;
      figma.viewport.scrollAndZoomIntoView(createdFrames);
    }

    sendProgress(100, 'Import complete!');
    
    // Send success message
    figma.ui.postMessage({
      type: 'success',
      message: `Successfully imported ${totalSlides} slide(s) with ${countElements(parseResult.slides)} elements`,
    });
  } catch (error) {
    console.error('Import error:', error);
    figma.ui.postMessage({
      type: 'error',
      message: `Import failed: ${error instanceof Error ? error.message : 'Unknown error'}`,
    });
  }
}

/**
 * Send progress update to UI
 */
function sendProgress(percent: number, text: string): void {
  figma.ui.postMessage({
    type: 'progress',
    percent,
    text,
  });
}

/**
 * Count total elements across all slides
 */
function countElements(slides: PPTXSlide[]): number {
  let count = 0;
  for (const slide of slides) {
    count += countSlideElements(slide.elements);
  }
  return count;
}

/**
 * Count elements recursively
 */
function countSlideElements(elements: any[]): number {
  let count = elements.length;
  for (const element of elements) {
    if (element.type === 'group' && element.children) {
      count += countSlideElements(element.children);
    }
  }
  return count;
}

