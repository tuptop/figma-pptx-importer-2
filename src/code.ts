/// <reference path="../node_modules/@figma/plugin-typings/index.d.ts" />

import { SlideData, TextElement, ImageElement, RectElement, TextParagraph, TextRun } from "./types";

figma.showUI(__html__, { width: 400, height: 300, title: "PPTX Importer" });

const hexToRgb = (hex: string): RGB => {
  const cleaned = hex.replace("#", "").padEnd(6, "0");
  return {
    r: parseInt(cleaned.slice(0, 2), 16) / 255,
    g: parseInt(cleaned.slice(2, 4), 16) / 255,
    b: parseInt(cleaned.slice(4, 6), 16) / 255,
  };
};

const createTextNode = async (el: TextElement) => {
  const node = figma.createText();

  const fullText = (el.paragraphs || [])
    .map((p: TextParagraph) => (p.runs || []).map((r: TextRun) => r.text || "").join(""))
    .join("\n");

  if (!fullText.trim()) {
    node.remove();
    return null;
  }

  let font: FontName = { family: "Inter", style: "Regular" };
  try {
    await figma.loadFontAsync(font);
  } catch (_) {
    try {
      font = { family: "Roboto", style: "Regular" };
      await figma.loadFontAsync(font);
    } catch (fe2) {
      console.error("Font load failed:", String(fe2));
      node.remove();
      return null;
    }
  }

  node.fontName = font;
  node.x = el.x || 0;
  node.y = el.y || 0;
  node.resize(Math.max(el.width || 1, 1), Math.max(el.height || 1, 1));
  node.textAutoResize = "NONE";
  node.characters = fullText;
  node.fontSize = Math.max(el.fontSize || 18, 1);
  node.fills = [{ type: "SOLID", color: hexToRgb(el.fontColor || "000000") }];
  node.textAlignHorizontal = (el.paragraphs || [])[0]?.align || "LEFT";

  return node;
};

const POLYGON_POINTS: Record<string, number> = {
  triangle: 3, pentagon: 5, hexagon: 6,
  heptagon: 7, octagon: 8, decagon: 10, dodecagon: 12,
};

const createShapeNode = (el: RectElement): SceneNode => {
  const type = el.shapeType || "rect";
  const w = Math.max(el.width || 1, 1);
  const h = Math.max(el.height || 1, 1);
  const x = el.x || 0;
  const y = el.y || 0;

  let node: SceneNode;

  if (type === "ellipse" || type === "pie" || type === "arc" || type === "chord") {
    const n = figma.createEllipse();
    n.x = x; n.y = y; n.resize(w, h);
    node = n;
  } else if (type === "roundRect") {
    const n = figma.createRectangle();
    n.x = x; n.y = y; n.resize(w, h);
    if (el.cornerRadius !== undefined) n.cornerRadius = el.cornerRadius;
    node = n;
  } else if (POLYGON_POINTS[type]) {
    const n = figma.createPolygon();
    n.x = x; n.y = y; n.resize(w, h);
    n.pointCount = POLYGON_POINTS[type];
    node = n;
  } else if (/^star\d+$/.test(type)) {
    const pts = parseInt(type.slice(4)) || 5;
    const n = figma.createStar();
    n.x = x; n.y = y; n.resize(w, h);
    n.pointCount = pts;
    node = n;
  } else if (type === "line" || /onnector/i.test(type)) {
    const n = figma.createLine();
    const len = (w > 2 && h > 2) ? Math.hypot(w, h) : Math.max(w, h, 1);
    const lineAngle = (w > 2 && h > 2) ? Math.atan2(h, w) * 180 / Math.PI : (h > w ? 90 : 0);
    n.x = x; n.y = y;
    n.resize(Math.max(len, 1), 0);
    n.strokes = [{ type: "SOLID", color: hexToRgb(el.strokeColor || "000000") }];
    n.strokeWeight = Math.max(el.strokeWidth || 1, 1);
    const totalRot = lineAngle + (el.rotation || 0);
    if (totalRot !== 0) n.rotation = totalRot;
    return n;
  } else {
    const n = figma.createRectangle();
    n.x = x; n.y = y; n.resize(w, h);
    node = n;
  }

  (node as any).fills = el.fillColor
    ? [{ type: "SOLID", color: hexToRgb(el.fillColor) }]
    : [];
  if (el.strokeColor && el.strokeWidth > 0) {
    (node as any).strokes = [{ type: "SOLID", color: hexToRgb(el.strokeColor) }];
    (node as any).strokeWeight = el.strokeWidth;
  }
  if (el.rotation) (node as any).rotation = el.rotation;

  return node;
};

const createImageNode = async (el: ImageElement) => {
  const imageData = el.data instanceof Uint8Array
    ? el.data
    : new Uint8Array(el.data as unknown as number[]);
  const image = figma.createImage(imageData);
  const node = figma.createRectangle();
  node.x = el.x;
  node.y = el.y;
  node.resize(Math.max(el.width, 1), Math.max(el.height, 1));
  node.fills = [{ type: "IMAGE", scaleMode: "FIT", imageHash: image.hash }];
  return node;
};

const createSlide = async (slide: SlideData, slideX: number): Promise<FrameNode> => {
  const frame = figma.createFrame();
  frame.name = `Slide ${slide.index}`;
  frame.resize(Math.max(slide.width, 1), Math.max(slide.height, 1));
  frame.x = slideX;
  frame.y = 0;
  frame.fills = [{ type: "SOLID", color: hexToRgb(slide.background || "FFFFFF") }];
  frame.clipsContent = true;

  for (const el of slide.elements) {
    try {
      let node: SceneNode | null = null;
      if (el.type === "text") node = await createTextNode(el as TextElement);
      else if (el.type === "image") node = await createImageNode(el as ImageElement);
      else if (el.type === "rect") node = createShapeNode(el as RectElement);
      if (node) frame.appendChild(node);
    } catch (err) {
      const e = err as Error;
      console.error("Ошибка элемента:", e.message || String(e), e.stack || "");
    }
  }
  return frame;
};

const GAP = 40;
let currentX = 0;
let doneSlides = 0;

figma.ui.onmessage = async (msg: any) => {
  if (msg.type === "start") {
    currentX = 0;
    doneSlides = 0;
    return;
  }

  if (msg.type === "slide") {
    const slide: SlideData = msg.slide;
    try {
      const typeCounts = slide.elements.reduce((acc: Record<string, number>, el: any) => { acc[el.type] = (acc[el.type] || 0) + 1; return acc; }, {});
      console.log(`[Sandbox] Слайд ${msg.index + 1}: элементов=${slide.elements.length}`, JSON.stringify(typeCounts));
      await createSlide(slide, currentX);
      currentX += slide.width + GAP;
      doneSlides++;
      // Подтверждаем UI что слайд готов
      figma.ui.postMessage({ type: "slide-done", index: msg.index });
    } catch (err) {
      figma.ui.postMessage({ type: "error", message: (err as Error).message });
    }
    return;
  }

  if (msg.type === "finish") {
    figma.viewport.scrollAndZoomIntoView(figma.currentPage.children);
    figma.ui.postMessage({ type: "done", count: doneSlides });
    return;
  }
};
