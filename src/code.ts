/// <reference path="../node_modules/@figma/plugin-typings/index.d.ts" />

import { SlideData, TextElement, ImageElement, RectElement, TextRun, TextCase } from "./types";

figma.showUI(__html__, { width: 400, height: 300, title: "PPTX Importer V1.1" });

const hexToRgb = (hex: string): RGB => {
  const cleaned = hex.replace("#", "").padEnd(6, "0");
  return {
    r: parseInt(cleaned.slice(0, 2), 16) / 255,
    g: parseInt(cleaned.slice(2, 4), 16) / 255,
    b: parseInt(cleaned.slice(4, 6), 16) / 255,
  };
};

// Нормализация имени: убираем пробелы, дефисы, приводим к нижнему регистру
const normalizeFontName = (name: string): string => {
  return name.toLowerCase().replace(/[\s-]+/g, '');
};

// Кэш списка доступных шрифтов
let availableFontsCache: FontName[] | null = null;

async function getAvailableFonts(): Promise<FontName[]> {
  if (!availableFontsCache) {
    try {
      const fonts = await figma.listAvailableFontsAsync();
      availableFontsCache = fonts.map(f => f.fontName);
    } catch (e) {
      sendLog("error", 'Не удалось получить список шрифтов Figma');
      availableFontsCache = [];
    }
  }
  return availableFontsCache;
}

// Ищет наилучшее совпадение шрифта в списке доступных
async function findBestFontMatch(family: string, style: string): Promise<FontName | null> {
  const fonts = await getAvailableFonts();
  const targetFamilyNorm = normalizeFontName(family);
  const targetStyleNorm = normalizeFontName(style);

  // 1. Точное совпадение и семейства, и стиля
  let best = fonts.find(f => normalizeFontName(f.family) === targetFamilyNorm && normalizeFontName(f.style) === targetStyleNorm);
  if (best) return best;

  // 2. Совпадение семейства, стиль близкий (предпочитаем Regular)
  const sameFamily = fonts.filter(f => normalizeFontName(f.family) === targetFamilyNorm);
  if (sameFamily.length > 0) {
    const regular = sameFamily.find(f => normalizeFontName(f.style) === 'regular');
    if (regular) return regular;
    return sameFamily[0];
  }

  // 3. Пытаемся найти семейство, пробуя варианты написания
  const familyVariants = [
    family,
    family.replace(/\s+/g, ''),
    family.replace(/\s+/g, '-'),
    family.replace(/\s+/g, '_'),
  ];
  for (const fam of familyVariants) {
    const normFam = normalizeFontName(fam);
    const match = fonts.find(f => normalizeFontName(f.family) === normFam);
    if (match) {
      return match;
    }
  }

  return null;
}

// Загружает шрифт с умным поиском
async function loadFontWithFallback(family: string, style: string): Promise<FontName | null> {
  try {
    await figma.loadFontAsync({ family, style: style as FontName['style'] });
    return { family, style: style as FontName['style'] };
  } catch (e) {
    // Не получилось, ищем в доступных шрифтах
  }

  const bestMatch = await findBestFontMatch(family, style);
  if (bestMatch) {
    try {
      await figma.loadFontAsync(bestMatch);
      sendLog("info", `Успешно загружен шрифт: ${bestMatch.family} ${bestMatch.style}`);
      return bestMatch;
    } catch (e) {
      sendLog("warning", `Не удалось загрузить найденный шрифт ${bestMatch.family} ${bestMatch.style}`);
    }
  }

  // Если не нашли, пробуем Arial
  try {
    const arial = { family: 'Arial', style: style as FontName['style'] };
    await figma.loadFontAsync(arial);
    sendLog("warning", `Шрифт "${family} ${style}" не найден, заменён на Arial`);
    return arial;
  } catch (e) {
    try {
      const arialRegular = { family: 'Arial', style: 'Regular' };
      await figma.loadFontAsync(arialRegular);
      sendLog("warning", `Шрифт "${family} ${style}" не найден, заменён на Arial Regular`);
      return arialRegular;
    } catch (e2) {
      sendLog("error", 'Не удалось загрузить даже Arial');
      return null;
    }
  }
}

// Определяет стиль шрифта на основе run или общих настроек элемента
function getFontStyle(run: TextRun, el: TextElement): string {
  if (run.fontStyle) {
    return run.fontStyle;
  }
  const isBold = run.bold !== undefined ? run.bold : el.bold;
  const isItalic = run.italic !== undefined ? run.italic : el.italic;
  return isBold && isItalic ? 'Bold Italic' : isBold ? 'Bold' : isItalic ? 'Italic' : 'Regular';
}

const createTextNode = async (el: TextElement) => {
  const node = figma.createText();

  // ---------- Сбор текста и метаданных ----------
  const paragraphs = el.paragraphs || [];
  const fullTextParts: string[] = [];
  const runsMeta: Array<{ start: number; end: number; run: TextRun }> = [];
  const paragraphMeta: Array<{
    start: number;
    end: number;
    align: string;
    lineHeight?: number;
    lineHeightUnit?: "PIXELS" | "PERCENT";
    letterSpacing?: number;
    textCase?: TextCase;
    leftIndent?: number;
    indent?: number;
    spacingBefore?: number;
    spacingAfter?: number;
  }> = [];

  let currentOffset = 0;
  for (let i = 0; i < paragraphs.length; i++) {
    const para = paragraphs[i];
    const paraRuns = para.runs || [];
    const paraText = paraRuns.map((r) => r.text || '').join('');

    fullTextParts.push(paraText);
    if (i < paragraphs.length - 1) fullTextParts.push('\n');

    const paraStart = currentOffset;
    const paraEnd = currentOffset + paraText.length;
    paragraphMeta.push({
      start: paraStart,
      end: paraEnd,
      align: para.align || 'LEFT',
      lineHeight: para.lineHeight,
      lineHeightUnit: para.lineHeightUnit || 'PIXELS',
      letterSpacing: para.letterSpacing,
      textCase: para.textCase,
      leftIndent: para.leftIndent,
      indent: para.indent,
      spacingBefore: para.spacingBefore,
      spacingAfter: para.spacingAfter,
    });

    let runOffset = currentOffset;
    for (const run of paraRuns) {
      const runText = run.text || '';
      const runStart = runOffset;
      const runEnd = runOffset + runText.length;
      runsMeta.push({ start: runStart, end: runEnd, run });
      runOffset += runText.length;
    }

    currentOffset += paraText.length + (i < paragraphs.length - 1 ? 1 : 0);
  }

  const fullText = fullTextParts.join('');
  if (!fullText.trim()) {
    node.remove();
    return null;
  }

  // ---------- Загрузка базового шрифта ----------
  let defaultFont: FontName = { family: 'Inter', style: 'Regular' };
  try {
    await figma.loadFontAsync(defaultFont);
  } catch {
    try {
      defaultFont = { family: 'Roboto', style: 'Regular' };
      await figma.loadFontAsync(defaultFont);
    } catch (e) {
      sendLog("error", 'Не удалось загрузить базовый шрифт Inter/Roboto');
      node.remove();
      return null;
    }
  }

  // ---------- Сбор уникальных шрифтов ----------
  const fontMap = new Map<string, FontName>();
  fontMap.set(`${defaultFont.family}-${defaultFont.style}`, defaultFont);

  if (el.fontFamily) {
    const style = el.bold && el.italic ? 'Bold Italic' : el.bold ? 'Bold' : el.italic ? 'Italic' : 'Regular';
    const key = `${el.fontFamily}-${style}`;
    if (!fontMap.has(key)) fontMap.set(key, { family: el.fontFamily, style: style as FontName['style'] });
  }

  for (const { run } of runsMeta) {
    const family = run.fontFamily || el.fontFamily || defaultFont.family;
    const style = getFontStyle(run, el);
    const key = `${family}-${style}`;
    if (!fontMap.has(key)) fontMap.set(key, { family, style: style as FontName['style'] });
  }

  // ---------- Загрузка шрифтов с умным поиском ----------
  for (const [key, font] of fontMap.entries()) {
    if (key === `${defaultFont.family}-${defaultFont.style}`) continue;
    const loaded = await loadFontWithFallback(font.family, font.style);
    if (loaded) {
      fontMap.set(key, loaded);
    } else {
      fontMap.delete(key);
    }
  }

  // ---------- Базовые свойства узла ----------
  node.x = el.x || 0;
  node.y = el.y || 0;
  node.resize(Math.max(el.width || 1, 1), Math.max(el.height || 1, 1));
  node.textAutoResize = 'NONE';
  node.characters = fullText;

  node.fontName = fontMap.get(`${defaultFont.family}-${defaultFont.style}`) || defaultFont;

  const baseFontSize = Math.max(el.fontSize || 18, 1);
  node.fontSize = baseFontSize;
  node.fills = [{ type: 'SOLID', color: hexToRgb(el.fontColor || '000000') }];

  if (el.letterSpacing !== undefined) {
    node.letterSpacing = { value: el.letterSpacing, unit: 'PIXELS' };
  }
  if (el.lineHeight !== undefined) {
    node.lineHeight = { value: el.lineHeight, unit: 'PIXELS' };
  }
  if (el.textCase) {
    node.textCase = el.textCase;
  }

  // ---------- Применение стилей для каждого run ----------
  for (const { start, end, run } of runsMeta) {
    if (start >= end) continue;

    const family = run.fontFamily || el.fontFamily || defaultFont.family;
    const style = getFontStyle(run, el);
    const font = fontMap.get(`${family}-${style}`);
    if (font) {
      node.setRangeFontName(start, end, font);
    }

    const runFontSize = run.fontSize !== undefined ? run.fontSize : baseFontSize;
    node.setRangeFontSize(start, end, Math.max(runFontSize, 1));

    const runColor = run.fontColor || el.fontColor || '000000';
    node.setRangeFills(start, end, [{ type: 'SOLID', color: hexToRgb(runColor) }]);

    const underline = run.underline !== undefined ? run.underline : el.underline;
    const strikethrough = run.strikethrough !== undefined ? run.strikethrough : el.strikethrough;
    if (underline || strikethrough) {
      let decoration: 'NONE' | 'UNDERLINE' | 'STRIKETHROUGH' = 'NONE';
      if (underline && strikethrough) decoration = 'UNDERLINE';
      else if (underline) decoration = 'UNDERLINE';
      else if (strikethrough) decoration = 'STRIKETHROUGH';
      node.setRangeTextDecoration(start, end, decoration);
    }

    const letterSpacing = run.letterSpacing !== undefined ? run.letterSpacing : el.letterSpacing;
    if (letterSpacing !== undefined) {
      node.setRangeLetterSpacing(start, end, { value: letterSpacing, unit: 'PIXELS' });
    }

    const paragraph = paragraphs.find(p => p.runs?.includes(run));
    const paraLineHeight = paragraph?.lineHeight;
    const paraLineHeightUnit = paragraph?.lineHeightUnit || 'PIXELS';
    const lineHeight = run.lineHeight ?? paraLineHeight ?? el.lineHeight;
    if (lineHeight !== undefined) {
      node.setRangeLineHeight(start, end, { value: lineHeight, unit: paraLineHeightUnit });
    }

    const textCase = run.textCase ?? paragraph?.textCase ?? el.textCase;
    if (textCase) {
      node.setRangeTextCase(start, end, textCase);
    }
  }

  // ---------- Применяем отступы и интервалы для абзацев ----------
  for (const paraMeta of paragraphMeta) {
    if (paraMeta.start < paraMeta.end) {
      if (paraMeta.indent !== undefined) {
        const indentVal = Math.max(0, paraMeta.indent);
        (node as any).setRangeParagraphIndent(paraMeta.start, paraMeta.end, indentVal);
      } else if (paraMeta.leftIndent !== undefined) {
        const leftIndentVal = Math.max(0, paraMeta.leftIndent);
        (node as any).setRangeParagraphIndent(paraMeta.start, paraMeta.end, leftIndentVal);
      }
      if (paraMeta.spacingAfter !== undefined) {
        const spacing = Math.max(0, paraMeta.spacingAfter);
        (node as any).setRangeParagraphSpacing(paraMeta.start, paraMeta.end, spacing);
      }
    }
  }

  // ---------- Выравнивание ----------
  const globalAlign = el.align || paragraphMeta[0]?.align || 'LEFT';
  node.textAlignHorizontal = globalAlign as any;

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
  const imageData = new Uint8Array(el.data as any);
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
      sendLog("error", `Ошибка элемента: ${e.message || String(e)}`);
    }
  }
  return frame;
};

const GAP = 40;
let currentX = 0;
let doneSlides = 0;
let currentSlideIndex: number | null = null;

function sendLog(level: "info" | "warning" | "error", message: string, slideIndex?: number) {
  const idx = slideIndex ?? currentSlideIndex ?? undefined;
  if (level === "error") {
    console.error(message);
  } else if (level === "warning") {
    console.warn(message);
  } else {
    console.log(message);
  }
  if (level === "warning" || level === "error") {
    figma.ui.postMessage({ type: "log", level, message, slideIndex: idx });
  }
}

figma.ui.onmessage = async (msg: any) => {
  if (msg.type === "start") {
    currentX = 0;
    doneSlides = 0;
    currentSlideIndex = null;
    return;
  }

  if (msg.type === "slide") {
    const slide: SlideData = msg.slide;
    const slideIndex = msg.index + 1;
    currentSlideIndex = slideIndex;
    try {
      sendLog("info", `Обработка слайда ${slideIndex}: элементов ${slide.elements.length}`, slideIndex);
      await createSlide(slide, currentX);
      currentX += slide.width + GAP;
      doneSlides++;
      figma.ui.postMessage({ type: "slide-done", index: msg.index });
    } catch (err) {
      sendLog("error", `Ошибка при создании слайда ${slideIndex}: ${(err as Error).message}`, slideIndex);
      figma.ui.postMessage({ type: "error", message: (err as Error).message });
      return;
    }
    return;
  }

  if (msg.type === "finish") {
    figma.viewport.scrollAndZoomIntoView(figma.currentPage.children);
    figma.ui.postMessage({ type: "done", count: doneSlides });
    return;
  }
};