import JSZip from "jszip";
import {
  SlideData,
  TextElement,
  ImageElement,
  RectElement,
  TextParagraph,
  TextRun,
} from "./types";

const emuToPx = (emu: number): number => (emu / 914400) * 96;

const parseColor = (colorNode: Element | null): string => {
  if (!colorNode) return "000000";
  const val = colorNode.getAttribute("val") || colorNode.textContent || "000000";
  return val.replace("#", "");
};

// Ищет прямой дочерний элемент с заданным localName (не вглубь)
const findDirectChild = (parent: Element, localName: string): Element | null => {
  for (let i = 0; i < parent.childNodes.length; i++) {
    const child = parent.childNodes[i] as Element;
    const local = child.localName || (child.nodeName || "").replace(/^.*:/, "");
    if (local === localName) return child;
  }
  return null;
};

// Возвращает hex цвет из solidFill или "" если нет заливки / тип не поддерживается
const parseSolidFill = (container: Element | null, themeColors?: Map<string, string>): string => {
  if (!container) return "";
  if (findDirectChild(container, "noFill")) return "";
  const solidFill = findDirectChild(container, "solidFill");
  if (!solidFill) return "";
  const srgbClr = findFirst(solidFill, "srgbClr");
  if (srgbClr) return parseColor(srgbClr);
  if (themeColors) {
    const schemeClr = findFirst(solidFill, "schemeClr");
    if (schemeClr) return themeColors.get(schemeClr.getAttribute("val") || "") || "";
  }
  return "";
};

const parseThemeColors = async (zip: JSZip): Promise<Map<string, string>> => {
  const map = new Map<string, string>();
  const themeFile = zip.file("ppt/theme/theme1.xml");
  if (!themeFile) return map;
  const xml = await themeFile.async("text");
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  for (const name of ["dk1","lt1","dk2","lt2","accent1","accent2","accent3","accent4","accent5","accent6","hlink","folHlink"]) {
    const el = findFirst(doc as unknown as Element, name);
    if (!el) continue;
    const srgbClr = findFirst(el, "srgbClr");
    if (srgbClr) { map.set(name, parseColor(srgbClr)); continue; }
    const sysClr = findFirst(el, "sysClr");
    if (sysClr) map.set(name, sysClr.getAttribute("lastClr") || "000000");
  }
  return map;
};

const parseAlign = (val: string | null): "LEFT" | "CENTER" | "RIGHT" => {
  if (val === "ctr") return "CENTER";
  if (val === "r") return "RIGHT";
  return "LEFT";
};

// Ищем элементы с учётом namespace префиксов (a:r, p:sp и т.д.)
const findAll = (parent: Element | Document, localName: string): Element[] => {
  const results: Element[] = [];
  const all = parent.getElementsByTagName("*");
  for (let i = 0; i < all.length; i++) {
    const el = all[i];
    const local = el.localName || el.nodeName.replace(/^.*:/, "");
    if (local === localName) results.push(el);
  }
  return results;
};

const findFirst = (parent: Element | Document, localName: string): Element | null => {
  const all = parent.getElementsByTagName("*");
  for (let i = 0; i < all.length; i++) {
    const el = all[i];
    const local = el.localName || el.nodeName.replace(/^.*:/, "");
    if (local === localName) return el;
  }
  return null;
};

// Нормализация имени шрифта: удаляем скобки и лишние пробелы
const normalizeFontFamily = (name: string): string => {
  return name.replace(/\s*\(.*?\)\s*/g, '').trim();
};

// Разбирает строку шрифта на family и style (если style в конце через пробел/дефис)
const parseFontName = (typeface: string): { family: string; style?: string } => {
  const clean = normalizeFontFamily(typeface);
  const knownStyles = [
    'Regular', 'Bold', 'Italic', 'BoldItalic',
    'DemiBold', 'Demibold', 'Light', 'Medium', 'Black', 'Thin',
    'ExtraBold', 'ExtraLight', 'SemiBold', 'Semibold', 'Trl'
  ];
  const parts = clean.split(/[\s-]+/);
  if (parts.length > 1) {
    const last = parts[parts.length - 1];
    if (knownStyles.some(s => s.toLowerCase() === last.toLowerCase())) {
      return { family: parts.slice(0, -1).join(' '), style: last };
    }
  }
  return { family: clean };
};

// Извлекает цвет текста из solidFill (учитывает schemeClr и алиасы)
const parseFontColor = (
    rPr: Element | null,
    themeColors: Map<string, string>,
    defaultColor?: string
): string => {
  if (!rPr) return defaultColor || "000000";
  const solidFill = findFirst(rPr, "solidFill");
  if (!solidFill) return defaultColor || "000000";
  const srgbClr = findFirst(solidFill, "srgbClr");
  if (srgbClr) return parseColor(srgbClr);
  const schemeClr = findFirst(solidFill, "schemeClr");
  if (schemeClr) {
    const val = schemeClr.getAttribute("val") || "";
    // Алиасы schemeClr
    const schemeMap: Record<string, string> = {
      bg1: "lt1",
      tx1: "dk1",
      bg2: "lt2",
      tx2: "dk2",
    };
    const mappedVal = schemeMap[val] || val;
    return themeColors.get(mappedVal) || defaultColor || "000000";
  }
  return defaultColor || "000000";
};

const parseTextRun = (
    rNode: Element,
    defaultFontSize: number,
    defaultFontFamily: string | undefined,
    defaultFontStyle: string | undefined,
    defaultFontColor: string | undefined,
    themeColors: Map<string, string>
): TextRun => {
  const rPr = findFirst(rNode, "rPr");
  const tNode = findFirst(rNode, "t");

  const bold = rPr?.getAttribute("b") === "1";
  const italic = rPr?.getAttribute("i") === "1";
  const szAttr = rPr?.getAttribute("sz");
  const fontSize = szAttr ? parseInt(szAttr) / 100 : defaultFontSize;

  const fontColor = parseFontColor(rPr, themeColors, defaultFontColor);

  // Извлечение шрифта и стиля
  let fontFamily: string | undefined;
  let fontStyle: string | undefined;
  const latinNode = rPr ? findFirst(rPr, "latin") : null;
  if (latinNode) {
    const typeface = latinNode.getAttribute("typeface");
    if (typeface) {
      const parsed = parseFontName(typeface);
      fontFamily = parsed.family;
      fontStyle = parsed.style;
      console.log(`[parser] Найден шрифт в run: ${typeface} -> family=${fontFamily}, style=${fontStyle || 'не определён'}`);
    }
  }

  // Если шрифт не найден, используем переданные default
  if (!fontFamily && defaultFontFamily) {
    fontFamily = defaultFontFamily;
    fontStyle = defaultFontStyle;
  }

  // Подчёркивание
  const uAttr = rPr?.getAttribute("u");
  const underline = uAttr !== null && uAttr !== "none" && uAttr !== "sng";

  // Зачёркивание
  const strikeAttr = rPr?.getAttribute("strike");
  const strikethrough = strikeAttr !== null && strikeAttr !== "no" && strikeAttr !== "0";

  // Регистр (cap)
  const capAttr = rPr?.getAttribute("cap");
  let textCase: TextRun["textCase"];
  if (capAttr === "all") textCase = "UPPER";
  else if (capAttr === "small") textCase = "SMALL_CAPS";

  // Межбуквенный интервал (spc) – значение в 1/100 пункта
  let letterSpacing: number | undefined;
  const spcAttr = rPr?.getAttribute("spc");
  if (spcAttr) {
    const val = parseInt(spcAttr);
    if (!isNaN(val)) {
      letterSpacing = val * 96 / 72 / 100;
    }
  }

  return {
    text: tNode?.textContent || "",
    fontSize,
    fontColor,
    bold,
    italic,
    fontFamily,
    fontStyle,
    underline,
    strikethrough,
    letterSpacing,
    textCase,
  };
};

const parseParagraphs = (
    txBody: Element,
    defaultFontSize: number,
    defaultFontFamily: string | undefined,
    defaultFontStyle: string | undefined,
    defaultFontColor: string | undefined,
    themeColors: Map<string, string>
): TextParagraph[] => {
  const paragraphs: TextParagraph[] = [];

  const pNodes: Element[] = [];
  for (let i = 0; i < txBody.childNodes.length; i++) {
    const child = txBody.childNodes[i] as Element;
    const local = child.localName || (child.nodeName || "").replace(/^.*:/, "");
    if (local === "p") pNodes.push(child);
  }

  // Читаем lstStyle из txBody, если есть
  const lstStyle = findFirst(txBody, "lstStyle");
  let listDefaultFontSize: number | undefined;
  let listDefaultFontFamily: string | undefined;
  let listDefaultFontStyle: string | undefined;
  let listDefaultFontColor: string | undefined;

  if (lstStyle) {
    const lvl1pPr = findDirectChild(lstStyle, "lvl1pPr");
    if (lvl1pPr) {
      const lvlDefRPr = findFirst(lvl1pPr, "defRPr");
      if (lvlDefRPr) {
        const lvlSz = lvlDefRPr.getAttribute("sz");
        if (lvlSz) {
          listDefaultFontSize = parseInt(lvlSz) / 100;
        }
        const lvlLatin = findFirst(lvlDefRPr, "latin");
        if (lvlLatin) {
          const typeface = lvlLatin.getAttribute("typeface");
          if (typeface) {
            const parsed = parseFontName(typeface);
            listDefaultFontFamily = parsed.family;
            listDefaultFontStyle = parsed.style;
          }
        }
        listDefaultFontColor = parseFontColor(lvlDefRPr, themeColors, defaultFontColor);
      }
    }
  }

  // Используем переданные default если нет из lstStyle
  const effectiveDefaultFontSize = listDefaultFontSize ?? defaultFontSize;
  const effectiveDefaultFontFamily = listDefaultFontFamily ?? defaultFontFamily;
  const effectiveDefaultFontStyle = listDefaultFontStyle ?? defaultFontStyle;
  const effectiveDefaultFontColor = listDefaultFontColor ?? defaultFontColor ?? "000000";

  for (const pNode of pNodes) {
    const pPr = findFirst(pNode, "pPr");
    const align = parseAlign(pPr?.getAttribute("algn") || null);

    // --- Отступы и интервалы ---
    const marLAttr = pPr?.getAttribute("marL");
    const indentAttr = pPr?.getAttribute("indent");
    const leftIndent = marLAttr ? emuToPx(parseInt(marLAttr)) : undefined;
    const indent = indentAttr ? emuToPx(parseInt(indentAttr)) : undefined;

    let spacingBefore: number | undefined;
    let spacingAfter: number | undefined;
    const spcBef = pPr ? findFirst(pPr, "spcBef") : null;
    if (spcBef) {
      const spcPts = findFirst(spcBef, "spcPts");
      if (spcPts) {
        const val = parseInt(spcPts.getAttribute("val") || "0");
        if (!isNaN(val) && val > 0) spacingBefore = val * 96 / 72 / 100;
      }
    }
    const spcAft = pPr ? findFirst(pPr, "spcAft") : null;
    if (spcAft) {
      const spcPts = findFirst(spcAft, "spcPts");
      if (spcPts) {
        const val = parseInt(spcPts.getAttribute("val") || "0");
        if (!isNaN(val) && val > 0) spacingAfter = val * 96 / 72 / 100;
      }
    }

    // Межстрочный интервал
    let lineHeight: number | undefined;
    let lineHeightUnit: "PIXELS" | "PERCENT" = "PIXELS";
    const lnSpc = pPr ? findFirst(pPr, "lnSpc") : null;
    if (lnSpc) {
      const spcPts = findFirst(lnSpc, "spcPts");
      if (spcPts) {
        const val = parseInt(spcPts.getAttribute("val") || "0");
        if (!isNaN(val) && val > 0) {
          lineHeight = val * 96 / 72 / 100;
          lineHeightUnit = "PIXELS";
          console.log(`[parser] Межстрочный интервал (pt): ${lineHeight}px`);
        }
      } else {
        const spcPct = findFirst(lnSpc, "spcPct");
        if (spcPct) {
          const val = parseInt(spcPct.getAttribute("val") || "0");
          if (!isNaN(val) && val > 0) {
            lineHeight = val / 1000;
            lineHeightUnit = "PERCENT";
            console.log(`[parser] Межстрочный интервал (%): ${lineHeight}%`);
          }
        }
      }
    }

    // Параметры по умолчанию для runs из defRPr
    const defRPr = findFirst(pNode, "defRPr");
    let paragraphDefaultFontSize = effectiveDefaultFontSize;
    let paragraphDefaultFontFamily = effectiveDefaultFontFamily;
    let paragraphDefaultFontStyle = effectiveDefaultFontStyle;
    let paragraphDefaultFontColor = effectiveDefaultFontColor;

    if (defRPr) {
      const defSz = defRPr.getAttribute("sz");
      if (defSz) paragraphDefaultFontSize = parseInt(defSz) / 100;
      const defLatin = findFirst(defRPr, "latin");
      if (defLatin) {
        const typeface = defLatin.getAttribute("typeface");
        if (typeface) {
          const parsed = parseFontName(typeface);
          paragraphDefaultFontFamily = parsed.family;
          paragraphDefaultFontStyle = parsed.style;
        }
      }
      paragraphDefaultFontColor = parseFontColor(defRPr, themeColors, paragraphDefaultFontColor);
    }

    let defaultLetterSpacing: number | undefined;
    const defSpc = defRPr?.getAttribute("spc");
    if (defSpc) {
      const val = parseInt(defSpc);
      if (!isNaN(val)) defaultLetterSpacing = val * 96 / 72 / 100;
    }

    let defaultTextCase: TextRun["textCase"];
    const defCap = defRPr?.getAttribute("cap");
    if (defCap === "all") defaultTextCase = "UPPER";
    else if (defCap === "small") defaultTextCase = "SMALL_CAPS";

    const runs: TextRun[] = [];
    let paraText = "";

    // Обходим дочерние узлы pNode в порядке следования
    for (let i = 0; i < pNode.childNodes.length; i++) {
      const child = pNode.childNodes[i] as Element;
      const local = child.localName || (child.nodeName || "").replace(/^.*:/, "");

      if (local === "r") {
        const run = parseTextRun(
            child,
            paragraphDefaultFontSize,
            paragraphDefaultFontFamily,
            paragraphDefaultFontStyle,
            paragraphDefaultFontColor,
            themeColors
        );
        if (run.letterSpacing === undefined && defaultLetterSpacing !== undefined) {
          run.letterSpacing = defaultLetterSpacing;
        }
        if (run.textCase === undefined && defaultTextCase !== undefined) {
          run.textCase = defaultTextCase;
        }
        if (run.text) {
          runs.push(run);
          paraText += run.text;
        }
      } else if (local === "br") {
        runs.push({
          text: "\n",
          fontSize: paragraphDefaultFontSize,
          fontColor: paragraphDefaultFontColor,
          bold: false,
          italic: false,
          fontFamily: paragraphDefaultFontFamily,
          fontStyle: paragraphDefaultFontStyle,
          underline: false,
          strikethrough: false,
          letterSpacing: defaultLetterSpacing,
          textCase: defaultTextCase,
        });
        paraText += "\n";
      } else if (local === "fld") {
        const t = findFirst(child, "t");
        if (t?.textContent) {
          runs.push({
            text: t.textContent,
            fontSize: paragraphDefaultFontSize,
            fontColor: paragraphDefaultFontColor,
            bold: false,
            italic: false,
            fontFamily: paragraphDefaultFontFamily,
            fontStyle: paragraphDefaultFontStyle,
            letterSpacing: defaultLetterSpacing,
            textCase: defaultTextCase,
          });
          paraText += t.textContent;
        }
      }
    }

    // Если текст пустой, но есть rawText
    if (!paraText.trim()) {
      const rawText = (pNode.textContent || "").trim();
      if (rawText) {
        runs.push({
          text: rawText,
          fontSize: paragraphDefaultFontSize,
          fontColor: paragraphDefaultFontColor,
          bold: false,
          italic: false,
          fontFamily: paragraphDefaultFontFamily,
          fontStyle: paragraphDefaultFontStyle,
          letterSpacing: defaultLetterSpacing,
          textCase: defaultTextCase,
        });
        paraText = rawText;
      }
    }

    paragraphs.push({
      runs,
      align,
      lineHeight,
      lineHeightUnit,
      leftIndent,
      indent,
      spacingBefore,
      spacingAfter,
    });
  }

  return paragraphs;
};

const parseShape = (
    sp: Element,
    themeColors: Map<string, string>,
    defaultStyles: Map<string, { fontSize?: number; fontFamily?: string; fontStyle?: string; fontColor?: string }>
): (TextElement | RectElement)[] => {
  const xfrm = findFirst(sp, "xfrm");
  if (!xfrm) return [];

  const off = findFirst(xfrm, "off");
  const ext = findFirst(xfrm, "ext");
  if (!off || !ext) return [];

  const x = emuToPx(parseInt(off.getAttribute("x") || "0"));
  const y = emuToPx(parseInt(off.getAttribute("y") || "0"));
  const width = emuToPx(parseInt(ext.getAttribute("cx") || "0"));
  const height = emuToPx(parseInt(ext.getAttribute("cy") || "0"));

  const spPr = findFirst(sp, "spPr");
  const prstGeom = spPr ? findFirst(spPr, "prstGeom") : null;
  const shapeType = prstGeom?.getAttribute("prst") || "rect";

  const rotAttr = xfrm.getAttribute("rot");
  const rotation = rotAttr ? parseInt(rotAttr) / 60000 : undefined;

  let fillColor = parseSolidFill(spPr, themeColors);
  if (!fillColor) {
    const spStyle = findFirst(sp, "style");
    const fillRef = spStyle ? findFirst(spStyle, "fillRef") : null;
    if (fillRef && (fillRef.getAttribute("idx") || "0") !== "0") {
      const sc = findFirst(fillRef, "schemeClr");
      if (sc) fillColor = themeColors.get(sc.getAttribute("val") || "") || "";
      if (!fillColor) { const sg = findFirst(fillRef, "srgbClr"); if (sg) fillColor = parseColor(sg); }
    }
  }

  const ln = spPr ? findFirst(spPr, "ln") : null;
  const strokeColor = parseSolidFill(ln, themeColors);
  const wAttr = ln?.getAttribute("w");
  const strokeWidth = wAttr ? emuToPx(parseInt(wAttr)) : 0;

  let cornerRadius: number | undefined;
  if (shapeType === "roundRect" && prstGeom) {
    const gd = findFirst(prstGeom, "gd");
    const adj = parseInt((gd?.getAttribute("fmla") || "val 0").replace("val ", "")) || 0;
    cornerRadius = Math.round((adj / 100000) * Math.min(width, height));
  }

  const results: (TextElement | RectElement)[] = [];

  results.push({ type: "rect", x, y, width, height, fillColor, strokeColor, strokeWidth, shapeType, cornerRadius, rotation } as RectElement);

  // Ищем default style по placeholder
  const ph = findFirst(sp, "ph");
  let defaultFontSize = 18;
  let defaultFontFamily: string | undefined;
  let defaultFontStyle: string | undefined;
  let defaultFontColor: string | undefined;
  if (ph) {
    const type = ph.getAttribute("type");
    const idx = ph.getAttribute("idx");
    const key = `${type}-${idx}`;
    const ds = defaultStyles.get(key);
    if (ds) {
      defaultFontSize = ds.fontSize ?? 18;
      defaultFontFamily = ds.fontFamily;
      defaultFontStyle = ds.fontStyle;
      defaultFontColor = ds.fontColor;
    }
  }

  const txBody = findFirst(sp, "txBody");
  if (txBody) {
    let paragraphs = parseParagraphs(
        txBody,
        defaultFontSize,
        defaultFontFamily,
        defaultFontStyle,
        defaultFontColor,
        themeColors
    );
    let content = paragraphs
        .map((p) => p.runs.map((r) => r.text).join(""))
        .join("\n");

    const rawText = (txBody.textContent || "").trim();
    if (!content.trim() && rawText) {
      paragraphs = [{
        runs: [{
          text: rawText,
          fontSize: defaultFontSize,
          fontColor: defaultFontColor || "000000",
          bold: false,
          italic: false,
          fontFamily: defaultFontFamily,
          fontStyle: defaultFontStyle,
        }],
        align: "LEFT",
      }];
      content = rawText;
    }

    if (content.trim()) {
      const allRuns: TextRun[] = [];
      paragraphs.forEach((p) => p.runs.forEach((r) => allRuns.push(r)));
      const firstRun = allRuns[0];
      const textEl: TextElement = {
        type: "text",
        x, y, width, height,
        content,
        paragraphs,
        fontSize: firstRun?.fontSize || defaultFontSize,
        fontColor: firstRun?.fontColor || defaultFontColor || "000000",
        bold: firstRun?.bold || false,
        italic: firstRun?.italic || false,
        align: paragraphs[0]?.align || "LEFT",
        fontFamily: firstRun?.fontFamily || defaultFontFamily,
        underline: firstRun?.underline,
        strikethrough: firstRun?.strikethrough,
        letterSpacing: firstRun?.letterSpacing,
        lineHeight: paragraphs[0]?.lineHeight,
        textCase: firstRun?.textCase,
      };
      console.log("[parser] Создан TextElement: ", {
        fontFamily: textEl.fontFamily,
        fontSize: textEl.fontSize,
        color: textEl.fontColor,
        bold: textEl.bold,
        italic: textEl.italic,
        paragraphsCount: paragraphs.length,
        runsCount: allRuns.length,
      });
      results.push(textEl);
    }
  }

  return results;
};

const parseCxnSp = (cxn: Element, themeColors: Map<string, string>): RectElement | null => {
  const xfrm = findFirst(cxn, "xfrm");
  if (!xfrm) return null;
  const off = findFirst(xfrm, "off");
  const ext = findFirst(xfrm, "ext");
  if (!off || !ext) return null;

  const x = emuToPx(parseInt(off.getAttribute("x") || "0"));
  const y = emuToPx(parseInt(off.getAttribute("y") || "0"));
  const width = emuToPx(parseInt(ext.getAttribute("cx") || "0"));
  const height = emuToPx(parseInt(ext.getAttribute("cy") || "0"));

  const spPr = findFirst(cxn, "spPr");
  const prstGeom = spPr ? findFirst(spPr, "prstGeom") : null;
  const shapeType = prstGeom?.getAttribute("prst") || "straightConnector1";

  const rotAttr = xfrm.getAttribute("rot");
  const rotation = rotAttr ? parseInt(rotAttr) / 60000 : undefined;

  const fillColor = parseSolidFill(spPr, themeColors);
  const ln = spPr ? findFirst(spPr, "ln") : null;
  let strokeColor = parseSolidFill(ln, themeColors);
  const wAttr = ln?.getAttribute("w");
  const strokeWidth = wAttr ? emuToPx(parseInt(wAttr)) : 1;

  if (!strokeColor) {
    const spStyle = findFirst(cxn, "style");
    const lnRef = spStyle ? findFirst(spStyle, "lnRef") : null;
    if (lnRef && (lnRef.getAttribute("idx") || "0") !== "0") {
      const sc = findFirst(lnRef, "schemeClr");
      if (sc) strokeColor = themeColors.get(sc.getAttribute("val") || "") || "";
      if (!strokeColor) { const sg = findFirst(lnRef, "srgbClr"); if (sg) strokeColor = parseColor(sg); }
    }
  }

  return { type: "rect", x, y, width, height, fillColor, strokeColor: strokeColor || "595959", strokeWidth, shapeType, rotation } as RectElement;
};

const parsePic = async (
    pic: Element,
    zip: JSZip,
    relsMap: Map<string, string>,
    onLog?: (level: "info" | "warning" | "error", message: string, slideIndex?: number) => void,
    slideIndex?: number
): Promise<ImageElement | null> => {
  const xfrm = findFirst(pic, "xfrm");
  if (!xfrm) return null;

  const off = findFirst(xfrm, "off");
  const ext = findFirst(xfrm, "ext");
  if (!off || !ext) return null;

  const x = emuToPx(parseInt(off.getAttribute("x") || "0"));
  const y = emuToPx(parseInt(off.getAttribute("y") || "0"));
  const width = emuToPx(parseInt(ext.getAttribute("cx") || "0"));
  const height = emuToPx(parseInt(ext.getAttribute("cy") || "0"));

  const blip = findFirst(pic, "blip");
  if (!blip) return null;

  const rId = blip.getAttribute("r:embed")
      || blip.getAttribute("embed")
      || blip.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "embed");

  if (!rId) return null;

  const imagePath = relsMap.get(rId);
  if (!imagePath) return null;

  const imageFile = zip.file(imagePath);
  if (!imageFile) return null;

  const data = await imageFile.async("uint8array");
  const extName = imagePath.split(".").pop()?.toLowerCase() || "png";

  // Проверка поддерживаемых форматов
  const supportedTypes = ['png', 'jpg', 'jpeg', 'gif', 'webp'];
  if (!supportedTypes.includes(extName)) {
    const message = `Пропущено изображение с неподдерживаемым форматом: ${extName}`;
    console.warn(`[parser] ${message}`);
    onLog?.("warning", message, slideIndex);
    return null;
  }

  const mimeType = extName === "jpg" || extName === "jpeg" ? "image/jpeg" : `image/${extName}`;

  return { type: "image", x, y, width, height, data, mimeType };
};

const parseRels = async (zip: JSZip, slideIndex: number): Promise<{ map: Map<string, string>; layoutPath?: string }> => {
  const relsPath = `ppt/slides/_rels/slide${slideIndex}.xml.rels`;
  const relsFile = zip.file(relsPath);
  const map = new Map<string, string>();
  let layoutPath: string | undefined;
  if (!relsFile) return { map };
  const xml = await relsFile.async("text");
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  const rels = doc.getElementsByTagName("Relationship");
  for (let i = 0; i < rels.length; i++) {
    const rel = rels[i];
    const id = rel.getAttribute("Id") || "";
    const target = rel.getAttribute("Target") || "";
    const type = rel.getAttribute("Type") || "";
    const fullPath = target.startsWith("/")
        ? target.slice(1)
        : `ppt/slides/${target}`.replace(/\/[^/]+\/\.\.\//g, "/");
    map.set(id, fullPath);
    if (type.includes("slideLayout")) {
      layoutPath = fullPath;
    }
  }
  return { map, layoutPath };
};

const parseSlideBackground = (doc: Document): string => {
  const bgPr = findFirst(doc as unknown as Element, "bgPr");
  if (bgPr) {
    const solidFill = findFirst(bgPr, "solidFill");
    const srgbClr = solidFill ? findFirst(solidFill, "srgbClr") : null;
    if (srgbClr) return parseColor(srgbClr);
  }
  return "FFFFFF";
};

const parseSlideDimensions = async (zip: JSZip): Promise<{ width: number; height: number }> => {
  const presFile = zip.file("ppt/presentation.xml");
  if (!presFile) return { width: 960, height: 540 };
  const xml = await presFile.async("text");
  const parser = new DOMParser();
  const doc = parser.parseFromString(xml, "application/xml");
  const sldSz = findFirst(doc as unknown as Element, "sldSz");
  return {
    width: emuToPx(parseInt(sldSz?.getAttribute("cx") || "9144000")),
    height: emuToPx(parseInt(sldSz?.getAttribute("cy") || "5143500")),
  };
};

const parseDefaultTextStyles = async (
    zip: JSZip,
    layoutPath?: string,
    masterPath?: string,
    themeColors?: Map<string, string>
): Promise<Map<string, { fontSize?: number; fontFamily?: string; fontStyle?: string; fontColor?: string }>> => {
  const styles = new Map<string, { fontSize?: number; fontFamily?: string; fontStyle?: string; fontColor?: string }>();

  const extractStylesFromFile = async (filePath: string) => {
    const file = zip.file(filePath);
    if (!file) return;
    const xml = await file.async("text");
    const doc = new DOMParser().parseFromString(xml, "application/xml");
    const spNodes = findAll(doc as unknown as Element, "sp");
    for (const sp of spNodes) {
      const ph = findFirst(sp, "ph");
      const idx = ph?.getAttribute("idx");
      const type = ph?.getAttribute("type");
      const key = `${type}-${idx}`;
      const txBody = findFirst(sp, "txBody");
      if (txBody) {
        const lstStyle = findFirst(txBody, "lstStyle");
        if (lstStyle) {
          const lvl1pPr = findDirectChild(lstStyle, "lvl1pPr");
          const defRPr = lvl1pPr ? findFirst(lvl1pPr, "defRPr") : null;
          if (defRPr) {
            const sz = defRPr.getAttribute("sz");
            const latin = findFirst(defRPr, "latin");
            const typeface = latin?.getAttribute("typeface");
            const fontColor = parseFontColor(defRPr, themeColors || new Map());
            if (sz || typeface || fontColor !== "000000") {
              const parsed = typeface ? parseFontName(typeface) : undefined;
              styles.set(key, {
                fontSize: sz ? parseInt(sz) / 100 : undefined,
                fontFamily: parsed?.family,
                fontStyle: parsed?.style,
                fontColor: fontColor !== "000000" ? fontColor : undefined,
              });
            }
          }
        }
      }
    }
  };

  if (layoutPath) await extractStylesFromFile(layoutPath);
  if (masterPath) await extractStylesFromFile(masterPath);
  return styles;
};

export const parsePptx = async (
    file: File,
    onProgress: (msg: string) => void,
    onLog?: (level: "info" | "warning" | "error", message: string, slideIndex?: number) => void
): Promise<SlideData[]> => {
  onProgress("Распаковка файла...");
  const zip = await JSZip.loadAsync(file);

  const themeColors = await parseThemeColors(zip);
  const { width: slideWidth, height: slideHeight } = await parseSlideDimensions(zip);

  const slideFiles = Object.keys(zip.files).filter((name) =>
      /^ppt\/slides\/slide\d+\.xml$/.test(name)
  );
  slideFiles.sort((a, b) => {
    const numA = parseInt(a.match(/\d+/)?.[0] || "0");
    const numB = parseInt(b.match(/\d+/)?.[0] || "0");
    return numA - numB;
  });

  onProgress(`Найдено слайдов: ${slideFiles.length}`);
  const slides: SlideData[] = [];

  for (let i = 0; i < slideFiles.length; i++) {
    const slideIndex = i + 1;
    onProgress(`Парсинг слайда ${slideIndex}/${slideFiles.length}...`);

    const slideFile = zip.file(`ppt/slides/slide${slideIndex}.xml`);
    if (!slideFile) continue;

    const xml = await slideFile.async("text");
    const parser = new DOMParser();
    const doc = parser.parseFromString(xml, "application/xml");
    const rels = await parseRels(zip, slideIndex);
    const relsMap = rels.map;
    const layoutPath = rels.layoutPath;

    // Предполагаем мастер-файл, обычно slideMaster1.xml
    const masterPath = "ppt/slideMasters/slideMaster1.xml";

    // Получаем default стили из layout/master
    const defaultStyles = await parseDefaultTextStyles(zip, layoutPath, masterPath, themeColors);

    const elements: SlideData["elements"] = [];

    // Рекурсивно обходим все sp в spTree (включая группы)
    const collectShapes = (parent: Element) => {
      const spNodes = findAll(parent, "sp");
      for (const sp of spNodes) {
        const els = parseShape(sp, themeColors, defaultStyles);
        for (const el of els) elements.push(el);
      }
      // Рекурсивно заходим в группы
      const grpNodes = findAll(parent, "grpSp");
      for (const grp of grpNodes) {
        collectShapes(grp);
      }
    };

    const spTree = findFirst(doc as unknown as Element, "spTree");
    if (spTree) {
      collectShapes(spTree);
    } else {
      // fallback: ищем по всему документу
      collectShapes(doc as unknown as Element);
    }

    // Коннекторы и изображения обрабатываем как раньше
    const cxnNodes = findAll(doc as unknown as Element, "cxnSp");
    for (const cxn of cxnNodes) {
      const el = parseCxnSp(cxn, themeColors);
      if (el) elements.push(el);
    }

    const picNodes = findAll(doc as unknown as Element, "pic");
    const imagePromises = picNodes.map((pic) => parsePic(pic, zip, relsMap, onLog, slideIndex));
    const images = await Promise.all(imagePromises);
    images.forEach((img) => img && elements.push(img));

    const background = parseSlideBackground(doc);
    slides.push({ index: slideIndex, width: slideWidth, height: slideHeight, background, elements });
  }

  return slides;
};