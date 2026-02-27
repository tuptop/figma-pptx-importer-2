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
// Использует findDirectChild чтобы не захватывать noFill/solidFill внутри дочерних тегов (например <a:ln>)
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
  for (const name of ["dk1","lt1","dk2","lt2","acc1","acc2","acc3","acc4","acc5","acc6","hlink","folHlink"]) {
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

const parseTextRun = (rNode: Element, defaultFontSize: number): TextRun => {
  const rPr = findFirst(rNode, "rPr");
  const tNode = findFirst(rNode, "t");

  const bold = rPr?.getAttribute("b") === "1";
  const italic = rPr?.getAttribute("i") === "1";
  const szAttr = rPr?.getAttribute("sz");
  const fontSize = szAttr ? parseInt(szAttr) / 100 : defaultFontSize;

  const solidFill = rPr ? findFirst(rPr, "solidFill") : null;
  const srgbClr = solidFill ? findFirst(solidFill, "srgbClr") : null;
  const fontColor = parseColor(srgbClr);

  return {
    text: tNode?.textContent || "",
    fontSize,
    fontColor,
    bold,
    italic,
  };
};

const parseParagraphs = (txBody: Element): TextParagraph[] => {
  const paragraphs: TextParagraph[] = [];

  // Берём только прямые <a:p> дочерние элементы txBody — не ищем вглубь,
  // чтобы не захватить параграфы из вложенных таблиц и т.п.
  const pNodes: Element[] = [];
  for (let i = 0; i < txBody.childNodes.length; i++) {
    const child = txBody.childNodes[i] as Element;
    const local = child.localName || (child.nodeName || "").replace(/^.*:/, "");
    if (local === "p") pNodes.push(child);
  }

  for (const pNode of pNodes) {
    const pPr = findFirst(pNode, "pPr");
    const align = parseAlign(pPr?.getAttribute("algn") || null);

    const defRPr = findFirst(pNode, "defRPr");
    const defSz = defRPr?.getAttribute("sz");
    const defaultFontSize = defSz ? parseInt(defSz) / 100 : 18;

    const runs: TextRun[] = [];

    // Ищем <a:r> на ЛЮБОЙ глубине внутри параграфа.
    // Это нужно для PPTX с track-changes (<a:ins>, <a:del>),
    // где <a:r> является внучатым элементом <a:p>.
    const rNodes = findAll(pNode, "r");
    for (const rNode of rNodes) {
      const run = parseTextRun(rNode, defaultFontSize);
      if (run.text) runs.push(run);
    }

    // <a:fld> — поля (номер слайда и т.п.): у них <a:t> без промежуточного <a:r>
    for (let i = 0; i < pNode.childNodes.length; i++) {
      const child = pNode.childNodes[i] as Element;
      const local = child.localName || (child.nodeName || "").replace(/^.*:/, "");
      if (local === "fld") {
        const t = findFirst(child, "t");
        if (t?.textContent) {
          runs.push({
            text: t.textContent,
            fontSize: defaultFontSize,
            fontColor: "000000",
            bold: false,
            italic: false,
          });
        }
      }
    }

    paragraphs.push({ runs, align });
  }

  return paragraphs;
};

// Возвращает массив: всегда RectElement (фон фигуры) + опционально TextElement (текст поверх)
const parseShape = (sp: Element, themeColors: Map<string, string>): (TextElement | RectElement)[] => {
  const xfrm = findFirst(sp, "xfrm");
  if (!xfrm) return [];

  const off = findFirst(xfrm, "off");
  const ext = findFirst(xfrm, "ext");
  if (!off || !ext) return [];

  const x = emuToPx(parseInt(off.getAttribute("x") || "0"));
  const y = emuToPx(parseInt(off.getAttribute("y") || "0"));
  const width = emuToPx(parseInt(ext.getAttribute("cx") || "0"));
  const height = emuToPx(parseInt(ext.getAttribute("cy") || "0"));

  // Визуальные свойства фигуры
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

  // Всегда добавляем фоновую фигуру
  results.push({ type: "rect", x, y, width, height, fillColor, strokeColor, strokeWidth, shapeType, cornerRadius, rotation } as RectElement);

  // Если есть txBody с текстом — добавляем TextElement поверх
  const txBody = findFirst(sp, "txBody");
  if (txBody) {
    let paragraphs = parseParagraphs(txBody);
    let content = paragraphs
      .map((p) => p.runs.map((r) => r.text).join(""))
      .join("\n");

    const rawText = (txBody.textContent || "").trim();
    if (!content.trim() && rawText) {
      paragraphs = [{
        runs: [{ text: rawText, fontSize: 18, fontColor: "000000", bold: false, italic: false }],
        align: "LEFT",
      }];
      content = rawText;
    }

    if (content.trim()) {
      const allRuns: TextRun[] = [];
      paragraphs.forEach((p) => p.runs.forEach((r) => allRuns.push(r)));
      const firstRun = allRuns[0];
      results.push({
        type: "text",
        x, y, width, height,
        content,
        paragraphs,
        fontSize: firstRun?.fontSize || 18,
        fontColor: firstRun?.fontColor || "000000",
        bold: firstRun?.bold || false,
        italic: firstRun?.italic || false,
        align: paragraphs[0]?.align || "LEFT",
      } as TextElement);
    }
  }

  return results;
};

// Парсит коннекторы <p:cxnSp>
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

  // Цвет линии из spStyle.lnRef если нет явного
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
  relsMap: Map<string, string>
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

  // r:embed может быть в разных форматах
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
  const mimeType = extName === "jpg" || extName === "jpeg" ? "image/jpeg" : `image/${extName}`;

  return { type: "image", x, y, width, height, data, mimeType };
};

const parseRels = async (zip: JSZip, slideIndex: number): Promise<Map<string, string>> => {
  const relsPath = `ppt/slides/_rels/slide${slideIndex}.xml.rels`;
  const relsFile = zip.file(relsPath);
  const map = new Map<string, string>();
  if (!relsFile) return map;

  const xml = await relsFile.async("text");
  const parser = new DOMParser();
  const doc = parser.parseFromString(xml, "application/xml");

  const rels = doc.getElementsByTagName("Relationship");
  for (let i = 0; i < rels.length; i++) {
    const rel = rels[i];
    const id = rel.getAttribute("Id") || "";
    const target = rel.getAttribute("Target") || "";
    const fullPath = target.startsWith("/")
      ? target.slice(1)
      : `ppt/slides/${target}`.replace(/\/[^/]+\/\.\.\//g, "/");
    map.set(id, fullPath);
  }
  return map;
};

// Парсит цвет фона слайда (только solidFill → srgbClr, остальное → белый)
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

export const parsePptx = async (
  file: File,
  onProgress: (msg: string) => void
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
    const relsMap = await parseRels(zip, slideIndex);
    const elements: SlideData["elements"] = [];

    // Фигуры и текст — ищем все <p:sp>
    const spNodes = findAll(doc as unknown as Element, "sp");
    for (const sp of spNodes) {
      const els = parseShape(sp, themeColors);
      for (const el of els) elements.push(el);
    }

    // Коннекторы — <p:cxnSp>
    const cxnNodes = findAll(doc as unknown as Element, "cxnSp");
    for (const cxn of cxnNodes) {
      const el = parseCxnSp(cxn, themeColors);
      if (el) elements.push(el);
    }

    // Изображения — <p:pic>
    const picNodes = findAll(doc as unknown as Element, "pic");
    const imagePromises = picNodes.map((pic) => parsePic(pic, zip, relsMap));
    const images = await Promise.all(imagePromises);
    images.forEach((img) => img && elements.push(img));

    const background = parseSlideBackground(doc);
    slides.push({ index: slideIndex, width: slideWidth, height: slideHeight, background, elements });
  }

  return slides;
};
