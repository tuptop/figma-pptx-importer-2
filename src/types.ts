// Shared types between UI and plugin code

export interface SlideElement {
  type: "text" | "image" | "shape" | "rect";
  x: number;       // в пикселях (EMU → px)
  y: number;
  width: number;
  height: number;
}

export interface TextElement extends SlideElement {
  type: "text";
  content: string;
  fontSize: number;
  fontColor: string;   // hex без #, например "FF0000"
  bold: boolean;
  italic: boolean;
  align: "LEFT" | "CENTER" | "RIGHT";
  paragraphs: TextParagraph[];
}

export interface TextParagraph {
  runs: TextRun[];
  align: "LEFT" | "CENTER" | "RIGHT";
}

export interface TextRun {
  text: string;
  fontSize: number;
  fontColor: string;
  bold: boolean;
  italic: boolean;
}

export interface ImageElement extends SlideElement {
  type: "image";
  data: Uint8Array;   // бинарные данные изображения
  mimeType: string;
}

export interface RectElement extends SlideElement {
  type: "rect";
  fillColor: string;    // hex без #, "" = нет заливки
  strokeColor: string;  // hex без #, "" = нет обводки
  strokeWidth: number;
  shapeType: string;    // "rect", "ellipse", "roundRect", "triangle", "line", ...
  cornerRadius?: number; // px, для roundRect
  rotation?: number;    // градусы, по часовой стрелке
}

export interface SlideData {
  index: number;
  width: number;   // ширина слайда в px
  height: number;
  background: string; // hex цвет фона, например "1F1F1F"
  elements: (TextElement | ImageElement | RectElement)[];
}

// Сообщения между UI и plugin sandbox
export type PluginMessage =
  | { type: "import-pptx"; slides: SlideData[] }
  | { type: "cancel" }
  | { type: "progress"; message: string };
