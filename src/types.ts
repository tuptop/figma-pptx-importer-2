// Shared types between UI and plugin code

export interface SlideElement {
  type: "text" | "image" | "shape" | "rect";
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface TextElement extends SlideElement {
  type: "text";
  content: string;
  fontSize: number;
  fontColor: string;
  bold: boolean;
  italic: boolean;
  align: "LEFT" | "CENTER" | "RIGHT";
  paragraphs: TextParagraph[];
  // Общие необязательные свойства (fallback для runs)
  fontFamily?: string;
  underline?: boolean;
  strikethrough?: boolean;
  letterSpacing?: number;
  lineHeight?: number;
  lineHeightUnit?: "PIXELS" | "PERCENT";
  textCase?: TextCase;
}

export type TextCase =
    | "ORIGINAL"
    | "UPPER"
    | "LOWER"
    | "TITLE"
    | "SMALL_CAPS"
    | "SMALL_CAPS_FORCED";

export interface TextParagraph {
  runs: TextRun[];
  align: "LEFT" | "CENTER" | "RIGHT";
  lineHeight?: number;
  lineHeightUnit?: "PIXELS" | "PERCENT";
  letterSpacing?: number;
  textCase?: TextCase;
  leftIndent?: number;   // marL
  indent?: number;       // indent (первая строка)
  spacingBefore?: number; // spcBef
  spacingAfter?: number;  // spcAft
}

export interface TextRun {
  text: string;
  fontSize: number;
  fontColor: string;
  bold: boolean;
  italic: boolean;
  // Поддерживаемые дополнительные стили
  fontFamily?: string;
  fontStyle?: string;
  underline?: boolean;
  strikethrough?: boolean;
  letterSpacing?: number;
  lineHeight?: number;
  lineHeightUnit?: "PIXELS" | "PERCENT";
  textCase?: TextCase;
}

export interface ImageElement extends SlideElement {
  type: "image";
  data: Uint8Array;
  mimeType: string;
}

export interface RectElement extends SlideElement {
  type: "rect";
  fillColor: string;
  strokeColor: string;
  strokeWidth: number;
  shapeType: string;
  cornerRadius?: number;
  rotation?: number;
}

export interface SlideData {
  index: number;
  width: number;
  height: number;
  background: string;
  elements: (TextElement | ImageElement | RectElement)[];
}

export type PluginMessage =
    | { type: "import-pptx"; slides: SlideData[] }
    | { type: "cancel" }
    | { type: "progress"; message: string };