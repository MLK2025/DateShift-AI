import type { PositionedText } from "./pdf-word-positioned";

export type WordFont = { font: string; bold: boolean; italic: boolean };

export const wordFontStyles = ["embedRegular", "embedBold", "embedItalic", "embedBoldItalic"] as const;

export function wordFontStyle({ bold, italic }: WordFont) {
  return wordFontStyles[Number(bold) + 2 * Number(italic)];
}

export function wordFontKey(font: WordFont) {
  return JSON.stringify([font.font, wordFontStyle(font)]);
}

export function fontFamilyCss(family: string) {
  return `"${family.replace(/[\\"]/g, "\\$&")}"`;
}

export function positionedTextBoxStyle(run: PositionedText, families: ReadonlyMap<string, string>) {
  return {
    left: `${run.x}pt`, top: `${run.y}pt`, width: `${run.width}pt`, height: `${run.height}pt`,
    fontSize: `${run.size}pt`, lineHeight: `${run.height}pt`, fontFamily: fontFamilyCss(families.get(wordFontKey(run)) ?? run.font),
    fontWeight: run.bold ? "700" : "400", fontStyle: run.italic ? "italic" : "normal", color: `#${run.color}`,
    direction: run.rtl ? "rtl" as const : "ltr" as const, textAlign: run.rtl ? "right" as const : "left" as const,
    transform: `rotate(${run.rotation}deg)`,
  };
}

export function positionedTextRunStyle(run: PositionedText) {
  return { transform: `scaleX(${run.stretch / 100})`, transformOrigin: run.rtl ? "right" : "left" };
}

// OOXML obfuscates the first 32 bytes with the font key in reverse byte order.
export function obfuscateWordFont(bytes: Uint8Array, key: string) {
  const hex = key.replace(/[{}-]/g, "");
  if (!/^[a-f0-9]{32}$/i.test(hex) || bytes.length < 32) return null;
  const result = bytes.slice();
  for (let i = 0; i < 32; i++) {
    const position = 30 - (i % 16) * 2;
    result[i] ^= Number.parseInt(hex.slice(position, position + 2), 16);
  }
  return result;
}
