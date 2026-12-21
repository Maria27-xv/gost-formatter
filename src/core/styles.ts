import { parseXml, serializeXml, ensureW, setWAttr, createW, getWAttr, findW } from './xml';
import { cmToTwips, ptToHalfPoints } from '../utils/twips';
import type { Preset } from '../presets/types';

export function applyStyles(stylesXml: string, preset: Preset): string {
  const doc = parseXml(stylesXml);

  // Remove paragraph borders from styles too: otherwise a border inherited
  // from a named style can recreate horizontal separator lines.
  removeParagraphBordersFromStyles(doc);
  applyDocDefaults(doc, preset);

  let normal = findStyle(doc, 'Normal');
  if (!normal) normal = findDefaultParagraphStyle(doc);
  if (!normal) normal = createNormalStyle(doc);

  applyFont(normal, preset);
  applyParagraph(normal, preset);

  return serializeXml(doc);
}

function applyDocDefaults(doc: Document, preset: Preset): void {
  const root = doc.documentElement;
  const docDefaults = findW(root, 'docDefaults');
  if (!docDefaults) return;

  const rPrDefault = findW(docDefaults, 'rPrDefault');
  if (rPrDefault) {
    const rPr = ensureW(rPrDefault, 'rPr');
    applyRunProps(rPr, preset);
  }

  const pPrDefault = findW(docDefaults, 'pPrDefault');
  if (pPrDefault) {
    const pPr = ensureW(pPrDefault, 'pPr');
    applyParagraphProps(pPr, preset);
  }
}

function applyRunProps(rPr: Element, preset: Preset): void {
  const rFonts = ensureW(rPr, 'rFonts');
  setWAttr(rFonts, 'ascii', preset.font);
  setWAttr(rFonts, 'hAnsi', preset.font);
  setWAttr(rFonts, 'cs', preset.font);
  setWAttr(rFonts, 'eastAsia', preset.font);

  const color = ensureW(rPr, 'color');
  setWAttr(color, 'val', '000000');

  const sz = ensureW(rPr, 'sz');
  setWAttr(sz, 'val', String(ptToHalfPoints(preset.fontSizePt)));
  const szCs = ensureW(rPr, 'szCs');
  setWAttr(szCs, 'val', String(ptToHalfPoints(preset.fontSizePt)));
}

function applyParagraphProps(pPr: Element, preset: Preset): void {
  const spacing = ensureW(pPr, 'spacing');
  setWAttr(spacing, 'before', '0');
  setWAttr(spacing, 'after', '0');
  setWAttr(spacing, 'line', String(Math.round(preset.lineSpacing * 240)));
  setWAttr(spacing, 'lineRule', 'auto');

  const ind = ensureW(pPr, 'ind');
  setWAttr(ind, 'firstLine', String(cmToTwips(preset.firstLineIndentCm)));

  if (preset.justify) {
    const jc = ensureW(pPr, 'jc');
    setWAttr(jc, 'val', 'both');
  }
}

function findStyle(doc: Document, styleId: string): Element | null {
  for (const style of Array.from(doc.querySelectorAll('*|style'))) {
    if (getWAttr(style, 'styleId') === styleId) return style;
  }
  return null;
}

function findDefaultParagraphStyle(doc: Document): Element | null {
  for (const style of Array.from(doc.querySelectorAll('*|style'))) {
    if (getWAttr(style, 'type') === 'paragraph' && (getWAttr(style, 'default') === '1' || getWAttr(style, 'default') === 'true')) {
      return style;
    }
  }
  for (const style of Array.from(doc.querySelectorAll('*|style'))) {
    if (getWAttr(style, 'type') === 'paragraph') return style;
  }
  return null;
}

function createNormalStyle(doc: Document): Element {
  const root = doc.documentElement;
  const style = createW(doc, 'style');
  setWAttr(style, 'type', 'paragraph');
  setWAttr(style, 'default', '1');
  setWAttr(style, 'styleId', 'Normal');

  const name = createW(doc, 'name');
  setWAttr(name, 'val', 'Normal');
  style.appendChild(name);

  root.appendChild(style);
  return style;
}

function applyFont(style: Element, preset: Preset): void {
  const rPr = ensureW(style, 'rPr');
  applyRunProps(rPr, preset);
}

function applyParagraph(style: Element, preset: Preset): void {
  const pPr = ensureW(style, 'pPr');
  applyParagraphProps(pPr, preset);
}
/** Remove paragraph borders from style definitions and defaults only. */
function removeParagraphBordersFromStyles(doc: Document): void {
  for (const pPr of Array.from(doc.querySelectorAll('*|pPr'))) {
    if (pPr.namespaceURI !== 'http://schemas.openxmlformats.org/wordprocessingml/2006/main') continue;
    for (const border of Array.from(pPr.querySelectorAll('*|pBdr'))) {
      if (border.namespaceURI === 'http://schemas.openxmlformats.org/wordprocessingml/2006/main') {
        border.remove();
      }
    }
  }
}
