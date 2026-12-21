import { parseXml, serializeXml, ensureW, setWAttr, findAllW } from './xml';
import { cmToTwips, ptToHalfPoints } from '../utils/twips';
import type { Preset, TransformOptions } from '../presets/types';

/**
 * Applies the selected page and typography preset without flattening the DOCX.
 * Semantic structure (styles, lists, tables, fields, drawings, hyperlinks and
 * explicit page/line breaks) is retained.
 */
export function applySection(
  documentXml: string,
  preset: Preset,
  _options: TransformOptions,
): string {
  const doc = parseXml(documentXml);
  const body = doc.querySelector('*|body') ?? doc.documentElement;

  // A document can contain several sections. Apply the page geometry to each.
  let sections = findAllW(doc, 'sectPr');
  if (sections.length === 0) {
    const sectPr = doc.createElementNS(
      'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
      'w:sectPr',
    );
    body.appendChild(sectPr);
    sections = [sectPr];
  }

  for (const sectPr of sections) {
    const pgSz = ensureW(sectPr, 'pgSz');
    setWAttr(pgSz, 'w', '11906'); // A4 width in twips
    setWAttr(pgSz, 'h', '16838'); // A4 height in twips
    setWAttr(pgSz, 'orient', 'portrait');

    const pgMar = ensureW(sectPr, 'pgMar');
    setWAttr(pgMar, 'top', String(cmToTwips(preset.marginsCm.top)));
    setWAttr(pgMar, 'right', String(cmToTwips(preset.marginsCm.right)));
    setWAttr(pgMar, 'bottom', String(cmToTwips(preset.marginsCm.bottom)));
    setWAttr(pgMar, 'left', String(cmToTwips(preset.marginsCm.left)));
    setWAttr(pgMar, 'header', '567');
    setWAttr(pgMar, 'footer', '567');
    setWAttr(pgMar, 'gutter', '0');

    // Remove inherited vertical centering (common in slide-like documents).
    // It shifts the whole text area and makes the footer appear mid-page.
    setWAttr(ensureW(sectPr, 'vAlign'), 'val', 'top');
  }

  // Normalize every paragraph and run, including those inside tables.
  for (const paragraph of findAllW(doc, 'p')) {
    // Remove decorative paragraph rules (often imported from AI-generated
    // Markdown horizontal separators). This does not touch page breaks,
    // section breaks, or table borders.
    removeParagraphBorders(paragraph);
    styleParagraph(paragraph, preset);
  }
  for (const run of findAllW(doc, 'r')) {
    styleRun(run, preset);
  }

  return serializeXml(doc);
}

function styleRun(run: Element, preset: Preset): void {
  // Keep semantic emphasis (bold/italic/underline), language and other metadata.
  const rPr = ensureW(run, 'rPr');
  const rFonts = ensureW(rPr, 'rFonts');
  for (const key of ['ascii', 'hAnsi', 'cs', 'eastAsia']) {
    setWAttr(rFonts, key, preset.font);
  }

  const color = ensureW(rPr, 'color');
  setWAttr(color, 'val', '000000');
  // Remove visual artifacts from pasted text while retaining bold/italic/underline.
  for (const name of ['highlight', 'shd', 'outline', 'shadow', 'emboss', 'imprint']) {
    const element = rPr.querySelector(`*|${name}`);
    if (element) element.remove();
  }
  const size = String(ptToHalfPoints(preset.fontSizePt));
  setWAttr(ensureW(rPr, 'sz'), 'val', size);
  setWAttr(ensureW(rPr, 'szCs'), 'val', size);
}

function styleParagraph(paragraph: Element, preset: Preset): void {
  const pPr = ensureW(paragraph, 'pPr');

  // Replace only layout properties. Keep paragraph style, numbering, tabs,
  // keep-with-next, widow control and page-break semantics intact.
  const spacing = ensureW(pPr, 'spacing');
  setWAttr(spacing, 'before', '0');
  setWAttr(spacing, 'after', '0');
  setWAttr(spacing, 'line', String(Math.round(preset.lineSpacing * 240)));
  setWAttr(spacing, 'lineRule', 'auto');

  const ind = ensureW(pPr, 'ind');
  setWAttr(ind, 'left', '0');
  setWAttr(ind, 'right', '0');
  setWAttr(ind, 'firstLine', String(cmToTwips(preset.firstLineIndentCm)));
  // A hanging indent and first-line indent must not coexist.
  for (const name of ['hanging', 'firstLineChars', 'hangingChars', 'leftChars', 'rightChars']) {
    ind.removeAttributeNS('http://schemas.openxmlformats.org/wordprocessingml/2006/main', name);
    ind.removeAttribute(`w:${name}`);
  }

  if (preset.justify) {
    setWAttr(ensureW(pPr, 'jc'), 'val', 'both');
  }
}

/** Remove paragraph-level top/bottom/left/right rules without touching table borders. */
function removeParagraphBorders(paragraph: Element): void {
  const pPr = paragraph.querySelector('*|pPr');
  if (!pPr) return;

  for (const border of Array.from(pPr.querySelectorAll('*|pBdr'))) {
    if (border.namespaceURI === 'http://schemas.openxmlformats.org/wordprocessingml/2006/main') {
      border.remove();
    }
  }
}
