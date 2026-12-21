import {
  parseXml,
  serializeXml,
  ensureW,
  setWAttr,
  getWAttr,
  findAllW,
} from './xml';

import { cmToTwips, ptToHalfPoints } from '../utils/twips';
import type { Preset, TransformOptions } from '../presets/types';

const W_NS =
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const XML_NS = 'http://www.w3.org/XML/1998/namespace';

const A4_WIDTH = 11906;
const A4_HEIGHT = 16838;

export function applySection(
  documentXml: string,
  preset: Preset,
  options: TransformOptions,
  stylesXml?: string | null,
): string {
  const doc = parseXml(documentXml);

  const body =
    doc.getElementsByTagNameNS(W_NS, 'body')[0] ??
    doc.documentElement;

  let sections = findAllW(doc, 'sectPr');

  if (sections.length === 0) {
    const sectPr = doc.createElementNS(W_NS, 'w:sectPr');
    body.appendChild(sectPr);
    sections = [sectPr];
  }

  // Настраиваем страницы, сохраняя альбомную ориентацию.
  for (const sectPr of sections) {
    const pgSz = ensureW(sectPr, 'pgSz');

    const oldWidth = Number(getWAttr(pgSz, 'w') ?? 0);
    const oldHeight = Number(getWAttr(pgSz, 'h') ?? 0);
    const oldOrientation = getWAttr(pgSz, 'orient');

    const landscape =
      oldOrientation === 'landscape' ||
      (oldWidth > 0 && oldHeight > 0 && oldWidth > oldHeight);

    if (landscape) {
      setWAttr(pgSz, 'w', String(A4_HEIGHT));
      setWAttr(pgSz, 'h', String(A4_WIDTH));
      setWAttr(pgSz, 'orient', 'landscape');
    } else {
      setWAttr(pgSz, 'w', String(A4_WIDTH));
      setWAttr(pgSz, 'h', String(A4_HEIGHT));
      setWAttr(pgSz, 'orient', 'portrait');
    }

    const pgMar = ensureW(sectPr, 'pgMar');

    setWAttr(pgMar, 'top', String(cmToTwips(preset.marginsCm.top)));
    setWAttr(pgMar, 'right', String(cmToTwips(preset.marginsCm.right)));
    setWAttr(pgMar, 'bottom', String(cmToTwips(preset.marginsCm.bottom)));
    setWAttr(pgMar, 'left', String(cmToTwips(preset.marginsCm.left)));

    setWAttr(pgMar, 'header', '567');
    setWAttr(pgMar, 'footer', '567');
    setWAttr(pgMar, 'gutter', '0');
  }

  const styles = stylesXml
    ? collectStyles(stylesXml)
    : new Map<string, Element>();

  for (const paragraph of findAllW(doc, 'p')) {
    removeParagraphBorders(paragraph);

    const list = isListParagraph(paragraph, styles);
    const heading = isHeadingParagraph(paragraph, styles);
    const inTable = hasAncestor(paragraph, 'tbl');

    styleParagraph(
      paragraph,
      preset,
      list,
      heading,
      inTable,
    );

    if (options.cleanManualSpacing) {
      cleanParagraphSpacing(paragraph);
    }
  }

  for (const run of findAllW(doc, 'r')) {
    styleRun(run, preset);
  }

  return serializeXml(doc);
}

function styleRun(
  run: Element,
  preset: Preset,
): void {
  const rPr = ensureW(run, 'rPr');
  const fonts = ensureW(rPr, 'rFonts');

  for (const key of ['ascii', 'hAnsi', 'cs', 'eastAsia']) {
    setWAttr(fonts, key, preset.font);
  }

  removeWAttrs(fonts, [
    'asciiTheme',
    'hAnsiTheme',
    'csTheme',
    'eastAsiaTheme',
  ]);

  const color = ensureW(rPr, 'color');

  setWAttr(color, 'val', '000000');

  removeWAttrs(color, [
    'themeColor',
    'themeTint',
    'themeShade',
  ]);

  const size = String(ptToHalfPoints(preset.fontSizePt));

  setWAttr(ensureW(rPr, 'sz'), 'val', size);
  setWAttr(ensureW(rPr, 'szCs'), 'val', size);

  // Убираем подчёркивание и декоративные эффекты.
  // Жирность и курсив сохраняем: они могут быть смысловыми.
  for (const name of [
    'u',
    'highlight',
    'outline',
    'shadow',
    'emboss',
    'imprint',
  ]) {
    for (const element of findAllW(rPr, name)) {
      element.remove();
    }
  }
}

function styleParagraph(
  paragraph: Element,
  preset: Preset,
  isList: boolean,
  isHeading: boolean,
  inTable: boolean,
): void {
  const pPr = ensureW(paragraph, 'pPr');
  const spacing = ensureW(pPr, 'spacing');

  setWAttr(spacing, 'before', '0');
  setWAttr(spacing, 'after', '0');

  setWAttr(
    spacing,
    'line',
    String(Math.round(preset.lineSpacing * 240)),
  );

  setWAttr(spacing, 'lineRule', 'auto');

  if (!isList) {
    const ind = ensureW(pPr, 'ind');

    setWAttr(ind, 'left', '0');
    setWAttr(ind, 'right', '0');

    if (isHeading || inTable) {
      setWAttr(ind, 'firstLine', '0');
    } else {
      setWAttr(
        ind,
        'firstLine',
        String(cmToTwips(preset.firstLineIndentCm)),
      );
    }

    removeWAttrs(ind, [
      'hanging',
      'firstLineChars',
      'hangingChars',
      'leftChars',
      'rightChars',
    ]);
  }

  // Не сбрасываем выравнивание заголовков и содержимого таблиц:
  // там центрирование или выравнивание вправо может быть намеренным.
  if (!isHeading && !inTable) {
    setWAttr(
      ensureW(pPr, 'jc'),
      'val',
      preset.justify ? 'both' : 'left',
    );
  }
}

function cleanParagraphSpacing(paragraph: Element): void {
  const pPr = findAllW(paragraph, 'pPr')[0];

  // Удаляем пользовательские позиции табуляции.
  if (pPr) {
    for (const tabs of findAllW(pPr, 'tabs')) {
      tabs.remove();
    }
  }

  // Заменяем отдельные символы табуляции пробелами.
  for (const tab of findAllW(paragraph, 'tab')) {
    const text = paragraph.ownerDocument.createElementNS(
      W_NS,
      'w:t',
    );

    text.textContent = ' ';
    preserveSpace(text);

    tab.parentNode?.replaceChild(text, tab);
  }

  const textNodes = findAllW(paragraph, 't');

  let paragraphStarted = false;

  for (const text of textNodes) {
    let value = text.textContent ?? '';

    value = value.replace(/\t/g, ' ');
    value = value.replace(/ {2,}/g, ' ');

    // Убираем ручные пробелы перед началом текста абзаца.
    if (!paragraphStarted) {
      value = value.replace(/^ +/, '');

      if (value.length > 0) {
        paragraphStarted = true;
      }
    }

    text.textContent = value;

    if (/^\s|\s$/.test(value)) {
      preserveSpace(text);
    } else {
      text.removeAttributeNS(XML_NS, 'space');
      text.removeAttribute('xml:space');
    }
  }
}

function preserveSpace(element: Element): void {
  element.setAttributeNS(XML_NS, 'xml:space', 'preserve');
}

function collectStyles(stylesXml: string): Map<string, Element> {
  const doc = parseXml(stylesXml);
  const result = new Map<string, Element>();

  for (const style of findAllW(doc, 'style')) {
    const id = getWAttr(style, 'styleId');

    if (id) {
      result.set(id, style);
    }
  }

  return result;
}

function isListParagraph(
  paragraph: Element,
  styles: Map<string, Element>,
): boolean {
  const directNumPr = findAllW(paragraph, 'numPr')[0];

  if (directNumPr && hasActiveNumPr(directNumPr)) {
    return true;
  }

  let styleId = getParagraphStyleId(paragraph);
  const visited = new Set<string>();

  while (styleId && !visited.has(styleId)) {
    visited.add(styleId);

    const style = styles.get(styleId);

    if (!style) break;

    const numPr = findAllW(style, 'numPr')[0];

    if (numPr && hasActiveNumPr(numPr)) {
      return true;
    }

    styleId = getBasedOn(style);
  }

  return false;
}

function hasActiveNumPr(numPr: Element): boolean {
  const numIdElement = findAllW(numPr, 'numId')[0];

  if (!numIdElement) return false;

  const numId = getWAttr(numIdElement, 'val');

  return !!numId && numId !== '0';
}

function isHeadingParagraph(
  paragraph: Element,
  styles: Map<string, Element>,
): boolean {
  let styleId = getParagraphStyleId(paragraph);
  const visited = new Set<string>();

  while (styleId && !visited.has(styleId)) {
    visited.add(styleId);

    if (/^(heading|заголовок|title|subtitle)/i.test(styleId)) {
      return true;
    }

    const style = styles.get(styleId);

    if (!style) break;

    styleId = getBasedOn(style);
  }

  return false;
}

function getParagraphStyleId(
  paragraph: Element,
): string | undefined {
  const pStyle = findAllW(paragraph, 'pStyle')[0];

  return pStyle
    ? getWAttr(pStyle, 'val') ?? undefined
    : undefined;
}

function getBasedOn(style: Element): string | undefined {
  const basedOn = findAllW(style, 'basedOn')[0];

  return basedOn
    ? getWAttr(basedOn, 'val') ?? undefined
    : undefined;
}

function hasAncestor(
  element: Element,
  localName: string,
): boolean {
  let parent = element.parentElement;

  while (parent) {
    if (
      parent.localName === localName &&
      parent.namespaceURI === W_NS
    ) {
      return true;
    }

    parent = parent.parentElement;
  }

  return false;
}

function removeWAttrs(
  element: Element,
  names: string[],
): void {
  for (const name of names) {
    element.removeAttributeNS(W_NS, name);
    element.removeAttribute(`w:${name}`);
  }
}

function removeParagraphBorders(paragraph: Element): void {
  const pPr = findAllW(paragraph, 'pPr')[0];

  if (!pPr) return;

  for (const border of findAllW(pPr, 'pBdr')) {
    border.remove();
  }
}