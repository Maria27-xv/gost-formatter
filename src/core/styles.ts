import {
  parseXml,
  serializeXml,
  ensureW,
  setWAttr,
  getWAttr,
  findW,
  findAllW,
  createW,
} from './xml';

import { cmToTwips, ptToHalfPoints } from '../utils/twips';
import type { Preset } from '../presets/types';

const W_NS =
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

export function applyStyles(
  stylesXml: string,
  preset: Preset,
): string {
  const doc = parseXml(stylesXml);

  removeParagraphBordersFromStyles(doc);
  applyDocDefaults(doc, preset);

  let normal = findStyle(doc, 'Normal');

  if (!normal) {
    normal = findDefaultParagraphStyle(doc);
  }

  if (!normal) {
    normal = createNormalStyle(doc);
  }

  const styles = findAllW(doc, 'style');

  for (const style of styles) {
    const type = getWAttr(style, 'type');
    const styleId = getWAttr(style, 'styleId') ?? '';

    const heading = isHeadingStyle(styleId);
    const listStyle = hasNumPr(style);

    const rPr = ensureW(style, 'rPr');

    applyRunProps(rPr, preset);

    // Убираем подчёркивания из всех стилей.
    // Жирность и курсив сохраняем у заголовков.
    clearUnderline(rPr);

    // У обычных стилей удаляем случайное выделение.
    // Для заголовков оставляем предусмотренное стилем начертание.
    if (!heading) {
      clearEmphasis(rPr);
    }

    if (type === 'paragraph') {
      const pPr = ensureW(style, 'pPr');

      applyParagraphProps(
        pPr,
        preset,
        style === normal,
        listStyle,
        heading,
      );
    }
  }

  // Дополнительно нормализуем основной стиль.
  const normalRun = ensureW(normal, 'rPr');

  applyRunProps(normalRun, preset);
  clearEmphasis(normalRun);
  clearUnderline(normalRun);

  applyParagraphProps(
    ensureW(normal, 'pPr'),
    preset,
    true,
    false,
    false,
  );

  // Удаляем ссылки на тему документа.
  for (const rFonts of findAllW(doc, 'rFonts')) {
    removeWAttrs(rFonts, [
      'asciiTheme',
      'hAnsiTheme',
      'csTheme',
      'eastAsiaTheme',
    ]);
  }

  return serializeXml(doc);
}

function applyDocDefaults(
  doc: Document,
  preset: Preset,
): void {
  const root = doc.documentElement;

  let defaults = findW(root, 'docDefaults');

  if (!defaults) {
    defaults = createW(doc, 'docDefaults');
    root.insertBefore(defaults, root.firstChild);
  }

  let rPrDefault = findW(defaults, 'rPrDefault');

  if (!rPrDefault) {
    rPrDefault = createW(doc, 'rPrDefault');
    defaults.appendChild(rPrDefault);
  }

  const defaultRun = ensureW(rPrDefault, 'rPr');

  applyRunProps(defaultRun, preset);
  clearEmphasis(defaultRun);
  clearUnderline(defaultRun);

  let pPrDefault = findW(defaults, 'pPrDefault');

  if (!pPrDefault) {
    pPrDefault = createW(doc, 'pPrDefault');
    defaults.appendChild(pPrDefault);
  }

  applyParagraphProps(
    ensureW(pPrDefault, 'pPr'),
    preset,
    true,
    false,
    false,
  );
}

function applyRunProps(
  rPr: Element,
  preset: Preset,
): void {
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

  const size = String(
    ptToHalfPoints(preset.fontSizePt),
  );

  setWAttr(ensureW(rPr, 'sz'), 'val', size);
  setWAttr(ensureW(rPr, 'szCs'), 'val', size);

  for (const name of [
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

function clearEmphasis(rPr: Element): void {
  for (const name of [
    'b',
    'bCs',
    'i',
    'iCs',
  ]) {
    for (const element of findAllW(rPr, name)) {
      element.remove();
    }
  }
}

function clearUnderline(rPr: Element): void {
  for (const element of findAllW(rPr, 'u')) {
    element.remove();
  }
}

function isHeadingStyle(styleId: string): boolean {
  return /^(heading|заголовок|title|subtitle)/i.test(styleId);
}

function hasNumPr(style: Element): boolean {
  const numPr = findAllW(style, 'numPr')[0];

  if (!numPr) {
    return false;
  }

  const numId = findAllW(numPr, 'numId')[0];

  return !!numId && getWAttr(numId, 'val') !== '0';
}

function applyParagraphProps(
  pPr: Element,
  preset: Preset,
  isNormal: boolean,
  isListStyle: boolean,
  isHeading: boolean,
): void {
  const spacing = ensureW(pPr, 'spacing');

  setWAttr(spacing, 'before', '0');
  setWAttr(spacing, 'after', '0');

  setWAttr(
    spacing,
    'line',
    String(Math.round(preset.lineSpacing * 240)),
  );

  setWAttr(spacing, 'lineRule', 'auto');

  if (!isListStyle) {
    const ind = ensureW(pPr, 'ind');

    setWAttr(ind, 'left', '0');
    setWAttr(ind, 'right', '0');

    const firstLine =
      isNormal && !isHeading
        ? String(cmToTwips(preset.firstLineIndentCm))
        : '0';

    setWAttr(ind, 'firstLine', firstLine);

    removeWAttrs(ind, [
      'hanging',
      'firstLineChars',
      'hangingChars',
      'leftChars',
      'rightChars',
    ]);
  }

  // Сохраняем существующее выравнивание заголовков.
  if (!isHeading) {
    setWAttr(
      ensureW(pPr, 'jc'),
      'val',
      preset.justify ? 'both' : 'left',
    );
  }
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

function findStyle(
  doc: Document,
  styleId: string,
): Element | null {
  return findAllW(doc, 'style').find(
    style => getWAttr(style, 'styleId') === styleId,
  ) ?? null;
}

function findDefaultParagraphStyle(
  doc: Document,
): Element | null {
  const styles = findAllW(doc, 'style');

  return (
    styles.find(style =>
      getWAttr(style, 'type') === 'paragraph' &&
      ['1', 'true'].includes(
        getWAttr(style, 'default') ?? '',
      ),
    ) ??
    styles.find(
      style => getWAttr(style, 'type') === 'paragraph',
    ) ??
    null
  );
}

function createNormalStyle(doc: Document): Element {
  const style = createW(doc, 'style');

  setWAttr(style, 'type', 'paragraph');
  setWAttr(style, 'default', '1');
  setWAttr(style, 'styleId', 'Normal');

  const name = createW(doc, 'name');

  setWAttr(name, 'val', 'Normal');

  style.appendChild(name);
  doc.documentElement.appendChild(style);

  return style;
}

function removeParagraphBordersFromStyles(
  doc: Document,
): void {
  for (const pPr of findAllW(doc, 'pPr')) {
    for (const border of findAllW(pPr, 'pBdr')) {
      border.remove();
    }
  }
}