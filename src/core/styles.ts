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

const HEADING_SPACING_TWIPS = 680;

interface StyleInfo {
  id: string;
  name: string;
  basedOn: string | null;
  element: Element;
}

export function applyStyles(
  stylesXml: string,
  preset: Preset,
): string {
  const doc = parseXml(stylesXml);

  applyDocDefaults(doc, preset);

  let styles = findAllW(doc, 'style');
  let styleMap = readStyleMap(styles);

  let normal = findStyle(doc, 'Normal');

  if (!normal) {
    normal = findDefaultParagraphStyle(doc);
  }

  if (!normal) {
    normal = createNormalStyle(doc);
    styles = findAllW(doc, 'style');
    styleMap = readStyleMap(styles);
  }

  for (const style of styles) {
    const type = getWAttr(style, 'type');

    if (type !== 'paragraph' && type !== 'character') {
      continue;
    }

    const styleId = getWAttr(style, 'styleId') ?? '';
    const heading = isHeadingStyle(styleId, styleMap);

    const listStyle =
      type === 'paragraph' &&
      isListStyle(styleId, styleMap);

    const hyperlinkStyle =
      type === 'character' &&
      isHyperlinkStyle(styleId, styleMap);

    applyRunProps(
      ensureW(style, 'rPr'),
      preset,
      hyperlinkStyle,
      heading,
    );

    if (type === 'paragraph') {
      applyParagraphProps(
        ensureW(style, 'pPr'),
        preset,
        style === normal,
        listStyle,
        heading,
      );
    }
  }

  applyRunProps(
    ensureW(normal, 'rPr'),
    preset,
    false,
    false,
  );

  applyParagraphProps(
    ensureW(normal, 'pPr'),
    preset,
    true,
    false,
    false,
  );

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

/* =========================================================
   STYLE MAP
   ========================================================= */

function readStyleMap(
  styles: Element[],
): Map<string, StyleInfo> {
  const result = new Map<string, StyleInfo>();

  for (const style of styles) {
    const id = getWAttr(style, 'styleId');

    if (!id) continue;

    const nameElement = findW(style, 'name');
    const basedOnElement = findW(style, 'basedOn');

    result.set(id, {
      id,
      name: nameElement
        ? getWAttr(nameElement, 'val') ?? id
        : id,
      basedOn: basedOnElement
        ? getWAttr(basedOnElement, 'val')
        : null,
      element: style,
    });
  }

  return result;
}

/* =========================================================
   DOCUMENT DEFAULTS
   ========================================================= */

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

  applyRunProps(
    ensureW(rPrDefault, 'rPr'),
    preset,
    false,
    false,
  );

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

/* =========================================================
   RUN PROPERTIES
   ========================================================= */

function applyRunProps(
  rPr: Element,
  preset: Preset,
  preserveHyperlinkFormatting: boolean,
  isHeading: boolean,
): void {
  const fonts = ensureW(rPr, 'rFonts');

  for (const key of [
    'ascii',
    'hAnsi',
    'cs',
    'eastAsia',
  ]) {
    setWAttr(fonts, key, preset.font);
  }

  removeWAttrs(fonts, [
    'asciiTheme',
    'hAnsiTheme',
    'csTheme',
    'eastAsiaTheme',
  ]);

  // Не перекрашиваем гиперссылки:
  // у них должен сохраниться исходный цвет.
  if (!preserveHyperlinkFormatting) {
    const color = ensureW(rPr, 'color');

    setWAttr(color, 'val', '000000');

    removeWAttrs(color, [
      'themeColor',
      'themeTint',
      'themeShade',
    ]);
  }

  const size = String(
    ptToHalfPoints(preset.fontSizePt),
  );

  setWAttr(ensureW(rPr, 'sz'), 'val', size);
  setWAttr(ensureW(rPr, 'szCs'), 'val', size);

  // Жирный задаётся только для стилей заголовков.
  if (isHeading) {
    setWAttr(ensureW(rPr, 'b'), 'val', '1');
    setWAttr(ensureW(rPr, 'bCs'), 'val', '1');
  } else {
    removeDirectChildren(rPr, ['b', 'bCs']);
  }

  // Курсив исходного оформления не переносим.
  removeDirectChildren(rPr, ['i', 'iCs']);

  // Убираем искусственное преобразование регистра.
  setWAttr(ensureW(rPr, 'caps'), 'val', '0');
  setWAttr(ensureW(rPr, 'smallCaps'), 'val', '0');

  // Убираем подсветку и декоративные эффекты.
  removeDirectChildren(rPr, [
    'highlight',
    'outline',
    'shadow',
    'emboss',
    'imprint',
  ]);

  // Обычное подчёркивание удаляем.
  // В стиле гиперссылки сохраняем.
  if (!preserveHyperlinkFormatting) {
    removeDirectChildren(rPr, ['u']);
  }
}

/* =========================================================
   PARAGRAPH PROPERTIES
   ========================================================= */

function applyParagraphProps(
  pPr: Element,
  preset: Preset,
  isNormal: boolean,
  isListStyle: boolean,
  isHeading: boolean,
): void {
  // Не удаляем pageBreakBefore и существующие настройки
  // keepNext/keepLines: они могут быть намеренными.
  // Новые keepNext принудительно не добавляем.

  if (isHeading) {
    setWAttr(ensureW(pPr, 'keepLines'), 'val', '1');
  }

  const spacing = ensureW(pPr, 'spacing');

  if (isHeading) {
    setWAttr(
      spacing,
      'before',
      String(HEADING_SPACING_TWIPS),
    );

    setWAttr(
      spacing,
      'after',
      String(HEADING_SPACING_TWIPS),
    );
  } else {
    setWAttr(spacing, 'before', '0');
    setWAttr(spacing, 'after', '0');
  }

  setWAttr(
    spacing,
    'line',
    String(Math.round(preset.lineSpacing * 240)),
  );

  setWAttr(spacing, 'lineRule', 'auto');

  // Не изменяем отступы стилей списков и прочих стилей.
  // Для Normal задаём только отступ первой строки,
  // не сбрасывая уже существующие левые и правые отступы.
  if (isNormal && !isListStyle && !isHeading) {
    const ind = ensureW(pPr, 'ind');

    const hasFirstLine =
      getWAttr(ind, 'firstLine') !== null ||
      getWAttr(ind, 'hanging') !== null ||
      getWAttr(ind, 'firstLineChars') !== null ||
      getWAttr(ind, 'hangingChars') !== null;

    if (!hasFirstLine) {
      setWAttr(
        ind,
        'firstLine',
        String(cmToTwips(preset.firstLineIndentCm)),
      );
    }
  }

  if (!isHeading) {
    setWAttr(
      ensureW(pPr, 'jc'),
      'val',
      preset.justify ? 'both' : 'left',
    );
  }
}

/* =========================================================
   HEADING STYLES
   ========================================================= */

function isHeadingStyle(
  styleId: string,
  styles: Map<string, StyleInfo>,
): boolean {
  const visited = new Set<string>();
  let current: string | null = styleId;

  while (current && !visited.has(current)) {
    visited.add(current);

    const info = styles.get(current);
    if (!info) break;

    const identity = `${info.id} ${info.name}`;

    if (
      /heading|заголовок|title|subtitle/i.test(identity)
    ) {
      return true;
    }

    const outline = findW(
      info.element,
      'outlineLvl',
    );

    if (outline) {
      const level = Number(
        getWAttr(outline, 'val'),
      );

      if (
        Number.isInteger(level) &&
        level >= 0 &&
        level <= 8
      ) {
        return true;
      }
    }

    current = info.basedOn;
  }

  return false;
}

/* =========================================================
   HYPERLINK STYLES
   ========================================================= */

function isHyperlinkStyle(
  styleId: string,
  styles: Map<string, StyleInfo>,
): boolean {
  const visited = new Set<string>();
  let current: string | null = styleId;

  while (current && !visited.has(current)) {
    visited.add(current);

    const info = styles.get(current);
    if (!info) break;

    const identity = `${info.id} ${info.name}`;

    if (/hyperlink|гиперссылк/i.test(identity)) {
      return true;
    }

    current = info.basedOn;
  }

  return false;
}

/* =========================================================
   LIST STYLES
   ========================================================= */

function isListStyle(
  styleId: string,
  styles: Map<string, StyleInfo>,
): boolean {
  const visited = new Set<string>();
  let current: string | null = styleId;

  while (current && !visited.has(current)) {
    visited.add(current);

    const info = styles.get(current);
    if (!info) break;

    if (hasNumPr(info.element)) {
      return true;
    }

    current = info.basedOn;
  }

  return false;
}

function hasNumPr(style: Element): boolean {
  const numPr = findW(style, 'numPr');

  if (!numPr) return false;

  const numId = findW(numPr, 'numId');

  return (
    !!numId &&
    getWAttr(numId, 'val') !== '0'
  );
}

/* =========================================================
   XML HELPERS
   ========================================================= */

function removeWAttrs(
  element: Element,
  names: string[],
): void {
  for (const name of names) {
    element.removeAttributeNS(W_NS, name);
    element.removeAttribute(`w:${name}`);
  }
}

function removeDirectChildren(
  parent: Element,
  names: string[],
): void {
  const nameSet = new Set(names);

  for (const child of Array.from(parent.children)) {
    if (
      child.namespaceURI === W_NS &&
      nameSet.has(child.localName)
    ) {
      child.remove();
    }
  }
}

/* =========================================================
   STYLE LOOKUP
   ========================================================= */

function findStyle(
  doc: Document,
  styleId: string,
): Element | null {
  return (
    findAllW(doc, 'style').find(
      style =>
        getWAttr(style, 'styleId') === styleId,
    ) ?? null
  );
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
      style =>
        getWAttr(style, 'type') === 'paragraph',
    ) ??
    null
  );
}

/* =========================================================
   CREATE NORMAL STYLE
   ========================================================= */

function createNormalStyle(
  doc: Document,
): Element {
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