import {
  parseXml,
  serializeXml,
  ensureW,
  setWAttr,
  getWAttr,
  findAllW,
  createW,
} from './xml';

import { cmToTwips, ptToHalfPoints } from '../utils/twips';
import type { Preset, TransformOptions } from '../presets/types';

const W_NS =
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const XML_NS = 'http://www.w3.org/XML/1998/namespace';

const A4_WIDTH = 11906;
const A4_HEIGHT = 16838;
const HEADING_SPACING = 240;

const LIST_LEFT_STEP = 360;
const LIST_HANGING = 360;
const LIST_BASE_LEFT = 720;

const TABLE_BORDER_COLOR = '000000';
const TABLE_BORDER_SIZE = '4';
const TABLE_CELL_MARGIN_SIDE = '60';
const TABLE_MIN_COL_WIDTH = 700;
const TABLE_FONT_SIZE_HALF_POINTS = '24';

const TCPR_ORDER = [
  'cnfStyle',
  'tcW',
  'gridSpan',
  'hMerge',
  'vMerge',
  'tcBorders',
  'shd',
  'noWrap',
  'tcMar',
  'textDirection',
  'tcFitText',
  'vAlign',
  'hideMark',
];

type ListKind = 'numbered' | 'manual' | 'none';

interface ParagraphFlags {
  inTable: boolean;
  heading: boolean;
}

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

  normalizeSections(sections, preset);

  const styles = stylesXml
    ? collectStyles(stylesXml)
    : new Map<string, Element>();

  normalizeTables(body, sections, preset);
  normalizeDocumentText(body);
  normalizeImplicitLists(body);

  const paragraphs = findAllW(body, 'p');
  const paragraphFlags = new WeakMap<Element, ParagraphFlags>();

  for (const paragraph of paragraphs) {
    const inTable = hasAncestor(paragraph, 'tbl');

    const heading =
      !inTable &&
      isHeadingParagraph(paragraph, styles);

    const listKind = heading
      ? 'none'
      : detectListKind(paragraph, styles, inTable);

    const listLevel =
      listKind === 'none'
        ? 0
        : getListLevel(paragraph, styles, listKind);

    paragraphFlags.set(paragraph, {
      inTable,
      heading,
    });

    styleParagraph(
      paragraph,
      preset,
      listKind,
      listLevel,
      heading,
      inTable,
    );
  }

  for (const run of findAllW(doc, 'r')) {
    const paragraph = getAncestor(run, 'p');
    const flags = paragraph
      ? paragraphFlags.get(paragraph)
      : undefined;

    const isHyperlink = isHyperlinkRun(run, styles);

    styleRun(
      run,
      preset,
      flags?.heading ?? false,
      flags?.inTable ?? hasAncestor(run, 'tbl'),
      isHyperlink,
    );
  }

  void options.cleanManualSpacing;

  return serializeXml(doc);
}

export function normalizeNumberingXml(numberingXml: string): string {
  const doc = parseXml(numberingXml);

  for (const abstractNum of findAllW(doc, 'abstractNum')) {
    for (const level of getDirectChildren(abstractNum, 'lvl')) {
      const ilvl = Number(getWAttr(level, 'ilvl') ?? '0');
      const safeLevel = Number.isInteger(ilvl)
        ? Math.max(0, Math.min(8, ilvl))
        : 0;

      const numFmt = getDirectChild(level, 'numFmt');
      const currentFormat = numFmt
        ? getWAttr(numFmt, 'val')
        : undefined;

      const isBullet = currentFormat === 'bullet';

      const normalizedFormat = isBullet
        ? 'bullet'
        : safeLevel === 1
          ? 'lowerLetter'
          : 'decimal';

      const fmt = numFmt ?? ensureW(level, 'numFmt');
      setWAttr(fmt, 'val', normalizedFormat);

      const lvlText = ensureW(level, 'lvlText');

      if (isBullet) {
        setWAttr(lvlText, 'val', '•');
      } else if (safeLevel === 1) {
        setWAttr(lvlText, 'val', `%${safeLevel + 1})`);
      } else {
        setWAttr(lvlText, 'val', `%${safeLevel + 1}.`);
      }

      const lvlJc = ensureW(level, 'lvlJc');
      setWAttr(lvlJc, 'val', 'left');

      const pPr = ensureW(level, 'pPr');
      const ind = ensureW(pPr, 'ind');

      const left = LIST_BASE_LEFT + safeLevel * LIST_LEFT_STEP;

      setWAttr(ind, 'left', String(left));
      setWAttr(ind, 'hanging', String(LIST_HANGING));

      removeWAttrs(ind, [
        'firstLine',
        'firstLineChars',
        'hangingChars',
        'leftChars',
        'rightChars',
      ]);
    }
  }

  return serializeXml(doc);
}

/* =========================================================
   SECTIONS
========================================================= */

function normalizeSections(
  sections: Element[],
  preset: Preset,
): void {
  for (const sectPr of sections) {
    const pgSz = ensureW(sectPr, 'pgSz');

    const currentOrient = getWAttr(pgSz, 'orient');
    const currentWidth = Number(getWAttr(pgSz, 'w') ?? A4_WIDTH);
    const currentHeight = Number(getWAttr(pgSz, 'h') ?? A4_HEIGHT);

    const isLandscape =
      currentOrient === 'landscape' ||
      (!currentOrient && currentWidth > currentHeight);

    setWAttr(pgSz, 'w', String(isLandscape ? A4_HEIGHT : A4_WIDTH));
    setWAttr(pgSz, 'h', String(isLandscape ? A4_WIDTH : A4_HEIGHT));
    setWAttr(pgSz, 'orient', isLandscape ? 'landscape' : 'portrait');

    const pgMar = ensureW(sectPr, 'pgMar');

    setWAttr(pgMar, 'top', String(cmToTwips(preset.marginsCm.top)));
    setWAttr(pgMar, 'right', String(cmToTwips(preset.marginsCm.right)));
    setWAttr(pgMar, 'bottom', String(cmToTwips(preset.marginsCm.bottom)));
    setWAttr(pgMar, 'left', String(cmToTwips(preset.marginsCm.left)));

    setWAttr(pgMar, 'header', '567');
    setWAttr(pgMar, 'footer', '567');
    setWAttr(pgMar, 'gutter', '0');
  }
}

/* =========================================================
   DOCUMENT TEXT CLEANUP
========================================================= */

function normalizeDocumentText(body: Element): void {
  const paragraphs = findAllW(body, 'p');

  for (const paragraph of paragraphs) {
    removeRenderedPageBreaks(paragraph);
    removeManualPageBreaks(paragraph);
    removePageBreakBefore(paragraph);

    if (hasAncestor(paragraph, 'tbl')) {
      continue;
    }

    removeLeadingParagraphTabs(paragraph);

    normalizeParagraphText(paragraph);
    normalizeMixedUppercase(paragraph);
    capitalizeSentenceStarts(paragraph);
    normalizeManualListMarker(paragraph);
    removeRedundantLineBreaks(paragraph);

    if (isEmptyParagraph(paragraph)) {
      paragraph.remove();
    }
  }
}

/**
 * Превращает перечисления вида:
 *   Введение:
 *   пункт один;
 *   пункт два;
 *   пункт три.
 * в нормальный список с маркером «•» и висячим отступом.
 */
function normalizeImplicitLists(body: Element): void {
  const paragraphs = findAllW(body, 'p').filter(
    p => !hasAncestor(p, 'tbl'),
  );

  for (let i = 0; i < paragraphs.length; i++) {
    const current = paragraphs[i];
    const text = getParagraphText(current).trim();

    if (!text.endsWith(':')) continue;
    if (text.length < 2) continue;

    // Смотрим следующие абзацы
    const group: Element[] = [];
    let j = i + 1;

    while (j < paragraphs.length) {
      const next = paragraphs[j];
      const nextText = getParagraphText(next).trim();

      if (!nextText) break;

      const endsSemicolon = nextText.endsWith(';');
      const endsPeriod = nextText.endsWith('.');

      // Останавливаемся, если строка не похожа на пункт перечисления:
      // заканчивается не на ; или ., или содержит больше одного предложения,
      // или уже имеет маркер списка.
      if (!endsSemicolon && !endsPeriod) break;

      const internalPeriods = (nextText.match(/\./g) ?? []).length;
      if (endsPeriod && internalPeriods > 1) break;

      // Не превращаем уже размеченные пункты и подпункты в маркеры •.
      if (/^\d{1,3}(?:\.\d{1,3}){0,8}[.)](?=\s|$)/.test(nextText)) break;
      if (/^[а-яёa-z][.)](?=\s|$)/i.test(nextText)) break;
      if (/^[oü](?=\s)/i.test(nextText)) break;
      if (/^[•●▪◦‣⁃·–—-](?=\s|$)/.test(nextText)) break;

      group.push(next);

      if (endsPeriod) break;
      j++;
    }

    if (group.length < 2) continue;

    for (const item of group) {
      const t = getParagraphText(item).trim();

      // Добавляем маркер в начало, если его нет
      if (!/^[•●▪◦‣⁃]/.test(t)) {
        prependTextToParagraph(item, '• ');
      }
    }

    // Сдвигаем i, чтобы не обрабатывать эти абзацы повторно
    i += group.length;
  }
}

function prependTextToParagraph(
  paragraph: Element,
  prefix: string,
): void {
  const textNodes = findAllW(paragraph, 't');

  for (const node of textNodes) {
    const value = node.textContent ?? '';

    if (!value) continue;

    const leadingWhitespace = value.match(/^\s*/)?.[0] ?? '';
    const content = value.slice(leadingWhitespace.length);

    if (!content) continue;

    node.textContent = leadingWhitespace + prefix + content;

    if (/^\s|\s$/.test(node.textContent)) {
      node.setAttributeNS(XML_NS, 'xml:space', 'preserve');
    }

    return;
  }

  // Если текстовых узлов нет, создаём новый прогон
  const run = createW(paragraph.ownerDocument, 'r');
  const t = createW(paragraph.ownerDocument, 't');
  t.textContent = prefix;
  run.appendChild(t);
  paragraph.appendChild(run);
}

function removeRenderedPageBreaks(paragraph: Element): void {
  for (const renderedBreak of findAllW(paragraph, 'lastRenderedPageBreak')) {
    renderedBreak.remove();
  }
}

function removeManualPageBreaks(paragraph: Element): void {
  for (const pageBreak of findAllW(paragraph, 'br')) {
    if (getWAttr(pageBreak, 'type') === 'page') {
      pageBreak.remove();
    }
  }
}

function removePageBreakBefore(paragraph: Element): void {
  const pPr = getDirectChild(paragraph, 'pPr');
  if (!pPr) return;

  const pageBreakBefore = getDirectChild(pPr, 'pageBreakBefore');
  pageBreakBefore?.remove();
}

function removeLeadingParagraphTabs(paragraph: Element): void {
  let foundContent = false;

  function visit(element: Element): void {
    if (foundContent) return;

    for (const child of Array.from(element.children)) {
      if (foundContent) return;
      if (child.namespaceURI !== W_NS) continue;
      if (child.localName === 'pPr' || child.localName === 'rPr') continue;

      if (child.localName === 'tab') {
        child.remove();
        continue;
      }

      if (child.localName === 't') {
        const value = child.textContent ?? '';
        const cleaned = value.replace(/^[\s\t]+/, '');
        child.textContent = cleaned;
        if (cleaned.length > 0) foundContent = true;
        continue;
      }

      if (child.localName === 'br' || child.localName === 'cr') {
        foundContent = true;
        continue;
      }

      visit(child);
    }
  }

  visit(paragraph);
}

function normalizeParagraphText(paragraph: Element): void {
  const textNodes = findAllW(paragraph, 't');

  const nonEmptyIndexes = textNodes
    .map((node, index) => ({ node, index, value: node.textContent ?? '' }))
    .filter(item => item.value.length > 0)
    .map(item => item.index);

  const firstTextIndex = nonEmptyIndexes[0];
  const lastTextIndex = nonEmptyIndexes[nonEmptyIndexes.length - 1];

  for (let index = 0; index < textNodes.length; index += 1) {
    const node = textNodes[index];
    let value = node.textContent ?? '';

    value = value
      .replace(/[\u00A0\u2007\u202F]/g, ' ')
      .replace(/[ \t]{2,}/g, ' ')
      .replace(/[.]{4,}/g, '...')
      .replace(/[?!]{2,}/g, match => {
        if (match.includes('?') && match.includes('!')) return '?!';
        return match[0];
      })
      .replace(/[ \t]+([.,;:!?])/g, '$1');

    if (index === firstTextIndex) value = value.replace(/^\s+/, '');
    if (index === lastTextIndex) value = value.replace(/\s+$/, '');

    node.textContent = value;

    if (/^\s|\s$/.test(value)) {
      node.setAttributeNS(XML_NS, 'xml:space', 'preserve');
    } else {
      node.removeAttributeNS(XML_NS, 'space');
      node.removeAttribute('xml:space');
    }
  }
}

function normalizeMixedUppercase(paragraph: Element): void {
  if (isAllCapsHeadingParagraph(paragraph)) return;

  const textNodes = findAllW(paragraph, 't');

  const preservedAbbreviations = new Set([
    'РФ', 'ООО', 'ОАО', 'ЗАО', 'ИП', 'НДС', 'НДФЛ',
    'СМИ', 'США', 'ЕС', 'МГУ', 'РАН', 'РЖД',
    'NASA', 'UNESCO', 'HTML', 'CSS', 'XML', 'PDF', 'ГОСТ',
  ]);

  for (const node of textNodes) {
    const value = node.textContent ?? '';
    node.textContent = value.replace(/[А-ЯЁA-Z]{4,}/g, word => {
      if (preservedAbbreviations.has(word)) return word;
      return word.toLocaleLowerCase('ru-RU');
    });
  }
}

function capitalizeSentenceStarts(paragraph: Element): void {
  const textNodes = findAllW(paragraph, 't');
  if (textNodes.length === 0) return;

  const values = textNodes.map(node => node.textContent ?? '');
  const chars: Array<{ nodeIndex: number; char: string }> = [];

  values.forEach((value, nodeIndex) => {
    for (const char of value) chars.push({ nodeIndex, char });
  });

  if (chars.length === 0) return;

  let shouldCapitalize = true;
  const replacements = values.map(value => Array.from(value));

  for (let index = 0; index < chars.length; index += 1) {
    const current = chars[index].char;
    if (/\s/.test(current)) continue;

    if (shouldCapitalize && /[a-zа-яё]/i.test(current)) {
      const nodeIndex = chars[index].nodeIndex;
      const localIndex = getCharacterIndexInNode(chars, index);
      replacements[nodeIndex][localIndex] =
        current.toLocaleUpperCase('ru-RU');
      shouldCapitalize = false;
      continue;
    }

    if (current === '!' || current === '?') {
      if (hasWhitespaceAfter(chars, index)) shouldCapitalize = true;
      continue;
    }

    if (current === '.' && hasWhitespaceAfter(chars, index)) {
      if (!isAbbreviationBefore(chars, index)) shouldCapitalize = true;
    }
  }

  textNodes.forEach((node, index) => {
    node.textContent = replacements[index].join('');
  });
}

function getCharacterIndexInNode(
  chars: Array<{ nodeIndex: number; char: string }>,
  globalIndex: number,
): number {
  const nodeIndex = chars[globalIndex].nodeIndex;
  let localIndex = 0;
  for (let index = 0; index < globalIndex; index += 1) {
    if (chars[index].nodeIndex === nodeIndex) localIndex += 1;
  }
  return localIndex;
}

function hasWhitespaceAfter(
  chars: Array<{ nodeIndex: number; char: string }>,
  index: number,
): boolean {
  return index + 1 < chars.length && /\s/.test(chars[index + 1].char);
}

function isAbbreviationBefore(
  chars: Array<{ nodeIndex: number; char: string }>,
  index: number,
): boolean {
  let start = index - 1;
  while (start >= 0 && /[a-zа-яё]/i.test(chars[start].char)) start -= 1;

  const word = chars
    .slice(start + 1, index)
    .map(item => item.char)
    .join('')
    .toLowerCase();

  if (word.length === 1) return true;

  const abbreviations = new Set([
    'т', 'д', 'п', 'е', 'г', 'ул', 'им', 'др',
    'см', 'рис', 'стр', 'руб', 'коп', 'тыс',
    'млн', 'млрд', 'mr', 'mrs', 'ms', 'dr',
    'prof', 'etc', 'vs',
  ]);

  return abbreviations.has(word);
}

function normalizeManualListMarker(paragraph: Element): void {
  if (isListParagraph(paragraph, new Map())) return;

  const text = getParagraphText(paragraph).trim();
  if (!text) return;

  const numericMarker = text.match(/^(\d{1,3}(?:\.\d{1,3}){0,8}\))(?=\s|$)/);
  if (numericMarker) {
    replaceLeadingMarker(
      paragraph,
      numericMarker[0],
      `${numericMarker[1].slice(0, -1)}.`,
    );
    return;
  }

  const letterMarker = text.match(/^([А-ЯЁA-Z])[.)](?=\s|$)/);
  if (letterMarker) {
    replaceLeadingMarker(
      paragraph,
      letterMarker[0],
      letterMarker[0].toLocaleLowerCase('ru-RU'),
    );
    return;
  }

  const bulletMarker = text.match(/^[·●▪◦‣⁃–—-](?=\s|$)/);
  if (!bulletMarker) return;

  const marker = bulletMarker[0];
  if (marker === '–' || marker === '—' || marker === '-') {
    if (!isDashManualListParagraph(paragraph)) return;
  }

  // Средняя точка (·) обозначает более глубокий уровень списка,
  // поэтому сохраняем её, а остальные варианты приводим к •.
  if (marker !== '•' && marker !== '·') {
    replaceLeadingMarker(paragraph, marker, '•');
  }
}

function replaceLeadingMarker(
  paragraph: Element,
  oldMarker: string,
  newMarker: string,
): void {
  const textNodes = findAllW(paragraph, 't');

  for (const node of textNodes) {
    const value = node.textContent ?? '';
    if (!value) continue;

    const leadingWhitespace = value.match(/^\s*/)?.[0] ?? '';
    const content = value.slice(leadingWhitespace.length);
    if (!content.startsWith(oldMarker)) return;

    const remainder = content.slice(oldMarker.length);
    node.textContent = leadingWhitespace + newMarker + remainder;

    if (/^\s|\s$/.test(node.textContent)) {
      node.setAttributeNS(XML_NS, 'xml:space', 'preserve');
    }
    return;
  }
}

function isDashManualListParagraph(paragraph: Element): boolean {
  const parent = paragraph.parentElement;
  if (!parent) return false;

  const siblings = Array.from(parent.children).filter(
    element => element.namespaceURI === W_NS && element.localName === 'p',
  );

  const index = siblings.indexOf(paragraph);
  if (index < 0) return false;

  const previous = siblings[index - 1] as Element | undefined;
  const next = siblings[index + 1] as Element | undefined;

  return isStrongListNeighbor(previous) || isStrongListNeighbor(next);
}

function isStrongListNeighbor(paragraph: Element | undefined): boolean {
  if (!paragraph) return false;
  if (isListParagraph(paragraph, new Map())) return true;

  const text = getParagraphText(paragraph).trim();
  if (!text) return false;

  return /^(?:(?:\d{1,3}(?:\.\d{1,3}){0,8})[.)]|(?:[а-яёa-z])[.)]|(?:[ivxlcdm]{2,})[.)]|[•●▪◦‣⁃·])(?=\s|$)/i.test(text) || /^[oü](?=\s)/i.test(text);
}

function removeRedundantLineBreaks(paragraph: Element): void {
  for (const run of findAllW(paragraph, 'r')) {
    const children = Array.from(run.children);
    let previousWasLineBreak = false;

    for (const child of children) {
      const isWordElement = child.namespaceURI === W_NS;
      const isPageBreak =
        isWordElement && child.localName === 'br' && getWAttr(child, 'type') === 'page';
      const isLineBreak =
        isWordElement &&
        (child.localName === 'cr' || (child.localName === 'br' && !isPageBreak));

      if (isPageBreak) {
        previousWasLineBreak = false;
        continue;
      }

      if (isLineBreak && previousWasLineBreak) {
        child.remove();
        continue;
      }

      previousWasLineBreak = isLineBreak;
    }
  }
}

function isEmptyParagraph(paragraph: Element): boolean {
  if (getParagraphText(paragraph).trim().length > 0) return false;

  const pPr = getDirectChild(paragraph, 'pPr');
  if (pPr && getDirectChild(pPr, 'sectPr')) return false;

  const protectedElements = [
    'drawing', 'pict', 'object', 'fldSimple', 'instrText',
    'footnoteReference', 'endnoteReference', 'commentRangeStart',
    'commentReference', 'sectPr',
  ];

  for (const name of protectedElements) {
    if (findAllW(paragraph, name).length > 0) return false;
  }

  return true;
}

/* =========================================================
   TABLES
========================================================= */

function ensureFirstW(parent: Element, localName: string): Element {
  const existing = getDirectChild(parent, localName);
  if (existing) return existing;

  const el = createW(parent.ownerDocument, localName);

  if (parent.localName === 'tr' && localName === 'trPr') {
    const tblPrEx = getDirectChild(parent, 'tblPrEx');
    if (tblPrEx && tblPrEx.nextSibling) {
      parent.insertBefore(el, tblPrEx.nextSibling);
    } else {
      parent.insertBefore(el, parent.firstChild);
    }
  } else {
    parent.insertBefore(el, parent.firstChild);
  }

  return el;
}

function clearChildren(element: Element): void {
  for (const child of Array.from(element.children)) {
    child.remove();
  }
}

function getRowGridInfo(row: Element): { before: number; after: number } {
  const trPr = getDirectChild(row, 'trPr');
  const gb = trPr ? getDirectChild(trPr, 'gridBefore') : null;
  const ga = trPr ? getDirectChild(trPr, 'gridAfter') : null;
  const before = Number(gb ? getWAttr(gb, 'val') ?? '0' : '0');
  const after = Number(ga ? getWAttr(ga, 'val') ?? '0' : '0');
  return {
    before: Number.isFinite(before) && before > 0 ? Math.floor(before) : 0,
    after: Number.isFinite(after) && after > 0 ? Math.floor(after) : 0,
  };
}

function normalizeTables(
  body: Element,
  sections: Element[],
  preset: Preset,
): void {
  for (const table of findAllW(body, 'tbl')) {
    const section = getSectionForTable(table, body, sections);
    normalizeSingleTable(table, section, preset);
  }
}

function getSectionForTable(
  table: Element,
  body: Element,
  sections: Element[],
): Element | null {
  let topLevelElement: Element = table;
  while (
    topLevelElement.parentElement &&
    topLevelElement.parentElement !== body
  ) {
    topLevelElement = topLevelElement.parentElement;
  }

  let sectionIndex = 0;

  for (const child of Array.from(body.children)) {
    if (child === topLevelElement) {
      return sections[Math.min(sectionIndex, sections.length - 1)] ?? null;
    }

    if (child.namespaceURI === W_NS && child.localName === 'p') {
      const pPr = getDirectChild(child, 'pPr');
      if (pPr && getDirectChild(pPr, 'sectPr')) sectionIndex += 1;
    }
  }

  return sections[sections.length - 1] ?? null;
}

function getAvailableWidthForTable(
  table: Element,
  section: Element | null,
): number {
  const parentTc = getAncestor(table, 'tc');
  if (parentTc) {
    const tcPr = getDirectChild(parentTc, 'tcPr');
    const tcW = tcPr ? getDirectChild(tcPr, 'tcW') : null;
    let w = Number(tcW ? getWAttr(tcW, 'w') ?? '0' : '0');
    if (!w || !Number.isFinite(w) || w <= 0) w = 4000;

    const tcMar = tcPr ? getDirectChild(tcPr, 'tcMar') : null;
    const leftEl = tcMar
      ? getDirectChild(tcMar, 'left') ?? getDirectChild(tcMar, 'start')
      : null;
    const rightEl = tcMar
      ? getDirectChild(tcMar, 'right') ?? getDirectChild(tcMar, 'end')
      : null;

    const left = Number(leftEl ? getWAttr(leftEl, 'w') ?? '60' : '60');
    const right = Number(rightEl ? getWAttr(rightEl, 'w') ?? '60' : '60');

    const safeLeft = Number.isFinite(left) ? Math.max(0, left) : 60;
    const safeRight = Number.isFinite(right) ? Math.max(0, right) : 60;

    return Math.max(800, w - safeLeft - safeRight);
  }

  return getSectionContentWidth(section);
}

function normalizeSingleTable(
  table: Element,
  section: Element | null,
  preset: Preset,
): void {
  const availableWidth = getAvailableWidthForTable(table, section);

  const tblPr = ensureFirstW(table, 'tblPr');
  clearChildren(tblPr);

  const tblW = ensureW(tblPr, 'tblW');
  setWAttr(tblW, 'w', String(availableWidth));
  setWAttr(tblW, 'type', 'dxa');

  const jc = ensureW(tblPr, 'jc');
  setWAttr(jc, 'val', 'left');

  const tblInd = ensureW(tblPr, 'tblInd');
  setWAttr(tblInd, 'w', '0');
  setWAttr(tblInd, 'type', 'dxa');

  const borders = ensureW(tblPr, 'tblBorders');
  for (const side of [
    'top', 'left', 'bottom', 'right', 'insideH', 'insideV', 'start', 'end',
  ]) {
    const b = ensureW(borders, side);
    setWAttr(b, 'val', 'single');
    setWAttr(b, 'sz', TABLE_BORDER_SIZE);
    setWAttr(b, 'space', '0');
    setWAttr(b, 'color', TABLE_BORDER_COLOR);
  }

  const tblLayout = ensureW(tblPr, 'tblLayout');
  setWAttr(tblLayout, 'type', 'fixed');

  const cellMar = ensureW(tblPr, 'tblCellMar');
  for (const [side, val] of [
    ['top', '0'],
    ['left', TABLE_CELL_MARGIN_SIDE],
    ['bottom', '0'],
    ['right', TABLE_CELL_MARGIN_SIDE],
    ['start', TABLE_CELL_MARGIN_SIDE],
    ['end', TABLE_CELL_MARGIN_SIDE],
  ] as Array<[string, string]>) {
    const m = ensureW(cellMar, side);
    setWAttr(m, 'w', val);
    setWAttr(m, 'type', 'dxa');
  }

  const rows = getDirectChildren(table, 'tr');
  let maxCols = 1;

  for (const row of rows) {
    const { before, after } = getRowGridInfo(row);
    let count = before + after;

    for (const cell of getDirectChildren(row, 'tc')) {
      const tcPr = getDirectChild(cell, 'tcPr');
      const gs = tcPr ? getDirectChild(tcPr, 'gridSpan') : null;
      const span = Number(gs ? getWAttr(gs, 'val') ?? '1' : '1');
      count += Number.isFinite(span) && span > 0 ? span : 1;
    }

    if (count > maxCols) maxCols = count;
  }

  const oldGrid = getDirectChild(table, 'tblGrid');
  if (oldGrid) oldGrid.remove();

  const newGrid = createW(table.ownerDocument, 'tblGrid');
  const widths: number[] = [];

  let base = Math.floor(availableWidth / maxCols);
  if (base < TABLE_MIN_COL_WIDTH) base = TABLE_MIN_COL_WIDTH;

  for (let i = 0; i < maxCols; i++) {
    widths.push(base);
    const col = createW(table.ownerDocument, 'gridCol');
    setWAttr(col, 'w', String(base));
    newGrid.appendChild(col);
  }

  let sum = widths.reduce((s, w) => s + w, 0);
  if (sum > availableWidth) {
    const excess = sum - availableWidth;
    const flexible = widths.map(w => Math.max(0, w - TABLE_MIN_COL_WIDTH));
    const totalFlexible = flexible.reduce((s, w) => s + w, 0);
    if (totalFlexible > 0) {
      const ratio = Math.min(1, excess / totalFlexible);
      for (let i = 0; i < widths.length; i++) {
        widths[i] = Math.round(widths[i] - flexible[i] * ratio);
      }
    }
  }

  sum = widths.reduce((s, w) => s + w, 0);
  if (widths.length > 0) widths[widths.length - 1] += availableWidth - sum;

  const gridCols = getDirectChildren(newGrid, 'gridCol');
  gridCols.forEach((col, i) => {
    setWAttr(col, 'w', String(Math.max(1, widths[i])));
  });

  const tblPrRef = getDirectChild(table, 'tblPr');
  if (tblPrRef && tblPrRef.nextSibling) {
    table.insertBefore(newGrid, tblPrRef.nextSibling);
  } else if (tblPrRef) {
    table.appendChild(newGrid);
  } else {
    table.insertBefore(newGrid, table.firstChild);
  }

  const font = preset.font;

  for (const row of rows) {
    const tblPrEx = getDirectChild(row, 'tblPrEx');
    if (tblPrEx) tblPrEx.remove();

    const trPr = getDirectChild(row, 'trPr');
    if (trPr) {
      removeDirectChildren(trPr, [
        'wBefore',
        'wAfter',
        'trHeight',
        'tblCellSpacing',
        'jc',
        'hidden',
        'ins',
        'del',
      ]);
    }

    const { before } = getRowGridInfo(row);
    let colIdx = before;

    for (const cell of getDirectChildren(row, 'tc')) {
      const oldTcPr = getDirectChild(cell, 'tcPr');

      const savedMerge: Element[] = [];
      if (oldTcPr) {
        for (const tag of ['gridSpan', 'hMerge', 'vMerge']) {
          const el = getDirectChild(oldTcPr, tag);
          if (el) savedMerge.push(el.cloneNode(true) as Element);
        }
      }

      savedMerge.sort(
        (a, b) =>
          TCPR_ORDER.indexOf(a.localName) -
          TCPR_ORDER.indexOf(b.localName),
      );

      const tcPr = ensureFirstW(cell, 'tcPr');
      clearChildren(tcPr);

      for (const el of savedMerge) {
        tcPr.appendChild(el);
      }

      const gridSpanEl = getDirectChild(tcPr, 'gridSpan');
      const span = Math.max(
        1,
        Number(gridSpanEl ? getWAttr(gridSpanEl, 'val') ?? '1' : '1') || 1,
      );

      const clampedSpan = Math.min(
        span,
        Math.max(1, widths.length - colIdx),
      );

      const cellWidth = widths
        .slice(colIdx, colIdx + clampedSpan)
        .reduce((s, w) => s + w, 0);

      const tcW = ensureW(tcPr, 'tcW');
      setWAttr(tcW, 'w', String(Math.max(1, cellWidth)));
      setWAttr(tcW, 'type', 'dxa');

      const tcMar = ensureW(tcPr, 'tcMar');
      for (const [side, val] of [
        ['top', '0'],
        ['left', TABLE_CELL_MARGIN_SIDE],
        ['bottom', '0'],
        ['right', TABLE_CELL_MARGIN_SIDE],
        ['start', TABLE_CELL_MARGIN_SIDE],
        ['end', TABLE_CELL_MARGIN_SIDE],
      ] as Array<[string, string]>) {
        const m = ensureW(tcMar, side);
        setWAttr(m, 'w', val);
        setWAttr(m, 'type', 'dxa');
      }

      const vAlign = ensureW(tcPr, 'vAlign');
      setWAttr(vAlign, 'val', 'top');

      colIdx += clampedSpan;

      for (const paragraph of findAllW(cell, 'p')) {
        if (getAncestor(paragraph, 'tbl') !== table) continue;

        const oldPPr = getDirectChild(paragraph, 'pPr');
        const savedSectPr = oldPPr
          ? getDirectChild(oldPPr, 'sectPr')
          : null;

        const pPr = ensureFirstW(paragraph, 'pPr');
        clearChildren(pPr);

        if (savedSectPr) {
          pPr.appendChild(savedSectPr.cloneNode(true) as Element);
        }

        const spacing = ensureW(pPr, 'spacing');
        setWAttr(spacing, 'before', '0');
        setWAttr(spacing, 'after', '0');
        setWAttr(spacing, 'line', '240');
        setWAttr(spacing, 'lineRule', 'auto');
        removeWAttrs(spacing, [
          'beforeLines',
          'afterLines',
          'beforeAutospacing',
          'afterAutospacing',
        ]);

        const ind = ensureW(pPr, 'ind');
        setWAttr(ind, 'left', '0');
        setWAttr(ind, 'right', '0');
        setWAttr(ind, 'start', '0');
        setWAttr(ind, 'end', '0');
        setWAttr(ind, 'firstLine', '0');
        setWAttr(ind, 'hanging', '0');
        setWAttr(ind, 'leftChars', '0');
        setWAttr(ind, 'rightChars', '0');
        setWAttr(ind, 'startChars', '0');
        setWAttr(ind, 'endChars', '0');
        setWAttr(ind, 'firstLineChars', '0');
        setWAttr(ind, 'hangingChars', '0');

        const pjc = ensureW(pPr, 'jc');
        setWAttr(pjc, 'val', 'left');

        ensureW(pPr, 'widowControl');
        setWAttr(getDirectChild(pPr, 'widowControl')!, 'val', '1');

        const markRPr = ensureW(pPr, 'rPr');
        clearChildren(markRPr);
        applyTableRunProps(markRPr, font, TABLE_FONT_SIZE_HALF_POINTS);

        const textNodes = findAllW(paragraph, 't');
        const nonEmpty = textNodes
          .map((node, i) => ({ node, i, value: node.textContent ?? '' }))
          .filter(item => item.value.length > 0);
        const firstIdx = nonEmpty[0]?.i;
        const lastIdx = nonEmpty[nonEmpty.length - 1]?.i;

        for (let i = 0; i < textNodes.length; i++) {
          const node = textNodes[i];
          let value = node.textContent ?? '';
          value = value
            .replace(/[\u00A0\u2007\u202F]/g, ' ')
            .replace(/[ \t]{2,}/g, ' ');
          if (i === firstIdx) value = value.replace(/^\s+/, '');
          if (i === lastIdx) value = value.replace(/\s+$/, '');
          node.textContent = value;

          if (/^\s|\s$/.test(value)) {
            node.setAttributeNS(XML_NS, 'xml:space', 'preserve');
          } else {
            node.removeAttributeNS(XML_NS, 'space');
            node.removeAttribute('xml:space');
          }
        }

        for (const run of findAllW(paragraph, 'r')) {
          for (const tab of getDirectChildren(run, 'tab')) {
            tab.remove();
          }

          const rPr = ensureFirstW(run, 'rPr');
          clearChildren(rPr);
          applyTableRunProps(rPr, font, TABLE_FONT_SIZE_HALF_POINTS);
        }
      }
    }
  }
}

function applyTableRunProps(
  rPr: Element,
  font: string,
  sizeHalfPoints: string,
): void {
  const rFonts = ensureW(rPr, 'rFonts');
  for (const key of ['ascii', 'hAnsi', 'cs', 'eastAsia']) {
    setWAttr(rFonts, key, font);
  }

  const color = ensureW(rPr, 'color');
  setWAttr(color, 'val', '000000');

  setWAttr(ensureW(rPr, 'sz'), 'val', sizeHalfPoints);
  setWAttr(ensureW(rPr, 'szCs'), 'val', sizeHalfPoints);
}

function getSectionContentWidth(section: Element | null): number {
  if (!section) return A4_WIDTH - cmToTwips(4);

  const pgSz = getDirectChild(section, 'pgSz');
  const pgMar = getDirectChild(section, 'pgMar');

  const pageWidth = Number(pgSz ? getWAttr(pgSz, 'w') ?? A4_WIDTH : A4_WIDTH);
  const leftMargin = Number(
    pgMar ? getWAttr(pgMar, 'left') ?? cmToTwips(3) : cmToTwips(3),
  );
  const rightMargin = Number(
    pgMar ? getWAttr(pgMar, 'right') ?? cmToTwips(1) : cmToTwips(1),
  );

  return Math.max(1000, pageWidth - leftMargin - rightMargin);
}

/* =========================================================
   RUNS
========================================================= */

function styleRun(
  run: Element,
  preset: Preset,
  isHeading: boolean,
  inTable: boolean,
  isHyperlink: boolean,
): void {
  if (inTable) return;

  const rPr = ensureFirstW(run, 'rPr');
  const fonts = ensureW(rPr, 'rFonts');

  for (const key of ['ascii', 'hAnsi', 'cs', 'eastAsia']) {
    setWAttr(fonts, key, preset.font);
  }

  for (const key of [
    'asciiTheme',
    'hAnsiTheme',
    'csTheme',
    'eastAsiaTheme',
  ]) {
    removeWAttr(fonts, key);
  }

  if (!isHyperlink) {
    const color = ensureW(rPr, 'color');
    setWAttr(color, 'val', '000000');
    for (const key of ['themeColor', 'themeTint', 'themeShade']) {
      removeWAttr(color, key);
    }
  }

  const size = String(ptToHalfPoints(preset.fontSizePt));

  setWAttr(ensureW(rPr, 'sz'), 'val', size);
  setWAttr(ensureW(rPr, 'szCs'), 'val', size);

  setWAttr(ensureW(rPr, 'w'), 'val', '100');
  setWAttr(ensureW(rPr, 'spacing'), 'val', '0');

  removeDirectChildren(rPr, ['position', 'vertAlign']);

  if (isHeading) {
    setWAttr(ensureW(rPr, 'b'), 'val', '1');
    setWAttr(ensureW(rPr, 'bCs'), 'val', '1');
  } else {
    removeDirectChildren(rPr, ['b', 'bCs']);
  }

  removeDirectChildren(rPr, ['i', 'iCs']);

  if (!isHyperlink) removeDirectChildren(rPr, ['u']);

  removeDirectChildren(rPr, ['highlight']);

  setWAttr(ensureW(rPr, 'caps'), 'val', '0');
  setWAttr(ensureW(rPr, 'smallCaps'), 'val', '0');

  removeDirectChildren(rPr, [
    'specVanish',
    'outline',
    'shadow',
    'emboss',
    'imprint',
  ]);
}

/* =========================================================
   HYPERLINK DETECTION
========================================================= */

function isHyperlinkRun(
  run: Element,
  styles: Map<string, Element>,
): boolean {
  if (hasAncestor(run, 'hyperlink')) return true;

  const rPr = getDirectChild(run, 'rPr');
  const rStyle = rPr ? getDirectChild(rPr, 'rStyle') : null;
  if (!rStyle) return false;

  let styleId = getWAttr(rStyle, 'val') ?? undefined;
  const visited = new Set<string>();

  while (styleId && !visited.has(styleId)) {
    visited.add(styleId);

    const style = styles.get(styleId);
    if (!style) break;

    const nameElement = getDirectChild(style, 'name');
    const styleName = nameElement ? getWAttr(nameElement, 'val') ?? '' : '';

    if (/hyperlink|гиперссылк/i.test(`${styleId} ${styleName}`)) return true;
    styleId = getBasedOn(style);
  }

  return false;
}

/* =========================================================
   PARAGRAPHS
========================================================= */

function styleParagraph(
  paragraph: Element,
  preset: Preset,
  listKind: ListKind,
  listLevel: number,
  isHeading: boolean,
  inTable: boolean,
): void {
  if (inTable) return;

  const pPr = ensureFirstW(paragraph, 'pPr');

  // У настоящих списков Word отступы задаются в numbering.xml.
  // Здесь задаём только интервалы и не перезаписываем ind.
  if (listKind === 'numbered') {
    const spacing = ensureW(pPr, 'spacing');
    setWAttr(spacing, 'before', '0');
    setWAttr(spacing, 'after', '0');
    setWAttr(spacing, 'line', String(Math.round(preset.lineSpacing * 240)));
    setWAttr(spacing, 'lineRule', 'auto');

    // Удаляем локальный ind, чтобы он не конфликтовал с numbering.xml.
    removeDirectChildren(pPr, ['ind']);

    setWAttr(ensureW(pPr, 'jc'), 'val', preset.justify ? 'both' : 'left');
    setWAttr(ensureW(pPr, 'widowControl'), 'val', '1');
    return;
  }

  // Для заголовков и обычного текста убираем pStyle,
  // чтобы не наследовать случайные отступы из стилей.
  removeDirectChildren(pPr, ['pStyle']);

  const spacing = ensureW(pPr, 'spacing');
  setWAttr(spacing, 'before', isHeading ? String(HEADING_SPACING) : '0');
  setWAttr(spacing, 'after', isHeading ? String(HEADING_SPACING) : '0');
  setWAttr(spacing, 'line', String(Math.round(preset.lineSpacing * 240)));
  setWAttr(spacing, 'lineRule', 'auto');

  const ind = ensureW(pPr, 'ind');

  if (isHeading) {
    setWAttr(ind, 'left', '0');
    setWAttr(ind, 'right', '0');
    setWAttr(ind, 'start', '0');
    setWAttr(ind, 'end', '0');
    setWAttr(ind, 'firstLine', '0');
    setWAttr(ind, 'hanging', '0');
    setWAttr(ind, 'firstLineChars', '0');
    setWAttr(ind, 'hangingChars', '0');
    setWAttr(ind, 'leftChars', '0');
    setWAttr(ind, 'rightChars', '0');
    setWAttr(ensureW(pPr, 'jc'), 'val', 'left');
  } else if (listKind === 'manual') {
    const level = Math.max(0, Math.min(8, listLevel));
    const left = LIST_BASE_LEFT + level * LIST_LEFT_STEP;

    setWAttr(ind, 'left', String(left));
    setWAttr(ind, 'hanging', String(LIST_HANGING));
    setWAttr(ind, 'start', '0');
    setWAttr(ind, 'end', '0');
    setWAttr(ind, 'firstLine', '0');
    setWAttr(ind, 'firstLineChars', '0');
    setWAttr(ind, 'hangingChars', '0');
    setWAttr(ind, 'leftChars', '0');
    setWAttr(ind, 'rightChars', '0');

    setWAttr(ensureW(pPr, 'jc'), 'val', preset.justify ? 'both' : 'left');
  } else {
    setWAttr(ind, 'left', '0');
    setWAttr(ind, 'right', '0');
    setWAttr(ind, 'start', '0');
    setWAttr(ind, 'end', '0');
    setWAttr(ind, 'firstLine', String(cmToTwips(preset.firstLineIndentCm)));
    setWAttr(ind, 'hanging', '0');
    setWAttr(ind, 'firstLineChars', '0');
    setWAttr(ind, 'hangingChars', '0');
    setWAttr(ind, 'leftChars', '0');
    setWAttr(ind, 'rightChars', '0');

    setWAttr(ensureW(pPr, 'jc'), 'val', preset.justify ? 'both' : 'left');
  }

  setWAttr(ensureW(pPr, 'widowControl'), 'val', '1');
}

/* =========================================================
   LIST LEVEL
========================================================= */

function getListLevel(
  paragraph: Element,
  styles: Map<string, Element>,
  listKind: ListKind,
): number {
  if (listKind === 'manual') {
    return getManualListLevel(paragraph);
  }

  if (listKind !== 'numbered') return 0;

  const readLevel = (numPr: Element | null): number | null => {
    if (!numPr) return null;
    const ilvlElement = getDirectChild(numPr, 'ilvl');
    if (!ilvlElement) return null;

    const value = Number(getWAttr(ilvlElement, 'val') ?? '0');
    return Number.isInteger(value) ? Math.max(0, Math.min(8, value)) : 0;
  };

  const pPr = getDirectChild(paragraph, 'pPr');
  const directNumPr = pPr ? getDirectChild(pPr, 'numPr') : null;
  const directLevel = readLevel(directNumPr);
  if (directLevel !== null) return directLevel;

  let styleId = getParagraphStyleId(paragraph);
  const visited = new Set<string>();

  while (styleId && !visited.has(styleId)) {
    visited.add(styleId);
    const style = styles.get(styleId);
    if (!style) break;

    const stylePPr = getDirectChild(style, 'pPr');
    const styleNumPr = stylePPr ? getDirectChild(stylePPr, 'numPr') : null;
    const styleLevel = readLevel(styleNumPr);
    if (styleLevel !== null) return styleLevel;

    styleId = getBasedOn(style);
  }

  return 0;
}

function getManualListLevel(paragraph: Element): number {
  const fullText = getParagraphText(paragraph);
  const text = fullText.trim();

  // Ведущие пробелы и табуляции также обозначают вложенность.
  const leadingWhitespace = fullText.match(/^[\s\t]*/)?.[0] ?? '';
  const leadingTabs = (leadingWhitespace.match(/\t/g) ?? []).length;
  const leadingSpaces = leadingWhitespace.replace(/\t/g, '').length;
  const whitespaceLevel = Math.floor(leadingSpaces / 4) + leadingTabs;

  // Иерархическая нумерация: 1. → уровень 0, 1.1. → 1, 1.1.1. → 2.
  // Обязательно требуем точку или скобку, чтобы не принять год/число за пункт.
  const numeric = text.match(/^(\d+(?:\.\d+){0,8})[.)](?=\s|$)/);
  if (numeric) {
    const depth = numeric[1].split('.').length - 1;
    return Math.max(0, Math.min(8, depth));
  }

  // Буквенные подпункты: а), б), a), b) — следующий уровень после 1.1.
  if (/^[а-яёa-z][.)](?=\s|$)/i.test(text)) {
    return Math.max(1, Math.min(8, 1 + whitespaceLevel));
  }

  // Римская нумерация — ещё один вложенный уровень.
  if (/^[ivxlcdm]{2,}[.)](?=\s|$)/i.test(text)) {
    return Math.max(2, Math.min(8, 2 + whitespaceLevel));
  }

  // Маркеры из документов Word часто копируются как o, ü и ·.
  if (/^o(?=\s)/i.test(text)) {
    return Math.max(1, Math.min(8, 1 + whitespaceLevel));
  }
  if (/^[ü·](?=\s)/i.test(text)) {
    return Math.max(2, Math.min(8, 2 + whitespaceLevel));
  }

  // Обычные круглые маркеры остаются на базовом уровне списка.
  if (/^[•●▪◦‣⁃–—-](?=\s|$)/.test(text)) {
    return Math.max(0, Math.min(8, whitespaceLevel));
  }

  return Math.max(0, Math.min(8, whitespaceLevel));
}

/* =========================================================
   LIST DETECTION
========================================================= */

function isListParagraph(
  paragraph: Element,
  styles: Map<string, Element>,
): boolean {
  const pPr = getDirectChild(paragraph, 'pPr');
  const directNumPr = pPr ? getDirectChild(pPr, 'numPr') : null;

  if (directNumPr) {
    const directNumId = getDirectChild(directNumPr, 'numId');
    if (directNumId && getWAttr(directNumId, 'val') === '0') return false;
    if (hasActiveNumPr(directNumPr)) return true;
  }

  let styleId = getParagraphStyleId(paragraph);
  const visited = new Set<string>();

  while (styleId && !visited.has(styleId)) {
    visited.add(styleId);
    const style = styles.get(styleId);
    if (!style) break;

    const stylePPr = getDirectChild(style, 'pPr');
    const numPr = stylePPr ? getDirectChild(stylePPr, 'numPr') : null;

    if (numPr && hasActiveNumPr(numPr)) return true;
    styleId = getBasedOn(style);
  }

  return false;
}

function hasActiveNumPr(numPr: Element): boolean {
  const numIdElement = getDirectChild(numPr, 'numId');
  if (!numIdElement) return false;
  const numId = getWAttr(numIdElement, 'val');
  return !!numId && numId !== '0';
}

function detectListKind(
  paragraph: Element,
  styles: Map<string, Element>,
  inTable: boolean,
): ListKind {
  if (isListParagraph(paragraph, styles)) return 'numbered';
  if (!inTable && isManualListParagraph(paragraph)) return 'manual';
  return 'none';
}

function isManualListParagraph(paragraph: Element): boolean {
  const fullText = getParagraphText(paragraph);
  const text = fullText.trim();
  if (!text) return false;

  const standardMarker =
    /^(?:(?:\d{1,3}(?:\.\d{1,3}){0,8})[.)]|(?:[а-яёa-z])[.)]|(?:[ivxlcdm]{2,})[.)]|[•●▪◦‣⁃·])(?=\s|$)/i;

  if (standardMarker.test(text)) return true;
  if (/^[oü](?=\s)/i.test(text)) return true;
  if (/^[–—-](?=\s|$)/.test(text)) {
    return isDashManualListParagraph(paragraph);
  }

  return false;
}

/* =========================================================
   HEADING DETECTION
========================================================= */

function isHeadingParagraph(
  paragraph: Element,
  styles: Map<string, Element>,
): boolean {
  return getHeadingLevel(paragraph, styles) !== null;
}

function getHeadingLevel(
  paragraph: Element,
  styles: Map<string, Element>,
): number | null {
  const pPr = getDirectChild(paragraph, 'pPr');
  const directOutline = pPr ? getDirectChild(pPr, 'outlineLvl') : null;

  if (directOutline) {
    const value = Number(getWAttr(directOutline, 'val'));
    if (Number.isInteger(value) && value >= 0 && value <= 8) return value;
  }

  let styleId = getParagraphStyleId(paragraph);
  const visited = new Set<string>();

  while (styleId && !visited.has(styleId)) {
    visited.add(styleId);
    const style = styles.get(styleId);
    if (!style) break;

    const nameElement = getDirectChild(style, 'name');
    const styleName = nameElement ? getWAttr(nameElement, 'val') ?? '' : '';
    const combinedName = `${styleId} ${styleName}`;

    const numberedHeading = combinedName.match(
      /(?:heading|заголовок)[\s_-]?([1-9])/i,
    );
    if (numberedHeading) return Number(numberedHeading[1]) - 1;

    if (/^(title|subtitle)$/i.test(styleId)) return 0;

    const stylePPr = getDirectChild(style, 'pPr');
    const outline = stylePPr ? getDirectChild(stylePPr, 'outlineLvl') : null;

    if (outline) {
      const value = Number(getWAttr(outline, 'val'));
      if (Number.isInteger(value) && value >= 0 && value <= 8) return value;
    }

    styleId = getBasedOn(style);
  }

  if (isAllCapsHeadingParagraph(paragraph)) return 0;
  return null;
}

function isAllCapsHeadingParagraph(paragraph: Element): boolean {
  const text = getParagraphText(paragraph).replace(/\s+/g, ' ').trim();
  if (!text || text.length > 240) return false;

  const words = text.split(/\s+/);
  if (words.length > 20) return false;

  const letters = text.match(/[а-яёa-z]/gi);
  if (!letters || letters.length < 3) return false;

  return letters.every(letter => letter === letter.toLocaleUpperCase('ru-RU'));
}

/* =========================================================
   STYLES
========================================================= */

function collectStyles(stylesXml: string): Map<string, Element> {
  const doc = parseXml(stylesXml);
  const result = new Map<string, Element>();

  for (const style of findAllW(doc, 'style')) {
    const id = getWAttr(style, 'styleId');
    if (id) result.set(id, style);
  }

  return result;
}

function getParagraphStyleId(paragraph: Element): string | undefined {
  const pPr = getDirectChild(paragraph, 'pPr');
  const pStyle = pPr ? getDirectChild(pPr, 'pStyle') : null;
  return pStyle ? getWAttr(pStyle, 'val') ?? undefined : undefined;
}

function getBasedOn(style: Element): string | undefined {
  const basedOn = getDirectChild(style, 'basedOn');
  return basedOn ? getWAttr(basedOn, 'val') ?? undefined : undefined;
}

/* =========================================================
   XML HELPERS
========================================================= */

function getDirectChild(parent: Element, localName: string): Element | null {
  for (const child of Array.from(parent.children)) {
    if (child.namespaceURI === W_NS && child.localName === localName) {
      return child;
    }
  }
  return null;
}

function getDirectChildren(parent: Element, localName: string): Element[] {
  return Array.from(parent.children).filter(
    child => child.namespaceURI === W_NS && child.localName === localName,
  );
}

function getAncestor(element: Element, localName: string): Element | null {
  let parent = element.parentElement;
  while (parent) {
    if (parent.localName === localName && parent.namespaceURI === W_NS) {
      return parent;
    }
    parent = parent.parentElement;
  }
  return null;
}

function hasAncestor(element: Element, localName: string): boolean {
  return getAncestor(element, localName) !== null;
}

function removeWAttr(element: Element, name: string): void {
  element.removeAttributeNS(W_NS, name);
  element.removeAttribute(`w:${name}`);
}

function removeWAttrs(element: Element, names: string[]): void {
  for (const name of names) removeWAttr(element, name);
}

function removeDirectChildren(parent: Element, names: string[]): void {
  const nameSet = new Set(names);
  for (const child of Array.from(parent.children)) {
    if (child.namespaceURI === W_NS && nameSet.has(child.localName)) {
      child.remove();
    }
  }
}

function getParagraphText(paragraph: Element): string {
  const parts: string[] = [];
  const ignoredContainers = new Set([
    'drawing',
    'pict',
    'object',
    'txbxContent',
  ]);

  function visit(element: Element): void {
    if (element.namespaceURI !== W_NS) return;
    if (element !== paragraph && ignoredContainers.has(element.localName)) return;

    if (element.localName === 't') {
      parts.push(element.textContent ?? '');
      return;
    }
    if (element.localName === 'tab') {
      parts.push('\t');
      return;
    }
    if (element.localName === 'br' || element.localName === 'cr') {
      parts.push('\n');
      return;
    }

    for (const child of Array.from(element.children)) visit(child);
  }

  visit(paragraph);
  return parts.join('');
}