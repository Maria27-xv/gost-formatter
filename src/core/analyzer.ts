
import type { DocxParts } from './docx';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const V = 'urn:schemas-microsoft-com:vml';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const R = 'http://schemas.openxmlformats.org/package/2006/relationships';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export interface AnalysisMetric {
  label: string;
  value: string | number;
  note?: string;
}

export interface AnalysisFinding {
  level: 'info' | 'warning' | 'review';
  title: string;
  detail: string;
}

export interface DocxAnalysis {
  metrics: AnalysisMetric[];
  findings: AnalysisFinding[];
}

interface StyleInfo {
  id: string;
  name: string;
  basedOn: string | null;
  outlineLevel: number | null;
  numId: string | null;
  ilvl: string | null;
}

interface NumberingLevelInfo {
  level: string;
  format: string;
  text: string;
}

interface NumberingInfo {
  numId: string;
  abstractNumId: string;
  levels: Map<string, NumberingLevelInfo>;
}

interface ParagraphNumbering {
  numId: string | null;
  ilvl: string | null;
}

interface TextStats {
  paragraphs: number;
  characters: number;
  words: number;
}

interface AuxiliaryStats {
  headers: TextStats;
  footers: TextStats;
  footnotes: TextStats;
  endnotes: TextStats;
  comments: TextStats;
}

function parse(xml: string | null): Document | null {
  if (!xml) return null;

  const doc = new DOMParser().parseFromString(xml, 'application/xml');

  if (doc.getElementsByTagName('parsererror').length > 0) {
    return null;
  }

  return doc;
}

function elements(root: ParentNode, ns: string, name: string): Element[] {
  let candidates: Element[];

  if (root instanceof Document || root instanceof Element) {
    candidates = Array.from(root.getElementsByTagNameNS(ns, name));
  } else {
    candidates = Array.from(root.querySelectorAll('*'));
  }

  return candidates.filter(
    (node): node is Element =>
      node instanceof Element &&
      node.namespaceURI === ns &&
      node.localName === name,
  );
}

function attr(el: Element, name: string): string | null {
  return el.getAttributeNS(W, name) ?? el.getAttribute(`w:${name}`);
}

function child(parent: Element | undefined, name: string): Element | undefined {
  if (!parent) return undefined;

  return Array.from(parent.children).find(
    element => element.namespaceURI === W && element.localName === name,
  );
}

function uniqueCounts(values: string[]): string {
  if (values.length === 0) return 'не задан';

  const counts = new Map<string, number>();

  for (const value of values) {
    counts.set(value, (counts.get(value) ?? 0) + 1);
  }

  return [...counts.entries()]
    .sort((a, b) => b[1] - a[1])
    .slice(0, 8)
    .map(([value, count]) => `${value} (${count})`)
    .join(', ');
}

function countFiles(parts: DocxParts, pattern: RegExp): number {
  return Object.keys(parts.zip.files).filter(
    name => pattern.test(name) && !parts.zip.files[name].dir,
  ).length;
}

function getTextStats(text: string): { characters: number; words: number } {
  const words = text.match(/[\p{L}\p{N}]+(?:[-'][\p{L}\p{N}]+)*/gu) ?? [];

  return {
    characters: text.length,
    words: words.length,
  };
}

function readStyles(stylesDoc: Document | null): Map<string, StyleInfo> {
  const result = new Map<string, StyleInfo>();

  if (!stylesDoc) return result;

  for (const style of elements(stylesDoc, W, 'style')) {
    if (attr(style, 'type') !== 'paragraph') continue;

    const id = attr(style, 'styleId');
    if (!id) continue;

    const nameEl = child(style, 'name');
    const basedOnEl = child(style, 'basedOn');
    const pPr = child(style, 'pPr');
    const outline = child(pPr, 'outlineLvl');
    const numPr = child(pPr, 'numPr');
    const numIdEl = child(numPr, 'numId');
    const ilvlEl = child(numPr, 'ilvl');

    const rawOutline = outline ? attr(outline, 'val') : null;
    const parsedOutline = rawOutline !== null ? Number(rawOutline) : null;

    result.set(id, {
      id,
      name: nameEl ? attr(nameEl, 'val') ?? id : id,
      basedOn: basedOnEl ? attr(basedOnEl, 'val') : null,
      outlineLevel:
        parsedOutline !== null && Number.isInteger(parsedOutline)
          ? parsedOutline
          : null,
      numId: numIdEl ? attr(numIdEl, 'val') : null,
      ilvl: ilvlEl ? attr(ilvlEl, 'val') : null,
    });
  }

  return result;
}

function inheritedStyleValue(
  styleId: string | null,
  styles: Map<string, StyleInfo>,
  key: 'outlineLevel' | 'numId' | 'ilvl',
): number | string | null {
  const visited = new Set<string>();
  let current = styleId;

  while (current && !visited.has(current)) {
    visited.add(current);

    const info = styles.get(current);
    if (!info) break;

    const value = info[key];

    if (value !== null) return value;

    current = info.basedOn;
  }

  return null;
}

function paragraphStyleId(paragraph: Element): string | null {
  const pStyle = child(child(paragraph, 'pPr'), 'pStyle');
  return pStyle ? attr(pStyle, 'val') : null;
}

function paragraphNumbering(
  paragraph: Element,
  styleId: string | null,
  styles: Map<string, StyleInfo>,
): ParagraphNumbering {
  const numPr = child(child(paragraph, 'pPr'), 'numPr');
  const directNumId = child(numPr, 'numId');
  const directIlvl = child(numPr, 'ilvl');

  return {
    numId: directNumId
      ? attr(directNumId, 'val')
      : inheritedStyleValue(styleId, styles, 'numId') as string | null,
    ilvl: directIlvl
      ? attr(directIlvl, 'val')
      : inheritedStyleValue(styleId, styles, 'ilvl') as string | null,
  };
}

/**
 * Читает текст абзаца, не включая повторно содержимое
 * вложенных текстовых полей.
 */
function paragraphText(paragraph: Element): string {
  const parts: string[] = [];

  function walk(node: Node): void {
    if (node.nodeType !== Node.ELEMENT_NODE) return;

    const element = node as Element;

    if (
      element.namespaceURI === W &&
      element.localName === 'txbxContent'
    ) {
      return;
    }

    if (element.namespaceURI === W && element.localName === 't') {
      parts.push(element.textContent ?? '');
      return;
    }

    if (
      element.namespaceURI === W &&
      ['tab', 'br', 'cr'].includes(element.localName)
    ) {
      parts.push(' ');
      return;
    }

    for (const nested of Array.from(element.childNodes)) {
      walk(nested);
    }
  }

  walk(paragraph);

  return parts.join('').trim();
}

function collectTextStats(root: ParentNode): TextStats {
  const paragraphs = elements(root, W, 'p');

  let characters = 0;
  let words = 0;

  for (const paragraph of paragraphs) {
    const stats = getTextStats(paragraphText(paragraph));
    characters += stats.characters;
    words += stats.words;
  }

  return {
    paragraphs: paragraphs.length,
    characters,
    words,
  };
}

function emptyTextStats(): TextStats {
  return { paragraphs: 0, characters: 0, words: 0 };
}

/**
 * Анализирует содержимое вспомогательных частей DOCX.
 * Ошибка отдельного XML-файла не прерывает анализ документа.
 */
async function getParagraphsInParts(
  parts: DocxParts,
  pattern: RegExp,
): Promise<TextStats> {
  const aggregate = emptyTextStats();

  for (const name of Object.keys(parts.zip.files)) {
    if (!pattern.test(name) || parts.zip.files[name].dir) continue;

    try {
      const file = parts.zip.file(name);
      if (!file) continue;

      const xml = await file.async('string');
      const doc = parse(xml);
      if (!doc) continue;

      const stats = collectTextStats(doc);

      aggregate.paragraphs += stats.paragraphs;
      aggregate.characters += stats.characters;
      aggregate.words += stats.words;
    } catch {
      // Повреждённая вспомогательная часть не должна
      // блокировать анализ основного документа.
    }
  }

  return aggregate;
}

function styleIsHeading(
  styleId: string | null,
  styles: Map<string, StyleInfo>,
): boolean {
  const visited = new Set<string>();
  let current = styleId;

  while (current && !visited.has(current)) {
    visited.add(current);

    const info = styles.get(current);
    if (!info) break;

    if (/heading|заголовок|title|subtitle/i.test(`${info.id} ${info.name}`)) {
      return true;
    }

    current = info.basedOn;
  }

  return false;
}

function paragraphOutlineLevel(
  paragraph: Element,
  styleId: string | null,
  styles: Map<string, StyleInfo>,
): number | null {
  const directOutline = child(child(paragraph, 'pPr'), 'outlineLvl');

  if (directOutline) {
    const raw = attr(directOutline, 'val');

    if (raw !== null) {
      const value = Number(raw);

      if (Number.isInteger(value) && value >= 0 && value <= 8) {
        return value;
      }
    }
  }

  const inherited = inheritedStyleValue(styleId, styles, 'outlineLevel');

  return typeof inherited === 'number' &&
    inherited >= 0 &&
    inherited <= 8
    ? inherited
    : null;
}

/**
 * Центрирование само по себе не считается признаком заголовка.
 * Нужен хотя бы один дополнительный признак: жирность или увеличенный шрифт.
 */
function paragraphLooksLikeHeading(paragraph: Element): boolean {
  const runs = elements(paragraph, W, 'r');

  let bold = false;
  let maxSize = 0;

  for (const run of runs) {
    const rPr = child(run, 'rPr');

    if (child(rPr, 'b')) bold = true;

    const size = child(rPr, 'sz');
    const rawSize = size ? attr(size, 'val') : null;

    if (rawSize !== null) {
      const value = Number(rawSize);
      if (Number.isFinite(value)) maxSize = Math.max(maxSize, value);
    }
  }

  const text = paragraphText(paragraph);

  return (
    text.length > 0 &&
    text.length <= 180 &&
    (bold || maxSize >= 30)
  );
}

function isSuspiciousUppercase(text: string): boolean {
  const letters = text.match(/[A-Za-zА-Яа-яЁё]/g) ?? [];

  if (letters.length < 8) return false;

  const uppercase = letters.filter(
    letter => letter === letter.toLocaleUpperCase('ru-RU'),
  ).length;

  return uppercase / letters.length >= 0.9;
}

function countSuspiciousPunctuation(text: string): number {
  return text.match(/[!?]{2,}|\.{3,}|,{2,}|;{2,}|:{2,}/g)?.length ?? 0;
}

/**
 * Читает определения списков из numbering.xml.
 */
function readNumbering(
  numberingDoc: Document | null,
): Map<string, NumberingInfo> {
  const result = new Map<string, NumberingInfo>();

  if (!numberingDoc) return result;

  const abstractDefinitions = new Map<
    string,
    Map<string, NumberingLevelInfo>
  >();

  for (const abstractNum of elements(numberingDoc, W, 'abstractNum')) {
    const abstractId = attr(abstractNum, 'abstractNumId');
    if (abstractId === null) continue;

    const levels = new Map<string, NumberingLevelInfo>();

    for (const level of elements(abstractNum, W, 'lvl')) {
      const ilvl = attr(level, 'ilvl') ?? '0';
      const numFmt = child(level, 'numFmt');
      const lvlText = child(level, 'lvlText');

      levels.set(ilvl, {
        level: ilvl,
        format: numFmt ? attr(numFmt, 'val') ?? 'unknown' : 'unknown',
        text: lvlText ? attr(lvlText, 'val') ?? '' : '',
      });
    }

    abstractDefinitions.set(abstractId, levels);
  }

  for (const num of elements(numberingDoc, W, 'num')) {
    const numId = attr(num, 'numId');
    const abstractNumIdEl = child(num, 'abstractNumId');
    const abstractNumId = abstractNumIdEl
      ? attr(abstractNumIdEl, 'val')
      : null;

    if (numId === null || abstractNumId === null) continue;

    const levels = new Map(abstractDefinitions.get(abstractNumId) ?? []);

    for (const override of elements(num, W, 'lvlOverride')) {
      const ilvl = attr(override, 'ilvl') ?? '0';
      const overrideLevel = child(override, 'lvl');

      if (!overrideLevel) continue;

      const numFmt = child(overrideLevel, 'numFmt');
      const lvlText = child(overrideLevel, 'lvlText');
      const previous = levels.get(ilvl);

      levels.set(ilvl, {
        level: ilvl,
        format: numFmt
          ? attr(numFmt, 'val') ?? 'unknown'
          : previous?.format ?? 'unknown',
        text: lvlText
          ? attr(lvlText, 'val') ?? ''
          : previous?.text ?? '',
      });
    }

    result.set(numId, {
      numId,
      abstractNumId,
      levels,
    });
  }

  return result;
}

function numberingDescription(
  numbering: ParagraphNumbering,
  definitions: Map<string, NumberingInfo>,
): string {
  if (!numbering.numId || numbering.numId === '0') {
    return 'не нумерованный';
  }

  const definition = definitions.get(numbering.numId);
  const levelInfo = definition?.levels.get(numbering.ilvl ?? '0');

  if (!levelInfo) return 'тип не определён';

  const formats: Record<string, string> = {
    decimal: 'арабская нумерация',
    upperRoman: 'римская нумерация',
    lowerRoman: 'римская нумерация',
    upperLetter: 'буквенная нумерация',
    lowerLetter: 'буквенная нумерация',
    bullet: 'маркированный список',
    none: 'без маркера',
  };

  return formats[levelInfo.format] ?? `формат ${levelInfo.format}`;
}

function countUniqueRelationships(
  root: ParentNode,
  ns: string,
  name: string,
  attributeName: string,
): number {
  const ids = new Set<string>();

  for (const element of elements(root, ns, name)) {
    const id =
      element.getAttributeNS(REL, attributeName) ??
      element.getAttribute(`r:${attributeName}`);

    if (id) ids.add(id);
  }

  return ids.size;
}

function countDistinctGraphicObjects(body: Element): number {
  return (
    elements(body, W, 'drawing').length +
    elements(body, W, 'pict').length +
    elements(body, W, 'object').length
  );
}

function getFontNames(rPr: Element | undefined): string[] {
  const fonts = child(rPr, 'rFonts');
  if (!fonts) return [];

  const result: string[] = [];

  for (const name of ['ascii', 'hAnsi', 'eastAsia', 'cs']) {
    const value =
      fonts.getAttributeNS(W, name) ??
      fonts.getAttribute(`w:${name}`);

    if (value) result.push(value);
  }

  return result;
}

function getFontSizes(rPr: Element | undefined): string[] {
  if (!rPr) return [];

  const result: string[] = [];

  for (const name of ['sz', 'szCs']) {
    const size = child(rPr, name);
    const raw = size ? attr(size, 'val') : null;

    if (raw === null) continue;

    const value = Number(raw);

    if (Number.isFinite(value) && value > 0) {
      result.push(`${(value / 2).toLocaleString('ru-RU')} пт`);
    }
  }

  return result;
}

function countExternalRelationships(xml: string | null): number {
  const doc = parse(xml);
  if (!doc) return 0;

  return elements(doc, R, 'Relationship').filter(
    rel => rel.getAttribute('TargetMode') === 'External',
  ).length;
}

async function analyzeExternalRelationships(parts: DocxParts): Promise<number> {
  let total = 0;

  for (const name of Object.keys(parts.zip.files)) {
    if (!/_rels\/[^/]+\.rels$/i.test(name) || parts.zip.files[name].dir) {
      continue;
    }

    try {
      const file = parts.zip.file(name);
      if (!file) continue;

      total += countExternalRelationships(await file.async('string'));
    } catch {
      // Пропускаем нечитаемый файл отношений.
    }
  }

  return total;
}

function addFinding(
  findings: AnalysisFinding[],
  level: AnalysisFinding['level'],
  title: string,
  detail: string,
): void {
  findings.push({ level, title, detail });
}

export async function analyzeDocx(parts: DocxParts): Promise<DocxAnalysis> {
  const doc = parse(parts.documentXml);

  if (!doc) {
    throw new Error(
      'Не удалось прочитать структуру основного документа DOCX.',
    );
  }

  const stylesXml =
    parts.stylesXml ??
    await parts.zip.file('word/styles.xml')?.async('string') ??
    null;

  const numberingXml =
    parts.numberingXml ??
    await parts.zip.file('word/numbering.xml')?.async('string') ??
    null;

  const stylesDoc = parse(stylesXml);
  const numberingDoc = parse(numberingXml);

  const styleMap = readStyles(stylesDoc);
  const numberingDefinitions = readNumbering(numberingDoc);

  const body =
    doc.getElementsByTagNameNS(W, 'body')[0] ??
    doc.documentElement;

  const paragraphs = elements(body, W, 'p');
  const tables = elements(body, W, 'tbl');
  const rows = elements(body, W, 'tr');
  const cells = elements(body, W, 'tc');
  const runs = elements(body, W, 'r');

  let semanticHeadings = 0;
  let outlineHeadings = 0;
  let heuristicHeadingCandidates = 0;
  let numberedParagraphs = 0;
  let uppercaseParagraphs = 0;
  let suspiciousPunctuation = 0;

  const numberingLevels = new Set<string>();
  const numberingTypes = new Map<string, number>();
  const headingLevels = new Set<number>();

  for (const paragraph of paragraphs) {
    const styleId = paragraphStyleId(paragraph);
    const text = paragraphText(paragraph);

    const styleHeading = styleIsHeading(styleId, styleMap);
    const outlineLevel = paragraphOutlineLevel(
      paragraph,
      styleId,
      styleMap,
    );

    if (styleHeading) semanticHeadings += 1;

    if (outlineLevel !== null) {
      outlineHeadings += 1;
      headingLevels.add(outlineLevel + 1);
    }

    if (
      !styleHeading &&
      outlineLevel === null &&
      paragraphLooksLikeHeading(paragraph)
    ) {
      heuristicHeadingCandidates += 1;
    }

    const numbering = paragraphNumbering(
      paragraph,
      styleId,
      styleMap,
    );

    if (numbering.numId !== null && numbering.numId !== '0') {
      numberedParagraphs += 1;

      const level = numbering.ilvl ?? '0';
      numberingLevels.add(level);

      const description = numberingDescription(
        numbering,
        numberingDefinitions,
      );

      numberingTypes.set(
        description,
        (numberingTypes.get(description) ?? 0) + 1,
      );
    }

    if (isSuspiciousUppercase(text)) uppercaseParagraphs += 1;

    suspiciousPunctuation += countSuspiciousPunctuation(text);
  }

  const documentText = paragraphs
    .map(paragraphText)
    .filter(Boolean)
    .join('\n');

  const nonEmptyParagraphs = paragraphs.filter(
    paragraph => paragraphText(paragraph).length > 0,
  );

  const emptyParagraphs = paragraphs.length - nonEmptyParagraphs.length;

  const fontNames: string[] = [];
  const fontSizes: string[] = [];

  for (const run of runs) {
    const rPr = child(run, 'rPr');
    fontNames.push(...getFontNames(rPr));
    fontSizes.push(...getFontSizes(rPr));
  }

  const paragraphBorders = elements(body, W, 'pBdr').length;
  const styleBorders = stylesDoc
    ? elements(stylesDoc, W, 'pBdr').length
    : 0;

  const tabs = elements(body, W, 'tab').length;

  const lineBreaks =
    elements(body, W, 'br').filter(
      element => attr(element, 'type') !== 'page',
    ).length + elements(body, W, 'cr').length;

  const pageBreaks =
    elements(body, W, 'br').filter(
      element => attr(element, 'type') === 'page',
    ).length + elements(body, W, 'pageBreakBefore').length;

  const sectionProperties = elements(body, W, 'sectPr');

  const images = countUniqueRelationships(body, A, 'blip', 'embed');
  const linkedImages = countUniqueRelationships(body, A, 'blip', 'link');

  const floatingImages = elements(body, WP, 'anchor').length;
  const inlineImages = elements(body, WP, 'inline').length;
  const vmlShapes = elements(body, V, 'shape').length;
  const textBoxes = elements(body, W, 'txbxContent').length;
  const contentControls = elements(body, W, 'sdt').length;
  const embeddedObjects = elements(body, W, 'OLEObject').length;

  const charts = countFiles(parts, /^word\/charts\/chart\d+\.xml$/i);
  const diagrams = countFiles(parts, /^word\/diagrams\//i);

  const altChunks = elements(body, W, 'altChunk').length;
  const bookmarks = elements(body, W, 'bookmarkStart').length;
  const hyperlinks = elements(body, W, 'hyperlink').length;
  const drawingObjects = countDistinctGraphicObjects(body);

  const revisions =
    elements(body, W, 'ins').length +
    elements(body, W, 'del').length +
    elements(body, W, 'moveFrom').length +
    elements(body, W, 'moveTo').length;

  const commentStarts = elements(body, W, 'commentRangeStart').length;
  const commentReferences = elements(body, W, 'commentReference').length;

  const footnoteReferences = elements(body, W, 'footnoteReference').length;
  const endnoteReferences = elements(body, W, 'endnoteReference').length;

  const styleCount = stylesDoc
    ? elements(stylesDoc, W, 'style').length
    : 0;

  const mediaFiles = Object.keys(parts.zip.files).filter(
    name => /^word\/media\//i.test(name) && !parts.zip.files[name].dir,
  );

  const headerFiles = countFiles(parts, /^word\/header[^/]*\.xml$/i);
  const footerFiles = countFiles(parts, /^word\/footer[^/]*\.xml$/i);

  const footnotesFile = !!parts.zip.file('word/footnotes.xml');
  const endnotesFile = !!parts.zip.file('word/endnotes.xml');
  const commentsFile = !!parts.zip.file('word/comments.xml');

  const [headers, footers, footnotesStats, endnotesStats, commentsStats] =
    await Promise.all([
      getParagraphsInParts(parts, /^word\/header[^/]*\.xml$/i),
      getParagraphsInParts(parts, /^word\/footer[^/]*\.xml$/i),
      getParagraphsInParts(parts, /^word\/footnotes\.xml$/i),
      getParagraphsInParts(parts, /^word\/endnotes\.xml$/i),
      getParagraphsInParts(parts, /^word\/comments\.xml$/i),
    ]);

  const auxiliaryStats: AuxiliaryStats = {
    headers,
    footers,
    footnotes: footnotesStats,
    endnotes: endnotesStats,
    comments: commentsStats,
  };

  const externalLinks = await analyzeExternalRelationships(parts);

  const findings: AnalysisFinding[] = [];

  if (fontNames.length > 0 && new Set(fontNames).size > 1) {
    addFinding(
      findings,
      'warning',
      'Несколько гарнитур шрифта',
      `Обнаружено: ${uniqueCounts(fontNames)}. При нормализации базовый шрифт можно унифицировать, сохранив смысловое выделение текста.`,
    );
  }

  if (new Set(fontSizes).size > 1) {
    addFinding(
      findings,
      'warning',
      'Разные размеры шрифта',
      `Обнаружено: ${uniqueCounts(fontSizes)}.`,
    );
  }

  if (uppercaseParagraphs > 0) {
    addFinding(
      findings,
      'warning',
      'Абзацы преимущественно заглавными буквами',
      `Найдено ${uppercaseParagraphs} абзацев, в которых не менее 90% букв — заглавные. Среди них могут быть аббревиатуры и официальные обозначения. Автоматическая смена регистра не выполняется.`,
    );
  }

  if (suspiciousPunctuation > 0) {
    addFinding(
      findings,
      'warning',
      'Повторяющиеся знаки препинания',
      `Найдено ${suspiciousPunctuation} подозрительных сочетаний знаков, например «??», «!!!» или «...». Перед заменой необходимо учитывать контекст.`,
    );
  }

  if (tabs > 0) {
    addFinding(
      findings,
      'warning',
      'Табуляции внутри документа',
      `${tabs} табуляций. Они могут использоваться для выравнивания реквизитов и других элементов. Автоматическое удаление без анализа контекста опасно.`,
    );
  }

  if (emptyParagraphs > 0) {
    addFinding(
      findings,
      'warning',
      'Пустые абзацы',
      `${emptyParagraphs} пустых абзацев. Среди них могут быть намеренные интервалы, абзацы-якоря изображений или элементы титульной страницы.`,
    );
  }

  if (paragraphBorders > 0 || styleBorders > 0) {
    addFinding(
      findings,
      'warning',
      'Границы абзацев',
      `Найдено ${paragraphBorders} элементов границ в абзацах и ${styleBorders} в стилях. Они могут быть декоративными линиями или частью оформления. Границы таблиц анализируются отдельно.`,
    );
  }

  if (
    images > 0 ||
    linkedImages > 0 ||
    mediaFiles.length > 0 ||
    drawingObjects > 0
  ) {
    addFinding(
      findings,
      'review',
      'Изображения и графические объекты',
      `В документе: ${images} уникальных ссылок на встроенные изображения, ${linkedImages} ссылок на внешние изображения, ${mediaFiles.length} файлов media, ${drawingObjects} графических объектов, ${vmlShapes} VML-фигур, ${textBoxes} текстовых блоков, ${floatingImages} плавающих и ${inlineImages} встроенных графических контейнеров, ${embeddedObjects} OLE-объектов, ${charts} диаграмм и ${diagrams} файлов схем. Назначение объектов требует проверки.`,
    );
  }

  if (tables.length > 0) {
    addFinding(
      findings,
      'review',
      'Таблицы требуют проверки',
      `${tables.length} таблиц, ${rows.length} строк и ${cells.length} ячеек. Подсчёт включает вложенные таблицы. Ширину, объединения, границы и переполнение следует проверять отдельно, не меняя геометрию автоматически.`,
    );
  }

  if (contentControls > 0 || altChunks > 0) {
    addFinding(
      findings,
      'review',
      'Встроенные и управляемые блоки',
      `${contentControls} content controls и ${altChunks} altChunk-блоков. Их содержимое и связи необходимо сохранить при преобразовании.`,
    );
  }

  if (revisions > 0 || commentStarts > 0 || commentReferences > 0) {
    addFinding(
      findings,
      'review',
      'Исправления и комментарии',
      `${revisions} элементов отслеживаемых изменений, ${commentStarts} начал диапазонов комментариев и ${commentReferences} ссылок на комментарии. Их нельзя молча удалять или принимать автоматически.`,
    );
  }

  if (pageBreaks > 0 || lineBreaks > 0) {
    addFinding(
      findings,
      'info',
      'Разрывы',
      `${pageBreaks} разрывов страниц или указаний начать абзац с новой страницы и ${lineBreaks} разрывов строк. Эти элементы имеют разное назначение и должны обрабатываться отдельно.`,
    );
  }

  if (
    semanticHeadings === 0 &&
    outlineHeadings === 0 &&
    nonEmptyParagraphs.length > 0
  ) {
    addFinding(
      findings,
      'review',
      'Заголовки не размечены структурно',
      'Не найдены стили Heading/Заголовок и уровни outlineLvl. Возможные заголовки по визуальным признакам показаны отдельно. Автоматически назначать им стили без подтверждения нельзя.',
    );
  }

  if (heuristicHeadingCandidates > 0) {
    addFinding(
      findings,
      'review',
      'Возможные заголовки по оформлению',
      `Найдено ${heuristicHeadingCandidates} абзацев с визуальными признаками заголовка: жирный текст или увеличенный размер. Это кандидаты, а не подтверждённые заголовки.`,
    );
  }

  if (numberedParagraphs > 0) {
    const typeSummary = [...numberingTypes.entries()]
      .map(([type, count]) => `${type}: ${count}`)
      .join('; ');

    addFinding(
      findings,
      'info',
      'Нумерованные и маркированные абзацы',
      `Найдено ${numberedParagraphs} абзацев с прямой или унаследованной нумерацией; уровней: ${numberingLevels.size}. Типы по numbering.xml: ${typeSummary || 'не определены'}.`,
    );
  }

  if (footnoteReferences > 0 || endnoteReferences > 0) {
    addFinding(
      findings,
      'review',
      'Ссылки на сноски',
      `${footnoteReferences} ссылок на сноски и ${endnoteReferences} ссылок на концевые сноски. При преобразовании нужно сохранить связи с соответствующими частями DOCX.`,
    );
  }

  if (headers.paragraphs > 0 || footers.paragraphs > 0) {
    addFinding(
      findings,
      'info',
      'Содержимое колонтитулов',
      `В верхних колонтитулах: ${headers.paragraphs} абзацев; в нижних: ${footers.paragraphs}. Текст колонтитулов учитывается отдельно от основного документа.`,
    );
  }

  if (commentsStats.paragraphs > 0 || commentsFile) {
    addFinding(
      findings,
      'review',
      'Содержимое комментариев',
      `Файл комментариев: ${commentsFile ? 'есть' : 'нет'}. Абзацев с текстом комментариев: ${commentsStats.paragraphs}. Комментарии и их связи необходимо сохранить.`,
    );
  }

  if (externalLinks > 0) {
    addFinding(
      findings,
      'info',
      'Внешние связи',
      `${externalLinks} внешних связей во всех файлах отношений DOCX. При обработке важно не ломать ссылки на внешние ресурсы.`,
    );
  }

  const documentStats = getTextStats(documentText);

  const metrics: AnalysisMetric[] = [
    {
      label: 'Абзацы',
      value: paragraphs.length,
      note: `${nonEmptyParagraphs.length} непустых · ${emptyParagraphs} пустых`,
    },
    {
      label: 'Символы текста',
      value: documentStats.characters,
    },
    {
      label: 'Слова',
      value: documentStats.words,
    },
    {
      label: 'Текст во вспомогательных частях',
      value:
        headers.characters +
        footers.characters +
        footnotesStats.characters +
        endnotesStats.characters +
        commentsStats.characters,
      note: 'Колонтитулы, сноски, концевые сноски и комментарии',
    },
    {
      label: 'Подозрительные абзацы капсом',
      value: uppercaseParagraphs,
      note: 'Требуют проверки; автоматическая замена не выполняется',
    },
    {
      label: 'Повторяющиеся знаки',
      value: suspiciousPunctuation,
      note: 'Подозрительные сочетания пунктуации',
    },
    {
      label: 'Таблицы',
      value: tables.length,
      note: `${rows.length} строк · ${cells.length} ячеек · учитываются вложенные таблицы`,
    },
    {
      label: 'Графические объекты',
      value: drawingObjects,
      note: `${mediaFiles.length} файлов media · ${images} встроенных ссылок · ${linkedImages} внешних ссылок · ${vmlShapes} VML-фигур`,
    },
    {
      label: 'Текстовые поля',
      value: textBoxes,
    },
    {
      label: 'Абзацы списков',
      value: numberedParagraphs,
      note: `${numberingLevels.size} уровней · тип маркера определяется по numbering.xml, если доступен`,
    },
    {
      label: 'Заголовки по стилям',
      value: semanticHeadings,
    },
    {
      label: 'Заголовки по outlineLvl',
      value: outlineHeadings,
      note: headingLevels.size
        ? `Уровни: ${[...headingLevels].sort((a, b) => a - b).join(', ')}`
        : 'уровни не заданы',
    },
    {
      label: 'Кандидаты в заголовки',
      value: heuristicHeadingCandidates,
      note: 'Требуют проверки; не считаются подтверждёнными заголовками',
    },
    {
      label: 'Стили документа',
      value: styleCount,
    },
    {
      label: 'Секции документа',
      value: sectionProperties.length,
    },
    {
      label: 'Колонтитулы',
      value: `${headerFiles} верхних · ${footerFiles} нижних`,
      note: `${headers.paragraphs} абзацев сверху · ${footers.paragraphs} снизу`,
    },
    {
      label: 'Сноски',
      value: `${footnotesFile ? 'есть' : 'нет'} · концевые: ${endnotesFile ? 'есть' : 'нет'}`,
      note: `${footnoteReferences} ссылок · ${endnoteReferences} ссылок на концевые сноски · ${footnotesStats.paragraphs} абзацев текста сносок`,
    },
    {
      label: 'Комментарии',
      value: commentsStats.paragraphs,
      note: `${commentStarts} маркеров начала диапазона · ${commentReferences} ссылок`,
    },
    {
      label: 'Ссылки',
      value: hyperlinks,
    },
    {
      label: 'Закладки',
      value: bookmarks,
    },
    {
      label: 'Встроенные блоки',
      value: contentControls + altChunks,
    },
    {
      label: 'Внешние связи',
      value: externalLinks,
      note: 'По всем файлам отношений DOCX',
    },
    {
      label: 'Гарнитуры',
      value: uniqueCounts(fontNames),
    },
    {
      label: 'Размеры шрифта',
      value: uniqueCounts(fontSizes),
    },
  ];

  if (findings.length === 0) {
    addFinding(
      findings,
      'info',
      'Явных структурных аномалий не обнаружено',
      'Это первичный XML-анализ. Визуальная проверка страниц всё равно может выявить проблемы.',
    );
  }

  return {
    metrics,
    findings,
  };
}
