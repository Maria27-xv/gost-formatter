import type { DocxParts } from './docx';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const V = 'urn:schemas-microsoft-com:vml';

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

function parse(xml: string | null): Document | null {
  if (!xml) return null;
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) return null;
  return doc;
}

function elements(root: ParentNode, ns: string, name: string): Element[] {
  return Array.from(root instanceof Document ? root.getElementsByTagNameNS(ns, name) : root.querySelectorAll('*'))
    .filter((node): node is Element => node instanceof Element && node.namespaceURI === ns && node.localName === name);
}

function attr(el: Element, name: string): string | null {
  return el.getAttributeNS(W, name) ?? el.getAttribute(`w:${name}`);
}

function uniqueCounts(values: string[]): string {
  if (!values.length) return 'не задан';
  const counts = new Map<string, number>();
  for (const value of values) counts.set(value, (counts.get(value) ?? 0) + 1);
  return [...counts.entries()]
    .sort((a, b) => b[1] - a[1])
    .slice(0, 5)
    .map(([value, count]) => `${value} (${count})`)
    .join(', ');
}


interface StyleInfo {
  id: string;
  name: string;
  basedOn: string | null;
  outlineLevel: number | null;
  numId: string | null;
  ilvl: string | null;
}

function child(parent: Element | undefined, name: string): Element | undefined {
  if (!parent) return undefined;
  return Array.from(parent.children).find(el => el.namespaceURI === W && el.localName === name);
}

function paragraphStyleId(paragraph: Element): string | null {
  const pPr = child(paragraph, 'pPr');
  const pStyle = child(pPr, 'pStyle');
  return pStyle ? attr(pStyle, 'val') : null;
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

    result.set(id, {
      id,
      name: nameEl ? (attr(nameEl, 'val') ?? id) : id,
      basedOn: basedOnEl ? attr(basedOnEl, 'val') : null,
      outlineLevel: outline && attr(outline, 'val') !== null ? Number(attr(outline, 'val')) : null,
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

function paragraphNumbering(
  paragraph: Element,
  styleId: string | null,
  styles: Map<string, StyleInfo>,
): { numId: string | null; ilvl: string | null } {
  const numPr = child(child(paragraph, 'pPr'), 'numPr');
  const directNumId = child(numPr, 'numId');
  const directIlvl = child(numPr, 'ilvl');
  return {
    numId: directNumId ? attr(directNumId, 'val') : inheritedStyleValue(styleId, styles, 'numId') as string | null,
    ilvl: directIlvl ? attr(directIlvl, 'val') : inheritedStyleValue(styleId, styles, 'ilvl') as string | null,
  };
}

function paragraphText(paragraph: Element): string {
  return elements(paragraph, W, 't').map(node => node.textContent ?? '').join('').trim();
}


function styleIsHeading(styleId: string | null, styles: Map<string, StyleInfo>): boolean {
  const visited = new Set<string>();
  let current = styleId;
  while (current && !visited.has(current)) {
    visited.add(current);
    const info = styles.get(current);
    if (!info) break;
    if (/heading|заголовок|title/i.test(`${info.id} ${info.name}`)) return true;
    current = info.basedOn;
  }
  return false;
}

function paragraphLooksLikeHeading(paragraph: Element): boolean {
  const pPr = child(paragraph, 'pPr');
  const jc = child(pPr, 'jc');
  const alignment = jc ? attr(jc, 'val') : null;
  const runs = elements(paragraph, W, 'r');
  let bold = false;
  let maxSize = 0;
  for (const run of runs) {
    const rPr = child(run, 'rPr');
    if (child(rPr, 'b')) bold = true;
    const size = child(rPr, 'sz');
    const value = size ? Number(attr(size, 'val')) : 0;
    if (Number.isFinite(value)) maxSize = Math.max(maxSize, value);
  }
  const text = paragraphText(paragraph);
  // Conservative candidate only: this never promotes text automatically.
  return text.length > 0 && text.length <= 180 && (bold || maxSize >= 30 || alignment === 'center');
}

export async function analyzeDocx(parts: DocxParts): Promise<DocxAnalysis> {
  const doc = parse(parts.documentXml);
  if (!doc) throw new Error('Не удалось прочитать структуру основного документа DOCX.');

  const stylesXml = parts.stylesXml ?? await parts.zip.file('word/styles.xml')?.async('string') ?? null;
  const stylesDoc = parse(stylesXml);
  const styleMap = readStyles(stylesDoc);
  const body = doc.getElementsByTagNameNS(W, 'body')[0] ?? doc.documentElement;
  const paragraphs = elements(body, W, 'p');

  let semanticHeadings = 0;
  let outlineHeadings = 0;
  let heuristicHeadingCandidates = 0;
  let numberedParagraphs = 0;
  const numberingLevels = new Set<string>();
  const headingLevels = new Set<number>();

  for (const paragraph of paragraphs) {
    const styleId = paragraphStyleId(paragraph);
    const styleHeading = styleIsHeading(styleId, styleMap);
    const pPr = child(paragraph, 'pPr');
    const directOutline = child(pPr, 'outlineLvl');
    const outlineLevel = directOutline && attr(directOutline, 'val') !== null
      ? Number(attr(directOutline, 'val'))
      : inheritedStyleValue(styleId, styleMap, 'outlineLevel');
    if (styleHeading) semanticHeadings += 1;
    if (typeof outlineLevel === 'number' && outlineLevel >= 0 && outlineLevel <= 8) {
      outlineHeadings += 1;
      headingLevels.add(outlineLevel + 1);
    }
    if (!styleHeading && outlineLevel === null && paragraphLooksLikeHeading(paragraph)) {
      heuristicHeadingCandidates += 1;
    }

    const numbering = paragraphNumbering(paragraph, styleId, styleMap);
    if (numbering.numId && numbering.numId !== '0') {
      numberedParagraphs += 1;
      numberingLevels.add(numbering.ilvl ?? '0');
    }
  }
  const tables = elements(body, W, 'tbl');
  const rows = elements(body, W, 'tr');
  const cells = elements(body, W, 'tc');
  const runs = elements(body, W, 'r');
  const text = elements(body, W, 't').map(node => node.textContent ?? '').join('');
  const nonEmptyParagraphs = paragraphs.filter(p => (p.textContent ?? '').trim().length > 0);
  const emptyParagraphs = paragraphs.length - nonEmptyParagraphs.length;

  const fontNames: string[] = [];
  const fontSizes: string[] = [];
  for (const run of runs) {
    const rPr = elements(run, W, 'rPr')[0];
    const fonts = rPr ? elements(rPr, W, 'rFonts')[0] : undefined;
    const size = rPr ? elements(rPr, W, 'sz')[0] : undefined;
    const font = fonts?.getAttributeNS(W, 'ascii') ?? fonts?.getAttribute('w:ascii');
    if (font) fontNames.push(font);
    const rawSize = size ? attr(size, 'val') : null;
    if (rawSize && Number.isFinite(Number(rawSize))) fontSizes.push(`${(Number(rawSize) / 2).toLocaleString('ru-RU')} пт`);
  }

  const paragraphBorders = elements(body, W, 'pBdr').length;
  const styleBorders = stylesDoc ? elements(stylesDoc, W, 'pBdr').length : 0;
  const tabs = elements(body, W, 'tab').length;
  const manualBreaks = elements(body, W, 'br').length;
  const pageBreaks = elements(body, W, 'br').filter(el => attr(el, 'type') === 'page').length
    + elements(body, W, 'pageBreakBefore').length;
  const sectionProperties = elements(body, W, 'sectPr');
  const images = elements(body, A, 'blip').length;
  const floatingImages = elements(body, W, 'anchor').length;
  const inlineImages = elements(body, W, 'inline').length;
  const vmlShapes = elements(body, V, 'shape').length;
  const textBoxes = elements(body, W, 'txbxContent').length;
  const contentControls = elements(body, W, 'sdt').length;
  const embeddedObjects = elements(body, W, 'OLEObject').length;
  const charts = Object.keys(parts.zip.files).filter(name => /^word\/charts\/chart\d+\.xml$/i.test(name)).length;
  const diagrams = Object.keys(parts.zip.files).filter(name => /^word\/diagrams\//i.test(name) && !parts.zip.files[name].dir).length;
  const altChunks = elements(body, W, 'altChunk').length;
  const bookmarks = elements(body, W, 'bookmarkStart').length;
  const drawingObjects = elements(body, W, 'drawing').length + elements(body, W, 'pict').length + elements(body, W, 'object').length;
  const hyperlinks = elements(body, W, 'hyperlink').length;
  const revisions = elements(body, W, 'ins').length + elements(body, W, 'del').length;
  const comments = elements(body, W, 'commentRangeStart').length;
  const lists = numberedParagraphs;
  const headingStyles = semanticHeadings;
  const styleCount = stylesDoc ? elements(stylesDoc, W, 'style').length : 0;
  const mediaFiles = Object.keys(parts.zip.files).filter(name => /^word\/media\//i.test(name) && !parts.zip.files[name].dir);
  const headerFiles = Object.keys(parts.zip.files).filter(name => /^word\/header\d*\.xml$/i.test(name));
  const footerFiles = Object.keys(parts.zip.files).filter(name => /^word\/footer\d*\.xml$/i.test(name));
  const footnotes = !!parts.zip.file('word/footnotes.xml');
  const endnotes = !!parts.zip.file('word/endnotes.xml');

  const findings: AnalysisFinding[] = [];
  if (fontNames.length > 0 && new Set(fontNames).size > 1) findings.push({ level: 'warning', title: 'Несколько гарнитур шрифта', detail: `Обнаружено: ${uniqueCounts(fontNames)}. Форматтер сможет унифицировать базовый шрифт, сохранив смысловое выделение.` });
  if (new Set(fontSizes).size > 1) findings.push({ level: 'warning', title: 'Разные размеры шрифта', detail: `Обнаружено: ${uniqueCounts(fontSizes)}.` });
  if (tabs > 0) findings.push({ level: 'warning', title: 'Табуляции внутри текста', detail: `${tabs} табуляций. Часть может быть ручными отступами, часть — элементами таблицы или выравнивания; автоматическое удаление без анализа контекста опасно.` });
  if (emptyParagraphs > 0) findings.push({ level: 'warning', title: 'Пустые абзацы', detail: `${emptyParagraphs} пустых абзацев. Среди них могут быть намеренные интервалы или абзацы-якоря изображений.` });
  if (paragraphBorders > 0 || styleBorders > 0) findings.push({ level: 'warning', title: 'Границы абзацев', detail: `Найдено ${paragraphBorders} границ в абзацах и ${styleBorders} в стилях. Это возможные декоративные линии; границы таблиц учитываются отдельно.` });
  if (images > 0 || mediaFiles.length > 0 || drawingObjects > 0) findings.push({ level: 'review', title: 'Изображения и графические объекты', detail: `В документе: ${images} ссылок на изображения, ${mediaFiles.length} файлов в media, ${drawingObjects} объектов DrawingML/VML, ${vmlShapes} VML-фигур, ${textBoxes} текстовых блоков, ${floatingImages} плавающих и ${inlineImages} встроенных объектов, ${embeddedObjects} OLE-объектов, ${charts} диаграмм и ${diagrams} файлов схем. Автоматически отличить стикер от содержательной схемы нельзя — нужна классификация/просмотр.` });
  if (tables.length > 0) findings.push({ level: 'review', title: 'Таблицы требуют проверки', detail: `${tables.length} таблиц, ${rows.length} строк и ${cells.length} ячеек. На первом этапе фиксируем структуру; оценка ширины, объединений и переполнения будет отдельным модулем.` });
  if (contentControls > 0 || altChunks > 0) findings.push({ level: 'review', title: 'Встроенные и управляемые блоки', detail: `${contentControls} content controls и ${altChunks} altChunk-блоков. Их содержимое и назначение нужно сохранить при преобразовании.` });
  if (revisions > 0 || comments > 0) findings.push({ level: 'review', title: 'Исправления и комментарии', detail: `${revisions} элементов отслеживаемых изменений и ${comments} маркеров комментариев. Их нельзя молча удалять.` });
  if (pageBreaks > 0 || manualBreaks > 0) findings.push({ level: 'info', title: 'Разрывы', detail: `${pageBreaks} явных разрывов страниц/начала со следующей страницы и ${manualBreaks} ручных разрывов строк/страниц. Нужно отличать полезные разрывы от случайных.` });
  if (headingStyles === 0 && outlineHeadings === 0 && nonEmptyParagraphs.length > 0) findings.push({ level: 'review', title: 'Заголовки не размечены структурно', detail: 'Не найдены стили Heading/Заголовок и уровни outlineLvl. Возможные заголовки по визуальным признакам показаны отдельно и не будут автоматически переоформляться без подтверждения.' });
  if (heuristicHeadingCandidates > 0) findings.push({ level: 'review', title: 'Возможные заголовки по оформлению', detail: `Найдено ${heuristicHeadingCandidates} абзацев с признаками заголовка (жирный текст, увеличенный размер или выравнивание по центру). Это только кандидаты: визуальное оформление само по себе не доказывает, что абзац является заголовком.` });
  if (numberedParagraphs > 0) findings.push({ level: 'info', title: 'Нумерованные и маркированные абзацы', detail: `Найдено ${numberedParagraphs} абзацев с прямой или унаследованной нумерацией; уровней списка: ${numberingLevels.size}. Определение конкретного вида маркера будет уточняться по numbering.xml.` });
  if (findings.length === 0) findings.push({ level: 'info', title: 'Явных структурных аномалий не обнаружено', detail: 'Это первичный XML-анализ; визуальная проверка страниц всё равно может выявить проблемы.' });

  const metrics: AnalysisMetric[] = [
    { label: 'Абзацы', value: paragraphs.length, note: `${nonEmptyParagraphs.length} непустых · ${emptyParagraphs} пустых` },
    { label: 'Символы текста', value: text.length },
    { label: 'Таблицы', value: tables.length, note: `${rows.length} строк · ${cells.length} ячеек` },
    { label: 'Графические контейнеры', value: drawingObjects, note: `${mediaFiles.length} файлов изображений · ${vmlShapes} VML-фигур · ${textBoxes} текстовых блоков` },
     { label: 'Абзацы списков', value: lists, note: `${numberingLevels.size} уровней нумерации · учитывается наследование стилей` },
    { label: 'Заголовки по стилям', value: semanticHeadings },
    { label: 'Заголовки по outlineLvl', value: outlineHeadings, note: headingLevels.size ? `Уровни: ${[...headingLevels].sort().join(', ')}` : 'уровни не заданы' },
    { label: 'Кандидаты в заголовки', value: heuristicHeadingCandidates, note: 'Требуют проверки; не считаются подтверждёнными заголовками' },
    { label: 'Стили документа', value: styleCount },
    { label: 'Секции документа', value: sectionProperties.length },
    { label: 'Колонтитулы', value: `${headerFiles.length} верхних · ${footerFiles.length} нижних` },
    { label: 'Сноски', value: `${footnotes ? 'есть' : 'нет'} · концевые: ${endnotes ? 'есть' : 'нет'}` },
    { label: 'Ссылки', value: hyperlinks },
    { label: 'Закладки', value: bookmarks },
    { label: 'Встроенные блоки', value: contentControls + altChunks },
    { label: 'Гарнитуры', value: uniqueCounts(fontNames) },
    { label: 'Размеры шрифта', value: uniqueCounts(fontSizes) },
  ];

  // Relationships are counted independently: a drawing can refer to an image, chart, or other object.
  const relsDoc = parse(await parts.zip.file('word/_rels/document.xml.rels')?.async('string') ?? null);
  const externalLinks = relsDoc ? elements(relsDoc, 'http://schemas.openxmlformats.org/package/2006/relationships', 'Relationship')
    .filter(rel => rel.getAttribute('TargetMode') === 'External').length : 0;
  if (externalLinks > 0) findings.push({ level: 'info', title: 'Внешние связи', detail: `${externalLinks} внешних связей. При обработке важно не ломать ссылки на внешние ресурсы.` });

  return { metrics, findings };
}
