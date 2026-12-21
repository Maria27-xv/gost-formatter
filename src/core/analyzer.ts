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

export async function analyzeDocx(parts: DocxParts): Promise<DocxAnalysis> {
  const doc = parse(parts.documentXml);
  if (!doc) throw new Error('Не удалось прочитать структуру основного документа DOCX.');

  const stylesXml = parts.stylesXml ?? await parts.zip.file('word/styles.xml')?.async('string') ?? null;
  const stylesDoc = parse(stylesXml);
  const body = doc.getElementsByTagNameNS(W, 'body')[0] ?? doc.documentElement;
  const paragraphs = elements(body, W, 'p');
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
  const lists = paragraphs.filter(p => elements(p, W, 'numPr').length > 0).length;
  const headingStyles = paragraphs.filter(p => {
    const pPr = elements(p, W, 'pPr')[0];
    const pStyle = pPr ? elements(pPr, W, 'pStyle')[0] : undefined;
    const id = pStyle ? attr(pStyle, 'val') ?? '' : '';
    return /heading|заголовок|title/i.test(id);
  }).length;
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
  if (headingStyles === 0 && nonEmptyParagraphs.length > 0) findings.push({ level: 'review', title: 'Заголовки не размечены стилями', detail: 'Не найдены абзацы со стилями Heading/Заголовок. Позже добавим распознавание заголовков по структуре и визуальным признакам.' });
  if (findings.length === 0) findings.push({ level: 'info', title: 'Явных структурных аномалий не обнаружено', detail: 'Это первичный XML-анализ; визуальная проверка страниц всё равно может выявить проблемы.' });

  const metrics: AnalysisMetric[] = [
    { label: 'Абзацы', value: paragraphs.length, note: `${nonEmptyParagraphs.length} непустых · ${emptyParagraphs} пустых` },
    { label: 'Символы текста', value: text.length },
    { label: 'Таблицы', value: tables.length, note: `${rows.length} строк · ${cells.length} ячеек` },
    { label: 'Графические контейнеры', value: drawingObjects, note: `${mediaFiles.length} файлов изображений · ${vmlShapes} VML-фигур · ${textBoxes} текстовых блоков` },
    { label: 'Списки', value: lists },
    { label: 'Распознанные стили заголовков', value: headingStyles },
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
