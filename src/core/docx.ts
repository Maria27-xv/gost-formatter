import JSZip from 'jszip';

export interface DocxParts {
  zip: JSZip;
  stylesXml: string | null;
  documentXml: string;
  settingsXml: string | null;
  numberingXml: string | null;
}

const W_NS =
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const R_NS =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const REL_NS =
  'http://schemas.openxmlformats.org/package/2006/relationships';

const CT_NS =
  'http://schemas.openxmlformats.org/package/2006/content-types';

const OFFICE_REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const GENERATED_DIR = 'gost_generated';
const PAGE_FIELD_BOOKMARK = 'GOST_PAGE_NUMBER_FIELD';

type HeaderFooterKind = 'hdr' | 'ftr';
type ReferenceType = 'default' | 'first';

interface PartRelationship {
  id: string;
  target: string;
  external: boolean;
}

export async function readDocx(file: File): Promise<DocxParts> {
  const zip = await JSZip.loadAsync(file);
  const documentFile = zip.file('word/document.xml');

  if (!documentFile) {
    throw new Error(
      'Файл не похож на DOCX: отсутствует word/document.xml',
    );
  }

  return {
    zip,
    documentXml: await documentFile.async('string'),
    stylesXml:
      await zip.file('word/styles.xml')?.async('string') ?? null,
    settingsXml:
      await zip.file('word/settings.xml')?.async('string') ?? null,
    numberingXml:
      await zip.file('word/numbering.xml')?.async('string') ?? null,
  };
}

export async function writeDocx(
  parts: DocxParts,
  overrides: {
    stylesXml?: string;
    documentXml?: string;
    settingsXml?: string;
    numberingXml?: string;
    pageNumbers?: boolean;
    pageNumberPosition?: 'top' | 'bottom';
    hasTitlePage?: boolean;
  },
): Promise<Blob> {
  const zip = parts.zip;

  if (overrides.stylesXml !== undefined) {
    zip.file('word/styles.xml', overrides.stylesXml);
  }

  if (overrides.documentXml !== undefined) {
    zip.file('word/document.xml', overrides.documentXml);
  }

  if (overrides.settingsXml !== undefined) {
    zip.file('word/settings.xml', overrides.settingsXml);
  }

  if (overrides.numberingXml !== undefined) {
    zip.file('word/numbering.xml', overrides.numberingXml);
  }

  await removeGeneratedPageNumbers(zip);
  await cleanHeaderFooterParts(zip);

  if (overrides.pageNumbers) {
    await configurePageNumbers(
      zip,
      overrides.pageNumberPosition ?? 'bottom',
      overrides.hasTitlePage ?? false,
    );
  }

  return zip.generateAsync({
    type: 'blob',
    mimeType:
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
}

function parseXml(xml: string): Document {
  const doc = new DOMParser().parseFromString(
    xml,
    'application/xml',
  );

  if (doc.getElementsByTagName('parsererror').length > 0) {
    throw new Error('Не удалось прочитать XML внутри DOCX.');
  }

  return doc;
}

function serializeXml(doc: Document): string {
  return new XMLSerializer().serializeToString(doc);
}

function getRelationshipId(element: Element): string | null {
  return element.getAttributeNS(R_NS, 'id');
}

function getReference(
  sectPr: Element,
  kind: HeaderFooterKind,
  type: ReferenceType,
): Element | undefined {
  const tag = kind === 'hdr'
    ? 'headerReference'
    : 'footerReference';

  return Array.from(sectPr.children).find(
    ref =>
      ref.namespaceURI === W_NS &&
      ref.localName === tag &&
      ref.getAttributeNS(W_NS, 'type') === type,
  );
}

function nextRelId(doc: Document): string {
  let max = 0;

  for (const rel of Array.from(
    doc.getElementsByTagNameNS(REL_NS, 'Relationship'),
  )) {
    const match = /^rId(\d+)$/.exec(
      rel.getAttribute('Id') ?? '',
    );

    if (match) {
      max = Math.max(max, Number(match[1]));
    }
  }

  return `rId${max + 1}`;
}

function resolveWordTarget(target: string): string {
  const normalized = target.replace(/\\/g, '/');

  if (normalized.startsWith('/')) {
    return normalized.slice(1);
  }

  const parts = ['word'];

  for (const part of normalized.split('/')) {
    if (!part || part === '.') continue;

    if (part === '..') {
      parts.pop();
    } else {
      parts.push(part);
    }
  }

  return parts.join('/');
}

function findRelationship(
  relsDoc: Document,
  id: string,
): Element | undefined {
  return Array.from(
    relsDoc.getElementsByTagNameNS(REL_NS, 'Relationship'),
  ).find(rel => rel.getAttribute('Id') === id);
}

function getRelationship(
  relsDoc: Document,
  id: string,
): PartRelationship | null {
  const rel = findRelationship(relsDoc, id);
  if (!rel) return null;

  const target = rel.getAttribute('Target');
  if (!target) return null;

  return {
    id,
    target,
    external: rel.getAttribute('TargetMode') === 'External',
  };
}

function insertReferenceInSchemaOrder(
  sectPr: Element,
  reference: Element,
  kind: HeaderFooterKind,
): void {
  const children = Array.from(sectPr.children);

  const headerReferences = children.filter(
    child =>
      child.namespaceURI === W_NS &&
      child.localName === 'headerReference',
  );

  const footerReferences = children.filter(
    child =>
      child.namespaceURI === W_NS &&
      child.localName === 'footerReference',
  );

  if (kind === 'hdr') {
    const firstFooter = footerReferences[0];

    if (firstFooter) {
      sectPr.insertBefore(reference, firstFooter);
      return;
    }

    const firstNonReference = children.find(
      child =>
        child.localName !== 'headerReference' &&
        child.localName !== 'footerReference',
    );

    sectPr.insertBefore(reference, firstNonReference ?? null);
    return;
  }

  const lastReference =
    footerReferences[footerReferences.length - 1] ??
    headerReferences[headerReferences.length - 1];

  if (lastReference) {
    sectPr.insertBefore(reference, lastReference.nextSibling);
    return;
  }

  const firstNonReference = children.find(
    child =>
      child.localName !== 'headerReference' &&
      child.localName !== 'footerReference',
  );

  sectPr.insertBefore(reference, firstNonReference ?? null);
}

function makeReference(
  doc: Document,
  kind: HeaderFooterKind,
  type: ReferenceType,
  relationshipId: string,
): Element {
  const reference = doc.createElementNS(
    W_NS,
    kind === 'hdr'
      ? 'w:headerReference'
      : 'w:footerReference',
  );

  reference.setAttributeNS(W_NS, 'w:type', type);
  reference.setAttributeNS(R_NS, 'r:id', relationshipId);

  return reference;
}

function emptyHeaderFooter(kind: HeaderFooterKind): Document {
  const doc = document.implementation.createDocument(
    W_NS,
    kind === 'hdr' ? 'w:hdr' : 'w:ftr',
  );

  doc.documentElement.setAttributeNS(
    'http://www.w3.org/2000/xmlns/',
    'xmlns:w',
    W_NS,
  );

  doc.documentElement.appendChild(
    doc.createElementNS(W_NS, 'w:p'),
  );

  return doc;
}

function createPageFieldRun(
  doc: Document,
  child: Element,
): Element {
  const run = doc.createElementNS(W_NS, 'w:r');
  const rPr = doc.createElementNS(W_NS, 'w:rPr');

  const fonts = doc.createElementNS(W_NS, 'w:rFonts');
  fonts.setAttributeNS(W_NS, 'w:ascii', 'Times New Roman');
  fonts.setAttributeNS(W_NS, 'w:hAnsi', 'Times New Roman');
  rPr.appendChild(fonts);

  const size = doc.createElementNS(W_NS, 'w:sz');
  size.setAttributeNS(W_NS, 'w:val', '28');
  rPr.appendChild(size);

  run.appendChild(rPr);
  run.appendChild(child);

  return run;
}

function pageFieldParagraph(doc: Document): Element {
  const paragraph = doc.createElementNS(W_NS, 'w:p');
  const pPr = doc.createElementNS(W_NS, 'w:pPr');

  const spacing = doc.createElementNS(W_NS, 'w:spacing');
  spacing.setAttributeNS(W_NS, 'w:before', '0');
  spacing.setAttributeNS(W_NS, 'w:after', '0');
  pPr.appendChild(spacing);

  const jc = doc.createElementNS(W_NS, 'w:jc');
  jc.setAttributeNS(W_NS, 'w:val', 'center');
  pPr.appendChild(jc);

  paragraph.appendChild(pPr);

  const bookmarkStart = doc.createElementNS(
    W_NS,
    'w:bookmarkStart',
  );

  bookmarkStart.setAttributeNS(W_NS, 'w:id', '987654');
  bookmarkStart.setAttributeNS(
    W_NS,
    'w:name',
    PAGE_FIELD_BOOKMARK,
  );

  paragraph.appendChild(bookmarkStart);

  const begin = doc.createElementNS(W_NS, 'w:fldChar');
  begin.setAttributeNS(W_NS, 'w:fldCharType', 'begin');
  paragraph.appendChild(createPageFieldRun(doc, begin));

  const instruction = doc.createElementNS(W_NS, 'w:instrText');
  instruction.setAttribute('xml:space', 'preserve');
  instruction.textContent = ' PAGE ';
  paragraph.appendChild(createPageFieldRun(doc, instruction));

  const separate = doc.createElementNS(W_NS, 'w:fldChar');
  separate.setAttributeNS(W_NS, 'w:fldCharType', 'separate');
  paragraph.appendChild(createPageFieldRun(doc, separate));

  const text = doc.createElementNS(W_NS, 'w:t');
  text.textContent = '1';
  paragraph.appendChild(createPageFieldRun(doc, text));

  const end = doc.createElementNS(W_NS, 'w:fldChar');
  end.setAttributeNS(W_NS, 'w:fldCharType', 'end');
  paragraph.appendChild(createPageFieldRun(doc, end));

  const bookmarkEnd = doc.createElementNS(
    W_NS,
    'w:bookmarkEnd',
  );

  bookmarkEnd.setAttributeNS(W_NS, 'w:id', '987654');
  paragraph.appendChild(bookmarkEnd);

  return paragraph;
}

function removeOwnPageField(doc: Document): boolean {
  let changed = false;

  const bookmarks = Array.from(
    doc.getElementsByTagNameNS(W_NS, 'bookmarkStart'),
  ).filter(
    bookmark =>
      bookmark.getAttributeNS(W_NS, 'name') === PAGE_FIELD_BOOKMARK,
  );

  for (const bookmark of bookmarks) {
    let parent = bookmark.parentElement;

    while (parent && parent.localName !== 'p') {
      parent = parent.parentElement;
    }

    if (parent?.parentNode) {
      parent.parentNode.removeChild(parent);
      changed = true;
    }
  }

  return changed;
}

function normalizeHeaderFooterText(value: string): string {
  return value
    .replace(/\u00a0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLocaleLowerCase('ru-RU');
}

function isServiceParagraph(paragraph: Element): boolean {
  const text = normalizeHeaderFooterText(
    Array.from(
      paragraph.getElementsByTagNameNS(W_NS, 't'),
    )
      .map(node => node.textContent ?? '')
      .join(' '),
  );

  if (!text) return false;

  return (
    /черновик/i.test(text) ||
    /не\s+для\s+печати/i.test(text) ||
    /конфиденц/i.test(text) ||
    /конфеденц/i.test(text) ||
    /страница\s*\?{2,}/i.test(text)
  );
}

function removeServiceParagraphs(doc: Document): boolean {
  let changed = false;

  const paragraphs = Array.from(
    doc.getElementsByTagNameNS(W_NS, 'p'),
  );

  for (const paragraph of paragraphs) {
    if (!isServiceParagraph(paragraph)) continue;

    paragraph.parentNode?.removeChild(paragraph);
    changed = true;
  }

  return changed;
}

async function cleanHeaderFooterParts(
  zip: JSZip,
): Promise<void> {
  const partNames = Object.keys(zip.files).filter(
    name =>
      /^word\/(?:header|footer)[^/]*\.xml$/i.test(name) &&
      !zip.files[name].dir,
  );

  for (const name of partNames) {
    try {
      const file = zip.file(name);
      if (!file) continue;

      const doc = parseXml(await file.async('string'));

      const changed = removeServiceParagraphs(doc);

      if (changed) {
        zip.file(name, serializeXml(doc));
      }
    } catch {
      // Неизвестную или повреждённую часть не изменяем.
    }
  }
}

async function removeGeneratedPageNumbers(
  zip: JSZip,
): Promise<void> {
  const partNames = Object.keys(zip.files).filter(
    name =>
      /^word\/(?:header|footer)[^/]*\.xml$/i.test(name) &&
      !zip.files[name].dir,
  );

  for (const name of partNames) {
    try {
      const file = zip.file(name);
      if (!file) continue;

      const doc = parseXml(await file.async('string'));

      if (removeOwnPageField(doc)) {
        zip.file(name, serializeXml(doc));
      }
    } catch {
      // Неизвестную или повреждённую часть не изменяем.
    }
  }
}

async function ensureContentType(
  zip: JSZip,
  path: string,
  contentType: string,
): Promise<void> {
  const file = zip.file('[Content_Types].xml');

  if (!file) {
    throw new Error('Отсутствует [Content_Types].xml.');
  }

  const doc = parseXml(await file.async('string'));

  const exists = Array.from(
    doc.getElementsByTagNameNS(CT_NS, 'Override'),
  ).some(
    element => element.getAttribute('PartName') === `/${path}`,
  );

  if (!exists) {
    const override = doc.createElementNS(CT_NS, 'Override');

    override.setAttribute('PartName', `/${path}`);
    override.setAttribute('ContentType', contentType);

    doc.documentElement.appendChild(override);
  }

  zip.file('[Content_Types].xml', serializeXml(doc));
}

async function createNewHeaderFooter(
  zip: JSZip,
  relsDoc: Document,
  kind: HeaderFooterKind,
  sectionIndex: number,
): Promise<string> {
  const prefix = kind === 'hdr' ? 'header' : 'footer';
  const name = `${prefix}_gost_${sectionIndex + 1}.xml`;
  const target = `${GENERATED_DIR}/${name}`;
  const path = `word/${target}`;

  const doc = emptyHeaderFooter(kind);
  zip.file(path, serializeXml(doc));

  const contentType =
    `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind === 'hdr' ? 'header' : 'footer'}+xml`;

  await ensureContentType(zip, path, contentType);

  const rel = relsDoc.createElementNS(REL_NS, 'Relationship');
  const id = nextRelId(relsDoc);

  rel.setAttribute('Id', id);
  rel.setAttribute(
    'Type',
    `${OFFICE_REL}/${kind === 'hdr' ? 'header' : 'footer'}`,
  );
  rel.setAttribute('Target', target);

  relsDoc.documentElement.appendChild(rel);

  return id;
}

async function ensureSectionReference(
  zip: JSZip,
  relsDoc: Document,
  documentDoc: Document,
  sectPr: Element,
  kind: HeaderFooterKind,
  type: ReferenceType,
  sectionIndex: number,
): Promise<PartRelationship> {
  const existingReference = getReference(sectPr, kind, type);
  const existingId = existingReference
    ? getRelationshipId(existingReference)
    : null;

  if (existingId) {
    const relationship = getRelationship(relsDoc, existingId);

    if (relationship && !relationship.external) {
      return relationship;
    }
  }

  const id = await createNewHeaderFooter(
    zip,
    relsDoc,
    kind,
    sectionIndex,
  );

  const reference = makeReference(
    documentDoc,
    kind,
    type,
    id,
  );

  if (existingReference) {
    sectPr.replaceChild(reference, existingReference);
  } else {
    insertReferenceInSchemaOrder(sectPr, reference, kind);
  }

  const relationship = getRelationship(relsDoc, id);

  if (!relationship) {
    throw new Error('Не удалось создать связь с колонтитулом.');
  }

  return relationship;
}

async function appendPageNumberToPart(
  zip: JSZip,
  relationship: PartRelationship,
  kind: HeaderFooterKind,
): Promise<void> {
  if (relationship.external) return;

  const path = resolveWordTarget(relationship.target);
  const file = zip.file(path);

  if (!file) {
    throw new Error(
      `Не найден файл колонтитула: ${path}`,
    );
  }

  const doc = parseXml(await file.async('string'));
  const expectedRoot = kind === 'hdr' ? 'hdr' : 'ftr';

  if (
    doc.documentElement.namespaceURI !== W_NS ||
    doc.documentElement.localName !== expectedRoot
  ) {
    throw new Error(
      `Некорректная структура колонтитула: ${path}`,
    );
  }

  removeOwnPageField(doc);

  doc.documentElement.appendChild(pageFieldParagraph(doc));

  zip.file(path, serializeXml(doc));
}

function ensureTitlePageElement(
  sectPr: Element,
  doc: Document,
): void {
  const exists = Array.from(sectPr.children).some(
    element =>
      element.namespaceURI === W_NS &&
      element.localName === 'titlePg',
  );

  if (exists) return;

  const titlePg = doc.createElementNS(W_NS, 'w:titlePg');

  const followingElement = Array.from(sectPr.children).find(
    element =>
      element.namespaceURI === W_NS &&
      [
        'textDirection',
        'bidi',
        'rtlGutter',
        'docGrid',
      ].includes(element.localName),
  );

  sectPr.insertBefore(titlePg, followingElement ?? null);
}

async function configurePageNumbers(
  zip: JSZip,
  position: 'top' | 'bottom',
  hasTitlePage: boolean,
): Promise<void> {
  const kind: HeaderFooterKind =
    position === 'top' ? 'hdr' : 'ftr';

  const relsPath = 'word/_rels/document.xml.rels';

  const relsXml =
    await zip.file(relsPath)?.async('string') ??
    `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="${REL_NS}"></Relationships>`;

  const relsDoc = parseXml(relsXml);

  const documentFile = zip.file('word/document.xml');

  if (!documentFile) {
    throw new Error('Отсутствует word/document.xml.');
  }

  const doc = parseXml(await documentFile.async('string'));

  const sections = Array.from(
    doc.getElementsByTagNameNS(W_NS, 'sectPr'),
  );

  if (sections.length === 0) {
    throw new Error('В документе отсутствуют секции.');
  }

  const processedParts = new Set<string>();

  for (let i = 0; i < sections.length; i++) {
    const sectPr = sections[i];

    const defaultRelationship = await ensureSectionReference(
      zip,
      relsDoc,
      doc,
      sectPr,
      kind,
      'default',
      i,
    );

    const defaultPath = resolveWordTarget(
      defaultRelationship.target,
    );

    if (!processedParts.has(defaultPath)) {
      await appendPageNumberToPart(
        zip,
        defaultRelationship,
        kind,
      );

      processedParts.add(defaultPath);
    }

    if (hasTitlePage && i === 0) {
      ensureTitlePageElement(sectPr, doc);
    }
  }

  zip.file(relsPath, serializeXml(relsDoc));
  zip.file('word/document.xml', serializeXml(doc));
}