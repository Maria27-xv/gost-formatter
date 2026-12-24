export const W_NS =
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/**
 * Порядок элементов в основных OOXML-структурах.
 * Нужен для корректной вставки новых элементов.
 */
const CHILD_ORDER: Record<string, string[]> = {
  pPr: [
    'pStyle',
    'keepNext',
    'keepLines',
    'pageBreakBefore',
    'framePr',
    'widowControl',
    'numPr',
    'suppressLineNumbers',
    'pBdr',
    'shd',
    'tabs',
    'suppressAutoHyphens',
    'kinsoku',
    'wordWrap',
    'overflowPunct',
    'topLinePunct',
    'autoSpaceDE',
    'autoSpaceDN',
    'bidi',
    'adjustRightInd',
    'snapToGrid',
    'spacing',
    'ind',
    'contextualSpacing',
    'mirrorIndents',
    'suppressOverlap',
    'jc',
    'textDirection',
    'textAlignment',
    'textboxTightWrap',
    'outlineLvl',
    'divId',
    'cnfStyle',
    'rPr',
    'sectPr',
    'pPrChange',
  ],

  rPr: [
    'rStyle',
    'rFonts',
    'b',
    'bCs',
    'i',
    'iCs',
    'caps',
    'smallCaps',
    'strike',
    'dstrike',
    'outline',
    'shadow',
    'emboss',
    'imprint',
    'noProof',
    'snapToGrid',
    'vanish',
    'webHidden',
    'color',
    'spacing',
    'w',
    'kern',
    'position',
    'sz',
    'szCs',
    'highlight',
    'u',
    'effect',
    'bdr',
    'shd',
    'fitText',
    'vertAlign',
    'rtl',
    'cs',
    'em',
    'lang',
    'eastAsianLayout',
    'specVanish',
    'oMath',
    'rPrChange',
  ],

  sectPr: [
    'headerReference',
    'footerReference',
    'footnotePr',
    'endnotePr',
    'type',
    'pgSz',
    'pgMar',
    'paperSrc',
    'pgBorders',
    'lnNumType',
    'pgNumType',
    'cols',
    'formProt',
    'vAlign',
    'noEndnote',
    'titlePg',
    'textDirection',
    'bidi',
    'rtlGutter',
    'docGrid',
    'printerSettings',
    'sectPrChange',
  ],

  tblPr: [
    'tblStyle',
    'tblpPr',
    'tblOverlap',
    'bidiVisual',
    'tblStyleRowBandSize',
    'tblStyleColBandSize',
    'tblW',
    'jc',
    'tblCellSpacing',
    'tblInd',
    'tblBorders',
    'shd',
    'tblLayout',
    'tblCellMar',
    'tblLook',
    'tblCaption',
    'tblDescription',
    'tblPrChange',
  ],

  tblGrid: [],

  tcPr: [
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
    'headers',
    'cellIns',
    'cellDel',
    'cellMerge',
    'tcPrChange',
  ],

  trPr: [
    'cnfStyle',
    'divId',
    'gridBefore',
    'gridAfter',
    'wBefore',
    'wAfter',
    'cantSplit',
    'trHeight',
    'tblHeader',
    'tblCellSpacing',
    'jc',
    'hidden',
    'ins',
    'del',
    'trPrChange',
  ],

  tblBorders: [
    'top',
    'left',
    'bottom',
    'right',
    'insideH',
    'insideV',
    'start',
    'end',
  ],

  tblCellMar: [
    'top',
    'left',
    'bottom',
    'right',
    'start',
    'end',
  ],

  pBdr: [
    'top',
    'left',
    'bottom',
    'right',
    'between',
    'bar',
  ],

  rFonts: [],
  spacing: [],
  ind: [],
  pgMar: [],
  pgSz: [],
};

/**
 * Разбирает XML-документ.
 */
export function parseXml(xml: string): Document {
  const parser = new DOMParser();

  const doc = parser.parseFromString(
    xml,
    'application/xml',
  );

  const errors = doc.getElementsByTagName('parsererror');

  if (errors.length > 0) {
    throw new Error(
      'Не удалось разобрать XML: ' +
        (errors[0].textContent ?? 'неизвестная ошибка'),
    );
  }

  return doc;
}

/**
 * Сериализует XML-документ.
 *
 * XMLSerializer самостоятельно сохраняет пространства имён.
 * Не дописываем xmlns вручную.
 */
export function serializeXml(doc: Document): string {
  return new XMLSerializer().serializeToString(doc);
}

/**
 * Ищет первый элемент WordprocessingML среди потомков.
 */
export function findW(
  parent: ParentNode,
  localName: string,
): Element | null {
  const elements = getDescendants(parent);

  for (const element of elements) {
    if (
      element.namespaceURI === W_NS &&
      element.localName === localName
    ) {
      return element;
    }
  }

  return null;
}

/**
 * Возвращает все элементы WordprocessingML среди потомков.
 */
export function findAllW(
  parent: ParentNode,
  localName: string,
): Element[] {
  return getDescendants(parent).filter(
    element =>
      element.namespaceURI === W_NS &&
      element.localName === localName,
  );
}

/**
 * Получает потомков без включения самого parent.
 */
function getDescendants(parent: ParentNode): Element[] {
  if (
    parent instanceof Document ||
    parent instanceof Element
  ) {
    const result: Element[] = [];
    const elements = parent.getElementsByTagNameNS('*', '*');

    for (let i = 0; i < elements.length; i++) {
      result.push(elements[i]);
    }

    return result;
  }

  const result: Element[] = [];

  const walker = document.createTreeWalker(
    parent,
    NodeFilter.SHOW_ELEMENT,
  );

  let current = walker.nextNode();

  while (current) {
    if (current instanceof Element) {
      result.push(current);
    }

    current = walker.nextNode();
  }

  return result;
}

/**
 * Создаёт элемент WordprocessingML.
 */
export function createW(
  doc: Document,
  localName: string,
): Element {
  return doc.createElementNS(
    W_NS,
    `w:${localName}`,
  );
}

/**
 * Устанавливает атрибут пространства имён WordprocessingML.
 */
export function setWAttr(
  element: Element,
  name: string,
  value: string,
): void {
  element.setAttributeNS(
    W_NS,
    `w:${name}`,
    value,
  );
}

/**
 * Получает атрибут WordprocessingML.
 */
export function getWAttr(
  element: Element,
  name: string,
): string | null {
  const value = element.getAttributeNS(W_NS, name);

  if (value !== null && value !== '') {
    return value;
  }

  const prefixedValue = element.getAttribute(`w:${name}`);

  return prefixedValue || null;
}

/**
 * Ищет только непосредственного дочернего элемента.
 */
function findDirectW(
  parent: Element,
  localName: string,
): Element | null {
  for (const child of Array.from(parent.children)) {
    if (
      child.namespaceURI === W_NS &&
      child.localName === localName
    ) {
      return child;
    }
  }

  return null;
}

/**
 * Возвращает непосредственных дочерних элементов.
 */
export function findDirectAllW(
  parent: Element,
  localName: string,
): Element[] {
  return Array.from(parent.children).filter(
    child =>
      child.namespaceURI === W_NS &&
      child.localName === localName,
  );
}

/**
 * Вставляет элемент с учётом порядка OOXML.
 */
function insertOrdered(
  parent: Element,
  child: Element,
  order: string[],
): void {
  const childIndex = order.indexOf(child.localName);

  if (childIndex === -1) {
    parent.appendChild(child);
    return;
  }

  for (const existing of Array.from(parent.children)) {
    if (existing.namespaceURI !== W_NS) {
      continue;
    }

    const existingIndex = order.indexOf(existing.localName);

    if (
      existingIndex !== -1 &&
      existingIndex > childIndex
    ) {
      parent.insertBefore(child, existing);
      return;
    }
  }

  parent.appendChild(child);
}

/**
 * Обеспечивает наличие непосредственного дочернего элемента.
 */
export function ensureW(
  parent: Element,
  localName: string,
): Element {
  const existing = findDirectW(parent, localName);

  if (existing) {
    return existing;
  }

  const child = createW(
    parent.ownerDocument,
    localName,
  );

  const order = CHILD_ORDER[parent.localName];

  if (order) {
    insertOrdered(parent, child, order);
  } else {
    parent.appendChild(child);
  }

  return child;
}