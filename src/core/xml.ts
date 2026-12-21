export const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

export function parseXml(xml: string): Document {
  const parser = new DOMParser();
  const doc = parser.parseFromString(xml, 'application/xml');
  const error = doc.querySelector('parsererror');
  if (error) {
    throw new Error('Не удалось разобрать XML: ' + error.textContent);
  }
  return doc;
}

export function serializeXml(doc: Document): string {
  const serializer = new XMLSerializer();
  let xml = serializer.serializeToString(doc);
  // Убеждаемся, что корневой элемент содержит объявление xmlns:w
  if (!xml.includes('xmlns:w=')) {
    xml = xml.replace(/(<[^>]+)(>)/, `$1 xmlns:w="${W_NS}"$2`);
  }
  return xml;
}

export function findW(parent: ParentNode, localName: string): Element | null {
  const nodes = parent.querySelectorAll(`*|${localName}`);
  for (const node of Array.from(nodes)) {
    if (node.namespaceURI === W_NS) return node;
  }
  return null;
}

export function findAllW(parent: ParentNode, localName: string): Element[] {
  const result: Element[] = [];
  const nodes = parent.querySelectorAll(`*|${localName}`);
  for (const node of Array.from(nodes)) {
    if (node.namespaceURI === W_NS) result.push(node);
  }
  return result;
}

export function createW(doc: Document, localName: string): Element {
  return doc.createElementNS(W_NS, `w:${localName}`);
}

export function setWAttr(el: Element, name: string, value: string): void {
  el.setAttributeNS(W_NS, `w:${name}`, value);
}

export function getWAttr(el: Element, name: string): string | null {
  return el.getAttributeNS(W_NS, name) ?? el.getAttribute(`w:${name}`);
}

// Точный порядок дочерних элементов по схеме OOXML
const PPR_ORDER = [
  'pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl',
  'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens',
  'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN',
  'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind', 'contextualSpacing',
  'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment',
  'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange',
];

const SECTPR_ORDER = [
  'headerReference', 'footerReference', 'footnotePr', 'endnotePr', 'type',
  'pgSz', 'pgMar', 'paperSrc', 'pgBorders', 'lnNumType', 'pgNumType', 'cols',
  'formProt', 'vAlign', 'noEndnote', 'titlePg', 'textDirection', 'bidi',
  'rtlGutter', 'docGrid', 'printerSettings', 'sectPrChange',
];

const TBLPR_ORDER = [
  'tblStyle', 'tblpPr', 'tblOverlap', 'bidiVisual', 'tblStyleRowBandSize',
  'tblStyleColBandSize', 'tblW', 'jc', 'tblCellSpacing', 'tblInd', 'tblBorders',
  'shd', 'tblLayout', 'tblCellMar', 'tblLook', 'tblCaption', 'tblDescription',
];

const TCPR_ORDER = [
  'cnfStyle', 'tcW', 'gridSpan', 'hMerge', 'vMerge', 'tcBorders', 'shd',
  'noWrap', 'tcMar', 'textDirection', 'tcFitText', 'vAlign', 'hideMark',
];

const RPR_ORDER = [
  'rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike',
  'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid',
  'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz',
  'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign',
  'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath',
];

function insertOrdered(parent: Element, child: Element, order: string[]): void {
  const idx = order.indexOf(child.localName);
  if (idx === -1) {
    parent.appendChild(child);
    return;
  }
  const children = Array.from(parent.children);
  const next = children.find(c => {
    const cIdx = order.indexOf(c.localName);
    return cIdx !== -1 && cIdx > idx;
  });
  if (next) parent.insertBefore(child, next);
  else parent.appendChild(child);
}

export function ensureW(parent: Element, localName: string): Element {
  const existing = findW(parent, localName);
  if (existing) return existing;
  const el = createW(parent.ownerDocument, localName);

  switch (parent.localName) {
    case 'pPr':
      insertOrdered(parent, el, PPR_ORDER);
      break;
    case 'sectPr':
      insertOrdered(parent, el, SECTPR_ORDER);
      break;
    case 'tblPr':
      insertOrdered(parent, el, TBLPR_ORDER);
      break;
    case 'tcPr':
      insertOrdered(parent, el, TCPR_ORDER);
      break;
    case 'rPr':
      insertOrdered(parent, el, RPR_ORDER);
      break;
    default:
      parent.appendChild(el);
  }
  return el;
}