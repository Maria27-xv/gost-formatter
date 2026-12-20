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
  return serializer.serializeToString(doc);
}

// Поиск элемента по локальному имени в namespace w:
export function findW(parent: ParentNode, localName: string): Element | null {
  const nodes = parent.querySelectorAll(`*|${localName}`);
  for (const node of Array.from(nodes)) {
    if (node.namespaceURI === W_NS) return node;
  }
  return null;
}

// Все элементы с локальным именем в namespace w:
export function findAllW(parent: ParentNode, localName: string): Element[] {
  const result: Element[] = [];
  const nodes = parent.querySelectorAll(`*|${localName}`);
  for (const node of Array.from(nodes)) {
    if (node.namespaceURI === W_NS) result.push(node);
  }
  return result;
}

// Создать элемент w:localName
export function createW(doc: Document, localName: string): Element {
  return doc.createElementNS(W_NS, `w:${localName}`);
}

// Получить или создать дочерний элемент w:localName
export function ensureW(parent: Element, localName: string): Element {
  const existing = findW(parent, localName);
  if (existing) return existing;
  const doc = parent.ownerDocument;
  const el = createW(doc, localName);
  parent.appendChild(el);
  return el;
}

// Установить атрибут w:name
export function setWAttr(el: Element, name: string, value: string): void {
  el.setAttributeNS(W_NS, `w:${name}`, value);
}

export function getWAttr(el: Element, name: string): string | null {
  return el.getAttributeNS(W_NS, name) ?? el.getAttribute(`w:${name}`);
}