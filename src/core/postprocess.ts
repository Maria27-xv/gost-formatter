import { parseXml, serializeXml, setWAttr, createW, W_NS, findW } from './xml';
import { ptToHalfPoints } from '../utils/twips';
import type { Preset, TransformOptions } from '../presets/types';

export function postprocess(
  documentXml: string,
  preset: Preset,
  options: TransformOptions,
): string {
  const doc = parseXml(documentXml);
  const body = doc.querySelector('*|body') ?? doc.documentElement;

  if (options.addLetterhead && options.organizationName.trim()) {
    prependLetterhead(doc, body, options);
  }

  if (options.addTitlePage) {
    prependTitlePage(doc, body, options, preset);
  }

  return serializeXml(doc);
}

function makeParagraph(doc: Document, text: string, opts?: {
  align?: 'center' | 'right' | 'left' | 'both';
  bold?: boolean;
  sizePt?: number;
  spaceBefore?: number;
  spaceAfter?: number;
  pageBreakBefore?: boolean;
  noFirstLineIndent?: boolean;
}): Element {
  const p = createW(doc, 'p');
  const pPr = createW(doc, 'pPr');

  if (opts?.pageBreakBefore) {
    const pb = createW(doc, 'pageBreakBefore');
    pPr.appendChild(pb);
  }

  if (opts?.noFirstLineIndent) {
    const ind = createW(doc, 'ind');
    setWAttr(ind, 'firstLine', '0');
    pPr.appendChild(ind);
  }

  const spacing = createW(doc, 'spacing');
  if (opts?.spaceBefore !== undefined) setWAttr(spacing, 'before', String(opts.spaceBefore));
  if (opts?.spaceAfter !== undefined) setWAttr(spacing, 'after', String(opts.spaceAfter));
  pPr.appendChild(spacing);

  if (opts?.align) {
    const jc = createW(doc, 'jc');
    setWAttr(jc, 'val', opts.align);
    pPr.appendChild(jc);
  }

  p.appendChild(pPr);

  const r = createW(doc, 'r');
  const rPr = createW(doc, 'rPr');
  if (opts?.bold) {
    const b = createW(doc, 'b');
    rPr.appendChild(b);
  }
  if (opts?.sizePt) {
    const sz = createW(doc, 'sz');
    setWAttr(sz, 'val', String(ptToHalfPoints(opts.sizePt)));
    rPr.appendChild(sz);
    const szCs = createW(doc, 'szCs');
    setWAttr(szCs, 'val', String(ptToHalfPoints(opts.sizePt)));
    rPr.appendChild(szCs);
  }
  r.appendChild(rPr);

  const t = createW(doc, 't');
  t.textContent = text;
  r.appendChild(t);
  p.appendChild(r);

  return p;
}

function prependLetterhead(doc: Document, body: Element, options: TransformOptions): void {
  const org = makeParagraph(doc, options.organizationName, {
    align: 'center',
    bold: true,
    sizePt: 14,
    spaceAfter: 240,
    noFirstLineIndent: true,
  });
  body.insertBefore(org, body.firstChild);
}

function prependTitlePage(
  doc: Document,
  body: Element,
  options: TransformOptions,
  preset: Preset,
): void {
  const nodes: Element[] = [];

  for (let i = 0; i < 3; i++) nodes.push(makeParagraph(doc, '', { noFirstLineIndent: true }));

  nodes.push(makeParagraph(doc, options.organizationName, {
    align: 'center',
    bold: true,
    sizePt: preset.fontSizePt,
    noFirstLineIndent: true,
  }));

  for (let i = 0; i < 5; i++) nodes.push(makeParagraph(doc, '', { noFirstLineIndent: true }));

  if (options.documentType.trim()) {
    nodes.push(makeParagraph(doc, options.documentType, {
      align: 'center',
      bold: true,
      sizePt: preset.fontSizePt,
      noFirstLineIndent: true,
    }));
  }

  nodes.push(makeParagraph(doc, options.documentTitle, {
    align: 'center',
    bold: true,
    sizePt: 18,
    noFirstLineIndent: true,
  }));

  for (let i = 0; i < 5; i++) nodes.push(makeParagraph(doc, '', { noFirstLineIndent: true }));

  if (options.authorName.trim()) {
    const authorLine = options.authorRole.trim()
      ? `${options.authorRole}: ${options.authorName}`
      : options.authorName;
    nodes.push(makeParagraph(doc, authorLine, {
      align: 'right',
      sizePt: preset.fontSizePt,
      noFirstLineIndent: true,
    }));
  }

  if (options.reviewerName.trim()) {
    nodes.push(makeParagraph(doc, `Проверил: ${options.reviewerName}`, {
      align: 'right',
      sizePt: preset.fontSizePt,
      noFirstLineIndent: true,
    }));
  }

  for (let i = 0; i < 6; i++) nodes.push(makeParagraph(doc, '', { noFirstLineIndent: true }));

  const cityYearLines = options.cityAndYear.split('\n');
  for (const line of cityYearLines) {
    nodes.push(makeParagraph(doc, line, {
      align: 'center',
      sizePt: preset.fontSizePt,
      noFirstLineIndent: true,
    }));
  }

  nodes.push(makeParagraph(doc, '', { pageBreakBefore: true, noFirstLineIndent: true }));

  const first = body.firstChild;
  for (const node of nodes) {
    if (first) body.insertBefore(node, first);
    else body.appendChild(node);
  }
  void findW;
  void W_NS;
}