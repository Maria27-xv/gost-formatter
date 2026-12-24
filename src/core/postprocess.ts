import {
  parseXml,
  serializeXml,
  setWAttr,
  createW,
} from './xml';

import { ptToHalfPoints } from '../utils/twips';
import type { Preset, TransformOptions } from '../presets/types';

const W_NS =
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function makeParagraph(
  doc: Document,
  text: string,
  preset: Preset,
  opts?: {
    align?: 'center' | 'right' | 'left' | 'both';
    bold?: boolean;
    sizePt?: number;
    spaceBefore?: number;
    spaceAfter?: number;
    pageBreakBefore?: boolean;
    noFirstLineIndent?: boolean;
  },
): Element {
  const p = createW(doc, 'p');
  const pPr = createW(doc, 'pPr');

  if (opts?.pageBreakBefore) {
    pPr.appendChild(createW(doc, 'pageBreakBefore'));
  }

  const spacing = createW(doc, 'spacing');

  setWAttr(spacing, 'before', String(opts?.spaceBefore ?? 0));
  setWAttr(spacing, 'after', String(opts?.spaceAfter ?? 0));
  setWAttr(
    spacing,
    'line',
    String(Math.round(preset.lineSpacing * 240)),
  );
  setWAttr(spacing, 'lineRule', 'auto');
  pPr.appendChild(spacing);

  if (opts?.noFirstLineIndent) {
    const ind = createW(doc, 'ind');
    setWAttr(ind, 'firstLine', '0');
    setWAttr(ind, 'left', '0');
    setWAttr(ind, 'right', '0');
    pPr.appendChild(ind);
  }

  const jc = createW(doc, 'jc');
  setWAttr(jc, 'val', opts?.align ?? 'left');
  pPr.appendChild(jc);

  p.appendChild(pPr);

  if (text.length > 0) {
    const run = createW(doc, 'r');
    const rPr = createW(doc, 'rPr');

    const fonts = createW(doc, 'rFonts');

    for (const key of ['ascii', 'hAnsi', 'cs', 'eastAsia']) {
      setWAttr(fonts, key, preset.font);
    }

    rPr.appendChild(fonts);

    if (opts?.bold) {
      rPr.appendChild(createW(doc, 'b'));
      rPr.appendChild(createW(doc, 'bCs'));
    }

    const color = createW(doc, 'color');
    setWAttr(color, 'val', '000000');
    rPr.appendChild(color);

    const size = String(
      ptToHalfPoints(opts?.sizePt ?? preset.fontSizePt),
    );

    const sz = createW(doc, 'sz');
    setWAttr(sz, 'val', size);
    rPr.appendChild(sz);

    const szCs = createW(doc, 'szCs');
    setWAttr(szCs, 'val', size);
    rPr.appendChild(szCs);

    run.appendChild(rPr);

    const t = createW(doc, 't');
    t.textContent = text;

    run.appendChild(t);
    p.appendChild(run);
  }

  return p;
}

function prependLetterhead(
  doc: Document,
  body: Element,
  options: TransformOptions,
  preset: Preset,
): void {
  const paragraph = makeParagraph(
    doc,
    options.organizationName,
    preset,
    {
      align: 'center',
      bold: true,
      sizePt: preset.fontSizePt,
      spaceAfter: 240,
      noFirstLineIndent: true,
    },
  );

  body.insertBefore(paragraph, body.firstChild);
}

function prependTitlePage(
  doc: Document,
  body: Element,
  options: TransformOptions,
  preset: Preset,
): void {
  const nodes: Element[] = [];

  for (let i = 0; i < 3; i++) {
    nodes.push(makeParagraph(doc, '', preset, {
      noFirstLineIndent: true,
    }));
  }

  nodes.push(makeParagraph(
    doc,
    options.organizationName,
    preset,
    {
      align: 'center',
      bold: true,
      noFirstLineIndent: true,
    },
  ));

  for (let i = 0; i < 5; i++) {
    nodes.push(makeParagraph(doc, '', preset, {
      noFirstLineIndent: true,
    }));
  }

  if (options.documentType.trim()) {
    nodes.push(makeParagraph(
      doc,
      options.documentType,
      preset,
      {
        align: 'center',
        bold: true,
        noFirstLineIndent: true,
      },
    ));
  }

  nodes.push(makeParagraph(
    doc,
    options.documentTitle,
    preset,
    {
      align: 'center',
      bold: true,
      sizePt: 18,
      noFirstLineIndent: true,
    },
  ));

  for (let i = 0; i < 5; i++) {
    nodes.push(makeParagraph(doc, '', preset, {
      noFirstLineIndent: true,
    }));
  }

  if (options.authorName.trim()) {
    const authorLine = options.authorRole.trim()
      ? `${options.authorRole}: ${options.authorName}`
      : options.authorName;

    nodes.push(makeParagraph(
      doc,
      authorLine,
      preset,
      {
        align: 'right',
        noFirstLineIndent: true,
      },
    ));
  }

  if (options.reviewerName.trim()) {
    nodes.push(makeParagraph(
      doc,
      `Проверил: ${options.reviewerName}`,
      preset,
      {
        align: 'right',
        noFirstLineIndent: true,
      },
    ));
  }

  for (let i = 0; i < 6; i++) {
    nodes.push(makeParagraph(doc, '', preset, {
      noFirstLineIndent: true,
    }));
  }

  for (const line of options.cityAndYear.split('\n')) {
    nodes.push(makeParagraph(
      doc,
      line,
      preset,
      {
        align: 'center',
        noFirstLineIndent: true,
      },
    ));
  }

  const pageBreak = makeParagraph(doc, '', preset, {
    pageBreakBefore: true,
    noFirstLineIndent: true,
  });

  nodes.push(pageBreak);

  // Вставляем в обратном порядке, чтобы сохранить порядок элементов.
  const reference = body.firstChild;

  for (const node of nodes) {
    body.insertBefore(node, reference);
  }
}

export function postprocess(
  documentXml: string,
  preset: Preset,
  options: TransformOptions,
): string {
  const doc = parseXml(documentXml);

  const body =
    doc.getElementsByTagNameNS(W_NS, 'body')[0] ??
    doc.documentElement;

  if (
    options.addLetterhead &&
    options.organizationName.trim() &&
    !options.addTitlePage
  ) {
    prependLetterhead(doc, body, options, preset);
  }

  if (options.addTitlePage) {
    prependTitlePage(doc, body, options, preset);
  }

  return serializeXml(doc);
}