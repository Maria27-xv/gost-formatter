import JSZip from 'jszip';

export interface DocxParts {
  zip: JSZip;
  stylesXml: string | null;
  documentXml: string;
  settingsXml: string | null;
  numberingXml: string | null;
}

export async function readDocx(file: File): Promise<DocxParts> {
  const zip = await JSZip.loadAsync(file);

  const documentFile = zip.file('word/document.xml');
  if (!documentFile) {
    throw new Error('Файл не похож на DOCX: отсутствует word/document.xml');
  }
  const documentXml = await documentFile.async('string');

  const stylesFile = zip.file('word/styles.xml');
  const stylesXml = stylesFile ? await stylesFile.async('string') : null;

  const settingsFile = zip.file('word/settings.xml');
  const settingsXml = settingsFile ? await settingsFile.async('string') : null;

  // Нумерация хранится отдельно от document.xml: здесь находятся
  // определения абзацных/символьных нумерационных стилей и уровней списков.
  const numberingFile = zip.file('word/numbering.xml');
  const numberingXml = numberingFile ? await numberingFile.async('string') : null;

  return { zip, stylesXml, documentXml, settingsXml, numberingXml };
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
  if (overrides.stylesXml !== undefined) {
    parts.zip.file('word/styles.xml', overrides.stylesXml);
  }
  if (overrides.documentXml !== undefined) {
    parts.zip.file('word/document.xml', overrides.documentXml);
  }
  if (overrides.settingsXml !== undefined) {
    parts.zip.file('word/settings.xml', overrides.settingsXml);
  }
  if (overrides.numberingXml !== undefined) {
    // Не создаём numbering.xml, если его не было: переданный override
    // предназначен для обновления уже существующей части DOCX.
    if (parts.zip.file('word/numbering.xml')) {
      parts.zip.file('word/numbering.xml', overrides.numberingXml);
    }
  }

  if (overrides.pageNumbers) {
    await configurePageNumbers(
      parts.zip,
      overrides.pageNumberPosition ?? 'bottom',
      overrides.hasTitlePage ?? false,
    );
  } else {
    await removeExistingPageNumbers(parts.zip);
  }

  return parts.zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
}

function pageNumberPart(kind: 'hdr' | 'ftr', empty: boolean): string {
  const tag = kind === 'hdr' ? 'hdr' : 'ftr';
  const jc = '<w:pPr><w:jc w:val="center"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>';
  if (empty) {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:${tag} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>${jc}</w:p>
</w:${tag}>`;
  }
  const rPr = '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>';
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:${tag} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    ${jc}
    <w:r>${rPr}<w:fldChar w:fldCharType="begin"/></w:r>
    <w:r>${rPr}<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>
    <w:r>${rPr}<w:fldChar w:fldCharType="separate"/></w:r>
    <w:r>${rPr}<w:t>2</w:t></w:r>
    <w:r>${rPr}<w:fldChar w:fldCharType="end"/></w:r>
  </w:p>
</w:${tag}>`;
}

async function configurePageNumbers(
  zip: JSZip,
  position: 'top' | 'bottom',
  hasTitlePage: boolean,
): Promise<void> {
  const isTop = position === 'top';
  const kind: 'hdr' | 'ftr' = isTop ? 'hdr' : 'ftr';
  const fileFirst = isTop ? 'word/header1.xml' : 'word/footer1.xml';
  const fileDefault = isTop ? 'word/header2.xml' : 'word/footer2.xml';

  zip.file(fileFirst, pageNumberPart(kind, true));
  zip.file(fileDefault, pageNumberPart(kind, false));

  let ct = await zip.file('[Content_Types].xml')?.async('string');
  if (ct) {
    const ctType = `application/vnd.openxmlformats-officedocument.wordprocessingml.${isTop ? 'header' : 'footer'}+xml`;
    for (const part of [`/${fileFirst}`, `/${fileDefault}`]) {
      if (!ct.includes(part)) {
        ct = ct.replace('</Types>', `<Override PartName="${part}" ContentType="${ctType}"/></Types>`);
      }
    }
    zip.file('[Content_Types].xml', ct);
  }

  let rels = await zip.file('word/_rels/document.xml.rels')?.async('string');
  if (!rels) {
    rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
</Relationships>`;
  }
  const relType = `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${isTop ? 'header' : 'footer'}`;
  const targetFirst = isTop ? 'header1.xml' : 'footer1.xml';
  const targetDefault = isTop ? 'header2.xml' : 'footer2.xml';

  const idFirst = nextRelId(rels);
  rels = rels.replace('</Relationships>', `<Relationship Id="${idFirst}" Type="${relType}" Target="${targetFirst}"/></Relationships>`);
  const idDefault = nextRelId(rels);
  rels = rels.replace('</Relationships>', `<Relationship Id="${idDefault}" Type="${relType}" Target="${targetDefault}"/></Relationships>`);
  zip.file('word/_rels/document.xml.rels', rels);

  let docXml = await zip.file('word/document.xml')?.async('string');
  if (!docXml) return;

  const parser = new DOMParser();
  const doc = parser.parseFromString(docXml, 'application/xml');
  const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

  for (const ref of [
    ...Array.from(doc.getElementsByTagNameNS(W_NS, 'headerReference')),
    ...Array.from(doc.getElementsByTagNameNS(W_NS, 'footerReference')),
  ]) ref.remove();

  const sectPrs = doc.getElementsByTagNameNS(W_NS, 'sectPr');
  const sectPr = sectPrs[sectPrs.length - 1];
  if (!sectPr) return;

  const refTag = isTop ? 'headerReference' : 'footerReference';

  const addRef = (type: 'default' | 'first', rid: string) => {
    const ref = doc.createElementNS(W_NS, `w:${refTag}`);
    ref.setAttributeNS(W_NS, 'w:type', type);
    ref.setAttributeNS(R_NS, 'r:id', rid);
    sectPr.insertBefore(ref, sectPr.firstChild);
  };

  if (hasTitlePage) {
    addRef('first', idFirst);
    addRef('default', idDefault);
    if (!sectPr.getElementsByTagNameNS(W_NS, 'titlePg').length) {
      const tp = doc.createElementNS(W_NS, 'w:titlePg');
      const cols = sectPr.getElementsByTagNameNS(W_NS, 'cols')[0];
      if (cols && cols.nextSibling) sectPr.insertBefore(tp, cols.nextSibling);
      else sectPr.appendChild(tp);
    }
  } else {
    addRef('default', idDefault);
    const titlePg = sectPr.getElementsByTagNameNS(W_NS, 'titlePg')[0];
    if (titlePg) titlePg.remove();
  }

  docXml = new XMLSerializer().serializeToString(doc);
  zip.file('word/document.xml', docXml);
}

async function removeExistingPageNumbers(zip: JSZip): Promise<void> {
  const docXml = await zip.file('word/document.xml')?.async('string');
  if (!docXml) return;
  const parser = new DOMParser();
  const doc = parser.parseFromString(docXml, 'application/xml');
  const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  for (const ref of [
    ...Array.from(doc.getElementsByTagNameNS(W_NS, 'headerReference')),
    ...Array.from(doc.getElementsByTagNameNS(W_NS, 'footerReference')),
  ]) ref.remove();
  zip.file('word/document.xml', new XMLSerializer().serializeToString(doc));
}

function nextRelId(rels: string): string {
  let max = 0;
  const re = /Id="rId(\d+)"/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(rels))) {
    const n = Number(m[1]);
    if (n > max) max = n;
  }
  return `rId${max + 1}`;
}
