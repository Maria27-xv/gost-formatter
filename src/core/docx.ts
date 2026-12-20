import JSZip from 'jszip';
import { parseXml, serializeXml } from './xml';

export interface DocxParts {
  zip: JSZip;
  stylesXml: string | null;   // word/styles.xml
  documentXml: string;        // word/document.xml (обязателен)
  settingsXml: string | null; // word/settings.xml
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

  return { zip, stylesXml, documentXml, settingsXml };
}

export async function writeDocx(
  parts: DocxParts,
  overrides: {
    stylesXml?: string;
    documentXml?: string;
    settingsXml?: string;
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
  return parts.zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}