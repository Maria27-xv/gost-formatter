import { readDocx } from './core/docx';
import { parseXml, findW } from './core/xml';

console.log('gost-formatter: bootstrapped');

(window as any).testReadDocx = async (file: File) => {
  const parts = await readDocx(file);
  console.log('document.xml:', parts.documentXml.slice(0, 200));
  console.log('styles.xml есть:', !!parts.stylesXml);
  if (parts.stylesXml) {
    const doc = parseXml(parts.stylesXml);
    const firstStyle = findW(doc, 'style');
    console.log('первый style:', firstStyle?.getAttribute('w:styleId'));
  }
};