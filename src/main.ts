import { readDocx } from './core/docx';
import { parseXml, findW } from './core/xml';

console.log('gost-formatter: bootstrapped');

// временная проверка: можно вручную вызвать из консоли
(window as any).testReadDocx = async (file: File) => {
  const parts = await readDocx(file);
  console.log('document.xml:', parts.documentXml.slice(0, 200));
  console.log('styles.xml есть:', !!parts.stylesXml);
  if (parts.stylesXml) {
    const doc = parseXml(parts.stylesXml);
    const normal = findW(doc, 'style'); // просто проверка парсинга
    console.log('первый style:', normal?.getAttribute('w:styleId'));
  }
};