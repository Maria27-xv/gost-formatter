import {
  ensureW,
  getWAttr,
  setWAttr,
} from './xml';

const W_NS =
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function getDirectChild(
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

function getDirectChildren(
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
 * Пропорционально подгоняет сетку колонок под ширину таблицы.
 * Объединённые ячейки получают ширину суммы занятых колонок.
 * Если tblGrid отсутствует или некорректен, документ не меняется.
 */
export function normalizeTableGrid(
  table: Element,
  targetWidth: number,
): void {
  const grid = getDirectChild(table, 'tblGrid');
  if (!grid || targetWidth <= 0) return;

  const columns = getDirectChildren(grid, 'gridCol');
  if (columns.length === 0) return;

  const originalWidths = columns.map(column => {
    const width = Number(getWAttr(column, 'w'));
    return Number.isFinite(width) && width > 0 ? width : 0;
  });

  const originalTotal = originalWidths.reduce(
    (sum, width) => sum + width,
    0,
  );

  if (originalTotal <= 0) return;

  const scaledWidths: number[] = [];
  let used = 0;

  for (let index = 0; index < originalWidths.length; index++) {
    const scaled = index === originalWidths.length - 1
      ? targetWidth - used
      : Math.max(
          1,
          Math.round(
            originalWidths[index] / originalTotal * targetWidth,
          ),
        );

    scaledWidths.push(scaled);
    used += scaled;
  }

  columns.forEach((column, index) => {
    setWAttr(column, 'w', String(scaledWidths[index]));
  });

  for (const row of getDirectChildren(table, 'tr')) {
    const trPr = getDirectChild(row, 'trPr');
    const gridBefore = trPr
      ? getDirectChild(trPr, 'gridBefore')
      : null;

    let gridIndex = gridBefore
      ? Math.max(0, Number(getWAttr(gridBefore, 'val')) || 0)
      : 0;

    for (const cell of getDirectChildren(row, 'tc')) {
      const tcPr = getDirectChild(cell, 'tcPr');
      const spanElement = tcPr
        ? getDirectChild(tcPr, 'gridSpan')
        : null;

      const span = spanElement
        ? Math.max(1, Number(getWAttr(spanElement, 'val')) || 1)
        : 1;

      const endIndex = Math.min(
        columns.length,
        gridIndex + span,
      );

      if (gridIndex < columns.length && endIndex > gridIndex) {
        const cellWidth = scaledWidths
          .slice(gridIndex, endIndex)
          .reduce((sum, width) => sum + width, 0);

        const cellProperties = ensureW(cell, 'tcPr');
        const cellWidthElement = ensureW(cellProperties, 'tcW');

        setWAttr(cellWidthElement, 'w', String(cellWidth));
        setWAttr(cellWidthElement, 'type', 'dxa');
      }

      gridIndex += span;
    }
  }
}