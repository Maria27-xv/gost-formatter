import type { Preset, TransformOptions } from './types';

export const GOST_PRESET: Preset = {
  font: 'Times New Roman',
  fontSizePt: 14,
  lineSpacing: 1.5,
  firstLineIndentCm: 1.25,
  marginsCm: { top: 2, right: 1, bottom: 2, left: 3 },
  justify: true,
};

export const DEFAULT_OPTIONS: TransformOptions = {
  cleanManualSpacing: true,
  pageNumbers: true,
  pageNumberPosition: 'bottom',
  addLetterhead: false,
  addTitlePage: false,
  organizationName: 'Наименование организации',
  documentType: 'ОТЧЁТ',
  documentTitle: 'Название работы',
  authorName: 'Иванов И.И.',
  authorRole: 'Выполнил',
  reviewerName: '',
  cityAndYear: 'Кострома | 2025',
};