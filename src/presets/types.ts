export interface Preset {
  font: string;
  fontSizePt: number;
  lineSpacing: 1 | 1.5;
  firstLineIndentCm: number;
  marginsCm: { top: number; right: number; bottom: number; left: number };
  justify: boolean;
}

export interface TransformOptions {
  cleanManualSpacing: boolean;
  pageNumbers: boolean;
  pageNumberPosition: 'top' | 'bottom';
  addLetterhead: boolean;
  addTitlePage: boolean;
  organizationName: string;
  documentType: string;
  documentTitle: string;
  authorName: string;
  authorRole: string;
  reviewerName: string;
  cityAndYear: string;
}