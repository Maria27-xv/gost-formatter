// 1 см = 567 twips (точно: 1440 twips = 1 дюйм = 2.54 см)
export const CM_TO_TWIPS = 567;
// 1 pt = 20 twips
export const PT_TO_TWIPS = 20;

export function cmToTwips(cm: number): number {
  return Math.round(cm * CM_TO_TWIPS);
}

export function ptToTwips(pt: number): number {
  return Math.round(pt * PT_TO_TWIPS);
}

export function twipsToCm(twips: number): number {
  return twips / CM_TO_TWIPS;
}