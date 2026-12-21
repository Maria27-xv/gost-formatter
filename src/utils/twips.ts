export const CM_TO_TWIPS = 567;
export const PT_TO_TWIPS = 20;

export function cmToTwips(cm: number): number {
  return Math.round(cm * CM_TO_TWIPS);
}

export function ptToTwips(pt: number): number {
  return Math.round(pt * PT_TO_TWIPS);
}

/** OOXML w:sz and w:szCs are measured in half-points, not twips. */
export function ptToHalfPoints(pt: number): number {
  return Math.round(pt * 2);
}

export function twipsToCm(twips: number): number {
  return twips / CM_TO_TWIPS;
}