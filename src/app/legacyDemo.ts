import type { SerialWorkbook } from '../engine/workbook';

/**
 * Earlier versions opened a demo workbook on the first visit and autosaved it. GRID now starts blank, so
 * a saved demo that was never edited is ignored. Any edit changes the fingerprint and the work is kept.
 */
const DEMO_FINGERPRINTS = new Set<string>(['15286-c13b3c4c-334483c', '14859-bd856933-146ac587', '14871-c375d04d-cf2a011']);

/** Content fingerprint that ignores randomly generated ids and the active sheet. */
export function fingerprint(w: SerialWorkbook): string {
  const ids = w.sheets.map((s) => s.id);
  const text = JSON.stringify([w.title, w.names, w.sheets], (k, v) =>
    k === 'id' ? undefined : k === 'dataSheetId' ? ids.indexOf(v) : v);
  let a = 0xdeadbeef, b = 0x41c6ce57;
  for (let i = 0; i < text.length; i++) {
    const ch = text.charCodeAt(i);
    a = Math.imul(a ^ ch, 2654435761);
    b = Math.imul(b ^ ch, 1597334677);
  }
  return `${text.length}-${(a >>> 0).toString(16)}-${(b >>> 0).toString(16)}`;
}

export function isUntouchedDemo(w: SerialWorkbook | null): boolean {
  try {
    return !!w && DEMO_FINGERPRINTS.has(fingerprint(w));
  } catch {
    return false; // malformed data is handled by the normal recovery path
  }
}
