import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { isUntouchedDemo } from '../src/app/legacyDemo';
import { Workbook } from '../src/engine/workbook';

const demo = () => JSON.parse(readFileSync(new URL('./fixtures/demo-autosave.json', import.meta.url), 'utf8'));

describe('startup', () => {
  it('ignores an untouched demo autosave, whatever its ids or active sheet', () => {
    expect(isUntouchedDemo(demo())).toBe(true);
    const d = demo();
    d.activeSheet = d.sheets[1].id;
    expect(isUntouchedDemo(d)).toBe(true);
    expect(isUntouchedDemo(JSON.parse(JSON.stringify(demo()).replaceAll(d.sheets[1].id, 'other')))).toBe(true);
  });

  it('keeps the demo once anything in it was edited', () => {
    const edits: ((d: any) => void)[] = [
      (d) => { d.title = 'My sales'; },
      (d) => { d.sheets[0].cells[20][2] = 'x'; },
      (d) => { d.sheets[0].cells.pop(); },
      (d) => { d.sheets[0].colWidths[0][1] = 111; },
      (d) => { d.sheets[1].charts.pop(); },
      (d) => { d.sheets.push({ ...d.sheets[0], id: 'n', name: 'New', cells: [] }); },
    ];
    for (const edit of edits) {
      const d = demo();
      edit(d);
      expect(isUntouchedDemo(d)).toBe(false);
    }
  });

  it('keeps ordinary workbooks and tolerates malformed data', () => {
    expect(isUntouchedDemo(new Workbook().serialize())).toBe(false);
    for (const bad of [null, {}, { sheets: [null] }, 'x']) expect(isUntouchedDemo(bad as any)).toBe(false);
  });
});
