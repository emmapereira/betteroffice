import { describe, expect, it } from 'bun:test';
import type { DisplayPage, DisplayPrimitive, GlyphRunPrimitive } from './displayList';
import { pageTextRuns } from './pageText';

function run(text: string, x: number, y: number, extra: Partial<GlyphRunPrimitive> = {}): GlyphRunPrimitive {
  let cluster = 0;
  return {
    kind: 'glyphRun', fontId: 1, size: 16, color: '#000000', text, docStart: 1, docEnd: 1 + text.length,
    glyphs: [...text].map((ch, i) => {
      const glyph = { id: i + 1, x: x + i * 8, y, cluster, advance: 8 };
      cluster += new TextEncoder().encode(ch).length;
      return glyph;
    }),
    ...extra,
  };
}

const page = (primitives: DisplayPrimitive[], more: Partial<DisplayPage> = {}): DisplayPage =>
  ({ pageIndex: 0, width: 600, height: 800, primitives, ...more });

describe('pageTextRuns', () => {
  it('splits a run into words at the engine positions of their glyphs', () => {
    const line = run('one  two', 100, 50);
    line.glyphs[5]!.x = 160; // a justified gap the canvas paints
    line.glyphs[6]!.x = 168;
    line.glyphs[7]!.x = 176;
    expect(pageTextRuns(page([line])).get(line)).toEqual([
      { text: 'one', x: 100, right: 124, baseline: 50 },
      { text: 'two', x: 160, right: 184, baseline: 50 },
    ]);
  });

  it('keeps a ligature or multi-byte letter in one word', () => {
    const word = run('café', 0, 20);
    const ligature: GlyphRunPrimitive = { ...run('fit', 0, 40), glyphs: [
      { id: 1, x: 0, y: 40, cluster: 0, advance: 14 }, { id: 2, x: 14, y: 40, cluster: 2, advance: 5 },
    ] };
    const runs = pageTextRuns(page([word, ligature]));
    expect(runs.get(word)?.map((w) => [w.text, w.right])).toEqual([['café', 32]]);
    expect(runs.get(ligature)?.map((w) => [w.text, w.right])).toEqual([['fit', 19]]);
  });

  it.each<[string, Partial<GlyphRunPrimitive>]>([
    ['a bullet', { listMarker: true, listMarkerBullet: true }],
    ['synthetic bold', { syntheticBold: true }],
    ['a clipped run', { paintClip: { x: 0, w: 10 } }],
    ['a grouped run', { clipGroup: { clip: { x: 0, y: 0, w: 50, h: 50 } } }],
    ['right-to-left text', { rtl: true, bidiLevel: 1 }],
    ['all caps', { allCaps: true }],
    ['rotated text', { rotationDeg: 90 }],
    ['text with effects', { modernEffects: {} as GlyphRunPrimitive['modernEffects'] }],
    ['hidden text', { hidden: true }],
    ['a translucent run', { opacity: 0.5 }],
  ])('leaves %s on the canvas', (_name, extra) => {
    const r = run('word', 10, 20, extra);
    expect(pageTextRuns(page([r])).has(r)).toBe(false);
  });

  it('leaves text on the canvas when something is painted over it, not under it', () => {
    const under = run('under', 10, 20);
    const over = run('over', 10, 120);
    const picture = (y: number): DisplayPrimitive =>
      ({ kind: 'image', x: 0, y, w: 100, h: 30, src: 'a.png' }) as unknown as DisplayPrimitive;
    const runs = pageTextRuns(page([picture(0), under, over, picture(100)]));
    expect(runs.has(under)).toBe(true);
    expect(runs.has(over)).toBe(false);
  });

  it('leaves body text on the canvas under a watermark only when the watermark is painted after it', () => {
    const header = run('header', 10, 20);
    const watermark = { kind: 'shape', x: 0, y: 0, w: 600, h: 800 } as unknown as DisplayPrimitive;
    const runs = pageTextRuns(page([watermark], {
      watermarkPrimitiveCount: 1,
      header: { rId: 'h', kind: 'header', y: 0, height: 40, primitives: [header] },
    }));
    expect(runs.has(header)).toBe(true);
  });

  it('leaves a run on the canvas when its glyphs do not map back to its text', () => {
    const odd = run('ab', 0, 20);
    odd.glyphs[1]!.cluster = 7;
    expect(pageTextRuns(page([odd])).has(odd)).toBe(false);
  });
});
