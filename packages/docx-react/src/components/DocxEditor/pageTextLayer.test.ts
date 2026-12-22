import { afterEach, beforeEach, expect, test } from 'bun:test';
import { PageTextFonts } from './pageTextLayer';

const added = new Set<unknown>();
const original = { FontFace: globalThis.FontFace, document: globalThis.document };

class StubFontFace {
  constructor(readonly family: string, readonly source: Uint8Array) {}
  async load() {
    if (this.source[0] === 0) throw new Error('bad face');
    return this;
  }
}

beforeEach(() => {
  added.clear();
  Object.assign(globalThis, {
    FontFace: StubFontFace,
    document: { fonts: { add: (face: unknown) => added.add(face), delete: (face: unknown) => added.delete(face) } },
  });
});
afterEach(() => { Object.assign(globalThis, original); });

test('faces load under private families, aliases resolve to their target, a failed face is skipped', async () => {
  const fonts = new PageTextFonts();
  let notified = 0;
  fonts.subscribe(() => { notified++; });
  await fonts.apply({
    faces: [{ fontId: 1, bytes: Uint8Array.of(1) }, { fontId: 2, bytes: Uint8Array.of(0) }],
    aliases: [{ fontId: 3, target: 1 }],
  });
  expect(fonts.family(1)).toStartWith('bo-text-');
  expect(fonts.family(3)).toBe(fonts.family(1));
  expect(fonts.family(2)).toBeUndefined();
  expect(added.size).toBe(1);
  expect(notified).toBe(1);
  fonts.clear();
  expect(fonts.family(1)).toBeUndefined();
  expect(added.size).toBe(0);
});

test('a newer apply wins over one still loading', async () => {
  const fonts = new PageTextFonts();
  const first = fonts.apply({ faces: [{ fontId: 1, bytes: Uint8Array.of(1) }], aliases: [] });
  const second = fonts.apply({ faces: [{ fontId: 2, bytes: Uint8Array.of(1) }], aliases: [] });
  await Promise.all([first, second]);
  expect(fonts.family(1)).toBeUndefined();
  expect(fonts.family(2)).toBeDefined();
  expect(added.size).toBe(1);
});

test('text shows as HTML before the canvas is told to stop painting it, so it never goes blank', async () => {
  const fonts = new PageTextFonts();
  const shown: number[][] = [];
  await fonts.apply({
    faces: [{ fontId: 1, bytes: Uint8Array.of(1) }, { fontId: 2, bytes: Uint8Array.of(0) }],
    aliases: [{ fontId: 3, target: 1 }, { fontId: 4, target: 2 }],
  }, async (fontIds) => {
    expect(fonts.family(1)).toBeDefined();
    shown.push(fontIds);
  });
  expect(shown).toEqual([[1, 3]]);
  expect(fonts.family(1)).toBeDefined();
});

test('text stays on the canvas when the canvas cannot be told', async () => {
  const fonts = new PageTextFonts();
  await fonts.apply({ faces: [{ fontId: 1, bytes: Uint8Array.of(1) }], aliases: [] }, async () => {
    throw new Error('worker gone');
  });
  expect(fonts.family(1)).toBeUndefined();
  expect(added.size).toBe(0);
});

test('a face with unchanged bytes is reused, not loaded again', async () => {
  const fonts = new PageTextFonts();
  await fonts.apply({ faces: [{ fontId: 1, bytes: Uint8Array.of(1, 2) }], aliases: [] });
  const family = fonts.family(1);
  const [face] = added;
  await fonts.apply({ faces: [{ fontId: 1, bytes: Uint8Array.of(1, 2) }], aliases: [] });
  expect(fonts.family(1)).toBe(family!);
  expect([...added]).toEqual([face]);
  await fonts.apply({ faces: [{ fontId: 1, bytes: Uint8Array.of(1, 3) }], aliases: [] });
  expect(fonts.family(1)).not.toBe(family!);
  expect(added.size).toBe(1);
});
