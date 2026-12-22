import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, beforeAll, expect, test } from 'bun:test';
import type { DisplayPage, GlyphRunPrimitive } from '@betteroffice/docx/layout/render';

beforeAll(() => GlobalRegistrator.register());
afterAll(() => GlobalRegistrator.unregister());

function run(text: string, x: number, y: number, extra: Partial<GlyphRunPrimitive> = {}): GlyphRunPrimitive {
  return {
    kind: 'glyphRun', fontId: 1, size: 16, color: '#336699', text, docStart: 1, docEnd: 1 + text.length,
    glyphs: [...text].map((_, i) => ({ id: i + 1, x: x + i * 8, y, cluster: i, advance: 8 })),
    ...extra,
  };
}

async function render(page: DisplayPage, loaded: boolean) {
  const { renderPageText } = await import('./pageTextLayer');
  HTMLCanvasElement.prototype.getContext = (() => ({
    font: '',
    measureText: (text: string) => ({ width: text.length * 7, fontBoundingBoxAscent: 12, fontBoundingBoxDescent: 4 }),
  })) as unknown as HTMLCanvasElement['getContext'];
  const layer = document.createElement('div');
  const fonts = { family: (id: number) => (loaded && id === 1 ? 'bo-text-x-1' : undefined) };
  renderPageText(layer, page, fonts as never);
  return [...layer.querySelectorAll<HTMLElement>('[data-page-text-word]')];
}

const page = (primitives: GlyphRunPrimitive[]): DisplayPage => ({ pageIndex: 0, width: 600, height: 800, primitives });

test('each word sits at its engine position and baseline, spaced to the engine width', async () => {
  const words = await render(page([run('one two', 100, 50)]), true);
  expect(words.map((w) => [w.textContent, w.style.left, w.style.top, w.style.lineHeight, w.style.color])).toEqual([
    ['one', '100px', '38px', '16px', '#336699'],
    ['two', '132px', '38px', '16px', '#336699'],
  ]);
  // 3 letters drawn 21px wide by the browser, 24px by the engine: 1.5px between letters
  expect(words[0]!.style.letterSpacing).toBe('1.5px');
  expect(words[0]!.style.fontFamily).toContain('bo-text-x-1');
});

test('nothing is shown for a font that has not loaded, or a run that stays on the canvas', async () => {
  expect(await render(page([run('word', 0, 20)]), false)).toEqual([]);
  expect(await render(page([run('word', 0, 20, { syntheticBold: true })]), true)).toEqual([]);
});
