import { createContext } from 'react';
import type { MirrorVisibleText } from '@betteroffice/docx/layout/render';
import type { DocxPageFonts } from '@betteroffice/docx/yrs';

/** Loads the engine's font faces into the document under private family names, for page text shown as HTML. */
export class PageTextFonts {
  private readonly prefix = `bo-text-${Math.random().toString(36).slice(2, 10)}`;
  private families = new Map<number, string>();
  private aliases = new Map<number, number>();
  private faces: FontFace[] = [];
  private readonly listeners = new Set<() => void>();
  private generation = 0;
  readonly visibleText: MirrorVisibleText = { fontFamily: (fontId) => this.family(fontId) };

  family(fontId: number): string | undefined {
    return this.families.get(fontId) ?? this.families.get(this.aliases.get(fontId) ?? -1);
  }

  subscribe(listener: () => void): () => void {
    this.listeners.add(listener);
    return () => { this.listeners.delete(listener); };
  }

  /**
   * Loads `fonts`, then awaits `show` with the ids that loaded so the canvas stops painting their
   * text, and only then shows that text as HTML. Text in a font that fails to load stays painted.
   */
  async apply(fonts: DocxPageFonts, show?: (fontIds: number[]) => Promise<unknown>): Promise<void> {
    const generation = ++this.generation;
    const loaded = await Promise.all(fonts.faces.map(async ({ fontId, bytes }) => {
      const family = `${this.prefix}-${generation}-${fontId}`;
      try {
        const face = new FontFace(family, bytes, { weight: '1 1000' });
        await face.load();
        return { fontId, family, face };
      } catch {
        return null;
      }
    }));
    if (generation !== this.generation) return;
    const loadedIds = new Set(loaded.flatMap((entry) => (entry ? [entry.fontId] : [])));
    const shown = [...loadedIds, ...fonts.aliases.filter(({ target }) => loadedIds.has(target)).map(({ fontId }) => fontId)];
    try {
      await show?.(shown);
    } catch {
      return;
    }
    if (generation !== this.generation) return;
    this.clear();
    for (const entry of loaded) {
      if (!entry) continue;
      document.fonts.add(entry.face);
      this.faces.push(entry.face);
      this.families.set(entry.fontId, entry.family);
    }
    this.aliases = new Map(fonts.aliases.map(({ fontId, target }) => [fontId, target]));
    for (const listener of this.listeners) listener();
  }

  /** Drops every face; an `apply` still loading is discarded. */
  clear(): void {
    this.generation++;
    for (const face of this.faces) document.fonts.delete(face);
    this.faces = [];
    this.families = new Map();
    this.aliases = new Map();
  }
}

export const PageTextFontsContext = createContext<PageTextFonts | null>(null);

let measure: CanvasRenderingContext2D | null | undefined;

function measureContext(): CanvasRenderingContext2D | null {
  if (measure === undefined) measure = document.createElement('canvas').getContext('2d');
  return measure;
}

/**
 * Fits one visible word to the box the engine shaped it in: its loaded face, letter spacing that
 * spreads it to the engine's width, and a shift that puts its baseline on the engine's.
 */
function fitWord(word: HTMLElement, fonts: PageTextFonts): void {
  const family = fonts.family(Number(word.dataset.fontId));
  const ctx = measureContext();
  if (!family || !ctx) {
    word.style.visibility = 'hidden';
    return;
  }
  const size = parseFloat(word.style.fontSize);
  const width = parseFloat(word.style.width);
  const height = parseFloat(word.style.height);
  const baseline = Number(word.dataset.baseline);
  const text = word.textContent ?? '';
  word.style.fontFamily = JSON.stringify(family);
  word.style.lineHeight = `${height}px`;
  ctx.font = `${word.style.fontStyle || 'normal'} ${word.style.fontWeight || '400'} ${size}px ${JSON.stringify(family)}`;
  const metrics = ctx.measureText(text);
  const count = [...text].length;
  const spacing = count > 0 && Number.isFinite(width) ? (width - metrics.width) / count : 0;
  word.style.letterSpacing = Math.abs(spacing) < size / 2 ? `${spacing}px` : '';
  const ascent = metrics.fontBoundingBoxAscent;
  const descent = metrics.fontBoundingBoxDescent;
  const shift = Number.isFinite(ascent) && Number.isFinite(descent) && Number.isFinite(baseline)
    ? baseline - ((height - ascent - descent) / 2 + ascent) : 0;
  word.dataset.baseTransform ??= word.style.transform;
  word.style.transform = `translateY(${shift}px) ${word.dataset.baseTransform}`.trim();
  word.style.visibility = 'visible';
}

const WORD = '[data-visible-text]';

let echo: { canvas: HTMLCanvasElement; band: { x: number; y: number; width: number; height: number } } | null = null;
const echoHidden = new Set<HTMLElement>();

/** Hides the visible words a typed line is painted over, so the line never shows twice; re-run when words change. */
function applyEchoCover(): void {
  for (const word of echoHidden) if (word.dataset.fontId && word.style.visibility === 'hidden') word.style.visibility = 'visible';
  echoHidden.clear();
  const page = echo?.canvas.parentElement;
  if (!echo || !page || echo.canvas.width === 0) return;
  const rect = echo.canvas.getBoundingClientRect();
  const scale = rect.width / echo.canvas.width;
  const top = rect.top + echo.band.y * scale;
  const bottom = top + echo.band.height * scale;
  const left = rect.left + echo.band.x * scale;
  const right = left + echo.band.width * scale;
  for (const word of page.querySelectorAll<HTMLElement>(WORD)) {
    const box = word.getBoundingClientRect();
    const middle = (box.top + box.bottom) / 2;
    if (middle < top || middle > bottom || box.right <= left || box.left >= right) continue;
    word.style.visibility = 'hidden';
    echoHidden.add(word);
  }
}

/** For the echo painter: the band a typed line is painted in, or `null` once the canvas shows its frame again. */
export function coverEchoLine(canvas: HTMLCanvasElement | null, band?: { x: number; y: number; width: number; height: number }): void {
  echo = canvas && band ? { canvas, band } : null;
  applyEchoCover();
}

/** Keeps the visible words under `host` fitted while the mirror changes and fonts load; returns its stop. */
export function alignVisibleText(host: HTMLElement, fonts: PageTextFonts): () => void {
  const fitAll = () => { for (const word of host.querySelectorAll<HTMLElement>(WORD)) fitWord(word, fonts); };
  const observer = new MutationObserver((records) => {
    const words = new Set<HTMLElement>();
    for (const record of records) {
      const target = record.target instanceof HTMLElement ? record.target : record.target.parentElement;
      if (target?.matches(WORD)) words.add(target);
      for (const node of record.addedNodes) {
        if (!(node instanceof HTMLElement)) continue;
        if (node.matches(WORD)) words.add(node);
        for (const word of node.querySelectorAll<HTMLElement>(WORD)) words.add(word);
      }
    }
    for (const word of words) fitWord(word, fonts);
    if (echo && words.size > 0 && host.parentElement?.contains(echo.canvas)) applyEchoCover();
  });
  observer.observe(host, { childList: true, subtree: true, characterData: true });
  const stopFonts = fonts.subscribe(fitAll);
  fitAll();
  return () => {
    observer.disconnect();
    stopFonts();
  };
}
