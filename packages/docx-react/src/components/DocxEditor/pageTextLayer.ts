import { createContext } from 'react';
import { pageTextRuns, type DisplayPage } from '@betteroffice/docx/layout/render';
import type { DocxPageFonts } from '@betteroffice/docx/yrs';

/** Loads the engine's font faces into the document under private family names, for page text shown as HTML. */
export class PageTextFonts {
  private readonly prefix = `bo-text-${Math.random().toString(36).slice(2, 10)}`;
  private faces = new Map<string, { family: string; face: FontFace }>();
  private families = new Map<number, string>();
  private aliases = new Map<number, number>();
  private readonly listeners = new Set<() => void>();
  private generation = 0;
  private named = 0;

  family(fontId: number): string | undefined {
    return this.families.get(fontId) ?? this.families.get(this.aliases.get(fontId) ?? -1);
  }

  subscribe(listener: () => void): () => void {
    this.listeners.add(listener);
    return () => { this.listeners.delete(listener); };
  }

  /**
   * Loads `fonts`, reusing faces already loaded with the same bytes, shows text in the faces that
   * loaded, then awaits `show` with their ids so the canvas stops painting that text. Text in a font
   * that fails to load stays on the canvas; if `show` fails, every face is dropped again.
   */
  async apply(fonts: DocxPageFonts, show?: (fontIds: number[]) => Promise<unknown>): Promise<void> {
    const generation = ++this.generation;
    const entries = await Promise.all(fonts.faces.map(async ({ fontId, bytes }) => {
      const key = `${fontId}:${bytes.length}:${checksum(bytes)}`;
      const known = this.faces.get(key);
      if (known) return { fontId, key, ...known };
      const family = `${this.prefix}-${++this.named}`;
      try {
        const face = new FontFace(family, bytes, { weight: '1 1000' });
        await face.load();
        return { fontId, key, family, face };
      } catch {
        return null;
      }
    }));
    if (generation !== this.generation) return;
    const faces = new Map<string, { family: string; face: FontFace }>();
    const families = new Map<number, string>();
    for (const entry of entries) {
      if (!entry) continue;
      faces.set(entry.key, { family: entry.family, face: entry.face });
      families.set(entry.fontId, entry.family);
    }
    for (const [key, { face }] of this.faces) if (!faces.has(key)) document.fonts.delete(face);
    for (const [key, { face }] of faces) if (!this.faces.has(key)) document.fonts.add(face);
    this.faces = faces;
    this.families = families;
    this.aliases = new Map(fonts.aliases.map(({ fontId, target }) => [fontId, target]));
    this.notify();
    const shown = [...families.keys(), ...fonts.aliases.filter(({ target }) => families.has(target)).map(({ fontId }) => fontId)];
    try {
      await show?.(shown);
    } catch {
      if (generation === this.generation) this.clear();
    }
  }

  /** Drops every face; an `apply` still loading is discarded. */
  clear(): void {
    this.generation++;
    for (const { face } of this.faces.values()) document.fonts.delete(face);
    this.faces = new Map();
    this.families = new Map();
    this.aliases = new Map();
    this.notify();
  }

  private notify(): void {
    for (const listener of this.listeners) listener();
  }
}

function checksum(bytes: Uint8Array): number {
  let hash = 0x811c9dc5;
  for (let i = 0; i < bytes.length; i += 1) hash = Math.imul(hash ^ bytes[i]!, 0x01000193);
  return hash >>> 0;
}

export const PageTextFontsContext = createContext<PageTextFonts | null>(null);

let measure: CanvasRenderingContext2D | null | undefined;
const metrics = new Map<string, { ascent: number; descent: number }>();
const widths = new Map<string, number>();

function measureContext(): CanvasRenderingContext2D | null {
  if (measure === undefined) measure = document.createElement('canvas').getContext('2d');
  return measure;
}

function lineMetrics(ctx: CanvasRenderingContext2D, family: string, size: number) {
  const key = `${family}|${size}`;
  let found = metrics.get(key);
  if (!found) {
    ctx.font = `${size}px ${JSON.stringify(family)}`;
    const box = ctx.measureText('Hg');
    found = { ascent: box.fontBoundingBoxAscent, descent: box.fontBoundingBoxDescent };
    metrics.set(key, found);
  }
  return found;
}

function textWidth(ctx: CanvasRenderingContext2D, family: string, size: number, text: string): number {
  const key = `${family}|${size}|${text}`;
  let found = widths.get(key);
  if (found === undefined) {
    if (widths.size > 20_000) widths.clear();
    ctx.font = `${size}px ${JSON.stringify(family)}`;
    found = ctx.measureText(text).width;
    widths.set(key, found);
  }
  return found;
}

const segmenter = typeof Intl !== 'undefined' && 'Segmenter' in Intl ? new Intl.Segmenter() : null;

function characters(text: string): number {
  return segmenter ? [...segmenter.segment(text)].length : [...text].length;
}

const WORD = '[data-page-text-word]';

/**
 * Fills `layer` with the page's text that `pageTextRuns` hands to HTML, one span per word at the
 * engine's position and baseline, spaced to the engine's width. Runs whose font hasn't loaded are
 * left out, so the canvas keeps painting them.
 */
export function renderPageText(layer: HTMLElement, page: DisplayPage, fonts: PageTextFonts): void {
  const ctx = measureContext();
  const doc = layer.ownerDocument;
  const fragment = doc.createDocumentFragment();
  if (ctx) {
    for (const [run, words] of pageTextRuns(page)) {
      const family = fonts.family(run.fontId);
      if (!family) continue;
      const { ascent, descent } = lineMetrics(ctx, family, run.size);
      if (!Number.isFinite(ascent) || !Number.isFinite(descent)) continue;
      for (const word of words) {
        const span = doc.createElement('span');
        span.textContent = word.text;
        span.dataset.pageTextWord = '';
        span.dataset.right = String(word.right);
        const style = span.style;
        style.position = 'absolute';
        style.left = `${word.x}px`;
        style.top = `${word.baseline - ascent}px`;
        style.lineHeight = `${ascent + descent}px`;
        style.fontFamily = JSON.stringify(family);
        style.fontSize = `${run.size}px`;
        style.color = run.color;
        style.whiteSpace = 'pre';
        style.setProperty('font-synthesis', 'none');
        const count = characters(word.text);
        const spacing = count > 1 ? (word.right - word.x - textWidth(ctx, family, run.size, word.text)) / (count - 1) : 0;
        if (spacing !== 0 && Math.abs(spacing) < run.size / 4) style.letterSpacing = `${spacing}px`;
        fragment.appendChild(span);
      }
    }
  }
  layer.replaceChildren(fragment);
  if (echo?.layer === layer) applyEchoCover();
}

type Band = { x: number; y: number; width: number; height: number };
let echo: { canvas: HTMLCanvasElement; band: Band; layer: HTMLElement | null } | null = null;
const echoHidden = new Set<HTMLElement>();

/** Hides the words a typed line is painted over, so the line never shows twice. */
function applyEchoCover(): void {
  for (const word of echoHidden) word.style.visibility = '';
  echoHidden.clear();
  const layer = echo?.layer;
  const pageWidth = Number(layer?.dataset.pageWidth);
  if (!echo || !layer || !(pageWidth > 0) || echo.canvas.width === 0) return;
  const scale = echo.canvas.width / pageWidth;
  const top = echo.band.y / scale;
  const bottom = top + echo.band.height / scale;
  const left = echo.band.x / scale;
  const right = left + echo.band.width / scale;
  for (const word of layer.querySelectorAll<HTMLElement>(WORD)) {
    const y = parseFloat(word.style.top) + parseFloat(word.style.lineHeight) / 2;
    const x = parseFloat(word.style.left);
    if (y < top || y > bottom || x >= right || Number(word.dataset.right) <= left) continue;
    word.style.visibility = 'hidden';
    echoHidden.add(word);
  }
}

/** For the echo painter: the band a typed line is painted in, or `null` once the canvas shows its frame again. */
export function coverEchoLine(canvas: HTMLCanvasElement | null, band?: Band): void {
  echo = canvas && band
    ? { canvas, band, layer: canvas.parentElement?.querySelector<HTMLElement>('.paged-editor__page-text') ?? null }
    : null;
  applyEchoCover();
}
