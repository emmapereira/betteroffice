import type { DisplayPage, DisplayPrimitive, GlyphRunPrimitive } from './displayList';
import { displayPrimitiveRect, glyphRunRect, type GeoRect } from './displayListGeometry';

/** One word of a glyph run, placed where the engine shaped it. */
export interface PageTextWord {
  text: string;
  /** Page-local x of the word's first glyph origin. */
  x: number;
  /** Page-local x where the word's last glyph advance ends. */
  right: number;
  /** Page-local baseline y. */
  baseline: number;
}

/**
 * The page's glyph runs a host may show as HTML text instead of painting, each split into words.
 *
 * A run qualifies only when HTML text can draw it exactly as the canvas would: a plain left-to-right
 * run with no clip, group, effect, transform or case change, not a bullet or synthetic bold, and with
 * nothing painted over it afterwards. Every other run stays on the canvas. The canvas and the host
 * both read this one answer, so a run is never painted twice or left out.
 */
export function pageTextRuns(page: DisplayPage): Map<GlyphRunPrimitive, PageTextWord[]> {
  const order = paintOrder(page);
  const covers: Array<{ at: number; rect: GeoRect }> = [];
  order.forEach((primitive, at) => {
    if (coversText(primitive)) covers.push({ at, rect: displayPrimitiveRect(primitive) });
  });
  const runs = new Map<GlyphRunPrimitive, PageTextWord[]>();
  order.forEach((primitive, at) => {
    if (primitive.kind !== 'glyphRun' || !plainRun(primitive)) return;
    const rect = glyphRunRect(primitive);
    if (covers.some((cover) => cover.at > at && overlaps(cover.rect, rect))) return;
    const words = splitWords(primitive);
    if (words) runs.set(primitive, words);
  });
  return runs;
}

function paintOrder(page: DisplayPage): DisplayPrimitive[] {
  const watermarks = page.watermarkPrimitiveCount ?? 0;
  return [
    ...page.primitives.slice(0, watermarks),
    ...(page.header?.primitives ?? []),
    ...(page.footer?.primitives ?? []),
    ...page.primitives.slice(watermarks),
    ...(page.noteAreas ?? []).flatMap((area) => [...(area.separatorPrimitives ?? []), ...(area.primitives ?? [])]),
  ];
}

function coversText(primitive: DisplayPrimitive): boolean {
  if (primitive.kind === 'decoration') return primitive.deco === 'strike';
  return primitive.kind !== 'glyphRun';
}

function plainRun(run: GlyphRunPrimitive): boolean {
  return !run.listMarkerBullet && !run.syntheticBold && !run.paintClip && !run.clipGroup && !run.rtl &&
    (run.bidiLevel ?? 0) % 2 === 0 && (run.opacity ?? 1) === 1 && !run.rotationDeg &&
    (run.horizontalScale ?? 100) === 100 && !run.allCaps && !run.smallCaps && !run.hidden &&
    !run.textShadow && !run.textOutline && !run.emphasisMark && !run.textEffect && !run.modernEffects &&
    !run.leaderGlyphs && !run.paintText && /^#[0-9a-f]{6}$/i.test(run.color) && run.glyphs.length > 0;
}

function overlaps(a: GeoRect, b: GeoRect): boolean {
  return a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h;
}

/** Splits a run at whitespace; undefined when its glyphs can't be mapped back to its text exactly. */
function splitWords(run: GlyphRunPrimitive): PageTextWord[] | undefined {
  const offsets = new Map<number, number>();
  let byte = 0;
  let index = 0;
  for (const character of run.text) {
    offsets.set(byte, index);
    const code = character.codePointAt(0)!;
    byte += code < 0x80 ? 1 : code < 0x800 ? 2 : code < 0x10000 ? 3 : 4;
    index += character.length;
  }
  offsets.set(byte, index);
  const baseline = run.glyphs[0]!.y;
  // consecutive glyphs of one cluster (a ligature's parts, a base and its marks) form one group
  const groups: Array<{ cluster: number; start: number; x: number; right: number }> = [];
  for (const glyph of run.glyphs) {
    const start = offsets.get(glyph.cluster);
    if (start === undefined || glyph.advance === undefined || glyph.y !== baseline) return undefined;
    const last = groups[groups.length - 1];
    if (last && glyph.cluster === last.cluster) {
      last.right = Math.max(last.right, glyph.x + glyph.advance);
      continue;
    }
    if (last && glyph.cluster < last.cluster) return undefined;
    groups.push({ cluster: glyph.cluster, start, x: glyph.x, right: glyph.x + glyph.advance });
  }
  const words: PageTextWord[] = [];
  let word: { start: number; end: number; x: number; right: number } | undefined;
  for (let i = 0; i < groups.length; i += 1) {
    const group = groups[i]!;
    const end = groups[i + 1]?.start ?? run.text.length;
    if (/^\s+$/.test(run.text.slice(group.start, end))) {
      if (word) words.push({ text: run.text.slice(word.start, word.end), x: word.x, right: word.right, baseline });
      word = undefined;
      continue;
    }
    if (word) {
      word.end = end;
      word.right = Math.max(word.right, group.right);
    } else {
      word = { start: group.start, end, x: group.x, right: group.right };
    }
  }
  if (word) words.push({ text: run.text.slice(word.start, word.end), x: word.x, right: word.right, baseline });
  return words;
}
