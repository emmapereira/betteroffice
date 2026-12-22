// @betteroffice/docx declaration layout/render/pageText.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import type { DisplayPage, GlyphRunPrimitive } from './displayList';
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
export declare function pageTextRuns(page: DisplayPage): Map<GlyphRunPrimitive, PageTextWord[]>;
