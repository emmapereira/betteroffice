import { useContext, useLayoutEffect, useRef, type ReactElement } from 'react';
import type { DisplayPage } from '@betteroffice/docx/layout/render';
import { PageTextFontsContext, renderPageText } from './pageTextLayer';

/**
 * Shows a page's plain text as HTML over its canvas, in the engine's fonts and positions, when the
 * editor's `textRendering` is `'dom'`. Decorative only: the page mirror stays the accessible text.
 */
export function PageTextOverlay({ page, revision }: { page: DisplayPage; revision: number }): ReactElement | null {
  const fonts = useContext(PageTextFontsContext);
  const layer = useRef<HTMLDivElement>(null);
  useLayoutEffect(() => {
    const element = layer.current;
    if (!fonts || !element) return;
    const render = () => renderPageText(element, page, fonts);
    render();
    const stop = fonts.subscribe(render);
    return () => {
      stop();
      element.replaceChildren();
    };
  }, [fonts, page, revision]);
  if (!fonts) return null;
  return <div ref={layer} className="paged-editor__page-text" aria-hidden="true" data-page-width={page.width}
    style={{ position: 'absolute', inset: 0, pointerEvents: 'none', userSelect: 'none', overflow: 'hidden' }} />;
}
