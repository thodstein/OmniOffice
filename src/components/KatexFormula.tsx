import { useEffect, useRef } from 'react';
import katex from 'katex';

interface KatexFormulaProps {
  latex: string;
  displayMode?: boolean;
  className?: string;
}

/**
 * Renders a LaTeX math expression into a DOM node via KaTeX's native DOM renderer.
 */
export function KatexFormula({ latex, displayMode = false, className = '' }: KatexFormulaProps) {
  const containerRef = useRef<HTMLSpanElement | null>(null);

  useEffect(() => {
    const el = containerRef.current;
    if (!el) return;
    try {
      katex.render(latex || '', el, {
        throwOnError: false,
        displayMode,
        strict: false,
        trust: false,
      });
    } catch {
      el.textContent = latex;
    }
  }, [latex, displayMode]);

  return <span ref={containerRef} className={className} />;
}
