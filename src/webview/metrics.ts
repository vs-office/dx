// Font measuring for the layout engine in the webview, the way Word measures: advance widths without kerning or
// ligatures (a canvas with both off), and the height of a line of a font as ascent + descent + line gap, which is
// the browser's `line-height: normal`.

import type { FontKey, FontMetrics, Measure } from './core/layout.ts';

const GENERIC_SERIF = /times|georgia|cambria|garamond|serif|book|minion|palatino/i;
const GENERIC_MONO = /courier|consolas|mono|menlo/i;

export const DEFAULT_STACK = 'Calibri, Carlito, sans-serif';

export function fontStack(name: string | undefined): string {
    if (!name) {
        return '';
    }
    const generic = GENERIC_MONO.test(name) ? 'monospace' : GENERIC_SERIF.test(name) ? 'serif' : 'sans-serif';
    return `"${name.replace(/["\\]/g, '')}", ${generic}`;
}

export type { FontKey as Font, Measure };

interface WordCanvasContext extends CanvasRenderingContext2D {
    fontVariantLigatures?: string;
}

const SIZE = 100;
const PROBE_SIZE = 1000;

// Ascent (with the line gap above the text), descent and units per em of the fonts Word documents mostly use.
const FONT_LINES: Record<string, readonly [number, number, number]> = {
    'times new roman': [1912, 443, 2048],
    arial: [1921, 434, 2048],
    calibri: [1950, 550, 2048],
    cambria: [1946, 455, 2048],
    'courier new': [1705, 615, 2048],
    aptos: [1923, 577, 2048],
    georgia: [1878, 449, 2048],
    verdana: [2059, 430, 2048],
    tahoma: [2049, 423, 2048],
    'trebuchet ms': [1923, 455, 2048]
};

function css(font: FontKey): string {
    return `${font.i ? 'italic ' : ''}${font.b ? 'bold ' : ''}${SIZE}px ${fontStack(font.family) || DEFAULT_STACK}`;
}

const ratios = new Map<string, number>();
let probe: HTMLElement | undefined;

// The height of a line of the font at `line-height: normal`, in ems.
export function lineRatio(stack: string, bold = false, italic = false): number {
    const key = stack + (bold ? 'b' : '') + (italic ? 'i' : '');
    const known = ratios.get(key);
    if (known !== undefined) {
        return known;
    }
    if (!probe) {
        probe = document.createElement('div');
        probe.style.cssText = 'position:absolute;left:-9999px;top:0;visibility:hidden;white-space:nowrap';
        probe.appendChild(document.createElement('span'));
        document.body.appendChild(probe);
    }
    const span = probe.firstChild;
    if (!(span instanceof HTMLElement)) {
        return 1.15;
    }
    span.style.cssText = `display:inline-block;font:${italic ? 'italic ' : ''}${bold ? 'bold ' : ''}${PROBE_SIZE}px ${stack};line-height:normal`;
    span.textContent = 'Hg';
    const ratio = span.getBoundingClientRect().height / PROBE_SIZE;
    const value = ratio > 0.5 && ratio < 3 ? ratio : 1.15;
    ratios.set(key, value);
    return value;
}

export function createMeasure(): Measure {
    const ctx: WordCanvasContext | null = document.createElement('canvas').getContext('2d');
    if (!ctx) {
        throw new Error('Could not create 2D canvas context for font measurement.');
    }
    // Word sets text without kerning and without ligatures unless a run asks for them.
    ctx.fontKerning = 'none';
    ctx.textRendering = 'optimizeSpeed';
    ctx.fontVariantLigatures = 'none';
    const widths = new Map<string, number>();
    const lines = new Map<string, FontMetrics>();
    let current = '';
    const use = (font: FontKey): string => {
        const f = css(font);
        if (f !== current) {
            ctx.font = f;
            current = f;
        }
        return f;
    };
    return {
        width(text: string, font: FontKey): number {
            const key = css(font) + '\u0000' + text;
            let w = widths.get(key);
            if (w === undefined) {
                use(font);
                w = ctx.measureText(text).width / SIZE;
                widths.set(key, w);
            }
            return w * font.size;
        },
        metrics(font: FontKey): FontMetrics {
            const key = css(font);
            let m = lines.get(key);
            if (!m) {
                const known = FONT_LINES[font.family.toLowerCase()];
                if (known) {
                    m = {
                        ascent: known[0] / known[2],
                        descent: known[1] / known[2],
                        natural: (known[0] + known[1]) / known[2]
                    };
                } else {
                    use(font);
                    const box = ctx.measureText('Hg');
                    const natural = lineRatio(
                        fontStack(font.family) || DEFAULT_STACK,
                        Boolean(font.b),
                        Boolean(font.i)
                    );
                    const descent = (box.fontBoundingBoxDescent || 0.216 * SIZE) / SIZE;
                    // The line gap sits above the text, in the ascent.
                    m = { ascent: natural - descent, descent, natural };
                }
                lines.set(key, m);
            }
            return { ascent: m.ascent * font.size, descent: m.descent * font.size, natural: m.natural * font.size };
        }
    };
}
