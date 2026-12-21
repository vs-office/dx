// The page layout of a Word document, computed the way Word computes it, without a DOM.

import type { Block, DocModel, PageSpec, ParagraphBlock, Run, SectionSpec, TableBlock } from './model.ts';

const EPSILON = 0.01;

export interface FontKey {
    family: string;
    size: number;
    b?: boolean | undefined;
    i?: boolean | undefined;
}

export interface FontMetrics {
    ascent: number;
    descent: number;
    natural: number;
}

export interface Measure {
    width: (ch: string, font: FontKey) => number;
    metrics: (font: FontKey) => FontMetrics;
}

export interface WordToken {
    kind: 'word';
    start: number;
    end: number;
    width: number;
    tail: number;
    spaces: number;
    inner: number;
    hang: number;
    fonts: FontKey[];
    text: string;
}

export interface BrToken {
    kind: 'br';
    start: number;
    end: number;
    width: number;
    tail: number;
    font: FontKey;
}

export interface TabToken {
    kind: 'tab';
    start: number;
    end: number;
    width: number;
    tail: number;
    font: FontKey;
}

export interface ImageToken {
    kind: 'image';
    start: number;
    end: number;
    width: number;
    tail: number;
    height: number;
}

export type Token = WordToken | BrToken | TabToken | ImageToken;

export interface TabPlacement {
    at: number;
    width: number;
}

export interface LayoutLine {
    start: number;
    end: number;
    x: number;
    offset: number;
    width: number;
    spaces: number;
    tabs: TabPlacement[];
    ascent: number;
    descent: number;
    natural: number;
    image: number;
    text: boolean;
    height: number;
    fit: number;
    single: number;
    room: number;
}

export interface ParagraphPagePart {
    block: number;
    from: number;
    to: number;
    lines?: [number, number] | undefined;
    first: boolean;
    last: boolean;
    empty?: boolean | undefined;
}

export interface TablePagePart {
    block: number;
    rows: [number, number];
    repeat: number;
    last: boolean;
}

export interface BoxPagePart {
    block: number;
    whole: true;
}

export type PagePart = ParagraphPagePart | TablePagePart | BoxPagePart;

export interface LayoutPage {
    section: number;
    first: boolean;
    hard: boolean;
    number: number;
    kind: 'first' | 'even' | 'default';
    parts: PagePart[];
}

export interface DocumentLayout {
    pages: LayoutPage[];
    steps: () => Generator<void, void, void>;
    linesOf: (block: ParagraphBlock, w: number) => LayoutLine[];
}

// ---------- characters ----------

// How many characters of a paragraph a run stands for; the renderer cuts runs by the same count.
export function runLength(run: Run): number {
    if (run.br || run.image) {
        return 1;
    }
    return run.text ? run.text.length : 0;
}

// Breaking spaces (the no-break space and the figure space are not), and the hyphens and dashes a line may break
// after (the non-breaking hyphen is not).
const SPACE = /[\u0020\u2000-\u2006\u2008-\u200A\u205F\u3000]/;
const BREAK_AFTER = /[-\u2010\u2012-\u2015]/;
// With East Asian layout on, these may hang past the right margin at the end of a line...
const HANGING = /[.,:;!?)\]}%»”’、。，．：；！？）」』]/;
// ...these never start a line, and these never end one (kinsoku).
const NO_LINE_START = /^[%)\]}»”’!?,.:;>、。，．：；！？）」』]/;
const NO_LINE_END = /[([{«“‘$（「『]$/;

function fontOf(run: Run, block: ParagraphBlock, model: DocModel | undefined): FontKey {
    const base = model?.font;
    const size = run.size ?? block.markSize ?? base?.size ?? 11;
    return {
        family: run.font ?? block.markFont ?? base?.family ?? 'Calibri',
        size: run.sup || run.sub ? size * 0.65 : size,
        b: Boolean(run.b),
        i: Boolean(run.i)
    };
}

// The pieces a line can break between: words with the spaces after them, tabs, line breaks and pictures. Every
// token keeps its character range, so that lines and pages can be cut there.
export function tokenize(
    block: ParagraphBlock,
    runs: Run[],
    model: DocModel | undefined,
    measure: Measure
): { tokens: Token[]; length: number } {
    const fe = Boolean(model?.feLayout);
    const tokens: Token[] = [];
    let pos = 0;
    let word: WordToken | null = null;
    const currentWord = (): WordToken | null => word;
    const flush = (): void => {
        if (word) {
            tokens.push(word);
            word = null;
        }
    };
    const start = (): WordToken => {
        const w: WordToken = {
            kind: 'word',
            start: pos,
            end: pos,
            width: 0,
            tail: 0,
            spaces: 0,
            inner: 0,
            hang: 0,
            fonts: [],
            text: ''
        };
        word = w;
        return w;
    };
    for (const run of runs) {
        if (run.br) {
            flush();
            tokens.push({ kind: 'br', start: pos, end: pos + 1, width: 0, tail: 0, font: fontOf(run, block, model) });
            pos += 1;
            continue;
        }
        if (run.image) {
            flush();
            const width = run.image.width ?? 0;
            const height = run.image.height ?? 0;
            tokens.push({ kind: 'image', start: pos, end: pos + 1, width, tail: 0, height });
            pos += 1;
            continue;
        }
        const text = run.text ?? '';
        const font = fontOf(run, block, model);
        for (let k = 0; k < text.length; k++) {
            const ch = text[k] ?? '';
            if (ch === '\t') {
                flush();
                tokens.push({ kind: 'tab', start: pos, end: pos + 1, width: 0, tail: 0, font });
                pos += 1;
                continue;
            }
            if (SPACE.test(ch)) {
                const wObj = currentWord() ?? start();
                wObj.tail += measure.width(ch, font);
                if (ch === ' ') {
                    wObj.spaces++;
                }
                wObj.end = pos + 1;
                wObj.fonts.push(font);
                pos += 1;
                continue;
            }
            const existing = currentWord();
            if (existing && existing.tail) {
                flush();
            }
            const wObj = currentWord() ?? start();
            const w = measure.width(ch, font);
            wObj.width += w;
            wObj.text += ch;
            wObj.hang = fe && HANGING.test(ch) ? w : 0;
            wObj.end = pos + 1;
            wObj.fonts.push(font);
            pos += 1;
            // A line may break after a hyphen or a dash, also where the next run begins.
            const nextCh = text[k + 1];
            if (BREAK_AFTER.test(ch) && !(nextCh !== undefined && SPACE.test(nextCh))) {
                flush();
            }
        }
    }
    flush();
    return { tokens: fe ? kinsoku(tokens) : tokens, length: pos };
}

// No break before a word that may not start a line, nor after one that may not end it: they are glued.
function kinsoku(tokens: Token[]): Token[] {
    const out: Token[] = [];
    for (const t of tokens) {
        const prev = out[out.length - 1];
        if (
            prev &&
            prev.kind === 'word' &&
            t.kind === 'word' &&
            (NO_LINE_START.test(t.text) || NO_LINE_END.test(prev.text))
        ) {
            prev.width += prev.tail + t.width;
            prev.inner += prev.spaces + t.inner;
            prev.tail = t.tail;
            prev.spaces = t.spaces;
            prev.hang = t.hang;
            prev.end = t.end;
            prev.text += t.text;
            prev.fonts.push(...t.fonts);
        } else {
            out.push(t);
        }
    }
    return out;
}

// ---------- lines ----------

// Symbol fonts of Word that the browser cannot measure as Word does (the system fonts of those names differ):
// ascent, descent and line gap in 2048ths of an em, from the fonts Word ships.
const WORD_FONT_METRICS: Record<string, readonly [number, number, number]> = {
    symbol: [2059, 450, 0],
    wingdings: [1841, 432, 0],
    'wingdings 2': [1727, 432, 0],
    'wingdings 3': [1900, 432, 0]
};

// One line of a font, in points: ascent (with the line gap above the text), descent and their sum.
function fontLine(measure: Measure, font: FontKey): FontMetrics {
    const known = WORD_FONT_METRICS[(font.family || '').toLowerCase()];
    if (known) {
        const k = font.size / 2048;
        return {
            ascent: (known[0] + known[2]) * k,
            descent: known[1] * k,
            natural: (known[0] + known[1] + known[2]) * k
        };
    }
    return measure.metrics(font);
}

// Left and right indent and the indent of the first line, in points.
function indents(block: ParagraphBlock): { left: number; right: number; first: number } {
    const layout = block.layout ?? {};
    return {
        left: block.list && !layout.left ? 18 * (block.list.level + 1) : (layout.left ?? 0),
        right: layout.right ?? 0,
        // A list item starts its text at the indent; its marker hangs in front of it.
        first: block.list ? 0 : (layout.first ?? 0)
    };
}

interface WorkingLine extends LayoutLine {
    pending: number;
}

// Breaks a paragraph into lines for a column `width` points wide and gives every line its height.
export function paragraphLines(
    block: ParagraphBlock,
    model: DocModel | undefined,
    measure: Measure,
    width: number,
    runs: Run[] = block.runs
): LayoutLine[] {
    const layout = block.layout ?? {};
    const { left, right, first } = indents(block);
    const tabStop = model?.tabStop ?? 36;
    const { tokens, length } = tokenize(block, runs, model, measure);
    const mark = fontOf({}, block, model);
    const markLine = fontLine(measure, mark);
    const end = width - right;
    const lines: WorkingLine[] = [];

    const makeLine = (at: number): WorkingLine => {
        const x = lines.length ? left : left + first;
        const l: WorkingLine = {
            start: at,
            end: at,
            x,
            offset: x,
            width: 0,
            spaces: 0,
            pending: 0,
            tabs: [],
            ascent: 0,
            descent: 0,
            natural: 0,
            image: 0,
            text: false,
            height: 0,
            fit: 0,
            single: 0,
            room: 0
        };
        if (!lines.length && block.list) {
            // The marker is part of the first line: its font can make the line taller.
            const family = block.list.metricFont ?? block.list.format?.font;
            if (family) {
                const m = fontLine(measure, {
                    family,
                    size: block.list.format?.size ?? mark.size
                });
                l.ascent = m.ascent;
                l.descent = m.descent;
            }
        }
        return l;
    };

    let line: WorkingLine = makeLine(0);

    const grow = (font: FontKey): void => {
        const m = fontLine(measure, font);
        line.ascent = Math.max(line.ascent, m.ascent);
        line.descent = Math.max(line.descent, m.descent);
        line.natural = Math.max(line.natural, m.natural);
        line.text = true;
    };
    const close = (): void => {
        lines.push(line);
    };

    for (const token of tokens) {
        if (token.kind === 'br') {
            grow(token.font);
            line.end = token.end;
            close();
            line = makeLine(token.end);
            continue;
        }
        if (token.kind === 'tab') {
            // The next default tab stop, measured from the margin.
            const next = (Math.floor((line.x + EPSILON) / tabStop) + 1) * tabStop;
            if (next > end && line.end > line.start) {
                close();
                line = makeLine(token.start);
            }
            const to = Math.max(line.x, Math.min(next, end));
            line.tabs.push({ at: token.start, width: to - line.x });
            line.x = to;
            line.width = line.x - line.offset;
            // Justification stretches the spaces after the last tab only.
            line.spaces = 0;
            line.pending = 0;
            line.end = token.end;
            grow(token.font);
            continue;
        }
        const hang = token.kind === 'word' ? token.hang : 0;
        if (line.x + token.width - hang > end + EPSILON && line.end > line.start) {
            close();
            line = makeLine(token.start);
        }
        if (token.kind === 'image') {
            line.image = Math.max(line.image, token.height);
        } else {
            for (const font of token.fonts) {
                grow(font);
            }
        }
        if (token.kind === 'word') {
            line.spaces += line.pending + token.inner;
            line.pending = token.spaces;
        } else {
            line.spaces += line.pending;
            line.pending = 0;
        }
        line.width = line.x + token.width - line.offset;
        line.x += token.width + token.tail;
        line.end = token.end;
    }
    if (line.end > line.start || !lines.length) {
        line.end = length;
        close();
    }

    const spacing = layout.line;
    return lines.map(l => {
        if (!l.text && !l.image) {
            l.ascent = Math.max(l.ascent, markLine.ascent);
            l.descent = Math.max(l.descent, markLine.descent);
        }
        const natural = l.natural || markLine.natural;
        // Nothing hangs below a picture alone on its line.
        const single = l.image
            ? Math.max(l.image, l.text ? l.ascent : 0) + (l.text ? l.descent : 0)
            : l.ascent + l.descent;
        let height: number;
        let fit: number;
        if (spacing && spacing.pt && !spacing.atLeast) {
            height = spacing.pt;
            fit = spacing.pt;
        } else if (spacing && spacing.atLeast && spacing.pt !== undefined) {
            height = Math.max(spacing.pt, single);
            fit = height;
        } else {
            const factor = spacing && spacing.factor !== undefined ? Math.max(0.06, spacing.factor) : 1;
            height = single + (factor - 1) * natural;
            // What multiple spacing adds hangs below the text and may run into the bottom margin.
            fit = Math.min(single, height);
        }
        return {
            start: l.start,
            end: l.end,
            x: l.x,
            offset: l.offset,
            width: l.width,
            spaces: l.spaces,
            tabs: l.tabs,
            ascent: l.ascent,
            descent: l.descent,
            natural: l.natural,
            image: l.image,
            text: l.text,
            height,
            fit,
            single,
            room: end - l.offset
        };
    });
}

// ---------- blocks ----------

export const CELL_MARGIN = 5.4;
const BORDER = 0.5;

function spacingOf(block: ParagraphBlock): { before: number; after: number } {
    const layout = block.layout ?? {};
    return { before: layout.before ?? 0, after: layout.after ?? 0 };
}

function sameStyle(a: ParagraphBlock | null, b: ParagraphBlock): boolean {
    return Boolean(a && a.sid && a.sid === b.sid);
}

// The gap between two paragraphs: the larger of the space after and the space before, without the sides that
// contextual spacing drops between paragraphs of one style.
function gapBetween(prev: ParagraphBlock | null, block: ParagraphBlock): number {
    const { before } = spacingOf(block);
    if (!prev) {
        return before;
    }
    const same = sameStyle(prev, block);
    const after = same && prev.layout?.contextual ? 0 : spacingOf(prev).after;
    const own = same && block.layout?.contextual ? 0 : before;
    return Math.max(after, own);
}

// The widths of the cells of every row, inside their margins.
export function cellWidths(block: TableBlock): number[][] {
    const grid = block.grid ?? [];
    return block.rows.map(row => {
        let col = 0;
        return row.map(cell => {
            const span = cell.colspan ?? 1;
            let w = 0;
            for (let k = col; k < col + span; k++) {
                w += grid[k] ?? 0;
            }
            col += span;
            return Math.max(1, w - 2 * CELL_MARGIN);
        });
    });
}

// The height of a stack of blocks (a cell, a text box, a header) laid out in `width` points. Framed paragraphs
// (a page number in a header) are placed by their frame and take no room.
function stackHeight(
    blocks: Block[],
    model: DocModel,
    measure: Measure,
    width: number,
    tableCache?: WeakMap<TableBlock, { height: number }[]>
): number {
    let height = 0;
    let prev: ParagraphBlock | null = null;
    for (const b of blocks) {
        if (b.type === 'pagebreak' || b.type === 'section') {
            continue;
        }
        if (b.type === 'p' && b.layout?.frame) {
            continue;
        }
        if (b.type === 'table') {
            height += tableRows(b, model, measure, tableCache).reduce((s, r) => s + r.height, 0);
            prev = null;
            continue;
        }
        if (b.type === 'box') {
            height += stackHeight(b.blocks, model, measure, Math.min(width, b.width ?? width), tableCache);
            prev = null;
            continue;
        }
        height += gapBetween(prev, b) - (prev ? spacingOf(prev).after : 0);
        height += paragraphLines(b, model, measure, width).reduce((s, l) => s + l.height, 0) + spacingOf(b).after;
        prev = b;
    }
    return height;
}

function tableRows(
    block: TableBlock,
    model: DocModel,
    measure: Measure,
    cache?: WeakMap<TableBlock, { height: number }[]>
): { height: number }[] {
    const cached = cache?.get(block);
    if (cached) {
        return cached;
    }
    const widths = cellWidths(block);
    const result = block.rows.map((row, r) => {
        let height = 0;
        row.forEach((cell, c) => {
            if (!cell.rowspan || cell.rowspan === 1) {
                const cellWidth = widths[r]?.[c] ?? 1;
                height = Math.max(height, stackHeight(cell.blocks, model, measure, cellWidth, cache));
            }
        });
        return { height: height + (block.borders === false ? 0 : BORDER) };
    });
    cache?.set(block, result);
    return result;
}

// ---------- pages ----------

const DEFAULT_PAGE: PageSpec = { width: 595.3, height: 841.9, top: 56.7, right: 56.7, bottom: 56.7, left: 56.7 };

// Lays the body out page by page. `layout.steps()` does one block per step; `layout.pages` grows as it goes.
export function createLayout(model: DocModel, measure: Measure): DocumentLayout {
    const blocks = model.blocks;
    const sections: SectionSpec[] = model.sections?.length ? model.sections : [{ header: {}, footer: {} }];
    const pageOf = (s: number): PageSpec => sections[s]?.page ?? model.page ?? DEFAULT_PAGE;
    const pages: LayoutPage[] = [];
    const lineCache = new WeakMap<ParagraphBlock, Map<number, LayoutLine[]>>();
    const tableCache = new WeakMap<TableBlock, { height: number }[]>();
    const hfCache = new Map<string, number>();

    let section = 0;
    let page: LayoutPage = { section: 0, first: true, hard: false, number: 0, kind: 'default', parts: [] };
    let number = 0;
    let y = 0;
    let room = 0;
    let width = 0;
    let prev: ParagraphBlock | null = null;
    let afterHard = false;

    // A header (or footer) pushes the body when it is taller than the margin.
    const hfHeight = (s: number, kind: string, which: 'header' | 'footer'): number => {
        const list = sections[s]?.[which][kind];
        if (!list || !list.length) {
            return 0;
        }
        const key = `${s}${which}${kind}`;
        const cached = hfCache.get(key);
        if (cached !== undefined) {
            return cached;
        }
        const p = pageOf(s);
        const h = stackHeight(list, model, measure, p.width - p.left - p.right, tableCache);
        hfCache.set(key, h);
        return h;
    };

    const newPage = (first: boolean, hard: boolean): void => {
        const sec = sections[section];
        number = first && sec?.start !== undefined ? sec.start : number + 1;
        const kind: 'first' | 'even' | 'default' =
            first && sec?.titlePg ? 'first' : model.evenOdd && number % 2 === 0 ? 'even' : 'default';
        const p = pageOf(section);
        const top = Math.max(p.top, (p.header ?? 36) + hfHeight(section, kind, 'header'));
        const bottom = Math.max(p.bottom, (p.footer ?? 36) + hfHeight(section, kind, 'footer'));
        page = { section, first, hard, number, kind, parts: [] };
        pages.push(page);
        room = p.height - top - bottom;
        width = p.width - p.left - p.right;
        y = 0;
        prev = null;
        afterHard = hard;
    };

    const linesFor = (b: ParagraphBlock, w: number): LayoutLine[] => {
        let byWidth = lineCache.get(b);
        if (!byWidth) {
            byWidth = new Map();
            lineCache.set(b, byWidth);
        }
        const cached = byWidth.get(w);
        if (cached) {
            return cached;
        }
        const lines = paragraphLines(b, model, measure, w);
        byWidth.set(w, lines);
        return lines;
    };
    const linesOf = (i: number): LayoutLine[] => {
        const b = blocks[i];
        if (!b || b.type !== 'p') {
            return [];
        }
        return linesFor(b, width);
    };
    const heightOf = (lines: LayoutLine[]): number => lines.reduce((s, l) => s + l.height, 0);
    // The height a run of lines needs on a page: the last one only needs its text to fit.
    const fitOf = (lines: LayoutLine[]): number => {
        const last = lines[lines.length - 1];
        return last ? heightOf(lines.slice(0, -1)) + last.fit : 0;
    };

    // The gap above a paragraph that starts here.
    const gapHere = (block: ParagraphBlock): number => {
        if (y === 0) {
            return afterHard ? 0 : spacingOf(block).before;
        }
        // The space after the paragraph before is already counted.
        return gapBetween(prev, block) - (prev ? spacingOf(prev).after : 0);
    };

    const placeParagraph = (i: number, block: ParagraphBlock): void => {
        const lines = linesOf(i);
        const layout = block.layout ?? {};
        const { after } = spacingOf(block);
        let k = 0;
        while (k < lines.length) {
            let used = k === 0 ? gapHere(block) : 0;
            let n = 0;
            while (k + n < lines.length) {
                const candidate = lines[k + n];
                if (!candidate || y + used + candidate.fit > room + EPSILON) {
                    break;
                }
                used += candidate.height;
                n++;
            }
            if (n === lines.length - k) {
                const fromLine = lines[k];
                const lastLine = lines[lines.length - 1];
                if (fromLine && lastLine) {
                    page.parts.push({
                        block: i,
                        from: fromLine.start,
                        to: lastLine.end,
                        lines: [k, lines.length],
                        first: k === 0,
                        last: true
                    });
                }
                y += used + after;
                prev = block;
                afterHard = false;
                return;
            }
            if (y > 0) {
                const rest = lines.length - k;
                if (layout.keepLines && k === 0) {
                    n = 0;
                } else if (!layout.noWidow) {
                    // No last line alone at the top of the next page: one more line goes along.
                    if (n > 0 && rest - n === 1) {
                        n -= 1;
                    }
                    // No first line alone at the bottom of this page: the paragraph starts on the next one.
                    if (k === 0 && n === 1) {
                        n = 0;
                    }
                }
            } else if (n === 0) {
                // Taller than a page: it takes the page anyway.
                n = 1;
            }
            if (n > 0) {
                const fromLine = lines[k];
                const toLine = lines[k + n - 1];
                if (fromLine && toLine) {
                    page.parts.push({
                        block: i,
                        from: fromLine.start,
                        to: toLine.end,
                        lines: [k, k + n],
                        first: k === 0,
                        last: false
                    });
                }
                afterHard = false;
            }
            k += n;
            newPage(false, false);
        }
    };

    const placeTable = (i: number, block: TableBlock): void => {
        const rows = tableRows(block, model, measure, tableCache);
        const header = block.headerRows ?? 0;
        const headerHeight = rows.slice(0, header).reduce((s, r) => s + r.height, 0);
        let r = 0;
        while (r < rows.length) {
            const repeat = r > 0 ? header : 0;
            let used = repeat ? headerHeight : 0;
            let n = 0;
            while (r + n < rows.length) {
                const row = rows[r + n];
                if (!row || y + used + row.height > room + EPSILON) {
                    break;
                }
                used += row.height;
                n++;
            }
            // The header rows are never left alone at the bottom of a page.
            if (r === 0 && header && n <= header && n < rows.length && y > 0) {
                n = 0;
            }
            if (n === 0 && y === 0) {
                const row = rows[r];
                n = 1;
                used += row ? row.height : 0;
            }
            if (n > 0) {
                page.parts.push({ block: i, rows: [r, r + n], repeat, last: r + n === rows.length });
                y += used;
                prev = null;
                afterHard = false;
            }
            r += n;
            if (r < rows.length) {
                newPage(false, false);
            }
        }
    };

    // What has to come along with a block that keeps with it.
    const headHeight = (i: number): number => {
        const b = blocks[i];
        if (!b) {
            return 0;
        }
        if (b.type === 'table') {
            const rows = tableRows(b, model, measure, tableCache);
            return rows.slice(0, (b.headerRows ?? 0) + 1).reduce((s, r) => s + r.height, 0);
        }
        if (b.type !== 'p') {
            return 0;
        }
        const lines = linesOf(i);
        // With widow control a paragraph of up to three lines cannot be split at all (2 + 1 leaves a widow).
        const count = b.layout?.keepLines ? lines.length : b.layout?.noWidow ? 1 : lines.length <= 3 ? lines.length : 2;
        return spacingOf(b).before + fitOf(lines.slice(0, count));
    };

    const keepTogether = (i: number, block: ParagraphBlock): void => {
        const layout = block.layout ?? {};
        let need = 0;
        let j = i;
        while (j < blocks.length) {
            const candidate = blocks[j];
            if (!candidate || candidate.type !== 'p' || !candidate.layout?.keepNext || candidate.pageBreakOnly) {
                break;
            }
            need +=
                (j === i ? gapHere(candidate) : spacingOf(candidate).before) +
                heightOf(linesOf(j)) +
                spacingOf(candidate).after;
            j++;
        }
        const nextBlock = blocks[j];
        if (j > i && nextBlock && nextBlock.type !== 'pagebreak' && nextBlock.type !== 'section') {
            need += headHeight(j);
        } else if (layout.keepLines) {
            need = gapHere(block) + fitOf(linesOf(i));
        } else {
            return;
        }
        if (y + need > room + EPSILON && need <= room + EPSILON) {
            newPage(false, false);
        }
    };

    function* steps(): Generator<void, void, void> {
        newPage(true, false);
        let pendingBreak = false;
        let pendingFirst = false;
        for (let i = 0; i < blocks.length; i++) {
            const block = blocks[i];
            if (!block) {
                continue;
            }
            if (block.type === 'pagebreak') {
                pendingBreak = true;
                continue;
            }
            if (block.type === 'section') {
                section++;
                pendingFirst = pendingFirst || Boolean(block.newPage);
                continue;
            }
            if (pendingBreak) {
                newPage(pendingFirst, true);
                pendingBreak = false;
                pendingFirst = false;
            }
            if (block.type === 'table') {
                placeTable(i, block);
            } else if (block.type === 'box') {
                const h = stackHeight(block.blocks, model, measure, Math.min(width, block.width ?? width), tableCache);
                if (y + h > room + EPSILON && y > 0) {
                    newPage(false, false);
                }
                page.parts.push({ block: i, whole: true });
                y += h;
                prev = null;
            } else if (block.type === 'p') {
                if (block.pageBreakOnly) {
                    page.parts.push({ block: i, from: 0, to: 0, first: true, last: true, empty: true });
                } else {
                    if (block.layout?.pageBreakBefore && y > 0) {
                        newPage(false, false);
                    }
                    if (y > 0) {
                        keepTogether(i, block);
                    }
                    placeParagraph(i, block);
                }
            }
            yield;
        }
    }

    return {
        pages,
        steps,
        linesOf: (block: ParagraphBlock, w: number) => linesFor(block, w)
    };
}

export function layoutDocument(model: DocModel, measure: Measure): { pages: LayoutPage[] } {
    const layout = createLayout(model, measure);
    const steps = layout.steps();
    while (!steps.next().done) {
        // drained
    }
    return { pages: layout.pages };
}
