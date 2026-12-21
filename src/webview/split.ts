// Splits a paragraph between two of its lines, the way Word breaks a page inside a paragraph.

interface Chars {
    count: number;
    rect(index: number): DOMRect;
    at(index: number): [Text, number];
}

function chars(p: HTMLElement): Chars {
    const nodes: Text[] = [];
    const starts: number[] = [];
    let count = 0;
    const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
        if (!(n instanceof Text)) {
            continue;
        }
        if (!n.data.length || n.parentElement?.closest('.dx-marker')) {
            continue;
        }
        nodes.push(n);
        starts.push(count);
        count += n.data.length;
    }
    const range = document.createRange();
    const at = (index: number): [Text, number] => {
        let lo = 0;
        let hi = nodes.length - 1;
        while (lo < hi) {
            const mid = (lo + hi + 1) >> 1;
            if ((starts[mid] ?? 0) <= index) {
                lo = mid;
            } else {
                hi = mid - 1;
            }
        }
        const node = nodes[lo];
        if (!node) {
            throw new Error('Character index out of bounds.');
        }
        return [node, index - (starts[lo] ?? 0)];
    };
    const rect = (index: number): DOMRect => {
        for (let i = index; i < Math.min(count, index + 40); i++) {
            const [node, offset] = at(i);
            range.setStart(node, offset);
            range.setEnd(node, offset + 1);
            const r = range.getBoundingClientRect();
            if (r.height > 0) {
                return r;
            }
        }
        const [node, offset] = at(Math.min(index, count - 1));
        range.setStart(node, offset);
        range.setEnd(node, offset + 1);
        return range.getBoundingClientRect();
    };
    return { count, rect, at };
}

function first(from: number, to: number, test: (i: number) => boolean): number {
    let lo = from;
    let hi = to;
    while (lo < hi) {
        const mid = (lo + hi) >> 1;
        if (test(mid)) {
            hi = mid;
        } else {
            lo = mid + 1;
        }
    }
    return lo;
}

export function splitParagraph(p: HTMLElement, limit: number, scale: number): HTMLElement | null {
    const c = chars(p);
    if (c.count < 2) {
        return null;
    }
    const lineHeight = parseFloat(getComputedStyle(p).lineHeight);
    const bottomOf = (i: number): number => {
        const r = c.rect(i);
        const lead = isFinite(lineHeight) ? Math.max(0, (lineHeight * scale - r.height) / 2) : 0;
        return r.bottom + lead;
    };
    const sameLine = 2 * scale;

    const over = first(0, c.count, i => bottomOf(i) > limit);
    if (over === 0 || over >= c.count) {
        return null;
    }
    const lineStart = (i: number): number => {
        const top = c.rect(i).top;
        return first(0, i, j => c.rect(j).top > top - sameLine);
    };
    let cut = lineStart(over);
    const secondLine = first(0, c.count, i => c.rect(i).top > c.rect(0).top + sameLine);
    const lastLine = first(0, c.count, i => c.rect(i).top > c.rect(c.count - 1).top - sameLine);
    if (secondLine >= c.count) {
        return null;
    }
    if (cut >= lastLine) {
        cut = lineStart(cut - 1);
    }
    if (cut <= secondLine) {
        return null;
    }

    const [node, offset] = c.at(cut);
    const range = document.createRange();
    range.setStart(node, offset);
    range.setEnd(p, p.childNodes.length);
    const tail = range.extractContents();
    const rest = p.cloneNode(false);
    if (!(rest instanceof HTMLElement)) {
        return null;
    }
    rest.classList.add('dx-cont');
    rest.style.textIndent = '0pt';
    rest.style.marginTop = '0';
    rest.appendChild(tail);
    p.style.marginBottom = '0';
    p.classList.remove('dx-keep');
    if (p.style.textAlign === 'justify') {
        p.style.textAlignLast = 'justify';
    }
    p.after(rest);
    return rest;
}
