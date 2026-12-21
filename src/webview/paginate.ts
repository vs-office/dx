// Cuts a sheet that holds more than one page of content into pages.

import { splitParagraph } from './split.ts';

export interface Measure {
    capacity: number;
    scale: number;
}

export interface PageHost {
    measure(sheet: HTMLElement): Measure | undefined;
    bodyOf(sheet: HTMLElement): HTMLElement;
    follow(sheet: HTMLElement): HTMLElement;
    splitTable(wrap: HTMLElement, limit: number): boolean;
    label(sheet: HTMLElement): number;
}

const OPEN_MIN_PAGES = 3;

export function cutSheet(host: PageHost, sheet: HTMLElement, final: boolean): HTMLElement {
    const first = host.measure(sheet);
    const last = host.bodyOf(sheet).lastElementChild;
    if (!first || !last) {
        return sheet;
    }
    const ratio =
        (last.getBoundingClientRect().bottom - host.bodyOf(sheet).getBoundingClientRect().top) / first.capacity;
    const pages = Math.round(ratio);
    if (final ? pages < 2 : ratio < OPEN_MIN_PAGES) {
        return sheet;
    }
    console.log('[dx] sheet ' + host.label(sheet) + ' holds ' + ratio.toFixed(2) + ' pages, cut into ' + pages);

    let cur = sheet;
    for (let left = pages; left > 1; left--) {
        const measure = host.measure(cur);
        const body = host.bodyOf(cur);
        if (!measure) {
            break;
        }
        const limit = body.getBoundingClientRect().top + measure.capacity;

        let kids = Array.from(body.children).filter((el): el is HTMLElement => el instanceof HTMLElement);
        const table = kids.find(c => {
            if (!c.classList.contains('dx-table-wrap')) {
                return false;
            }
            const r = c.getBoundingClientRect();
            return r.top < limit - 1 && r.bottom > limit + 1;
        });
        if (table && host.splitTable(table, limit)) {
            kids = Array.from(body.children).filter((el): el is HTMLElement => el instanceof HTMLElement);
        }

        let at = kids.findIndex(c => c.getBoundingClientRect().bottom > limit + 0.5);
        if (at < 0) {
            break;
        }
        const target = kids[at];
        if (target && target.classList.contains('dx-p') && splitParagraph(target, limit, measure.scale)) {
            at++;
            kids = Array.from(body.children).filter((el): el is HTMLElement => el instanceof HTMLElement);
        }
        at = Math.max(at, 1);
        while (at > 1 && kids[at - 1]?.classList.contains('dx-keep')) {
            at--;
        }
        if (at >= kids.length) {
            break;
        }
        const next = host.follow(cur);
        host.bodyOf(next).append(...kids.slice(at));
        cur = next;
    }
    return cur;
}
