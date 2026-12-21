// The .docx and .doc viewer. The format is decided by the bytes, not by the file name.
import { readDocx, writeDocx } from './core/docx.ts';
import type { DocxDocument } from './core/docx.ts';
import { readDoc } from './core/doc.ts';
import type { DocModel, DocxEdit, DocxEditSegment } from './core/model.ts';
import { modelToMarkdown } from './markdown.ts';
import { Renderer } from './render.ts';
import {
    Shell,
    ViewState,
    readOptions,
    post,
    h,
    icon,
    button,
    ICONS,
    errorText,
    toBytes,
    fetchDirect,
    interceptLinks,
    isRecord
} from './shell.ts';
import type { FindQuery } from './shell.ts';

interface CssHighlight {
    add(...ranges: Range[]): void;
}
interface CssHighlightRegistry {
    set(name: string, highlight: CssHighlight): void;
    delete(name: string): void;
}
interface CssWithHighlights {
    highlights?: CssHighlightRegistry;
}
type HighlightConstructor = new (...ranges: Range[]) => CssHighlight;

interface WordSavedState {
    zoom: number | 'fit';
    scroll: number;
}

function parseSavedState(raw: Record<string, unknown> | null): WordSavedState | null {
    if (!raw) {
        return null;
    }
    const z = raw['zoom'];
    const zoom: number | 'fit' = z === 'fit' ? 'fit' : typeof z === 'number' ? z : 'fit';
    const scroll = typeof raw['scroll'] === 'number' ? raw['scroll'] : 0;
    return { zoom, scroll };
}

function parseFindQuery(json: string): FindQuery | null {
    try {
        const parsed: unknown = JSON.parse(json);
        if (
            isRecord(parsed) &&
            typeof parsed['query'] === 'string' &&
            typeof parsed['caseSensitive'] === 'boolean' &&
            typeof parsed['entireWord'] === 'boolean'
        ) {
            return {
                query: parsed['query'],
                caseSensitive: parsed['caseSensitive'],
                entireWord: parsed['entireWord']
            };
        }
    } catch {
        // Invalid JSON.
    }
    return null;
}

const t0 = performance.now();
const options = readOptions();
const appEl = document.getElementById('app');
if (!appEl) {
    throw new Error('Missing #app mount point.');
}
const shell = new Shell(appEl);
const viewState = new ViewState(options, '1');
const PX_PER_PT = 4 / 3;
const CHUNK_MIN_BLOCKS = 300;
const SLICE_MS = 12;

const scroller = h('div', 'dx-scroll');
scroller.tabIndex = 0;
const pagesEl = h('div', 'dx-pages');
scroller.appendChild(pagesEl);
shell.main.appendChild(scroller);

let docx: DocxDocument | undefined;
let currentModel: DocModel | undefined;
let pages: HTMLElement[] = [];
let images: string[] = [];
let words = 0;
let pageWidthPt = 595.3;
let zoom = 1;
let fitWidth = false;
let canEdit = false;
let editing = false;
let changeReported = false;
const dirty = new Set<number>();
let saved: WordSavedState | null = parseSavedState(viewState.load());
let loading = false;
let renderToken = 0;
let renderer: Renderer | undefined;
let interacted = false;

// ---------- toolbar ----------

const editBtn = button('dx-labeled', 'Edit the text of the document', icon(ICONS.pen));
editBtn.appendChild(h('span', '', 'Edit'));
editBtn.style.display = 'none';
const fitBtn = button('', 'Fit width', icon(ICONS.fitWidth));
const copyMdBtn = button('', 'Copy as Markdown', icon(ICONS.copy));
copyMdBtn.style.display = 'none';
const readOnlyTag = h('span', 'dx-tag', 'Read-only');
readOnlyTag.style.display = 'none';
shell.left.append(editBtn, fitBtn, copyMdBtn, readOnlyTag);

editBtn.addEventListener('click', () => setEditing(!editing));
fitBtn.addEventListener('click', () => {
    fitWidth = true;
    applyZoom(fitZoom());
});
copyMdBtn.addEventListener('click', () => {
    if (!currentModel) {
        return;
    }
    const md = modelToMarkdown(currentModel);
    void navigator.clipboard.writeText(md).then(
        () => {
            shell.setMessage('Copied as Markdown');
        },
        () => {
            shell.setMessage('Could not copy to clipboard');
        }
    );
});

function setEditing(on: boolean): void {
    editing = on && canEdit;
    pagesEl.contentEditable = editing ? 'true' : 'false';
    pagesEl.spellcheck = false;
    pagesEl.classList.toggle('dx-editing', editing);
    editBtn.classList.toggle('on', editing);
    editBtn.setAttribute('aria-pressed', String(editing));
    shell.setMessage(editing ? 'Editing: text changes only, Ctrl+S saves' : canEdit ? 'Ready' : 'Read-only');
}

// ---------- zoom and position ----------

function fitZoom(): number {
    const available = scroller.clientWidth - 48;
    return available > 0 ? Math.min(4, Math.max(0.25, available / (pageWidthPt * PX_PER_PT))) : 1;
}

function applyZoom(z: number): void {
    const anchor = scroller.scrollTop / Math.max(1, scroller.scrollHeight);
    zoom = z;
    pagesEl.style.setProperty('zoom', String(z));
    scroller.scrollTop = anchor * scroller.scrollHeight;
    shell.showZoom(z);
    updatePage();
    saveState();
}

shell.enableZoom({
    get: () => zoom,
    set: z => {
        fitWidth = false;
        applyZoom(z);
    },
    reset: () => {
        fitWidth = false;
        applyZoom(1);
    }
});

new ResizeObserver(() => {
    if (fitWidth) {
        applyZoom(fitZoom());
    }
}).observe(scroller);

function saveState(): void {
    if (loading) {
        return;
    }
    viewState.save({
        zoom: fitWidth ? 'fit' : zoom,
        scroll: scroller.scrollTop / Math.max(1, scroller.scrollHeight)
    });
}

for (const type of ['wheel', 'keydown', 'pointerdown']) {
    scroller.addEventListener(
        type,
        () => {
            interacted = true;
        },
        { passive: true }
    );
}

let pageFrame = 0;
function updatePage(): void {
    if (pageFrame) {
        return;
    }
    pageFrame = requestAnimationFrame(() => {
        pageFrame = 0;
        const view = scroller.getBoundingClientRect();
        const middle = view.top + view.height / 3;
        let current = 1;
        if (pages.length > 0) {
            let lo = 0;
            let hi = pages.length - 1;
            while (lo <= hi) {
                const mid = (lo + hi) >> 1;
                const page = pages[mid];
                if (page && page.getBoundingClientRect().top <= middle) {
                    current = mid + 1;
                    lo = mid + 1;
                } else {
                    hi = mid - 1;
                }
            }
        }
        const count = words.toLocaleString() + (words === 1 ? ' word' : ' words');
        shell.setInfo(pages.length ? `Page ${current} of ${pages.length}  ·  ${count}` : '');
    });
}

scroller.addEventListener(
    'scroll',
    () => {
        updatePage();
        saveState();
    },
    { passive: true }
);

// ---------- find ----------

function getHighlightRegistry(): CssHighlightRegistry | undefined {
    const cssObj: unknown = Reflect.get(globalThis, 'CSS');
    if (isRecord(cssObj)) {
        const registry = (cssObj as CssWithHighlights).highlights;
        return registry;
    }
    return undefined;
}

function getHighlightCtor(): HighlightConstructor | undefined {
    const ctor: unknown = Reflect.get(globalThis, 'Highlight');
    return typeof ctor === 'function' ? (ctor as HighlightConstructor) : undefined;
}

interface SearchEntry {
    nodes: Text[];
    starts: number[];
    text: string;
}

const highlights = getHighlightRegistry();
const HighlightCtor = getHighlightCtor();
let searchIndex: SearchEntry[] | null = null;
let matches: Range[] = [];
let matchIndex = -1;
let matchKey = '';

function escapeRegExp(s: string): string {
    return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function buildSearchIndex(): SearchEntry[] {
    const entries: SearchEntry[] = [];
    for (const p of Array.from(pagesEl.querySelectorAll('.dx-body .dx-p'))) {
        const nodes: Text[] = [];
        const starts: number[] = [];
        let text = '';
        const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT, {
            acceptNode: n =>
                n.parentElement?.closest('.dx-marker') ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT
        });
        for (let n = walker.nextNode(); n; n = walker.nextNode()) {
            if (!(n instanceof Text)) {
                continue;
            }
            if (n.parentElement?.closest('.dx-p') !== p) {
                continue;
            }
            nodes.push(n);
            starts.push(text.length);
            text += n.data;
        }
        if (text) {
            entries.push({ nodes, starts, text });
        }
    }
    return entries;
}

function search(q: FindQuery): void {
    matches = [];
    if (!searchIndex) {
        searchIndex = buildSearchIndex();
    }
    const flags = 'gu' + (q.caseSensitive ? '' : 'i');
    const body = escapeRegExp(q.query);
    const re = new RegExp(q.entireWord ? `(?<![\\p{L}\\p{N}_])${body}(?![\\p{L}\\p{N}_])` : body, flags);
    for (const entry of searchIndex) {
        const { nodes, starts, text } = entry;
        const locate = (offset: number, end: boolean): [Text, number] | undefined => {
            let i = nodes.length - 1;
            while (i > 0 && ((starts[i] ?? 0) > offset || (end && (starts[i] ?? 0) === offset))) {
                i--;
            }
            const node = nodes[i];
            if (!node) {
                return undefined;
            }
            return [node, offset - (starts[i] ?? 0)];
        };
        re.lastIndex = 0;
        let m: RegExpExecArray | null;
        while ((m = re.exec(text)) && matches.length < 10000) {
            if (!m[0].length) {
                re.lastIndex++;
                continue;
            }
            const startLoc = locate(m.index, false);
            const endLoc = locate(m.index + m[0].length, true);
            if (!startLoc || !endLoc) {
                continue;
            }
            const range = document.createRange();
            range.setStart(startLoc[0], startLoc[1]);
            range.setEnd(endLoc[0], endLoc[1]);
            matches.push(range);
        }
    }
    if (highlights && HighlightCtor) {
        highlights.set('dx-find', new HighlightCtor(...matches));
    }
}

function showMatch(index: number): void {
    matchIndex = index;
    const range = matches[index];
    if (highlights && HighlightCtor) {
        if (range) {
            highlights.set('dx-find-current', new HighlightCtor(range));
        } else {
            highlights.delete('dx-find-current');
        }
    }
    shell.setFindCount(range ? index + 1 : 0, matches.length);
    if (range) {
        const r = range.getBoundingClientRect();
        const view = scroller.getBoundingClientRect();
        if (r.top < view.top + 20 || r.bottom > view.bottom - 20) {
            scroller.scrollTop += r.top - view.top - view.height / 3;
        }
        if (r.left < view.left || r.right > view.right) {
            scroller.scrollLeft += r.left - view.left - view.width / 3;
        }
    }
}

function runFind(q: FindQuery): void {
    search(q);
    matchKey = JSON.stringify(q);
    const top = scroller.getBoundingClientRect().top;
    const first = matches.findIndex(r => r.getBoundingClientRect().bottom >= top);
    showMatch(matches.length ? Math.max(0, first) : -1);
}

const findHandler = {
    find: runFind,
    next: (q: FindQuery, previous: boolean): void => {
        if (JSON.stringify(q) !== matchKey) {
            runFind(q);
            return;
        }
        if (!matches.length) {
            shell.setFindCount(0, 0);
            return;
        }
        showMatch((matchIndex + (previous ? matches.length - 1 : 1)) % matches.length);
    },
    clear: (): void => {
        matches = [];
        matchIndex = -1;
        matchKey = '';
        if (highlights) {
            highlights.delete('dx-find');
            highlights.delete('dx-find-current');
        }
    }
};
shell.findHandler = findHandler;

// ---------- editing ----------

const paragraphOf = (node: Node | null): HTMLElement | null => {
    const el = node instanceof Element ? node : node?.parentElement;
    return el ? el.closest<HTMLElement>('.dx-p[data-p]') : null;
};

let inputParagraph: HTMLElement | null = null;

pagesEl.addEventListener('beforeinput', (e: InputEvent) => {
    inputParagraph = null;
    if (!editing) {
        e.preventDefault();
        return;
    }
    const type = e.inputType;
    if (type === 'historyUndo' || type === 'historyRedo') {
        return;
    }
    if (
        type === 'insertParagraph' ||
        type === 'insertLineBreak' ||
        type.startsWith('format') ||
        type === 'insertFromDrop' ||
        type === 'deleteByDrag' ||
        type === 'insertLink' ||
        type === 'insertOrderedList' ||
        type === 'insertUnorderedList' ||
        type === 'insertHorizontalRule'
    ) {
        e.preventDefault();
        return;
    }
    const ranges: StaticRange[] = e.getTargetRanges();
    const selection = window.getSelection();
    const pairs: [Node, Node][] = ranges.length
        ? ranges.map(r => [r.startContainer, r.endContainer])
        : selection && selection.rangeCount
          ? [[selection.getRangeAt(0).startContainer, selection.getRangeAt(0).endContainer]]
          : [];
    for (const [start, end] of pairs) {
        const a = paragraphOf(start);
        if (!a || a !== paragraphOf(end)) {
            e.preventDefault();
            return;
        }
        inputParagraph = a;
    }
    if (!pairs.length) {
        e.preventDefault();
    }
});

pagesEl.addEventListener('input', () => {
    const selection = window.getSelection();
    for (const p of [inputParagraph, selection ? paragraphOf(selection.anchorNode) : null]) {
        const pId = p?.dataset['p'];
        if (pId !== undefined) {
            dirty.add(+pId);
        }
    }
    inputParagraph = null;
    searchIndex = null;
    if (!changeReported) {
        changeReported = true;
        post({ changed: true, reason: 'Edit text' });
    }
    if (matchKey) {
        const q = parseFindQuery(matchKey);
        if (q) {
            search(q);
            showMatch(Math.min(matchIndex, matches.length - 1));
        }
    }
});

pagesEl.addEventListener('paste', e => {
    e.preventDefault();
    if (!editing || !e.clipboardData) {
        return;
    }
    const text = e.clipboardData.getData('text/plain').replace(/\s*[\r\n]+\s*/g, ' ');
    if (text) {
        document.execCommand('insertText', false, text);
    }
});
pagesEl.addEventListener('drop', e => e.preventDefault());

document.addEventListener('keydown', e => {
    if (e.key === 'Escape' && editing && !shell.findOpen) {
        setEditing(false);
        return;
    }
    const active = document.activeElement;
    const inInput = active instanceof HTMLInputElement || active instanceof HTMLTextAreaElement;
    if (editing || inInput || e.ctrlKey || e.metaKey || e.altKey || !pages.length) {
        return;
    }
    if (e.key === 'Home') {
        e.preventDefault();
        scroller.scrollTop = 0;
    } else if (e.key === 'End') {
        e.preventDefault();
        scroller.scrollTop = scroller.scrollHeight;
    }
});

function segments(p: HTMLElement): DocxEditSegment[] {
    const out: DocxEditSegment[] = [];
    const seen = new Set<number>();
    const walk = (node: Node): void => {
        for (const c of Array.from(node.childNodes)) {
            if (c instanceof Text) {
                out.push({ text: c.data });
            } else if (c instanceof HTMLElement) {
                if (c.classList.contains('dx-marker')) {
                    continue;
                }
                const slot = c.dataset['s'];
                const last = out[out.length - 1];
                if (slot !== undefined && last && last.slot === +slot) {
                    last.text += c.textContent ?? '';
                } else if (slot !== undefined && !seen.has(+slot)) {
                    seen.add(+slot);
                    out.push({ slot: +slot, text: c.textContent ?? '' });
                } else if (c.tagName !== 'BR') {
                    walk(c);
                }
            }
        }
    };
    walk(p);
    return out;
}

function joinSlots(list: DocxEditSegment[]): DocxEditSegment[] {
    const out: DocxEditSegment[] = [];
    for (const segment of list) {
        const prev = out[out.length - 1];
        if (prev && segment.slot !== undefined && prev.slot === segment.slot) {
            prev.text += segment.text;
        } else {
            out.push({ ...segment });
        }
    }
    return out;
}

function getData(requestId: number): void {
    try {
        if (!docx) {
            throw new Error('This document cannot be saved by dx.');
        }
        const edits: DocxEdit[] = [];
        for (const id of dirty) {
            const parts = Array.from(pagesEl.querySelectorAll<HTMLElement>(`.dx-p[data-p="${id}"]`));
            if (parts.length) {
                edits.push({ p: id, segments: joinSlots(parts.flatMap(segments)) });
            }
        }
        const body = writeDocx(docx, edits);
        changeReported = false;
        post({ response: true, requestId, body });
    } catch (error: unknown) {
        post({ response: true, requestId, error: errorText(error) });
    }
}

interceptLinks(pagesEl, () => !editing);

// ---------- loading ----------

function detect(bytes: Uint8Array): 'docx' | 'doc' | 'rtf' | 'unknown' {
    if (bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b) {
        return 'docx';
    }
    if (bytes.length >= 8 && bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0) {
        return 'doc';
    }
    if (String.fromCharCode(...Array.from(bytes.subarray(0, 5))) === '{\\rtf') {
        return 'rtf';
    }
    return 'unknown';
}

function load(bytes: Uint8Array, editable: boolean): void {
    const token = ++renderToken;
    loading = false;
    if (renderer) {
        renderer.dispose();
    }
    const keep: WordSavedState | null = pagesEl.childNodes.length
        ? { zoom: fitWidth ? 'fit' : zoom, scroll: scroller.scrollTop / Math.max(1, scroller.scrollHeight) }
        : null;
    for (const url of images) {
        URL.revokeObjectURL(url);
    }
    findHandler.clear();
    searchIndex = null;
    pagesEl.textContent = '';
    dirty.clear();
    changeReported = false;
    docx = undefined;
    currentModel = undefined;
    copyMdBtn.style.display = 'none';
    let model: DocModel;
    let files: Record<string, Uint8Array> | undefined;
    const format = detect(bytes);
    try {
        if (format === 'docx') {
            const parsed = readDocx(bytes);
            docx = parsed;
            model = parsed.model;
            files = parsed.files;
        } else if (format === 'doc') {
            model = readDoc(bytes);
        } else if (format === 'rtf') {
            throw new Error('This is an RTF document saved with a Word extension; dx does not read RTF.');
        } else if (bytes.length === 0) {
            throw new Error('The file is empty.');
        } else {
            throw new Error('The file is neither a Word 97-2003 (.doc) nor a Word 2007+ (.docx) document.');
        }
    } catch (error: unknown) {
        shell.showError('The document could not be opened.', errorText(error));
        post({ error: `Could not open '${options.name}': ${errorText(error)}` });
        return;
    }
    canEdit = editable && format === 'docx' && options.kind === 'docx';
    if (!canEdit) {
        docx = undefined;
    }
    if (!scroller.isConnected) {
        shell.main.textContent = '';
        shell.main.appendChild(scroller);
    }
    pagesEl.classList.toggle('dx-plain', format === 'doc');
    currentModel = model;
    copyMdBtn.style.display = '';
    pageWidthPt = model.page?.width ?? 595.3;

    const current = new Renderer(pagesEl, files, canEdit, scroller);
    renderer = current;
    const steps = current.steps(model);
    const state = keep ?? saved;
    saved = null;
    interacted = false;
    loading = true;

    const pump = (stop: () => boolean): boolean => {
        while (!stop()) {
            if (steps.next().done) {
                return true;
            }
        }
        return false;
    };
    const sync = (): void => {
        const rendered = current.result();
        pages = rendered.pages;
        images = rendered.images;
        words = rendered.words;
        current.numberPages();
    };
    const finish = (): void => {
        sync();
        searchIndex = null;
        loading = false;
        editBtn.style.display = canEdit ? '' : 'none';
        readOnlyTag.style.display = canEdit ? 'none' : '';
        readOnlyTag.title =
            format === 'doc' ? 'dx shows Word 97-2003 documents read-only' : 'This document cannot be saved by dx';
        setEditing(editing);
        if (state && state.scroll && !interacted) {
            scroller.scrollTop = state.scroll * scroller.scrollHeight;
        }
        saveState();
        updatePage();
        if (matchKey) {
            const q = parseFindQuery(matchKey);
            if (q) {
                search(q);
                showMatch(Math.min(matchIndex, matches.length - 1));
            }
        }
        console.log('[dx] document rendered ' + Math.round(performance.now() - t0) + ' ms after start');
        post({ loaded: { kind: format, pages: pages.length, words, editable: canEdit } });
    };

    const chunked = model.blocks.length > CHUNK_MIN_BLOCKS;
    const firstDone = pump(chunked ? () => current.pageCount >= 2 : () => false);
    sync();
    editBtn.style.display = 'none';
    pagesEl.contentEditable = 'false';
    fitWidth = !state || state.zoom === 'fit';
    applyZoom(fitWidth ? Math.min(1, fitZoom()) : state && typeof state.zoom === 'number' ? state.zoom : 1);
    if (fitWidth && fitZoom() >= 1) {
        fitWidth = false;
    }
    scroller.focus();
    if (firstDone) {
        finish();
        return;
    }
    shell.setMessage('Rendering…');
    updatePage();
    const slice = (): void => {
        if (token !== renderToken) {
            return;
        }
        const end = performance.now() + SLICE_MS;
        const done = pump(() => performance.now() > end);
        sync();
        updatePage();
        if (done) {
            finish();
        } else {
            setTimeout(slice, 0);
        }
    };
    setTimeout(slice, 0);
}

function testEdit(): void {
    setEditing(true);
    const p = pagesEl.querySelector<HTMLElement>('.dx-p[data-p]');
    const piece = p?.querySelector<HTMLElement>('[data-s]');
    if (!p || !piece) {
        return;
    }
    piece.textContent = 'Edited by dx';
    inputParagraph = p;
    pagesEl.dispatchEvent(new Event('input'));
}

window.addEventListener('message', (event: MessageEvent<unknown>) => {
    const message = event.data;
    if (!isRecord(message)) {
        return;
    }
    if (message['type'] === 'getData' && typeof message['requestId'] === 'number') {
        getData(message['requestId']);
    } else if (message['type'] === 'test' && options.test) {
        testEdit();
    } else if (typeof message['failed'] === 'string') {
        shell.showError('The document could not be opened.', message['failed']);
    } else if (message['refresh'] || message['content']) {
        const bytes = toBytes(message['content']);
        if (!bytes) {
            shell.showError('The document did not reach the viewer.');
            return;
        }
        load(bytes, Boolean(message['editable']));
    }
});

if (options.directUrl) {
    void fetchDirect(options.directUrl).then(bytes => {
        if (bytes) {
            console.log(
                '[dx] file fetched in ' + Math.round(performance.now() - t0) + ' ms, ' + bytes.length + ' bytes'
            );
            load(bytes, Boolean(options.editable));
        } else {
            post({ refresh: true });
        }
    });
} else {
    post({ refresh: true });
}
