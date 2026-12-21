// A reader and a minimal writer of Office Open XML word processing documents (.docx).
// readDocx() unzips the package, resolves styles, numbering, relationships and the theme fonts, and turns
// word/document.xml into the block model shared with the .doc reader (see doc.ts). Every rendered piece of a
// paragraph keeps a slot that points back to its XML node, so text edits made in the viewer can be written
// into the original tree: everything that was not edited is serialized exactly as it was read.

import * as fflate from 'fflate';
import { child, children, element, find, isXmlElement, parseXml, serialize, setAttr, textOf } from './xml.ts';
import type { XmlElement } from './xml.ts';
import type {
    Align,
    Block,
    DocModel,
    DocxEdit,
    LineSpacing,
    ListFormat,
    PageSpec,
    ParagraphBlock,
    ParagraphLayout,
    Run,
    RunFormat,
    SectionSpec,
    TableBlock,
    TableCell
} from './model.ts';

const LIMITS = { maxEntries: 20000, maxPart: 256 * 1024 * 1024, maxTotal: 1024 * 1024 * 1024 };
const EMU_PER_PT = 12700;

const HIGHLIGHT: Record<string, string> = {
    yellow: '#ffff00',
    green: '#00ff00',
    cyan: '#00ffff',
    magenta: '#ff00ff',
    blue: '#0000ff',
    red: '#ff0000',
    darkBlue: '#000080',
    darkCyan: '#008080',
    darkGreen: '#008000',
    darkMagenta: '#800080',
    darkRed: '#800000',
    darkYellow: '#808000',
    darkGray: '#808080',
    lightGray: '#c0c0c0',
    black: '#000000',
    white: '#ffffff'
};

const IMAGE_TYPES: Record<string, string> = {
    png: 'image/png',
    jpg: 'image/jpeg',
    jpeg: 'image/jpeg',
    gif: 'image/gif',
    bmp: 'image/bmp',
    svg: 'image/svg+xml',
    webp: 'image/webp',
    tif: 'image/tiff',
    tiff: 'image/tiff'
};

export class DocxError extends Error {}

export interface RelEntry {
    type: string;
    target: string;
    external: boolean;
}

interface ThemeFonts {
    major?: string | undefined;
    minor?: string | undefined;
}

interface RawRunProps extends RunFormat {
    hidden?: boolean | undefined;
}

interface RawParaProps extends ParagraphLayout {
    align?: Align | undefined;
    numId?: string | undefined;
    ilvl?: number | undefined;
    outline?: number | undefined;
    widow?: boolean | undefined;
}

interface StyleEntry {
    id: string;
    type: string;
    name: string;
    basedOn?: string | undefined;
    r: RawRunProps;
    p: RawParaProps;
    borders?: boolean | undefined;
}

interface StylesTable {
    byId: Map<string, StyleEntry>;
    defaults: { r: RawRunProps; p: RawParaProps };
    defaultPara?: string | undefined;
    defaultTable?: string | undefined;
}

interface NumLevel {
    fmt: string;
    text: string;
    start: number;
    font?: string | undefined;
    r: RawRunProps;
    p: RawParaProps;
}

interface NumOverride {
    start?: number | undefined;
    level?: NumLevel | undefined;
}

interface NumEntry {
    abstractId?: string | undefined;
    overrides: Record<number, NumOverride>;
}

interface NumberingDef {
    abstract: Map<string, (NumLevel | undefined)[]>;
    nums: Map<string, NumEntry>;
}

export interface EditSlot {
    node: XmlElement;
    parent: XmlElement;
    kind: 't' | 'x';
    value?: { slot: EditSlot; value: string } | undefined;
}

export interface EditParagraph {
    node: XmlElement;
    slots: number[];
    baseRun?: XmlElement | undefined;
    extra?: XmlElement | undefined;
}

export interface DocxDocument {
    model: DocModel;
    files: Record<string, Uint8Array>;
    part: string;
    tree: XmlElement;
    slots: EditSlot[];
    paragraphs: EditParagraph[];
}

interface FieldState {
    code: string;
    result: boolean;
    kind?: 'page' | 'pages' | undefined;
    done?: boolean | undefined;
    href?: string | undefined;
}

interface ReaderContext {
    files: Record<string, Uint8Array>;
    rels: Map<string, RelEntry>;
    theme: ThemeFonts;
    styles: StylesTable;
    numbering: Numbering;
    slots: EditSlot[];
    paragraphs: EditParagraph[];
    sectPrs: XmlElement[];
    noteMark: (kind: 'footnotes' | 'endnotes', id: string) => string;
}

interface ParagraphState {
    fields: FieldState[];
    baseRun: RawRunProps;
    block: ParagraphBlock;
    after: Block[];
    seenText: boolean;
    hardBreak: boolean;
}

// Media parts are inflated when something asks for them (an image on screen or a save), not up front:
// a document with big pictures opens as fast as its text.
const LAZY_PART = /^word\/media\/[^/]+$/i;

function unzip(bytes: Uint8Array): Record<string, Uint8Array> {
    let entries = 0;
    let total = 0;
    const lazy: string[] = [];
    const files: Record<string, Uint8Array> = fflate.unzipSync(bytes, {
        filter(file) {
            entries++;
            total += file.originalSize;
            if (entries > LIMITS.maxEntries || file.originalSize > LIMITS.maxPart || total > LIMITS.maxTotal) {
                throw new DocxError('The file is too large or looks like a zip bomb.');
            }
            if (LAZY_PART.test(file.name)) {
                lazy.push(file.name);
                return false;
            }
            return true;
        }
    });
    for (const name of lazy) {
        let data: Uint8Array | undefined;
        Object.defineProperty(files, name, {
            enumerable: true,
            configurable: true,
            get() {
                if (!data) {
                    const extracted = fflate.unzipSync(bytes, { filter: file => file.name === name });
                    data = extracted[name];
                }
                return data;
            }
        });
    }
    return files;
}

const utf8 = new TextDecoder('utf-8');
const readPart = (files: Record<string, Uint8Array>, name: string): XmlElement | undefined => {
    const data = files[name];
    return data ? parseXml(utf8.decode(data)) : undefined;
};

function onOff(node: XmlElement | undefined): boolean | undefined {
    if (!node) {
        return undefined;
    }
    const v = node.attrs['w:val'];
    return v === undefined || !(v === '0' || v === 'false' || v === 'off' || v === 'none');
}

function num(node: XmlElement | undefined, name: string): number | undefined {
    const v = node?.attrs[name];
    if (v === undefined) {
        return undefined;
    }
    const n = parseFloat(v);
    return Number.isFinite(n) ? n : undefined;
}

// ---------- relationships ----------

function partDir(part: string): string {
    const slash = part.lastIndexOf('/');
    return slash < 0 ? '' : part.slice(0, slash + 1);
}

function resolvePath(base: string, target: string): string {
    if (target.startsWith('/')) {
        return target.slice(1);
    }
    const parts = (base + target).split('/');
    const out: string[] = [];
    for (const p of parts) {
        if (p === '..') {
            out.pop();
        } else if (p !== '.' && p !== '') {
            out.push(p);
        }
    }
    return out.join('/');
}

function readRels(files: Record<string, Uint8Array>, part: string): Map<string, RelEntry> {
    const rels = new Map<string, RelEntry>();
    const dir = partDir(part);
    const name = dir + '_rels/' + part.slice(dir.length) + '.rels';
    const tree = readPart(files, name);
    const root = child(tree, 'Relationships');
    for (const rel of children(root, 'Relationship')) {
        const id = rel.attrs['Id'];
        if (!id) {
            continue;
        }
        const external = rel.attrs['TargetMode'] === 'External';
        const rawTarget = rel.attrs['Target'] ?? '';
        rels.set(id, {
            type: (rel.attrs['Type'] ?? '').replace(/^.*\//, ''),
            target: external ? rawTarget : resolvePath(dir, rawTarget),
            external
        });
    }
    return rels;
}

function mainPart(files: Record<string, Uint8Array>): string | undefined {
    const tree = readPart(files, '_rels/.rels');
    const root = child(tree, 'Relationships');
    for (const rel of children(root, 'Relationship')) {
        if (/\/officeDocument$/.test(rel.attrs['Type'] ?? '')) {
            return resolvePath('', rel.attrs['Target'] ?? '');
        }
    }
    return files['word/document.xml'] ? 'word/document.xml' : undefined;
}

// ---------- theme, styles, numbering ----------

function readTheme(files: Record<string, Uint8Array>, rels: Map<string, RelEntry>): ThemeFonts {
    const fonts: ThemeFonts = {};
    for (const rel of rels.values()) {
        if (rel.type === 'theme') {
            const tree = readPart(files, rel.target);
            const major = find(tree, 'a:majorFont');
            const minor = find(tree, 'a:minorFont');
            fonts.major = child(major, 'a:latin')?.attrs['typeface'];
            fonts.minor = child(minor, 'a:latin')?.attrs['typeface'];
        }
    }
    return fonts;
}

function runProps(rPr: XmlElement | undefined, theme: ThemeFonts): RawRunProps {
    const p: RawRunProps = {};
    if (!rPr) {
        return p;
    }
    for (const c of rPr.children) {
        if (!isXmlElement(c)) {
            continue;
        }
        switch (c.name) {
            case 'w:b':
                p.b = onOff(c);
                break;
            case 'w:i':
                p.i = onOff(c);
                break;
            case 'w:strike':
            case 'w:dstrike':
                p.s = onOff(c);
                break;
            case 'w:u':
                p.u = c.attrs['w:val'] !== 'none';
                break;
            case 'w:caps':
                p.caps = onOff(c);
                break;
            case 'w:smallCaps':
                p.smallCaps = onOff(c);
                break;
            case 'w:vanish':
                p.hidden = onOff(c);
                break;
            case 'w:sz': {
                const sz = num(c, 'w:val');
                if (sz !== undefined) {
                    p.size = sz / 2;
                }
                break;
            }
            case 'w:color': {
                const v = c.attrs['w:val'];
                if (v && /^[0-9a-fA-F]{6}$/.test(v)) {
                    p.color = '#' + v.toLowerCase();
                } else if (v === 'auto') {
                    p.color = null;
                }
                break;
            }
            case 'w:highlight': {
                const v = c.attrs['w:val'];
                p.highlight = v !== undefined ? (HIGHLIGHT[v] ?? null) : null;
                break;
            }
            case 'w:shd': {
                const fill = c.attrs['w:fill'];
                if (fill && /^[0-9a-fA-F]{6}$/.test(fill) && !p.highlight) {
                    p.highlight = '#' + fill.toLowerCase();
                }
                break;
            }
            case 'w:vertAlign': {
                const v = c.attrs['w:val'];
                p.sup = v === 'superscript';
                p.sub = v === 'subscript';
                break;
            }
            case 'w:rFonts': {
                const a = c.attrs;
                const themed = a['w:asciiTheme'];
                if (a['w:ascii']) {
                    p.font = a['w:ascii'];
                } else if (themed) {
                    p.font = /^major/.test(themed) ? theme.major : theme.minor;
                } else if (a['w:hAnsi']) {
                    p.font = a['w:hAnsi'];
                }
                break;
            }
        }
    }
    return p;
}

function paraProps(pPr: XmlElement | undefined): RawParaProps {
    const p: RawParaProps = {};
    if (!pPr) {
        return p;
    }
    for (const c of pPr.children) {
        if (!isXmlElement(c)) {
            continue;
        }
        switch (c.name) {
            case 'w:framePr': {
                const x = c.attrs['w:xAlign'];
                if (x === 'center' || x === 'right') {
                    p.align = x;
                }
                p.frame = true;
                break;
            }
            case 'w:jc': {
                const v = c.attrs['w:val'];
                p.align =
                    v === 'center'
                        ? 'center'
                        : v === 'right' || v === 'end'
                          ? 'right'
                          : v === 'both' || v === 'distribute'
                            ? 'justify'
                            : 'left';
                break;
            }
            case 'w:ind': {
                const left = num(c, 'w:left') ?? num(c, 'w:start');
                if (left !== undefined) {
                    p.left = left / 20;
                }
                const right = num(c, 'w:right') ?? num(c, 'w:end');
                if (right !== undefined) {
                    p.right = right / 20;
                }
                const hanging = num(c, 'w:hanging');
                const firstLine = num(c, 'w:firstLine');
                if (c.attrs['w:hanging'] !== undefined && hanging !== undefined) {
                    p.first = -hanging / 20;
                } else if (c.attrs['w:firstLine'] !== undefined && firstLine !== undefined) {
                    p.first = firstLine / 20;
                }
                break;
            }
            case 'w:spacing': {
                const before = num(c, 'w:before');
                if (c.attrs['w:before'] !== undefined && before !== undefined) {
                    p.before = before / 20;
                }
                const after = num(c, 'w:after');
                if (c.attrs['w:after'] !== undefined && after !== undefined) {
                    p.after = after / 20;
                }
                const line = num(c, 'w:line');
                if (line !== undefined) {
                    const rule = c.attrs['w:lineRule'] ?? 'auto';
                    const ls: LineSpacing =
                        rule === 'auto'
                            ? { factor: line / 240 }
                            : rule === 'atLeast'
                              ? { pt: line / 20, atLeast: true }
                              : { pt: line / 20 };
                    p.line = ls;
                }
                break;
            }
            case 'w:numPr': {
                const id = child(c, 'w:numId');
                const lvl = child(c, 'w:ilvl');
                if (id && id.attrs['w:val'] !== undefined) {
                    p.numId = id.attrs['w:val'];
                }
                if (lvl) {
                    p.ilvl = num(lvl, 'w:val');
                }
                break;
            }
            case 'w:outlineLvl':
                p.outline = num(c, 'w:val');
                break;
            case 'w:contextualSpacing':
                p.contextual = onOff(c);
                break;
            case 'w:keepNext':
                p.keepNext = onOff(c);
                break;
            case 'w:keepLines':
                p.keepLines = onOff(c);
                break;
            case 'w:widowControl':
                p.widow = onOff(c);
                break;
            case 'w:pageBreakBefore':
                p.pageBreakBefore = onOff(c);
                break;
            case 'w:shd': {
                const fill = c.attrs['w:fill'];
                if (fill && /^[0-9a-fA-F]{6}$/.test(fill)) {
                    p.shade = '#' + fill.toLowerCase();
                }
                break;
            }
        }
    }
    return p;
}

function mergeRunProps(...items: (RawRunProps | undefined)[]): RawRunProps {
    const out: RawRunProps = {};
    for (const item of items) {
        if (!item) {
            continue;
        }
        if (item.b !== undefined) out.b = item.b;
        if (item.i !== undefined) out.i = item.i;
        if (item.u !== undefined) out.u = item.u;
        if (item.s !== undefined) out.s = item.s;
        if (item.sup !== undefined) out.sup = item.sup;
        if (item.sub !== undefined) out.sub = item.sub;
        if (item.caps !== undefined) out.caps = item.caps;
        if (item.smallCaps !== undefined) out.smallCaps = item.smallCaps;
        if (item.hidden !== undefined) out.hidden = item.hidden;
        if (item.size !== undefined) out.size = item.size;
        if (item.color !== undefined) out.color = item.color;
        if (item.highlight !== undefined) out.highlight = item.highlight;
        if (item.font !== undefined) out.font = item.font;
        if (item.href !== undefined) out.href = item.href;
    }
    return out;
}

function mergeParaProps(...items: (RawParaProps | undefined)[]): RawParaProps {
    const out: RawParaProps = {};
    for (const item of items) {
        if (!item) {
            continue;
        }
        if (item.left !== undefined) out.left = item.left;
        if (item.right !== undefined) out.right = item.right;
        if (item.first !== undefined) out.first = item.first;
        if (item.before !== undefined) out.before = item.before;
        if (item.after !== undefined) out.after = item.after;
        if (item.line !== undefined) out.line = item.line;
        if (item.shade !== undefined) out.shade = item.shade;
        if (item.contextual !== undefined) out.contextual = item.contextual;
        if (item.keepNext !== undefined) out.keepNext = item.keepNext;
        if (item.keepLines !== undefined) out.keepLines = item.keepLines;
        if (item.pageBreakBefore !== undefined) out.pageBreakBefore = item.pageBreakBefore;
        if (item.noWidow !== undefined) out.noWidow = item.noWidow;
        if (item.frame !== undefined) out.frame = item.frame;
        if (item.align !== undefined) out.align = item.align;
        if (item.numId !== undefined) out.numId = item.numId;
        if (item.ilvl !== undefined) out.ilvl = item.ilvl;
        if (item.outline !== undefined) out.outline = item.outline;
        if (item.widow !== undefined) out.widow = item.widow;
    }
    return out;
}

function hasBorders(node: XmlElement | undefined): boolean | undefined {
    if (!node) {
        return undefined;
    }
    return node.children.some(c => {
        if (!isXmlElement(c)) {
            return false;
        }
        const val = c.attrs['w:val'];
        return Boolean(val && val !== 'none' && val !== 'nil');
    });
}

function readStyles(files: Record<string, Uint8Array>, rels: Map<string, RelEntry>, theme: ThemeFonts): StylesTable {
    const styles: StylesTable = { byId: new Map(), defaults: { r: {}, p: {} } };
    let tree: XmlElement | undefined;
    for (const rel of rels.values()) {
        if (rel.type === 'styles') {
            tree = readPart(files, rel.target);
        }
    }
    const root = child(tree, 'w:styles');
    if (!root) {
        return styles;
    }
    const defaults = child(root, 'w:docDefaults');
    styles.defaults.r = runProps(child(child(defaults, 'w:rPrDefault'), 'w:rPr'), theme);
    styles.defaults.p = paraProps(child(child(defaults, 'w:pPrDefault'), 'w:pPr'));
    for (const s of children(root, 'w:style')) {
        const id = s.attrs['w:styleId'];
        if (!id) {
            continue;
        }
        const nameNode = child(s, 'w:name');
        const basedOn = child(s, 'w:basedOn');
        const entry: StyleEntry = {
            id,
            type: s.attrs['w:type'] ?? '',
            name: nameNode ? (nameNode.attrs['w:val'] ?? '') : '',
            basedOn: basedOn ? basedOn.attrs['w:val'] : undefined,
            r: runProps(child(s, 'w:rPr'), theme),
            p: paraProps(child(s, 'w:pPr')),
            borders: hasBorders(child(child(s, 'w:tblPr'), 'w:tblBorders'))
        };
        styles.byId.set(id, entry);
        if (s.attrs['w:default'] === '1' || s.attrs['w:default'] === 'true') {
            if (entry.type === 'paragraph') {
                styles.defaultPara = id;
            } else if (entry.type === 'table') {
                styles.defaultTable = id;
            }
        }
    }
    return styles;
}

function styleChain(styles: StylesTable, id: string | undefined): StyleEntry[] {
    const chain: StyleEntry[] = [];
    const seen = new Set<string>();
    let current = id ? styles.byId.get(id) : undefined;
    while (current && !seen.has(current.id) && chain.length < 32) {
        seen.add(current.id);
        chain.unshift(current);
        current = current.basedOn ? styles.byId.get(current.basedOn) : undefined;
    }
    return chain;
}

function headingOf(chain: StyleEntry[], outline: number | undefined): string | undefined {
    for (let i = chain.length - 1; i >= 0; i--) {
        const entry = chain[i];
        if (!entry) {
            continue;
        }
        const name = entry.name.toLowerCase();
        const m = /^heading\s*(\d)$/.exec(name);
        if (m && m[1] !== undefined) {
            return 'h' + Math.min(6, Math.max(1, +m[1]));
        }
        if (name === 'title') {
            return 'title';
        }
        if (name === 'subtitle') {
            return 'subtitle';
        }
    }
    if (outline !== undefined && outline >= 0 && outline < 9) {
        return 'h' + Math.min(6, outline + 1);
    }
    return undefined;
}

function readLevel(lvl: XmlElement, theme: ThemeFonts): NumLevel {
    const fmt = child(lvl, 'w:numFmt');
    const text = child(lvl, 'w:lvlText');
    const start = child(lvl, 'w:start');
    const font = child(child(lvl, 'w:rPr'), 'w:rFonts');
    return {
        fmt: fmt ? (fmt.attrs['w:val'] ?? 'decimal') : 'decimal',
        text: text ? (text.attrs['w:val'] ?? '') : '',
        start: (start ? num(start, 'w:val') : undefined) ?? 1,
        font: font ? font.attrs['w:ascii'] : undefined,
        r: runProps(child(lvl, 'w:rPr'), theme),
        p: paraProps(child(lvl, 'w:pPr'))
    };
}

function readNumbering(
    files: Record<string, Uint8Array>,
    rels: Map<string, RelEntry>,
    theme: ThemeFonts
): NumberingDef {
    const abstract = new Map<string, (NumLevel | undefined)[]>();
    const nums = new Map<string, NumEntry>();
    let tree: XmlElement | undefined;
    for (const rel of rels.values()) {
        if (rel.type === 'numbering') {
            tree = readPart(files, rel.target);
        }
    }
    const root = child(tree, 'w:numbering');
    if (!root) {
        return { abstract, nums };
    }
    for (const a of children(root, 'w:abstractNum')) {
        const id = a.attrs['w:abstractNumId'];
        if (id === undefined) {
            continue;
        }
        const levels: (NumLevel | undefined)[] = [];
        for (const lvl of children(a, 'w:lvl')) {
            levels[num(lvl, 'w:ilvl') ?? 0] = readLevel(lvl, theme);
        }
        abstract.set(id, levels);
    }
    for (const n of children(root, 'w:num')) {
        const id = n.attrs['w:numId'];
        if (id === undefined) {
            continue;
        }
        const ref = child(n, 'w:abstractNumId');
        const overrides: Record<number, NumOverride> = {};
        for (const o of children(n, 'w:lvlOverride')) {
            const start = child(o, 'w:startOverride');
            const lvl = child(o, 'w:lvl');
            overrides[num(o, 'w:ilvl') ?? 0] = {
                start: start ? num(start, 'w:val') : undefined,
                level: lvl ? readLevel(lvl, theme) : undefined
            };
        }
        nums.set(id, { abstractId: ref ? ref.attrs['w:val'] : undefined, overrides });
    }
    return { abstract, nums };
}

function roman(n: number): string {
    const table: readonly [number, string][] = [
        [1000, 'm'],
        [900, 'cm'],
        [500, 'd'],
        [400, 'cd'],
        [100, 'c'],
        [90, 'xc'],
        [50, 'l'],
        [40, 'xl'],
        [10, 'x'],
        [9, 'ix'],
        [5, 'v'],
        [4, 'iv'],
        [1, 'i']
    ];
    let out = '';
    for (const [value, sym] of table) {
        while (n >= value) {
            out += sym;
            n -= value;
        }
    }
    return out;
}

function letters(n: number): string {
    let out = '';
    while (n > 0) {
        const m = (n - 1) % 26;
        out = String.fromCharCode(97 + m) + out;
        n = (n - 1 - m) / 26;
    }
    return out;
}

export function formatNumber(n: number, fmt: string): string {
    switch (fmt) {
        case 'lowerLetter':
            return letters(n);
        case 'upperLetter':
            return letters(n).toUpperCase();
        case 'lowerRoman':
            return roman(n);
        case 'upperRoman':
            return roman(n).toUpperCase();
        case 'decimalZero':
            return n < 10 ? '0' + n : String(n);
        case 'none':
            return '';
        default:
            return String(n);
    }
}

// Symbol and Wingdings bullets live in the private use area; show their usual Unicode look.
export function bulletText(text: string, font?: string): string {
    if (!text) {
        return '';
    }
    const c = text.charCodeAt(0);
    if (c === 0xf0a7 || (font === 'Wingdings' && text === '§')) {
        return '▪';
    }
    if (c === 0xf0d8 || c === 0xf0e8) {
        return '➢';
    }
    if (c === 0xf0fc) {
        return '✓';
    }
    if (c === 0xf02d) {
        return '–';
    }
    if ((c >= 0xf000 && c <= 0xf0ff) || (font === 'Symbol' && text === '·')) {
        return '•';
    }
    if (text === 'o' && /courier/i.test(font ?? '')) {
        return '◦';
    }
    return text;
}

class Numbering {
    private readonly def: NumberingDef;
    private readonly counters = new Map<string, number[]>();

    constructor(def: NumberingDef) {
        this.def = def;
    }

    level(numId: string, ilvl: number): NumLevel | undefined {
        const n = this.def.nums.get(numId);
        if (!n) {
            return undefined;
        }
        const levels = n.abstractId !== undefined ? (this.def.abstract.get(n.abstractId) ?? []) : [];
        const override = n.overrides[ilvl];
        return override?.level ?? levels[ilvl];
    }

    // The marker text of the next item of a list level; deeper levels restart.
    next(numId: string, ilvl: number): string | undefined {
        const n = this.def.nums.get(numId);
        if (!n) {
            return undefined;
        }
        const levels = n.abstractId !== undefined ? (this.def.abstract.get(n.abstractId) ?? []) : [];
        let counters = this.counters.get(numId);
        if (!counters) {
            counters = [];
            this.counters.set(numId, counters);
        }
        const startOf = (l: number): number => {
            const o = n.overrides[l];
            const def = o?.level ?? levels[l];
            return o?.start !== undefined ? o.start : (def?.start ?? 1);
        };
        const prev = counters[ilvl];
        counters[ilvl] = prev === undefined ? startOf(ilvl) : prev + 1;
        counters.length = ilvl + 1;
        const lvl = this.level(numId, ilvl);
        if (!lvl) {
            return '•';
        }
        if (lvl.fmt === 'bullet') {
            return bulletText(lvl.text, lvl.font);
        }
        return lvl.text.replace(/%(\d)/g, (_m, k: string) => {
            const index = +k - 1;
            const value = counters[index] ?? startOf(index);
            const def = n.overrides[index]?.level ?? levels[index];
            return formatNumber(value, index === ilvl ? lvl.fmt : (def?.fmt ?? 'decimal'));
        });
    }
}

// ---------- body ----------

function extractRunFormat(props: RawRunProps): RunFormat {
    const format: RunFormat = {};
    if (props.b) format.b = props.b;
    if (props.i) format.i = props.i;
    if (props.u) format.u = props.u;
    if (props.s) format.s = props.s;
    if (props.sup) format.sup = props.sup;
    if (props.sub) format.sub = props.sub;
    if (props.caps) format.caps = props.caps;
    if (props.smallCaps) format.smallCaps = props.smallCaps;
    if (props.size) format.size = props.size;
    if (props.color) format.color = props.color;
    if (props.highlight) format.highlight = props.highlight;
    if (props.font) format.font = props.font;
    return format;
}

class BodyReader {
    private readonly ctx: ReaderContext;
    private readonly editable: boolean;
    private state: ParagraphState | undefined;

    constructor(ctx: ReaderContext, editable: boolean) {
        this.ctx = ctx;
        this.editable = editable;
    }

    private requireState(): ParagraphState {
        if (!this.state) {
            throw new DocxError('Internal reader error: missing paragraph state.');
        }
        return this.state;
    }

    blocks(container: XmlElement, out: Block[]): Block[] {
        for (const node of container.children) {
            if (!isXmlElement(node)) {
                continue;
            }
            switch (node.name) {
                case 'w:p':
                    this.paragraph(node, out);
                    break;
                case 'w:tbl':
                    out.push(this.table(node));
                    break;
                case 'w:sdt': {
                    const content = child(node, 'w:sdtContent');
                    if (content) {
                        this.blocks(content, out);
                    }
                    break;
                }
                case 'w:customXml':
                case 'w:ins':
                case 'w:moveTo':
                    this.blocks(node, out);
                    break;
                case 'mc:AlternateContent': {
                    const pick = child(node, 'mc:Fallback') ?? child(node, 'mc:Choice');
                    if (pick) {
                        this.blocks(pick, out);
                    }
                    break;
                }
            }
        }
        return out;
    }

    paragraph(node: XmlElement, out: Block[]): void {
        const ctx = this.ctx;
        const pPr = child(node, 'w:pPr');
        const direct = paraProps(pPr);
        const styleNode = child(pPr, 'w:pStyle');
        const styleId = styleNode ? styleNode.attrs['w:val'] : ctx.styles.defaultPara;
        const chain = styleChain(ctx.styles, styleId);
        let props = mergeParaProps(ctx.styles.defaults.p, ...chain.map(s => s.p), direct);
        const baseRun = mergeRunProps(ctx.styles.defaults.r, ...chain.map(s => s.r));

        const block: ParagraphBlock = { type: 'p', runs: [] };
        if (this.editable) {
            block.id = ctx.paragraphs.length;
            ctx.paragraphs.push({ node, slots: [], baseRun: child(pPr, 'w:rPr') });
        }
        const heading = headingOf(chain, props.outline);
        if (heading) {
            block.style = heading;
        }
        if (styleId) {
            block.sid = styleId;
        }

        if (props.numId && props.numId !== '0') {
            const ilvl = props.ilvl ?? 0;
            const lvl = ctx.numbering.level(props.numId, ilvl);
            const marker = ctx.numbering.next(props.numId, ilvl);
            if (lvl) {
                props = direct.numId
                    ? mergeParaProps(props, lvl.p, direct)
                    : mergeParaProps(ctx.styles.defaults.p, lvl.p, ...chain.map(s => s.p), direct);
            }
            if (marker !== undefined) {
                block.list = { marker, level: ilvl };
                const mark = mergeRunProps(baseRun, runProps(child(pPr, 'w:rPr'), ctx.theme), lvl?.r);
                const format: ListFormat = {};
                if (mark.font !== undefined) format.font = mark.font;
                if (mark.size !== undefined) format.size = mark.size;
                if (mark.b !== undefined) format.b = mark.b;
                if (mark.i !== undefined) format.i = mark.i;
                if (mark.color !== undefined) format.color = mark.color;
                if (format.font && /symbol|wingdings|webdings/i.test(format.font)) {
                    block.list.metricFont = format.font;
                    delete format.font;
                }
                if (Object.keys(format).length) {
                    block.list.format = format;
                }
            }
        }

        if (props.align && props.align !== 'left') {
            block.align = props.align;
        }
        const box: ParagraphLayout = {};
        if (props.left) box.left = props.left;
        if (props.right) box.right = props.right;
        if (props.first) box.first = props.first;
        if (props.before) box.before = props.before;
        if (props.after) box.after = props.after;
        if (props.shade) box.shade = props.shade;
        if (props.contextual) box.contextual = props.contextual;
        if (props.keepNext) box.keepNext = props.keepNext;
        if (props.keepLines) box.keepLines = props.keepLines;
        if (props.pageBreakBefore) box.pageBreakBefore = props.pageBreakBefore;
        if (props.frame) box.frame = props.frame;
        if (props.widow === false) {
            box.noWidow = true;
        }
        if (props.line) {
            box.line = props.line;
        }
        if (Object.keys(box).length) {
            block.layout = box;
        }

        const state: ParagraphState = { fields: [], baseRun, block, after: [], seenText: false, hardBreak: false };
        this.state = state;
        this.inline(node, block.runs, {});
        if (state.hardBreak && !block.runs.some(r => r.br || r.image || (r.text && r.text.length))) {
            block.pageBreakOnly = true;
        }
        if (!block.runs.some(r => r.text)) {
            const mark = mergeRunProps(baseRun, runProps(child(pPr, 'w:rPr'), ctx.theme));
            if (mark.size) {
                block.markSize = mark.size;
            }
            if (mark.font) {
                block.markFont = mark.font;
            }
        }
        out.push(block);
        for (const extra of state.after) {
            out.push(extra);
        }
        const sect = child(pPr, 'w:sectPr');
        if (sect) {
            ctx.sectPrs.push(sect);
            const type = child(sect, 'w:type');
            const newPage = !type || type.attrs['w:val'] !== 'continuous';
            out.push({ type: 'section', newPage });
            if (newPage) {
                out.push({ type: 'pagebreak' });
            }
        }
    }

    inline(container: XmlElement, runs: Run[], link: { href?: string | undefined }): void {
        const state = this.requireState();
        for (const node of container.children) {
            if (!isXmlElement(node)) {
                continue;
            }
            switch (node.name) {
                case 'w:r':
                    this.run(node, runs, link);
                    break;
                case 'w:hyperlink': {
                    const rId = node.attrs['r:id'];
                    const rel = rId ? this.ctx.rels.get(rId) : undefined;
                    const href = rel && rel.external ? rel.target : undefined;
                    this.inline(node, runs, href ? { href } : link);
                    break;
                }
                case 'w:fldSimple': {
                    const instr = node.attrs['w:instr'] ?? '';
                    const m = /HYPERLINK\s+"([^"]+)"/i.exec(instr);
                    const counter = this.counterOf(instr);
                    if (counter) {
                        state.fields.push({ code: instr, result: true, kind: counter, done: false });
                        this.inline(node, runs, link);
                        state.fields.pop();
                        break;
                    }
                    this.inline(node, runs, m && m[1] !== undefined ? { href: m[1] } : link);
                    break;
                }
                case 'w:sdt': {
                    const content = child(node, 'w:sdtContent');
                    if (content) {
                        this.inline(content, runs, link);
                    }
                    break;
                }
                case 'w:smartTag':
                case 'w:customXml':
                case 'w:ins':
                case 'w:moveTo':
                case 'w:dir':
                case 'w:bdo':
                    this.inline(node, runs, link);
                    break;
                case 'mc:AlternateContent': {
                    const pick = child(node, 'mc:Choice') ?? child(node, 'mc:Fallback');
                    if (pick) {
                        this.inline(pick, runs, link);
                    }
                    break;
                }
            }
        }
    }

    counterOf(code: string): 'page' | 'pages' | undefined {
        if (this.editable) {
            return undefined;
        }
        const m = /^\s*(PAGE|NUMPAGES)\b/i.exec(code);
        return m && m[1] !== undefined ? (m[1].toUpperCase() === 'PAGE' ? 'page' : 'pages') : undefined;
    }

    slot(node: XmlElement, parent: XmlElement, kind: 't' | 'x'): number | undefined {
        const ctx = this.ctx;
        const state = this.requireState();
        if (!this.editable || state.block.id === undefined) {
            return undefined;
        }
        const index = ctx.slots.length;
        ctx.slots.push({ node, parent, kind });
        ctx.paragraphs[state.block.id]?.slots.push(index);
        return index;
    }

    run(node: XmlElement, runs: Run[], link: { href?: string | undefined }): void {
        const ctx = this.ctx;
        const state = this.requireState();
        const rPr = child(node, 'w:rPr');
        const rStyle = child(rPr, 'w:rStyle');
        const charChain = rStyle ? styleChain(ctx.styles, rStyle.attrs['w:val']) : [];
        const props = mergeRunProps(state.baseRun, ...charChain.map(s => s.r), runProps(rPr, ctx.theme));
        const format = extractRunFormat(props);
        for (const c of node.children) {
            if (isXmlElement(c)) {
                this.runChild(c, node, format, runs, props, link);
            }
        }
    }

    pieceFormat(format: RunFormat, link: { href?: string | undefined }): RunFormat {
        let href = link.href;
        const fields = this.requireState().fields;
        for (let f = fields.length - 1; f >= 0 && !href; f--) {
            href = fields[f]?.href;
        }
        return href ? { ...format, href } : format;
    }

    runChild(
        c: XmlElement,
        parent: XmlElement,
        base: RunFormat,
        runs: Run[],
        props: RawRunProps,
        link: { href?: string | undefined }
    ): void {
        const state = this.requireState();
        const fields = state.fields;
        if (c.name === 'w:fldChar') {
            const type = c.attrs['w:fldCharType'];
            if (type === 'begin') {
                fields.push({ code: '', result: false });
            } else if (type === 'separate' && fields.length) {
                const field = fields[fields.length - 1];
                if (field) {
                    field.result = true;
                    const counter = this.counterOf(field.code);
                    if (counter) {
                        field.kind = counter;
                        field.done = true;
                        runs.push({ text: '', field: counter, ...this.pieceFormat(base, link) });
                    }
                    const m = /HYPERLINK\s+"([^"]+)"/i.exec(field.code);
                    if (m && m[1] !== undefined && !/\\l/.test(field.code)) {
                        field.href = m[1];
                    }
                }
            } else if (type === 'end') {
                fields.pop();
            }
            return;
        }
        const top = fields[fields.length - 1];
        if (top && !top.result) {
            if (c.name === 'w:instrText') {
                top.code += textOf(c);
            }
            return;
        }
        if (props.hidden) {
            return;
        }
        const format = this.pieceFormat(base, link);
        switch (c.name) {
            case 'w:t': {
                const text = textOf(c);
                if (top && top.kind) {
                    if (!top.done) {
                        top.done = true;
                        runs.push({ text: '', field: top.kind, ...format });
                    }
                    return;
                }
                if (text) {
                    state.seenText = true;
                }
                runs.push({ text, slot: this.slot(c, parent, 't'), ...format });
                return;
            }
            case 'w:tab':
            case 'w:ptab':
                runs.push({ text: '\t', slot: this.slot(c, parent, 'x'), atom: true, ...format });
                return;
            case 'w:noBreakHyphen':
                runs.push({ text: '‑', slot: this.slot(c, parent, 'x'), atom: true, ...format });
                return;
            case 'w:sym': {
                const code = parseInt(c.attrs['w:char'] ?? '', 16);
                const text = Number.isFinite(code) ? bulletText(String.fromCharCode(code), c.attrs['w:font']) : '';
                runs.push({ text, slot: this.slot(c, parent, 'x'), atom: true, ...format });
                return;
            }
            case 'w:br':
            case 'w:cr': {
                const type = c.attrs['w:type'];
                if (type === 'page' || type === 'column') {
                    state.after.push({ type: 'pagebreak' });
                    state.hardBreak = true;
                    return;
                }
                runs.push({ text: '', br: true, slot: this.slot(c, parent, 'x') });
                return;
            }
            case 'w:footnoteReference':
            case 'w:endnoteReference': {
                const id = c.attrs['w:id'] ?? '';
                const kind = c.name === 'w:footnoteReference' ? 'footnotes' : 'endnotes';
                const mark = this.ctx.noteMark(kind, id);
                runs.push({
                    ...format,
                    text: mark,
                    sup: true,
                    atom: true,
                    note: true,
                    slot: this.slot(c, parent, 'x')
                });
                return;
            }
            case 'w:drawing':
            case 'w:pict':
            case 'w:object':
                this.drawing(c, parent, runs);
                return;
            case 'mc:AlternateContent': {
                const choice = child(c, 'mc:Choice');
                const pick = choice && find(choice, 'w:drawing') ? choice : (child(c, 'mc:Fallback') ?? choice);
                if (pick) {
                    for (const inner of pick.children) {
                        if (isXmlElement(inner)) {
                            this.runChild(inner, parent, base, runs, props, link);
                        }
                    }
                }
                return;
            }
        }
    }

    drawing(node: XmlElement, parent: XmlElement, runs: Run[]): void {
        const ctx = this.ctx;
        const state = this.requireState();
        const blip = find(node, 'a:blip');
        const imageData = find(node, 'v:imagedata');
        const id = blip
            ? (blip.attrs['r:embed'] ?? blip.attrs['r:link'])
            : imageData
              ? imageData.attrs['r:id']
              : undefined;
        let width: number | undefined;
        let height: number | undefined;
        const extent = find(node, 'wp:extent');
        if (extent) {
            const cx = num(extent, 'cx');
            const cy = num(extent, 'cy');
            width = cx !== undefined ? cx / EMU_PER_PT : undefined;
            height = cy !== undefined ? cy / EMU_PER_PT : undefined;
        } else {
            const shape = find(node, 'v:shape');
            const style = shape?.attrs['style'] ?? '';
            const w = /width:\s*([\d.]+)pt/.exec(style);
            const h = /height:\s*([\d.]+)pt/.exec(style);
            width = w && w[1] !== undefined ? +w[1] : undefined;
            height = h && h[1] !== undefined ? +h[1] : undefined;
        }
        const rel = id ? ctx.rels.get(id) : undefined;
        const box = find(node, 'w:txbxContent');
        if (rel && !rel.external) {
            const ext = rel.target.replace(/^.*\./, '').toLowerCase();
            runs.push({
                image: { part: rel.target, type: IMAGE_TYPES[ext], width, height },
                atom: true,
                slot: this.slot(node, parent, 'x')
            });
        } else if (box) {
            const blocks = new BodyReader(ctx, false).blocks(box, []);
            if (blocks.length) {
                state.after.push({ type: 'box', blocks, width });
            }
        }
    }

    table(node: XmlElement): TableBlock {
        const ctx = this.ctx;
        const tblPr = child(node, 'w:tblPr');
        const styleNode = child(tblPr, 'w:tblStyle');
        const styleId = styleNode ? styleNode.attrs['w:val'] : ctx.styles.defaultTable;
        let borders = hasBorders(child(tblPr, 'w:tblBorders'));
        if (borders === undefined) {
            for (const s of styleChain(ctx.styles, styleId)) {
                if (s.borders !== undefined) {
                    borders = s.borders;
                }
            }
        }
        const grid = children(child(node, 'w:tblGrid'), 'w:gridCol').map(c => (num(c, 'w:w') ?? 0) / 20);
        const rows: XmlElement[] = [];
        const collectRows = (container: XmlElement): void => {
            for (const tr of container.children) {
                if (!isXmlElement(tr)) {
                    continue;
                }
                if (tr.name === 'w:tr') {
                    rows.push(tr);
                } else if (tr.name === 'w:sdt') {
                    const content = child(tr, 'w:sdtContent');
                    if (content) {
                        collectRows(content);
                    }
                } else if (tr.name === 'w:ins' || tr.name === 'w:customXml') {
                    collectRows(tr);
                }
            }
        };
        collectRows(node);

        const out: TableBlock = { type: 'table', rows: [], grid, borders: borders !== false };
        const open = new Map<number, TableCell>();
        let headerRows = 0;
        let heading = true;
        for (const tr of rows) {
            if (heading && onOff(child(child(tr, 'w:trPr'), 'w:tblHeader')) === true) {
                headerRows++;
            } else {
                heading = false;
            }
            const row: TableCell[] = [];
            let col = 0;
            const cells: XmlElement[] = [];
            const collectCells = (container: XmlElement): void => {
                for (const tc of container.children) {
                    if (!isXmlElement(tc)) {
                        continue;
                    }
                    if (tc.name === 'w:tc') {
                        cells.push(tc);
                    } else if (tc.name === 'w:sdt') {
                        const content = child(tc, 'w:sdtContent');
                        if (content) {
                            collectCells(content);
                        }
                    } else if (tc.name === 'w:customXml') {
                        collectCells(tc);
                    }
                }
            };
            collectCells(tr);
            for (const tc of cells) {
                const tcPr = child(tc, 'w:tcPr');
                const span = num(child(tcPr, 'w:gridSpan'), 'w:val') ?? 1;
                const vMerge = child(tcPr, 'w:vMerge');
                const shd = child(tcPr, 'w:shd');
                const merged = open.get(col);
                if (vMerge && vMerge.attrs['w:val'] !== 'restart' && merged) {
                    merged.rowspan = (merged.rowspan ?? 1) + 1;
                    this.blocks(tc, []);
                    col += span;
                    continue;
                }
                const cell: TableCell = { blocks: this.blocks(tc, []) };
                if (span > 1) {
                    cell.colspan = span;
                }
                const fill = shd?.attrs['w:fill'];
                if (fill && /^[0-9a-fA-F]{6}$/.test(fill)) {
                    cell.fill = '#' + fill.toLowerCase();
                }
                if (vMerge) {
                    open.set(col, cell);
                } else {
                    open.delete(col);
                }
                row.push(cell);
                col += span;
            }
            out.rows.push(row);
        }
        if (headerRows && headerRows < out.rows.length) {
            out.headerRows = headerRows;
        }
        return out;
    }
}

function readNotes(
    files: Record<string, Uint8Array>,
    rels: Map<string, RelEntry>,
    kind: 'footnotes' | 'endnotes'
): Map<string, XmlElement> {
    const notes = new Map<string, XmlElement>();
    for (const rel of rels.values()) {
        if (rel.type === kind) {
            const tree = readPart(files, rel.target);
            const root = child(tree, kind === 'footnotes' ? 'w:footnotes' : 'w:endnotes');
            for (const note of children(root, kind === 'footnotes' ? 'w:footnote' : 'w:endnote')) {
                const type = note.attrs['w:type'];
                const id = note.attrs['w:id'];
                if (id !== undefined && (!type || type === 'normal')) {
                    notes.set(id, note);
                }
            }
        }
    }
    return notes;
}

function pageOf(sectPr: XmlElement | undefined): PageSpec {
    const pgSz = child(sectPr, 'w:pgSz');
    const pgMar = child(sectPr, 'w:pgMar');
    return {
        width: (num(pgSz, 'w:w') ?? 11906) / 20,
        height: (num(pgSz, 'w:h') ?? 16838) / 20,
        top: (num(pgMar, 'w:top') ?? 1440) / 20,
        right: (num(pgMar, 'w:right') ?? 1440) / 20,
        bottom: (num(pgMar, 'w:bottom') ?? 1440) / 20,
        left: (num(pgMar, 'w:left') ?? 1440) / 20,
        header: (num(pgMar, 'w:header') ?? 720) / 20,
        footer: (num(pgMar, 'w:footer') ?? 720) / 20
    };
}

function readSections(
    files: Record<string, Uint8Array>,
    sectPrs: (XmlElement | undefined)[],
    rels: Map<string, RelEntry>,
    ctx: ReaderContext
): { sections: SectionSpec[]; evenOdd: boolean; feLayout: boolean; tabStop: number } {
    const cache = new Map<string, Block[]>();
    const blocksOf = (target: string): Block[] => {
        const cached = cache.get(target);
        if (cached) {
            return cached;
        }
        const tree = readPart(files, target);
        const root = child(tree, 'w:hdr') ?? child(tree, 'w:ftr');
        const own: ReaderContext = {
            ...ctx,
            rels: readRels(files, target),
            slots: [],
            paragraphs: [],
            sectPrs: []
        };
        const out = root ? new BodyReader(own, false).blocks(root, []) : [];
        cache.set(target, out);
        return out;
    };
    const inherited: { header: Record<string, string>; footer: Record<string, string> } = {
        header: {},
        footer: {}
    };
    const sections = sectPrs.map(sp => {
        const section: SectionSpec = { header: {}, footer: {}, page: pageOf(sp) };
        for (const kind of ['header', 'footer'] as const) {
            for (const ref of children(sp, `w:${kind}Reference`)) {
                const rId = ref.attrs['r:id'];
                const rel = rId ? rels.get(rId) : undefined;
                if (rel && !rel.external && files[rel.target]) {
                    inherited[kind][ref.attrs['w:type'] ?? 'default'] = rel.target;
                }
            }
            for (const [type, target] of Object.entries(inherited[kind])) {
                const blocks = blocksOf(target);
                if (blocks.length) {
                    section[kind][type] = blocks;
                }
            }
        }
        section.titlePg = onOff(child(sp, 'w:titlePg')) === true;
        const start = num(child(sp, 'w:pgNumType'), 'w:start');
        if (start !== undefined) {
            section.start = start;
        }
        return section;
    });
    const settings = child(readPart(files, 'word/settings.xml'), 'w:settings');
    const evenOdd = onOff(child(settings, 'w:evenAndOddHeaders')) === true;
    const compat = child(settings, 'w:compat');
    const feLayout = Boolean(child(compat, 'w:useFELayout'));
    const tab = num(child(settings, 'w:defaultTabStop'), 'w:val');
    return { sections, evenOdd, feLayout, tabStop: tab ? tab / 20 : 36 };
}

export function readDocx(bytes: Uint8Array): DocxDocument {
    if (!bytes || bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
        throw new DocxError('The file is not a ZIP package, so it is not a .docx document.');
    }
    let files: Record<string, Uint8Array>;
    try {
        files = unzip(bytes);
    } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        throw error instanceof DocxError ? error : new DocxError('The .docx package is damaged: ' + message);
    }
    const part = mainPart(files);
    if (!part || !files[part]) {
        throw new DocxError('The package has no main document part, it is not a .docx document.');
    }
    const tree = readPart(files, part);
    const documentNode = child(tree, 'w:document');
    const body = child(documentNode, 'w:body');
    if (!body || !tree) {
        throw new DocxError('The main document part has no body.');
    }
    const rels = readRels(files, part);
    const theme = readTheme(files, rels);
    const styles = readStyles(files, rels, theme);
    const numbering = new Numbering(readNumbering(files, rels, theme));

    const notes = { footnotes: readNotes(files, rels, 'footnotes'), endnotes: readNotes(files, rels, 'endnotes') };
    const noteOrder: { footnotes: string[]; endnotes: string[] } = { footnotes: [], endnotes: [] };
    const ctx: ReaderContext = {
        files,
        rels,
        theme,
        styles,
        numbering,
        slots: [],
        paragraphs: [],
        sectPrs: [],
        noteMark(kind, id) {
            let index = noteOrder[kind].indexOf(id);
            if (index < 0) {
                noteOrder[kind].push(id);
                index = noteOrder[kind].length - 1;
            }
            return kind === 'footnotes' ? String(index + 1) : roman(index + 1);
        }
    };

    const blocks = new BodyReader(ctx, true).blocks(body, []);
    const sectPrs = ctx.sectPrs.slice();

    // Footnotes and endnotes follow the body, read-only.
    const noteBlocks: Block[] = [];
    for (const kind of ['footnotes', 'endnotes'] as const) {
        for (const id of noteOrder[kind]) {
            const note = notes[kind].get(id);
            if (!note) {
                continue;
            }
            const reader = new BodyReader(ctx, false);
            const content = reader.blocks(note, []);
            const idx = noteOrder[kind].indexOf(id) + 1;
            const mark = kind === 'footnotes' ? String(idx) : roman(idx);
            const firstBlock = content[0];
            if (firstBlock && firstBlock.type === 'p') {
                firstBlock.runs = firstBlock.runs.filter(r => !r.note);
                firstBlock.runs.unshift({ text: mark + ' ', sup: true });
            }
            noteBlocks.push(...content);
        }
    }

    const sect = child(body, 'w:sectPr');
    const page = pageOf(sect);
    const defaults = styles.defaults.r;
    const font = { family: defaults.font ?? theme.minor, size: defaults.size ?? 11 };
    const { sections, evenOdd, feLayout, tabStop } = readSections(files, [...sectPrs, sect], rels, ctx);

    return {
        model: { blocks, notes: noteBlocks, page, font, sections, evenOdd, feLayout, tabStop },
        files,
        part,
        tree,
        slots: ctx.slots,
        paragraphs: ctx.paragraphs
    };
}

// ---------- writing ----------

function setText(t: XmlElement, text: string): void {
    t.children = [{ text }];
    if (/^\s|\s$/.test(text) || /\s\s/.test(text)) {
        setAttr(t, 'xml:space', 'preserve');
    }
}

function removeNode(parent: XmlElement, node: XmlElement): void {
    const index = parent.children.indexOf(node);
    if (index >= 0) {
        parent.children.splice(index, 1);
    }
}

export function applyEdits(doc: DocxDocument, edits: DocxEdit[]): void {
    for (const edit of edits) {
        const para = doc.paragraphs[edit.p];
        if (!para) {
            continue;
        }
        const present = new Set<number>();
        let lastText: { slot: EditSlot; value: string } | undefined;
        let pending = '';
        for (const segment of edit.segments) {
            const slotIndex = segment.slot;
            const slot = slotIndex !== undefined ? doc.slots[slotIndex] : undefined;
            if (slotIndex === undefined || !slot || para.slots.indexOf(slotIndex) < 0) {
                if (lastText) {
                    lastText.value += segment.text;
                } else {
                    pending += segment.text;
                }
                continue;
            }
            present.add(slotIndex);
            if (slot.kind === 't') {
                lastText = { slot, value: pending + segment.text };
                pending = '';
                slot.value = lastText;
            }
        }
        for (const index of para.slots) {
            const slot = doc.slots[index];
            if (!slot) {
                continue;
            }
            if (!present.has(index)) {
                if (slot.kind === 't') {
                    setText(slot.node, '');
                } else {
                    removeNode(slot.parent, slot.node);
                }
            } else if (slot.value) {
                setText(slot.node, slot.value.value);
                slot.value = undefined;
            }
        }
        if (para.extra) {
            setText(para.extra, pending);
        } else if (pending) {
            const run = element('w:r');
            if (para.baseRun) {
                const keep = para.baseRun.children.filter(
                    c => !isXmlElement(c) || !/^w:(ins|del|moveFrom|moveTo)$/.test(c.name)
                );
                run.children.push(element('w:rPr', {}, keep));
            }
            const t = element('w:t');
            setText(t, pending);
            run.children.push(t);
            para.node.children.push(run);
            para.extra = t;
        }
    }
}

const PRECOMPRESSED_EXT = /\.(png|jpe?g|webp|gif|zip|docx|xlsx|pptx|pdf)$/i;

export function writeDocx(doc: DocxDocument, edits: DocxEdit[]): Uint8Array {
    applyEdits(doc, edits);
    const serialized = new TextEncoder().encode(serialize(doc.tree));
    const files: fflate.Zippable = {};
    for (const [name, data] of Object.entries(doc.files)) {
        if (name === doc.part) {
            files[name] = [serialized, { level: 6 }];
        } else {
            // Already-compressed media is stored verbatim (level 0) instead of burning CPU re-deflating it.
            files[name] = PRECOMPRESSED_EXT.test(name) ? [data, { level: 0 }] : [data, { level: 6 }];
        }
    }
    return fflate.zipSync(files);
}
