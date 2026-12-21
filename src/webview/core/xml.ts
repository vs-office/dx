// A small XML tree parser for the OOXML parts. It keeps everything it does not understand
// (declaration, comments, processing instructions, the raw attribute text) so that a parsed part
// can be written back byte-for-byte except for the nodes that were edited.

export interface XmlElement {
    name: string;
    attrs: Record<string, string>;
    children: XmlNode[];
    raw?: string;
    selfClosing?: boolean;
    dirtyAttrs?: boolean;
}

export interface XmlText {
    text: string;
    cdata?: boolean;
}

export interface XmlOther {
    other: string;
}

export type XmlNode = XmlElement | XmlText | XmlOther;

export function isXmlElement(node: XmlNode): node is XmlElement {
    return 'name' in node;
}

function isXmlText(node: XmlNode): node is XmlText {
    return 'text' in node;
}

function isXmlOther(node: XmlNode): node is XmlOther {
    return 'other' in node;
}

const ENTITY = /&(#x[0-9a-fA-F]+|#[0-9]+|amp|lt|gt|quot|apos);/g;

export function decode(text: string): string {
    if (text.indexOf('&') < 0) {
        return text;
    }
    return text.replace(ENTITY, (match, group: string) => {
        switch (group) {
            case 'amp':
                return '&';
            case 'lt':
                return '<';
            case 'gt':
                return '>';
            case 'quot':
                return '"';
            case 'apos':
                return "'";
        }
        const code = group[1] === 'x' ? parseInt(group.slice(2), 16) : parseInt(group.slice(1), 10);
        return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : match;
    });
}

function encodeText(text: string): string {
    return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function encodeAttr(text: string): string {
    return encodeText(text).replace(/"/g, '&quot;');
}

const ATTR = /([^\s=]+)\s*=\s*("([^"]*)"|'([^']*)')/g;

function parseAttrs(source: string): Record<string, string> {
    const attrs: Record<string, string> = {};
    ATTR.lastIndex = 0;
    let m: RegExpExecArray | null;
    while ((m = ATTR.exec(source))) {
        const key = m[1];
        if (key !== undefined) {
            attrs[key] = decode(m[3] !== undefined ? m[3] : (m[4] ?? ''));
        }
    }
    return attrs;
}

export function parseXml(source: string): XmlElement {
    const root: XmlElement = { name: '#document', attrs: {}, children: [] };
    const stack: XmlElement[] = [root];
    const current = (): XmlElement => stack[stack.length - 1] ?? root;
    let i = 0;
    const n = source.length;
    while (i < n) {
        const lt = source.indexOf('<', i);
        if (lt < 0) {
            current().children.push({ text: decode(source.slice(i)) });
            break;
        }
        if (lt > i) {
            current().children.push({ text: decode(source.slice(i, lt)) });
        }
        const next = source[lt + 1];
        if (next === '?' || next === '!') {
            let end: number;
            if (source.startsWith('<!--', lt)) {
                end = source.indexOf('-->', lt + 4) + 3;
            } else if (source.startsWith('<![CDATA[', lt)) {
                end = source.indexOf(']]>', lt + 9) + 3;
            } else {
                end = source.indexOf('>', lt + 2) + 1;
            }
            if (end <= lt) {
                throw new Error('Unterminated XML markup.');
            }
            const raw = source.slice(lt, end);
            if (raw.startsWith('<![CDATA[')) {
                current().children.push({ text: raw.slice(9, -3), cdata: true });
            } else {
                current().children.push({ other: raw });
            }
            i = end;
            continue;
        }
        // Find the end of the tag, skipping quoted attribute values.
        let j = lt + 1;
        let quote = 0;
        while (j < n) {
            const c = source.charCodeAt(j);
            if (quote) {
                if (c === quote) {
                    quote = 0;
                }
            } else if (c === 34 || c === 39) {
                quote = c;
            } else if (c === 62) {
                break;
            }
            j++;
        }
        if (j >= n) {
            throw new Error('Unterminated XML tag.');
        }
        const body = source.slice(lt + 1, j);
        i = j + 1;
        if (body[0] === '/') {
            const name = body.slice(1).trim();
            while (stack.length > 1) {
                const open = stack.pop();
                if (open && open.name === name) {
                    break;
                }
            }
            continue;
        }
        const selfClosing = body.endsWith('/');
        const inner = selfClosing ? body.slice(0, -1) : body;
        const space = inner.search(/\s/);
        const name = space < 0 ? inner : inner.slice(0, space);
        const rawAttrs = space < 0 ? '' : inner.slice(space);
        const el: XmlElement = { name, attrs: parseAttrs(rawAttrs), children: [], raw: rawAttrs, selfClosing };
        current().children.push(el);
        if (!selfClosing) {
            stack.push(el);
        }
    }
    return root;
}

function attrsText(node: XmlElement): string {
    // Untouched elements keep their original attribute text, edited ones are re-encoded.
    if (node.raw !== undefined && !node.dirtyAttrs) {
        return node.raw;
    }
    let out = '';
    for (const key of Object.keys(node.attrs)) {
        out += ` ${key}="${encodeAttr(String(node.attrs[key] ?? ''))}"`;
    }
    return out;
}

export function serialize(node: XmlNode): string {
    const parts: string[] = [];
    const walk = (current: XmlNode): void => {
        if (isXmlOther(current)) {
            parts.push(current.other);
        } else if (isXmlText(current)) {
            parts.push(current.cdata ? `<![CDATA[${current.text}]]>` : encodeText(current.text));
        } else if (current.name === '#document') {
            current.children.forEach(walk);
        } else if (!current.children.length && current.selfClosing !== false) {
            parts.push(`<${current.name}${attrsText(current)}/>`);
        } else {
            parts.push(`<${current.name}${attrsText(current)}>`);
            current.children.forEach(walk);
            parts.push(`</${current.name}>`);
        }
    };
    walk(node);
    return parts.join('');
}

export function element(name: string, attrs?: Record<string, string>, childNodes?: XmlNode[]): XmlElement {
    return { name, attrs: attrs ?? {}, children: childNodes ?? [], dirtyAttrs: true };
}

export function setAttr(node: XmlElement, name: string, value: string): void {
    node.attrs[name] = value;
    node.dirtyAttrs = true;
}

// Child helpers. Names are matched with their namespace prefix (w:p, a:blip, ...).
export function child(node: XmlElement | undefined, name: string): XmlElement | undefined {
    if (!node) {
        return undefined;
    }
    for (const c of node.children) {
        if (isXmlElement(c) && c.name === name) {
            return c;
        }
    }
    return undefined;
}

export function children(node: XmlElement | undefined, name: string): XmlElement[] {
    if (!node) {
        return [];
    }
    const out: XmlElement[] = [];
    for (const c of node.children) {
        if (isXmlElement(c) && c.name === name) {
            out.push(c);
        }
    }
    return out;
}

// The first descendant with the name, depth first.
export function find(node: XmlElement | undefined, name: string): XmlElement | undefined {
    if (!node) {
        return undefined;
    }
    for (const c of node.children) {
        if (isXmlElement(c)) {
            if (c.name === name) {
                return c;
            }
            const deep = find(c, name);
            if (deep) {
                return deep;
            }
        }
    }
    return undefined;
}

export function textOf(node: XmlNode | undefined): string {
    if (!node) {
        return '';
    }
    if (isXmlText(node)) {
        return node.text;
    }
    if (isXmlElement(node)) {
        return node.children.map(textOf).join('');
    }
    return '';
}
