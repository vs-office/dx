// Converts a Word DocModel (DOCX or DOC) into clean Markdown.

import type { Block, DocModel, ParagraphBlock, Run, TableBlock } from './core/model.ts';

function wrapInline(text: string, marker: string): string {
    if (!text) {
        return '';
    }
    const leading = /^\s*/.exec(text)?.[0] ?? '';
    const trailing = /\s*$/.exec(text)?.[0] ?? '';
    const core = text.slice(leading.length, text.length - trailing.length);
    if (!core) {
        return text;
    }
    return `${leading}${marker}${core}${marker}${trailing}`;
}

function escapeMarkdownText(text: string): string {
    return text.replace(/([\\*_`[\]])/g, '\\$1');
}

function formatRun(run: Run): string {
    if (run.br) {
        return '  \n';
    }
    if (run.image) {
        return '![image]()';
    }
    const raw = run.text ?? '';
    if (!raw) {
        return '';
    }
    let out = escapeMarkdownText(raw);
    if (run.s) {
        out = wrapInline(out, '~~');
    }
    if (run.b && run.i) {
        out = wrapInline(out, '***');
    } else if (run.b) {
        out = wrapInline(out, '**');
    } else if (run.i) {
        out = wrapInline(out, '*');
    }
    if (run.href && /^(https?:|mailto:)/i.test(run.href)) {
        const label = out.trim();
        if (label) {
            out = `[${out}](${run.href})`;
        }
    }
    return out;
}

function paragraphText(block: ParagraphBlock): string {
    return block.runs.map(formatRun).join('').trimEnd();
}

function headingPrefix(style: string | undefined): string {
    if (!style) {
        return '';
    }
    if (style === 'title') {
        return '# ';
    }
    if (style === 'subtitle') {
        return '## ';
    }
    const m = /^h([1-6])$/.exec(style);
    if (m && m[1]) {
        return '#'.repeat(Number(m[1])) + ' ';
    }
    return '';
}

function formatParagraph(block: ParagraphBlock): string {
    const text = paragraphText(block);
    if (!text) {
        return '';
    }
    if (block.list) {
        const indent = '  '.repeat(Math.max(0, block.list.level));
        const rawMarker = block.list.marker?.trim() ?? '';
        const marker = /^\d+[.)]$/.test(rawMarker) ? rawMarker : block.list.ordered ? '1.' : '-';
        return `${indent}${marker} ${text}`;
    }
    return headingPrefix(block.style) + text;
}

function escapeCell(text: string): string {
    return text.replace(/\|/g, '\\|').replace(/\r?\n/g, '<br>');
}

function formatTable(block: TableBlock): string {
    if (!block.rows.length) {
        return '';
    }
    const formattedRows = block.rows.map(row =>
        row.map(cell => {
            const parts: string[] = [];
            for (const b of cell.blocks) {
                if (b.type === 'p') {
                    const t = paragraphText(b);
                    if (t) {
                        parts.push(t);
                    }
                }
            }
            return escapeCell(parts.join(' '));
        })
    );
    const cols = Math.max(0, ...formattedRows.map(r => r.length));
    if (cols === 0) {
        return '';
    }
    const pad = (row: string[]): string => {
        const cells = Array.from({ length: cols }, (_, i) => row[i] ?? '');
        return `| ${cells.join(' | ')} |`;
    };
    const header = formattedRows[0] ?? [];
    const sep = `| ${Array.from({ length: cols }, () => '---').join(' | ')} |`;
    const body = formattedRows.slice(1).map(pad);
    return [pad(header), sep, ...body].join('\n');
}

function formatBlocks(blocks: Block[]): string[] {
    const out: string[] = [];
    let prevWasList = false;
    for (const block of blocks) {
        if (block.type === 'pagebreak') {
            prevWasList = false;
            out.push('---');
            continue;
        }
        if (block.type === 'section') {
            continue;
        }
        if (block.type === 'table') {
            prevWasList = false;
            const md = formatTable(block);
            if (md) {
                out.push(md);
            }
            continue;
        }
        if (block.type === 'box') {
            prevWasList = false;
            const inner = formatBlocks(block.blocks);
            if (inner.length) {
                out.push(inner.join('\n\n'));
            }
            continue;
        }
        const md = formatParagraph(block);
        if (!md) {
            continue;
        }
        const isList = Boolean(block.list);
        if (isList && prevWasList && out.length) {
            out[out.length - 1] = `${out[out.length - 1]}\n${md}`;
        } else {
            out.push(md);
        }
        prevWasList = isList;
    }
    return out;
}

export function modelToMarkdown(model: DocModel): string {
    const chunks = formatBlocks(model.blocks);
    if (model.notes?.length) {
        const noteChunks = formatBlocks(model.notes);
        if (noteChunks.length) {
            chunks.push('---', ...noteChunks);
        }
    }
    return chunks.join('\n\n');
}
