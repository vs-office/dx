import test from 'node:test';
import assert from 'node:assert/strict';
import { modelToMarkdown } from '../webview/markdown.ts';
import type { DocModel } from '../webview/core/model.ts';

test('converts headings, inline styles, links, and escapes markdown characters', () => {
    const model: DocModel = {
        blocks: [
            { type: 'p', style: 'title', runs: [{ text: 'Doc Title' }] },
            { type: 'p', style: 'h2', runs: [{ text: 'Section' }] },
            {
                type: 'p',
                runs: [
                    { text: 'Hello ' },
                    { text: 'bold ', b: true },
                    { text: 'italic', i: true },
                    { text: ' ' },
                    { text: 'both', b: true, i: true },
                    { text: ' ' },
                    { text: 'gone', s: true },
                    { text: ' ' },
                    { text: 'link', href: 'https://example.com' },
                    { text: ' and *literal*' }
                ]
            }
        ]
    };
    assert.equal(
        modelToMarkdown(model),
        '# Doc Title\n\n## Section\n\nHello **bold** *italic* ***both*** ~~gone~~ [link](https://example.com) and \\*literal\\*'
    );
});

test('converts nested bullet and numbered lists', () => {
    const model: DocModel = {
        blocks: [
            { type: 'p', list: { level: 0, marker: '•' }, runs: [{ text: 'one' }] },
            { type: 'p', list: { level: 1, marker: '•' }, runs: [{ text: 'nested' }] },
            { type: 'p', list: { level: 0, marker: '1.' }, runs: [{ text: 'first' }] },
            { type: 'p', list: { level: 0, marker: '2.' }, runs: [{ text: 'second' }] }
        ]
    };
    assert.equal(modelToMarkdown(model), '- one\n  - nested\n1. first\n2. second');
});

test('converts tables, page breaks, and notes', () => {
    const model: DocModel = {
        blocks: [
            {
                type: 'table',
                rows: [
                    [
                        { blocks: [{ type: 'p', runs: [{ text: 'Col A' }] }] },
                        { blocks: [{ type: 'p', runs: [{ text: 'Col B' }] }] }
                    ],
                    [
                        { blocks: [{ type: 'p', runs: [{ text: 'a | b' }] }] },
                        { blocks: [{ type: 'p', runs: [{ text: '2' }] }] }
                    ]
                ]
            },
            { type: 'pagebreak' },
            { type: 'p', runs: [{ text: 'after' }] }
        ],
        notes: [{ type: 'p', runs: [{ text: '1 Footnote' }] }]
    };
    assert.equal(
        modelToMarkdown(model),
        '| Col A | Col B |\n| --- | --- |\n| a \\| b | 2 |\n\n---\n\nafter\n\n---\n\n1 Footnote'
    );
});

test('drops unsafe link schemes while preserving link text', () => {
    const model: DocModel = {
        blocks: [{ type: 'p', runs: [{ text: 'click', href: 'javascript:alert(1)' }] }]
    };
    assert.equal(modelToMarkdown(model), 'click');
});
