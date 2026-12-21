import test from 'node:test';
import assert from 'node:assert/strict';
import { safeJson, makeNonce, csp, cleanString, cleanEnum } from '../common/html.ts';
import { isRecord, errorMessage } from '../common/guards.ts';

test('safeJson escapes sequences that can break out of an inline script', () => {
    const raw = { s: '</script><script>alert(1)&</script>\u2028\u2029' };
    const encoded = safeJson(raw);
    assert.ok(!encoded.includes('<'));
    assert.ok(!encoded.includes('>'));
    assert.ok(!encoded.includes('&'));
    assert.ok(!encoded.includes('\u2028'));
    assert.ok(!encoded.includes('\u2029'));
    assert.deepEqual(JSON.parse(encoded), raw);
});

test('makeNonce returns 32 alphanumeric characters and varies across calls', () => {
    const a = makeNonce();
    const b = makeNonce();
    assert.match(a, /^[A-Za-z0-9]{32}$/);
    assert.match(b, /^[A-Za-z0-9]{32}$/);
    assert.notEqual(a, b);
});

test('csp includes nonce, strict default-src none, and blob worker/image support', () => {
    const policy = csp('https://example.vscode-cdn.net', 'abc123');
    assert.ok(policy.includes("default-src 'none'"));
    assert.ok(policy.includes("'nonce-abc123'"));
    assert.ok(policy.includes('worker-src blob:'));
    assert.ok(policy.includes('img-src https://example.vscode-cdn.net data: blob:'));
});

test('cleanString and cleanEnum validate untrusted settings', () => {
    assert.equal(cleanString('ok', 'fallback', 10), 'ok');
    assert.equal(cleanString('', 'fallback', 10), 'fallback');
    assert.equal(cleanString('toolong', 'fallback', 4), 'fallback');
    assert.equal(cleanString(42, 'fallback', 10), 'fallback');
    assert.equal(cleanString('', 'fallback', 10, 0), '');

    const modes = ['auto', 'page-width', 'page-fit'] as const;
    assert.equal(cleanEnum('page-width', modes, 'auto'), 'page-width');
    assert.equal(cleanEnum('invalid', modes, 'auto'), 'auto');
    assert.equal(cleanEnum(null, modes, 'auto'), 'auto');
});

test('isRecord and errorMessage narrow unknown values safely', () => {
    assert.equal(isRecord({ a: 1 }), true);
    assert.equal(isRecord(null), false);
    assert.equal(isRecord('text'), false);
    assert.equal(errorMessage(new Error('boom')), 'boom');
    assert.equal(errorMessage({ message: 'bad' }), 'bad');
    assert.equal(errorMessage('plain'), 'plain');
});
