import { window, ExtensionMode } from 'vscode';
import type { ExtensionContext, Memento, WebviewPanel, CancellationToken, Disposable } from 'vscode';
import { Utils } from 'vscode-uri';
import type { URI } from 'vscode-uri';
import { errorMessage, isRecord } from './common/guards';
import { safeJson, makeNonce, csp } from './common/html';
import { openExternalLink } from './common/links';
import type { DxDocument, Kind } from './editor';

const DATA_TIMEOUT_MS = 60000;
const MAX_STATE_CHARS = 1024 * 1024;
const MAX_FILE_BYTES = 1024 * 1024 * 1024;
// Bundles and the stylesheet produced by webpack and scripts/build-styles.js
const WEBVIEW_DIR = 'dist/webview';

function isSaneState(state: unknown): boolean {
    if (state === null) {
        return true;
    }
    if (typeof state !== 'object') {
        return false;
    }
    try {
        return JSON.stringify(state).length <= MAX_STATE_CHARS;
    } catch {
        return false;
    }
}

function isArrayLikeNumbers(value: Record<string, unknown>): value is Record<string, unknown> & ArrayLike<number> {
    return typeof value['length'] === 'number' && Number.isInteger(value['length']) && value['length'] > 0;
}

// The bytes the webview hands back for a save, checked against the signature of the format.
export function toFileBytes(body: unknown, kind: Kind): Uint8Array | undefined {
    let out: Uint8Array | undefined;
    if (body instanceof Uint8Array) {
        out = body;
    } else if (body instanceof ArrayBuffer) {
        out = new Uint8Array(body);
    } else if (ArrayBuffer.isView(body)) {
        out = new Uint8Array(body.buffer, body.byteOffset, body.byteLength);
    } else if (isRecord(body) && isArrayLikeNumbers(body)) {
        out = Uint8Array.from(body);
    }
    if (!out || out.length < 5 || out.length > MAX_FILE_BYTES) {
        return undefined;
    }
    if (kind === 'docx' && !(out[0] === 0x50 && out[1] === 0x4b)) {
        return undefined;
    }
    if (kind === 'pdf') {
        const b0 = out[0] ?? 0;
        const b1 = out[1] ?? 0;
        const b2 = out[2] ?? 0;
        const b3 = out[3] ?? 0;
        const b4 = out[4] ?? 0;
        if (String.fromCharCode(b0, b1, b2, b3, b4) !== '%PDF-') {
            return undefined;
        }
    }
    if (kind === 'doc') {
        return undefined;
    }
    return out;
}

// One webview showing one document. The webview parses and renders the bytes itself;
// the host only delivers them, persists the view state and asks for the edited bytes on save.
export default class DocumentView {
    // Every open view; the integration tests read their status through a test-only command.
    static readonly all = new Set<DocumentView>();
    public status: unknown = null;
    private readonly _test: boolean;
    private readonly _panel: WebviewPanel;
    private readonly _storage: Memento;
    private readonly _extensionUri: URI;
    private readonly _disposables: Disposable[] = [];
    private readonly _pending = new Map<number, { resolve: (b: Uint8Array) => void; reject: (e: Error) => void }>();
    private readonly _direct: boolean;
    private readonly _document: DxDocument;
    private _requestId = 0;
    private _disposed = false;

    constructor(context: ExtensionContext, document: DxDocument, panel: WebviewPanel) {
        this._document = document;
        this._panel = panel;
        this._storage = context.workspaceState;
        this._extensionUri = context.extensionUri;
        this._test = context.extensionMode === ExtensionMode.Test;
        DocumentView.all.add(this);
        // A clean, non-restored local file is fetched by the webview straight from disk (no host round trip).
        this._direct = document.uri.scheme === 'file' && !document.restored && !document.dirty;
        const roots = [Utils.joinPath(this._extensionUri, WEBVIEW_DIR), Utils.joinPath(this._extensionUri, 'media')];
        if (this._direct) {
            roots.push(Utils.dirname(document.uri));
        }
        panel.webview.options = { enableScripts: true, localResourceRoots: roots };
        panel.onDidDispose(() => this.dispose(), this, this._disposables);
        panel.webview.onDidReceiveMessage((e: unknown) => this.onMessage(e), this, this._disposables);
        panel.webview.html = this.getHtml();
    }

    get document(): DxDocument {
        return this._document;
    }

    get isDisposed(): boolean {
        return this._disposed;
    }

    private onMessage(e: unknown): void {
        if (!isRecord(e)) {
            return;
        }
        if (e['loaded']) {
            this.status = e['loaded'];
        } else if (e['refresh']) {
            this.refresh();
        } else if (e['save']) {
            if (isSaneState(e['state'])) {
                void this._storage.update(this.stateKey, e['state']);
            }
        } else if (e['changed']) {
            const reason = typeof e['reason'] === 'string' ? e['reason'].slice(0, 100) : 'Edit';
            this._document.change(reason, this);
        } else if (e['response']) {
            const requestId = e['requestId'];
            if (typeof requestId !== 'number') {
                return;
            }
            const p = this._pending.get(requestId);
            if (!p) {
                return;
            }
            this._pending.delete(requestId);
            if (e['error']) {
                p.reject(new Error(errorMessage(e['error'])));
            } else {
                const bytes = toFileBytes(e['body'], this._document.kind);
                if (bytes) {
                    p.resolve(bytes);
                } else {
                    p.reject(new Error('The editor returned no valid document data; the file was not written.'));
                }
            }
        } else if (typeof e['error'] === 'string') {
            this.status = { error: e['error'] };
            if (!this._test) {
                void window.showErrorMessage(e['error']);
            }
        } else if (typeof e['openLink'] === 'string') {
            openExternalLink(e['openLink']);
        }
    }

    // The custom editor shows the document model: that is what restores hot-exit backups and reverts.
    public refresh(): void {
        const doc = this._document;
        doc.ready.then(
            () => {
                if (!this._disposed) {
                    void this._panel.webview.postMessage({
                        refresh: true,
                        content: doc.documentData,
                        editable: doc.editable
                    });
                }
            },
            (reason: unknown) => {
                const detail = errorMessage(reason);
                const error = `Could not open '${Utils.basename(doc.uri)}': ${detail}`;
                this.status = { error };
                if (!this._disposed) {
                    void this._panel.webview.postMessage({ failed: detail });
                }
                if (!this._test) {
                    void window.showErrorMessage(error);
                }
            }
        );
    }

    public postTest(action: string): void {
        void this._panel.webview.postMessage({ type: 'test', action });
    }

    // Asks the webview for the current bytes; rejects on webview error, cancellation, close or timeout.
    public requestData(token?: CancellationToken): Promise<Uint8Array> {
        if (this._disposed) {
            return Promise.reject(new Error('The editor was closed.'));
        }
        const id = ++this._requestId;
        return new Promise<Uint8Array>((resolve, reject) => {
            let sub: Disposable | undefined;
            const done = (): void => {
                clearTimeout(timer);
                if (sub) {
                    sub.dispose();
                }
                this._pending.delete(id);
            };
            const timer = setTimeout(() => {
                done();
                reject(new Error('Timed out waiting for the editor to produce the file.'));
            }, DATA_TIMEOUT_MS);
            if (token) {
                sub = token.onCancellationRequested(() => {
                    done();
                    reject(new Error('Cancelled.'));
                });
            }
            this._pending.set(id, {
                resolve: b => {
                    done();
                    resolve(b);
                },
                reject: err => {
                    done();
                    reject(err);
                }
            });
            void this._panel.webview.postMessage({ type: 'getData', requestId: id });
        });
    }

    public dispose(): void {
        if (this._disposed) {
            return;
        }
        this._disposed = true;
        DocumentView.all.delete(this);
        const pending = Array.from(this._pending.values());
        this._pending.clear();
        pending.forEach(p => p.reject(new Error('The editor was closed.')));
        while (this._disposables.length) {
            const item = this._disposables.pop();
            if (item) {
                item.dispose();
            }
        }
        this._document.detach(this);
    }

    private get stateKey(): string {
        return 'editor:dx.' + this._document.kind + ':' + this._document.uri.toString();
    }

    private getHtml(): string {
        const webview = this._panel.webview;
        const out = webview.asWebviewUri(Utils.joinPath(this._extensionUri, WEBVIEW_DIR));
        const media = webview.asWebviewUri(Utils.joinPath(this._extensionUri, 'media'));
        const kind = this._document.kind;
        const nonce = makeNonce();
        const options = {
            kind,
            name: Utils.basename(this._document.uri),
            uri: this._document.uri.toString(),
            media: media.toString(),
            editable: this._document.editable,
            directUrl: this._direct ? webview.asWebviewUri(this._document.uri).toString() : undefined,
            state: this._test ? null : this._storage.get(this.stateKey, null),
            test: this._test
        };
        const pdfCss =
            kind === 'pdf'
                ? `<link href="${media.toString()}/pdfjs/pdf_viewer.css" rel="stylesheet" type="text/css" />`
                : '';
        return `<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="utf-8">
    <meta http-equiv="Content-Security-Policy" content="${csp(webview.cspSource, nonce)}">
    <meta name="viewport" content="width=device-width, initial-scale=1">
    ${pdfCss}
    <link href="${out.toString()}/style.css" rel="stylesheet" type="text/css" />
</head>
<body>
    <div id="app"></div>
    <script id="dx-options" nonce="${nonce}" type="application/json">${safeJson(options)}</script>
    <script nonce="${nonce}" src="${out.toString()}/${kind === 'pdf' ? 'pdf' : 'word'}.js"></script>
</body>
</html>`;
    }
}
