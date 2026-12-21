'use strict';
import type { WebviewPanel, ExtensionContext, TextDocument } from 'vscode';
import { window, workspace, WorkspaceEdit, EndOfLine, Range, Selection, ViewColumn } from 'vscode';
import type { URI } from 'vscode-uri';
import BaseDocumentView from '../common/baseDocumentView';
import type { LineEdit } from './csvLineEdits';
import { buildTextOps } from './csvLineEdits';
import { safeJson, makeNonce, csp, cleanString, cleanEnum } from '../common/html';
import { errorMessage, isRecord } from '../common/guards';

const MAX_EDITS = 200000;
const MAX_EDIT_CHARS = 32 * 1024 * 1024;

function languageFromPath(path: string): string | undefined {
    const ext = (/\.([^./\\]+)$/.exec(path)?.[1] ?? '').toLowerCase();
    return ext === 'tsv' || ext === 'tab' ? 'tsv' : ext === 'csv' ? 'csv' : undefined;
}

const INLINE_CHARS = 4 * 1024 * 1024;
const CHUNK_CHARS = 1024 * 1024;

export interface CsvOptions {
    separator: string;
    languageId: string | undefined;
    quoteMark: string;
    hasHeaders: boolean;
    capitalizeHeaders: boolean;
    resizeColumns: 'all' | 'first' | 'none';
    lineNumbers: 'none' | 'ordinal' | 'source';
    commentCharacter: string;
    skipComments: boolean;
    formatValues: 'always' | 'never' | 'unquoted';
    numberFormat: string;
    customEditor: boolean;
    uri: string;
    previewUri: string;
    state: unknown;
}

type ChunkMessage =
    | { refreshChunk: 'start'; chars: number; lines: number }
    | { refreshChunk: 'data'; seq: number; text: string }
    | { refreshChunk: 'end'; count: number };

export default class CsvDocumentView extends BaseDocumentView {
    static create(context: ExtensionContext, uri: URI, viewColumn: ViewColumn): CsvDocumentView {
        const preview = new CsvDocumentView(context, uri);
        preview.scheme = 'csv-preview';
        preview.initWebviewPanel(viewColumn);
        preview.initialize();
        return preview;
    }

    static revive(context: ExtensionContext, uri: URI, webviewPanel: WebviewPanel): CsvDocumentView {
        const preview = new CsvDocumentView(context, uri);
        preview.scheme = 'csv-preview';
        preview.attachWebviewPanel(webviewPanel);
        preview.initialize();
        return preview;
    }

    public languageId: string | undefined;
    private separator: string | undefined;
    private _document: TextDocument | undefined;
    private _queue: Promise<void> = Promise.resolve();
    private _inflight = false;
    private _seenVersions: number[] = [];
    private _refreshTimer: ReturnType<typeof setTimeout> | undefined;
    private _sendId = 0;
    // Document version the webview is known to be in sync with (-1: unknown, edits are stale).
    private _viewVersion = -1;

    public getOptions(): CsvOptions {
        const config = workspace.getConfiguration('csv-preview');
        let sep = cleanString(config.get('separator'), ',', 8);
        let lang = this.languageId;
        if (!lang) {
            const document = workspace.textDocuments.find(d => d.uri.toString() === this.uri.toString());
            lang = document ? document.languageId : languageFromPath(this.uri.path);
            if (lang) {
                this.languageId = lang;
            }
        }
        if (lang === 'tsv') {
            sep = '\t';
        } else if (lang === 'csv (semicolon)') {
            sep = ';';
        } else if (lang === 'csv (pipe)') {
            sep = '|';
        }
        if (this.separator) {
            sep = this.separator;
        }
        return {
            separator: sep,
            languageId: lang?.slice(0, 64),
            quoteMark: cleanString(config.get('quoteMark'), '"', 1),
            hasHeaders: config.get('hasHeaders') === true,
            capitalizeHeaders: config.get('capitalizeHeaders') === true,
            resizeColumns: cleanEnum(config.get('resizeColumns'), ['all', 'first', 'none'], 'none'),
            lineNumbers: cleanEnum(config.get('lineNumbers'), ['none', 'ordinal', 'source'], 'none'),
            commentCharacter: cleanString(config.get('commentCharacter'), '#', 4),
            skipComments: config.get('skipComments') === true,
            formatValues: cleanEnum(config.get('formatValues'), ['always', 'never', 'unquoted'], 'always'),
            numberFormat: cleanString(config.get('numberFormat'), '', 64, 0),
            customEditor: this.hasCustomEditor,
            uri: this.uri.toString(),
            previewUri: this.previewUri.toString(),
            state: this.state
        };
    }

    public override initialize() {
        super.initialize();
        this.webview.onDidReceiveMessage(
            (e: unknown) => {
                if (!isRecord(e) || !e.openRaw) {
                    return;
                }
                const line =
                    typeof e.line === 'number' && Number.isFinite(e.line) ? Math.max(0, Math.floor(e.line)) : 0;
                const split = e.split === true;
                void this.openRaw(line, split);
            },
            this,
            this._disposables
        );
        workspace.onDidChangeTextDocument(
            e => {
                if (this._disposed || e.document.uri.toString() !== this.uri.toString()) {
                    return;
                }
                if (this._inflight) {
                    this._seenVersions.push(e.document.version);
                    return;
                }
                if (e.contentChanges.length === 0) {
                    return;
                }
                this._viewVersion = -1;
                this.scheduleRefresh();
            },
            this,
            this._disposables
        );
    }

    public async openRaw(line: number = 0, split: boolean = false): Promise<void> {
        try {
            const doc = await workspace.openTextDocument(this.uri);
            const targetLine = Math.max(0, Math.min(Math.max(0, doc.lineCount - 1), line));
            const pos = new Range(targetLine, 0, targetLine, 0);
            const sel = new Selection(targetLine, 0, targetLine, 0);
            await window.showTextDocument(doc.uri, {
                viewColumn: split ? ViewColumn.Beside : (this.panel.viewColumn ?? ViewColumn.One),
                selection: sel,
                preview: false
            });
            const ed = window.activeTextEditor;
            if (ed && ed.document.uri.toString() === this.uri.toString()) {
                ed.revealRange(pos);
            }
        } catch (reason) {
            void window.showInformationMessage(errorMessage(reason));
        }
    }

    public enableEditing(document: TextDocument) {
        this._document = document;
        this.webview.onDidReceiveMessage(
            (e: unknown) => {
                if (!isRecord(e)) {
                    return;
                }
                if (e.lineEdits !== undefined) {
                    const edits = e.lineEdits,
                        version = e.version;
                    this.enqueue(() => this.applyLineEdits(edits, version));
                } else if (typeof e.separator === 'string' && e.separator.length >= 1 && e.separator.length <= 8) {
                    this.separator = e.separator;
                }
            },
            this,
            this._disposables
        );
    }

    // All host-side document work is serialized so line numbers always refer to the state the webview assumes.
    private enqueue(task: () => Promise<void>) {
        this._queue = this._queue.then(task).catch(() => this.scheduleRefresh());
    }

    // Returns the sanitized edits, or undefined when the message is malformed or out of the document's range.
    private validateEdits(edits: unknown, lineCount: number): LineEdit[] | undefined {
        if (!Array.isArray(edits) || edits.length === 0 || edits.length > MAX_EDITS) {
            return undefined;
        }
        const list: unknown[] = edits;
        const out: LineEdit[] = [];
        let chars = 0;
        for (const e of list) {
            if (!isRecord(e)) {
                return undefined;
            }
            const { text, start, end } = e;
            if (
                typeof text !== 'string' ||
                typeof start !== 'number' ||
                typeof end !== 'number' ||
                !Number.isInteger(start) ||
                !Number.isInteger(end) ||
                start < 0 ||
                end < start ||
                start > lineCount ||
                end > lineCount
            ) {
                return undefined;
            }
            chars += text.length;
            if (chars > MAX_EDIT_CHARS) {
                return undefined;
            }
            out.push({ start, end, text });
        }
        return out;
    }

    private async applyLineEdits(rawEdits: unknown, version: unknown) {
        const doc = this._document;
        if (!doc) {
            return;
        }
        if (version !== this._viewVersion || doc.version !== this._viewVersion) {
            // computed against content the document no longer has: never apply, resync instead
            this._viewVersion = -1;
            this.scheduleRefresh();
            return;
        }
        const edits = this.validateEdits(rawEdits, doc.lineCount);
        if (!edits) {
            this._viewVersion = -1;
            this.scheduleRefresh();
            return;
        }
        const eol = doc.eol === EndOfLine.CRLF ? '\r\n' : '\n';
        const ops = buildTextOps({ lineCount: doc.lineCount, lineLength: i => doc.lineAt(i).text.length }, eol, edits);
        if (!ops.length) {
            this._viewVersion = -1;
            this.scheduleRefresh();
            return;
        }
        const wsEdit = new WorkspaceEdit();
        for (const o of ops) {
            wsEdit.replace(this.uri, new Range(o.sl, o.sc, o.el, o.ec), o.text);
        }
        const before = doc.version;
        this._seenVersions = [];
        this._inflight = true;
        let ok: boolean;
        try {
            ok = await workspace.applyEdit(wsEdit);
        } finally {
            this._inflight = false;
        }
        // Anything other than our own single version bump means an external/undo change landed: resync.
        const seen = this._seenVersions;
        this._seenVersions = [];
        if (!ok || doc.version !== before + 1 || seen.some(v => v !== before + 1)) {
            this._viewVersion = -1;
            this.scheduleRefresh();
        } else {
            this._viewVersion = doc.version;
        }
    }

    private scheduleRefresh() {
        if (this._refreshTimer || this._disposed) {
            return;
        }
        this._refreshTimer = setTimeout(() => {
            this._refreshTimer = undefined;
            this.refresh();
        }, 20);
    }

    public override dispose() {
        if (this._refreshTimer) {
            clearTimeout(this._refreshTimer);
            this._refreshTimer = undefined;
        }
        this._sendId++;
        super.dispose();
    }

    refresh(): void {
        const id = ++this._sendId; // a newer refresh cancels a transfer in flight
        this.enqueue(async () => {
            if (this._disposed || id !== this._sendId) {
                return;
            }
            try {
                const document = await workspace.openTextDocument(this.uri);
                if (this._disposed || id !== this._sendId) {
                    return;
                }
                const last = document.lineCount - 1;
                const total = document.offsetAt(document.lineAt(last).range.end);
                if (total <= INLINE_CHARS) {
                    this._viewVersion = document.version;
                    void this.webview.postMessage({
                        refresh: true,
                        content: document.getText(),
                        version: document.version
                    });
                } else {
                    await this.sendChunks(document, id, total);
                }
            } catch (reason) {
                void window.showInformationMessage(errorMessage(reason));
            }
        });
    }

    // Big documents go out as ordered line-aligned chunks so no single message or string holds the whole file.
    private async sendChunks(document: TextDocument, id: number, total: number) {
        const version = document.version;
        const lines = document.lineCount;
        const eol = document.eol === EndOfLine.CRLF ? '\r\n' : '\n';
        const alive = () => !this._disposed && id === this._sendId;
        const post = async (m: ChunkMessage) => (await this.webview.postMessage({ id, version, ...m })) !== false;
        this._viewVersion = version;
        if (!(await post({ refreshChunk: 'start', chars: total, lines }))) {
            return;
        }
        let seq = 0,
            l0 = 0,
            perChunk = Math.max(1, Math.min(1000, Math.floor((CHUNK_CHARS * lines) / Math.max(1, total))));
        while (l0 < lines) {
            if (!alive()) {
                return;
            }
            if (document.version !== version) {
                this.scheduleRefresh();
                return;
            }
            const l1 = Math.min(lines, l0 + perChunk);
            const lastChunk = l1 >= lines;
            const text = document.getText(
                lastChunk
                    ? new Range(l0, 0, lines - 1, document.lineAt(lines - 1).text.length)
                    : new Range(l0, 0, l1, 0)
            );
            if (l1 - l0 === 1 && text.length > 2 * CHUNK_CHARS) {
                // one enormous line: split it by characters, never inside a surrogate pair
                const body = text.endsWith(eol) ? text.slice(0, text.length - eol.length) : text;
                const tail = body.length === text.length ? '' : eol;
                for (let a = 0; a < body.length;) {
                    let b = Math.min(body.length, a + CHUNK_CHARS);
                    const c = body.charCodeAt(b - 1);
                    if (b < body.length && c >= 0xd800 && c <= 0xdbff) {
                        b++;
                    }
                    if (
                        !alive() ||
                        !(await post({
                            refreshChunk: 'data',
                            seq: seq++,
                            text: body.slice(a, b) + (b >= body.length ? tail : '')
                        }))
                    ) {
                        return;
                    }
                    a = b;
                }
            } else {
                if (!(await post({ refreshChunk: 'data', seq: seq++, text }))) {
                    return;
                }
                perChunk = Math.max(
                    1,
                    Math.min(1000000, Math.floor((perChunk * CHUNK_CHARS) / Math.max(1, text.length)))
                );
            }
            l0 = l1;
        }
        if (alive()) {
            await post({ refreshChunk: 'end', count: seq });
        }
    }

    getHtml(ignoreState: boolean = false): string {
        const s = this.scriptUri;
        const nonce = makeNonce();
        return `
        <!DOCTYPE html>
        <html>
        <head>
        <meta http-equiv="Content-Security-Policy" content="${csp(this.webview.cspSource, nonce)}">
            <link href="${s.toString()}/style.css" rel="stylesheet" type="text/css" />
        </head>
        <body>
            <div id="app"></div>
            <script nonce="${nonce}" src="${s.toString()}/csv.js"></script>
            <script nonce="${nonce}" type="text/javascript">
                xlPage.start(${safeJson(this.getOptions())}, ${ignoreState === true});
            </script>
        </body>
        </html>`;
    }

    get viewType(): string {
        return 'xl-csv-preview';
    }

    get configurable(): boolean {
        return true;
    }
}
