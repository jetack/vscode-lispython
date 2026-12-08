import * as vscode from 'vscode';
import * as path from 'path';
import * as fs from 'fs';
import { execFile } from 'child_process';
import {
    CloseAction,
    ErrorAction,
    LanguageClient,
    LanguageClientOptions,
    ServerOptions,
} from 'vscode-languageclient/node';
import {
    chooseNreplHome, findNreplPortFor, nreplCompletionItems, type NreplCompletionItem, getReplHtml, makeNonce, NREPL_PORT_FILE,
    NreplConnectCancelled, checkServerIdEcho, NreplConnection, evalMessage, completeMessage, macroexpandMessage, nreplRequestOn, openFileRefusedMessage, openFileWarning, resolveActiveFile,
    resolveOpenableFile, nreplFileOf, inlineResultText, markdownCodeBlock,
    NreplServerSupervisor, panelCompleteMessage, panelEvalMessage, ReplScopeState, replScopeChoices,
    replPanelResult, type ReplPanelResult, NREPL_STDOUT_FIELD, NREPL_STDERR_FIELD, replScopeView, symbolPrefixStart, wordBoundaryRule, mergeCompletionResults, nreplReplaceStart,
} from './nreplCore';
import {
    backendProbeArgs, backendProblem, lispythonInstallCommand, lspInitializationOptions, parseBackendProbe,
    shouldProbeBackend,
} from './lspBackend';

let client: LanguageClient | undefined;
// Bumped by every server start and stop, so a backend probe of an earlier server stays silent.
let lspGeneration = 0;
let statusBarItem: vscode.StatusBarItem;

// ---------------------------------------------------------------------------
// Python discovery
// ---------------------------------------------------------------------------

interface PythonInfo {
    path: string;
    version: string;
    hasLispy: boolean;
    label: string;
}

function findPythonCandidates(): Promise<PythonInfo[]> {
    const candidates = new Set<string>();

    // 1. Current setting
    const config = vscode.workspace.getConfiguration('lispython');
    const configured = config.get<string>('lsp.pythonPath', '');
    if (configured) {
        candidates.add(configured);
    }

    // 2. Common system pythons
    for (const name of ['python3', 'python']) {
        candidates.add(name);
    }

    // 3. Scan workspace folders for .venv/venv
    for (const folder of vscode.workspace.workspaceFolders ?? []) {
        const root = folder.uri.fsPath;
        for (const venvDir of ['.venv', 'venv', '.env', 'env']) {
            const venvPython = path.join(root, venvDir, 'bin', 'python');
            if (fs.existsSync(venvPython)) {
                candidates.add(venvPython);
            }
        }
    }

    // 4. Check parent directories for .venv (e.g., lispython repo)
    for (const folder of vscode.workspace.workspaceFolders ?? []) {
        let dir = folder.uri.fsPath;
        for (let i = 0; i < 3; i++) {
            dir = path.dirname(dir);
            if (dir === '/') break;
            for (const venvDir of ['.venv', 'venv']) {
                const venvPython = path.join(dir, venvDir, 'bin', 'python');
                if (fs.existsSync(venvPython)) {
                    candidates.add(venvPython);
                }
            }
        }
    }

    // Probe each candidate where the server would run, so a relative path means the same thing
    const cwd = lspWorkingDir();
    return Promise.all(
        [...candidates].map((pythonPath) => probePython(pythonPath, cwd))
    ).then((results) => results.filter((r): r is PythonInfo => r !== null));
}

/**
 * The one working directory for everything run with the LSP's interpreter: the server and both
 * probes. This is vscode-languageclient's own default for the server (the first workspace folder
 * when it is a local directory, else the extension host's), resolved here because `execFile`
 * has no such default and a probe in another directory can find a different `lispy` or interpreter.
 */
function lspWorkingDir(): string | undefined {
    const folder = vscode.workspace.workspaceFolders?.[0];
    if (!folder || folder.uri.scheme !== 'file') return undefined;
    try {
        return fs.statSync(folder.uri.fsPath).isDirectory() ? folder.uri.fsPath : undefined;
    } catch {
        return undefined;
    }
}

function probePython(pythonPath: string, cwd: string | undefined): Promise<PythonInfo | null> {
    return new Promise((resolve) => {
        const script = `
import sys
try:
    import lispy.lsp
    has_lispy = True
except ImportError:
    has_lispy = False
v = sys.version.split()[0]
print(f"{v}|{has_lispy}")
`;
        execFile(
            pythonPath,
            ['-c', script],
            { timeout: 5000, cwd },
            (err, stdout) => {
                if (err) {
                    resolve(null);
                    return;
                }
                const [version, hasLispy] = stdout.trim().split('|');
                const ready = hasLispy === 'True';
                const tag = ready ? '' : ' (lispython not installed)';
                resolve({
                    path: pythonPath,
                    version,
                    hasLispy: ready,
                    label: `Python ${version} — ${pythonPath}${tag}`,
                });
            }
        );
    });
}

// ---------------------------------------------------------------------------
// Status bar
// ---------------------------------------------------------------------------

function createStatusBar(context: vscode.ExtensionContext): void {
    statusBarItem = vscode.window.createStatusBarItem(
        vscode.StatusBarAlignment.Right,
        100
    );
    statusBarItem.command = 'lispython.selectPythonPath';
    context.subscriptions.push(statusBarItem);
    updateStatusBar();
}

function updateStatusBar(): void {
    const config = vscode.workspace.getConfiguration('lispython');
    const pythonPath = config.get<string>('lsp.pythonPath', 'python3');
    const short = pythonPath.includes('/')
        ? path.basename(path.dirname(path.dirname(pythonPath))) + '/' + path.basename(pythonPath)
        : pythonPath;
    statusBarItem.text = `$(symbol-misc) LisPy: ${short}`;
    statusBarItem.tooltip = `LisPython LSP Python: ${pythonPath}\nClick to change`;
    statusBarItem.show();
}

// ---------------------------------------------------------------------------
// Select Python command
// ---------------------------------------------------------------------------

async function selectPythonPath(): Promise<void> {
    const statusMsg = vscode.window.setStatusBarMessage('$(loading~spin) Searching for Python interpreters...');

    let candidates: PythonInfo[];
    try {
        candidates = await findPythonCandidates();
    } finally {
        statusMsg.dispose();
    }

    // Sort: lispy-ready first, then by path
    candidates.sort((a, b) => {
        if (a.hasLispy !== b.hasLispy) return a.hasLispy ? -1 : 1;
        return a.path.localeCompare(b.path);
    });

    const items: (vscode.QuickPickItem & { pythonPath?: string })[] = candidates.map((c) => ({
        label: c.hasLispy ? `$(check) ${c.label}` : `$(warning) ${c.label}`,
        description: c.hasLispy ? 'ready' : 'needs lispython',
        pythonPath: c.path,
    }));

    items.push(
        { label: '', kind: vscode.QuickPickItemKind.Separator },
        { label: '$(file-directory) Browse for Python executable...' },
    );

    const selected = await vscode.window.showQuickPick(items, {
        placeHolder: 'Select Python interpreter for LisPython LSP',
        matchOnDescription: true,
    });

    if (!selected) return;

    let chosenPath: string | undefined;

    if (selected.pythonPath) {
        chosenPath = selected.pythonPath;
    } else {
        // Browse dialog
        const uris = await vscode.window.showOpenDialog({
            canSelectFiles: true,
            canSelectFolders: false,
            canSelectMany: false,
            title: 'Select Python Interpreter',
            openLabel: 'Select',
        });
        if (uris && uris.length > 0) {
            chosenPath = uris[0].fsPath;
        }
    }

    if (!chosenPath) return;

    const config = vscode.workspace.getConfiguration('lispython');
    await config.update('lsp.pythonPath', chosenPath, vscode.ConfigurationTarget.Workspace);

    updateStatusBar();
    await restartLspServer();
}

// ---------------------------------------------------------------------------
// LSP client lifecycle
// ---------------------------------------------------------------------------

let lspLifecycle: Promise<void> = Promise.resolve();

// Every start, stop and restart of the server runs on this one queue, one step at a time. A step
// run beside another sees its half-done state: a setting change during activation's interpreter
// probe would find no client to stop and start a second server, and both starts assign `client`,
// leaving one server untracked. Only the queued wrappers below call launch/shutdown.
function onLspLifecycle(step: () => Promise<void>): Promise<void> {
    const run = lspLifecycle.then(step);
    lspLifecycle = run.catch(() => undefined);
    return run;
}

function startLspServer(): Promise<void> {
    return onLspLifecycle(launchLspClient);
}

function stopLspServer(): Promise<void> {
    return onLspLifecycle(shutdownLspClient);
}

function restartLspServer(): Promise<void> {
    return onLspLifecycle(async () => {
        await shutdownLspClient();
        await launchLspClient();
        vscode.window.showInformationMessage('LisPython LSP server restarted.');
    });
}

async function launchLspClient(): Promise<void> {
    const generation = ++lspGeneration;
    const config = vscode.workspace.getConfiguration('lispython');
    const serverCommand = config.get<string>('lsp.pythonPath', 'python3');
    const serverArgs = ['-m', 'lispy.lsp'];
    const backend = config.get<string>('lsp.backend', 'auto');
    const cwd = lspWorkingDir();

    // Probe first — fail fast with a clear message instead of crash-looping
    const probe = await probePython(serverCommand, cwd);
    if (!probe) {
        throw new Error(
            `Cannot run '${serverCommand}'. Click the status bar or run "LisPython: Select Python Interpreter".`
        );
    }
    if (!probe.hasLispy) {
        throw new Error(
            `Python at '${serverCommand}' does not have lispython installed. ` +
            `Install it with '${lispythonInstallCommand(serverCommand, undefined)}' or select a different interpreter.`
        );
    }

    const serverOptions: ServerOptions = {
        command: serverCommand,
        args: serverArgs,
        options: { cwd },
    };

    const clientOptions: LanguageClientOptions = {
        documentSelector: [{ scheme: 'file', language: 'lispython' }],
        initializationOptions: lspInitializationOptions(backend),
        synchronize: {
            fileEvents: vscode.workspace.createFileSystemWatcher('**/*.lpy'),
        },
        middleware: {
            provideCompletionItem: async (document, position, context, token, next) => {
                const [lsp, runtime] = await Promise.allSettled([
                    next(document, position, context, token),
                    token.isCancellationRequested
                        ? Promise.resolve(undefined)
                        : fetchNreplCompletions(document, position),
                ]);
                // fetchNreplCompletions never rejects
                const fetched = runtime.status === 'fulfilled' ? runtime.value : undefined;
                const merged = mergeCompletionResults(lsp, fetched?.items ?? [], (entry) => {
                    const item = toVscodeCompletionItems([entry], fetched!.range)[0];
                    // VS Code orders by sortText, not array order: keep runtime names after the LSP's
                    item.sortText = '￿' + entry.label;
                    return item;
                });
                if (merged && !Array.isArray(merged)) {
                    return new vscode.CompletionList(merged.items, merged.isIncomplete);
                }
                return merged;
            },
        },
        errorHandler: {
            // Close the client after the first unexpected exit — don't crash-loop
            error: () => ({ action: ErrorAction.Shutdown }),
            closed: () => ({ action: CloseAction.DoNotRestart }),
        },
    };

    client = new LanguageClient(
        'lispython',
        'LisPython Language Server',
        serverOptions,
        clientOptions,
    );

    if (shouldProbeBackend(backend)) {
        void warnIfBackendMissing(serverCommand, backend, cwd, generation);
    }
    await client.start();
}

async function shutdownLspClient(): Promise<void> {
    // A backend probe still running for this server must not warn once it is gone.
    lspGeneration++;
    const current = client;
    client = undefined;
    if (!current) return;
    // vscode-languageclient's stop() throws unless the client is running, and a start that failed
    // leaves it in startFailed. Clearing `client` first and swallowing that error keeps one failed
    // start from making every later restart and deactivate fail.
    try {
        await current.stop();
    } catch (err) {
        const msg = err instanceof Error ? err.message : String(err);
        current.outputChannel.appendLine(`Stopping the previous language server: ${msg}`);
    }
}

/**
 * Warns when the named backend cannot run under `pythonPath`, asking the interpreter with the
 * server's own discovery. Runs beside the server start, never blocking it. Only a definitive
 * answer warns: a probe that fails (an import error, a timeout) is logged, never reported as a
 * missing backend. Every answer is logged, before any warning.
 */
async function warnIfBackendMissing(
    pythonPath: string, backend: string, cwd: string | undefined, generation: number,
): Promise<void> {
    // Same command, env and cwd as the server spawn.
    const outcome = await new Promise<{ stdout: string; error?: Error }>((resolve) => {
        execFile(pythonPath, backendProbeArgs(backend), { timeout: 10000, cwd }, (err, stdout) => {
            resolve({ stdout: String(stdout), error: err ?? undefined });
        });
    });
    if (generation !== lspGeneration) return;
    const result = outcome.error ? undefined : parseBackendProbe(outcome.stdout);
    if (!result) {
        const why = outcome.error ? outcome.error.message : 'no answer';
        client?.outputChannel.appendLine(`Could not check whether the Python backend "${backend}" is installed: ${why}`);
        return;
    }
    client?.outputChannel.appendLine(`Python backend "${backend}" for ${pythonPath}: ${result}`);
    const problem = backendProblem(backend, pythonPath, result);
    if (!problem) return;
    const copy = 'Copy Install Command';
    const pick = 'Select Interpreter';
    const buttons = problem.installCommand ? [copy, pick] : [pick];
    const choice = await vscode.window.showWarningMessage(problem.message, ...buttons);
    if (choice === copy && problem.installCommand) {
        await vscode.env.clipboard.writeText(problem.installCommand);
    } else if (choice === pick) {
        vscode.commands.executeCommand('lispython.selectPythonPath');
    }
}

/** The warning shown when the server cannot start, offering to pick another interpreter. */
async function showLspStartWarning(err: unknown): Promise<void> {
    const msg = err instanceof Error ? err.message : String(err);
    const pick = 'Select Interpreter';
    const choice = await vscode.window.showWarningMessage(`LisPython LSP: ${msg}`, pick);
    if (choice === pick) {
        vscode.commands.executeCommand('lispython.selectPythonPath');
    }
}

// ---------------------------------------------------------------------------
// Run / REPL terminal integration
// ---------------------------------------------------------------------------

let replTerminal: vscode.Terminal | undefined;

function getLpyCommand(): string {
    const config = vscode.workspace.getConfiguration('lispython');
    const explicit = config.get<string>('lpyPath', '');
    if (explicit) return explicit;

    // Prefer the venv's lpy if we're using a venv Python
    const pythonPath = config.get<string>('lsp.pythonPath', '');
    if (pythonPath && pythonPath.includes('/')) {
        const lpyInVenv = path.join(path.dirname(pythonPath), 'lpy');
        if (fs.existsSync(lpyInVenv)) return lpyInVenv;
    }

    return 'lpy';
}

function getOrCreateReplTerminal(): vscode.Terminal {
    if (replTerminal && replTerminal.exitStatus === undefined) {
        return replTerminal;
    }
    replTerminal = vscode.window.createTerminal({
        name: 'LisPython REPL',
        shellPath: getLpyCommand(),
    });
    return replTerminal;
}

async function runFile(): Promise<void> {
    const editor = vscode.window.activeTextEditor;
    if (!editor || editor.document.languageId !== 'lispython') {
        vscode.window.showErrorMessage('No LisPython file is active.');
        return;
    }

    // Save first so the file on disk is current
    if (editor.document.isDirty) {
        await editor.document.save();
    }

    // An untitled or non-file buffer has no path lpy could run
    const filePath = nreplFileOf(editor.document);
    if (!filePath) {
        vscode.window.showErrorMessage('Save the file to disk before running it.');
        return;
    }
    const lpy = getLpyCommand();
    const terminal = vscode.window.createTerminal({
        name: `Run: ${path.basename(filePath)}`,
        cwd: path.dirname(filePath),
    });
    terminal.show();
    terminal.sendText(`${lpy} ${JSON.stringify(filePath)}`);
}

async function startRepl(): Promise<void> {
    const terminal = getOrCreateReplTerminal();
    terminal.show();
}

// --- S-expression finding ---

const OPEN = new Set(['(', '[', '{']);
const CLOSE = new Set([')', ']', '}']);

/**
 * Given the full source and a character offset, scan forward from `start`
 * past whitespace/comments and find the end of the next s-expression.
 * Returns the offset just after the sexp, or -1 if none.
 */
function sexpEndFrom(src: string, start: number): number {
    let i = start;
    // Skip whitespace and comments
    while (i < src.length) {
        const c = src[i];
        if (c === ' ' || c === '\t' || c === '\n' || c === '\r') { i++; continue; }
        if (c === ';') { while (i < src.length && src[i] !== '\n') i++; continue; }
        break;
    }
    if (i >= src.length) return -1;

    const c = src[i];

    // String
    if (c === '"') {
        i++;
        while (i < src.length) {
            if (src[i] === '\\') { i += 2; continue; }
            if (src[i] === '"') { i++; break; }
            i++;
        }
        return i;
    }

    // Paren/bracket/brace form
    if (OPEN.has(c)) {
        const stack: string[] = [c];
        i++;
        while (i < src.length && stack.length > 0) {
            const ch = src[i];
            if (ch === ';') { while (i < src.length && src[i] !== '\n') i++; continue; }
            if (ch === '"') {
                i++;
                while (i < src.length) {
                    if (src[i] === '\\') { i += 2; continue; }
                    if (src[i] === '"') { i++; break; }
                    i++;
                }
                continue;
            }
            if (OPEN.has(ch)) { stack.push(ch); i++; continue; }
            if (CLOSE.has(ch)) { stack.pop(); i++; continue; }
            i++;
        }
        return i;
    }

    // Quote/quasiquote/unquote prefix — include it in the sexp
    if (c === "'" || c === '`' || c === '~') {
        i++;
        if (src[i] === '@') i++; // unquote-splice ~@
        return sexpEndFrom(src, i);
    }

    // Atom/symbol/number
    while (i < src.length) {
        const ch = src[i];
        if (ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r') break;
        if (OPEN.has(ch) || CLOSE.has(ch)) break;
        if (ch === ';') break;
        i++;
    }
    return i;
}

/**
 * Find the s-expression ending at or just before `offset`.
 * Returns [start, end] or null.
 */
function lastSexpBefore(src: string, offset: number): [number, number] | null {
    // Back up past trailing whitespace from the cursor
    let end = offset;
    while (end > 0) {
        const c = src[end - 1];
        if (c === ' ' || c === '\t' || c === '\n' || c === '\r') { end--; continue; }
        break;
    }
    if (end === 0) return null;

    // We need to find the start of the sexp that ends at `end`.
    // Scan backward tracking paren balance in reverse.
    let i = end - 1;
    const stack: string[] = [];

    // If we're looking at a close-bracket, jump to its matching open
    const last = src[i];
    if (CLOSE.has(last)) {
        stack.push(last);
        i--;
        while (i >= 0 && stack.length > 0) {
            const ch = src[i];
            if (ch === '"') {
                // Walk back over string
                i--;
                while (i >= 0) {
                    if (src[i] === '"' && (i === 0 || src[i - 1] !== '\\')) { i--; break; }
                    i--;
                }
                continue;
            }
            if (CLOSE.has(ch)) { stack.push(ch); i--; continue; }
            if (OPEN.has(ch)) { stack.pop(); i--; continue; }
            i--;
        }
        let start = i + 1;
        // Include meta-prefix (', `, ~, ~@) before the open-bracket
        while (start > 0) {
            const pc = src[start - 1];
            if (pc === "'" || pc === '`' || pc === '~' || pc === '@') { start--; continue; }
            break;
        }
        return [start, end];
    }

    // Close-quote: walk back to matching open-quote
    if (last === '"') {
        i--;
        while (i >= 0) {
            if (src[i] === '"' && (i === 0 || src[i - 1] !== '\\')) break;
            i--;
        }
        return [i, end];
    }

    // Atom: walk back until whitespace or bracket
    while (i >= 0) {
        const ch = src[i];
        if (ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r') break;
        if (OPEN.has(ch) || CLOSE.has(ch)) break;
        i--;
    }
    return [i + 1, end];
}

/**
 * Find the outermost (top-level) s-expression containing the given offset.
 * Returns [start, end] of the form, or null if none.
 */
function topLevelSexpAt(src: string, offset: number): [number, number] | null {
    // Parse from start tracking top-level forms; find the one containing offset.
    let i = 0;
    while (i < src.length) {
        // Skip whitespace and comments
        const c = src[i];
        if (c === ' ' || c === '\t' || c === '\n' || c === '\r') { i++; continue; }
        if (c === ';') { while (i < src.length && src[i] !== '\n') i++; continue; }

        const start = i;
        const end = sexpEndFrom(src, i);
        if (end < 0 || end === i) { i++; continue; }

        if (offset >= start && offset <= end) {
            return [start, end];
        }
        i = end;
    }
    return null;
}

async function sendSelectionToRepl(): Promise<void> {
    const editor = vscode.window.activeTextEditor;
    if (!editor || editor.document.languageId !== 'lispython') {
        vscode.window.showErrorMessage('No LisPython file is active.');
        return;
    }

    const selection = editor.selection;
    if (!selection.isEmpty) {
        const text = editor.document.getText(selection);
        if (!text.trim()) return;
        const range: [number, number] = [
            editor.document.offsetAt(selection.start),
            editor.document.offsetAt(selection.end),
        ];
        sendTextToRepl(text, editor, range);
        return;
    }

    vscode.window.showWarningMessage(
        'No selection. Use "Send Last S-Expression" or "Send Top-Level Form" instead.'
    );
}

async function sendLastSexp(): Promise<void> {
    const editor = vscode.window.activeTextEditor;
    if (!editor || editor.document.languageId !== 'lispython') return;

    const src = editor.document.getText();
    const offset = editor.document.offsetAt(editor.selection.active);
    const range = lastSexpBefore(src, offset);
    if (!range) {
        vscode.window.showInformationMessage('No s-expression before cursor.');
        return;
    }
    const text = src.slice(range[0], range[1]);
    sendTextToRepl(text, editor, range);
    flashRange(editor, range);
}

async function sendTopLevelForm(): Promise<void> {
    const editor = vscode.window.activeTextEditor;
    if (!editor || editor.document.languageId !== 'lispython') return;

    const src = editor.document.getText();
    const offset = editor.document.offsetAt(editor.selection.active);
    const range = topLevelSexpAt(src, offset);
    if (!range) {
        vscode.window.showInformationMessage('No top-level form at cursor.');
        return;
    }
    const text = src.slice(range[0], range[1]);
    sendTextToRepl(text, editor, range);
    flashRange(editor, range);
}

async function sendTextToRepl(text: string, editor?: vscode.TextEditor, range?: [number, number]): Promise<void> {
    if (!editor || !range) return;
    // The text and range describe this version; starting the server below can take a while.
    const version = editor.document.version;
    const echo = editorEcho(editor, range[0]);
    if (!nreplConnected()) {
        await startNrepl();
    }
    if (nreplConnected()) {
        evalAndShow(text, editor, range, version, echo);
    }
}

/** How the REPL panel draws code sent from an editor; display-only. */
interface EditorEcho {
    /** The document text before the range on its line, so a mid-line form keeps its columns. */
    lead: string;
    /** The editor's tab width, so tabs echo as wide as in the editor. */
    tabSize?: number;
}

/** The echo of code starting at `offset` in `editor`, read from that one line, not the whole document. */
function editorEcho(editor: vscode.TextEditor, offset: number): EditorEcho {
    const doc = editor.document;
    const pos = doc.positionAt(offset);
    const { tabSize } = editor.options;
    return {
        lead: doc.lineAt(pos.line).text.slice(0, pos.character),
        tabSize: typeof tabSize === 'number' ? tabSize : undefined,
    };
}

function flashRange(editor: vscode.TextEditor, range: [number, number]): void {
    const start = editor.document.positionAt(range[0]);
    const end = editor.document.positionAt(range[1]);
    const deco = vscode.window.createTextEditorDecorationType({
        backgroundColor: new vscode.ThemeColor('editor.findMatchHighlightBackground'),
    });
    editor.setDecorations(deco, [new vscode.Range(start, end)]);
    setTimeout(() => deco.dispose(), 200);
}

// ---------------------------------------------------------------------------
// nREPL client
// ---------------------------------------------------------------------------

const replScope = new ReplScopeState();
const nreplConn = new NreplConnection((connected) => {
    if (connected) replScope.connectionReset();
    updateNreplStatus(connected);
});
const nreplServer = new NreplServerSupervisor();
let nreplOutputChannel: vscode.OutputChannel | undefined;
let nreplStatusItem: vscode.StatusBarItem | undefined;

const resultDecorationType = vscode.window.createTextEditorDecorationType({
    after: {
        margin: '0 0 0 1em',
        fontStyle: 'italic',
    },
    isWholeLine: false,
});
// The hover over the evaluated code gets its own type: resultDecorationType's `after` would
// inject an empty 1em gap at the end of that range.
const resultHoverDecorationType = vscode.window.createTextEditorDecorationType({});

let nreplPanel: vscode.WebviewPanel | undefined;

function getNreplOutputChannel(): vscode.OutputChannel {
    if (!nreplOutputChannel) {
        nreplOutputChannel = vscode.window.createOutputChannel('LisPython nREPL');
    }
    return nreplOutputChannel;
}

function getOrCreateReplPanel(): vscode.WebviewPanel {
    if (nreplPanel) {
        return nreplPanel;
    }
    nreplPanel = vscode.window.createWebviewPanel(
        'lispythonRepl',
        'LisPython REPL',
        { viewColumn: vscode.ViewColumn.Two, preserveFocus: true },
        { enableScripts: true, retainContextWhenHidden: true },
    );
    nreplPanel.webview.html = getReplHtml(
        makeNonce(), nreplPanel.webview.cspSource, replScopeView(replScope.current, workspaceFileRoots()));
    const panel = nreplPanel;
    // Webview messages are untrusted input: every field is type-checked before use.
    nreplPanel.webview.onDidReceiveMessage(async (msg) => {
        if (msg?.type === 'eval' && typeof msg.code === 'string' && msg.code.trim() !== '') {
            await evalFromPanel(msg.code);
            return;
        }
        if (msg?.type === 'complete' && typeof msg.prefix === 'string' && msg.prefix !== '' && Number.isSafeInteger(msg.requestId)) {
            const { items, word } = await completeFromPanel(msg.prefix);
            if (nreplPanel === panel) panel.webview.postMessage({ type: 'completions', requestId: msg.requestId, items, word });
            return;
        }
        if (msg?.type === 'pickScope') {
            await setReplScope();
            return;
        }
        if (msg?.type === 'openFile' && typeof msg.file === 'string' && msg.file.length > 0 && Number.isInteger(msg.line) && msg.line > 0) {
            const resolved = resolveOpenableFile(msg.file, workspaceFileRoots());
            if (!resolved) {
                vscode.window.setStatusBarMessage(openFileRefusedMessage(msg.file), 5000);
                return;
            }
            try {
                const uri = vscode.Uri.file(resolved);
                const line = msg.line - 1;
                const doc = await vscode.workspace.openTextDocument(uri);
                const editor = await vscode.window.showTextDocument(doc, vscode.ViewColumn.One);
                const pos = new vscode.Position(line, 0);
                editor.selection = new vscode.Selection(pos, pos);
                editor.revealRange(new vscode.Range(pos, pos), vscode.TextEditorRevealType.InCenter);
            } catch {
                vscode.window.showWarningMessage(openFileWarning(msg.file));
            }
        }
    });
    nreplPanel.onDidDispose(() => { nreplPanel = undefined; });
    return nreplPanel;
}

/** Local workspace folder paths. */
function workspaceFileRoots(): string[] {
    return (vscode.workspace.workspaceFolders ?? [])
        .filter((f) => f.uri.scheme === 'file')
        .map((f) => f.uri.fsPath);
}

/**
 * `prompt` names the scope of a panel-typed entry, or `macroexpand`; editor evals leave it out and show `repl`.
 * `echo` is editorEcho of an editor-sent range; panel input and load-file have none.
 * Callers pass the whole nREPL reply (or an override of it); this is the one place that picks the
 * fields the webview renders, so a new reply field is one edit here and one in the webview script.
 */
function appendToReplPanel(
    code: string,
    reply: ReplPanelResult,
    prompt?: string,
    echo?: EditorEcho,
): void {
    const result = replPanelResult(reply);
    const panel = getOrCreateReplPanel();
    panel.webview.postMessage({
        type: 'eval', code, result,
        ...(prompt === undefined ? {} : { prompt }),
        ...(echo?.lead ? { lead: echo.lead } : {}),
        ...(echo?.tabSize === undefined ? {} : { tabSize: echo.tabSize }),
    });
}

function postReplScope(): void {
    if (!nreplPanel) return;
    const { label, title } = replScopeView(replScope.current, workspaceFileRoots());
    nreplPanel.webview.postMessage({ type: 'scope', label, title });
}

/** Evaluate code typed into the panel in the panel's scope; auto-starts the nREPL like the editor commands. */
async function evalFromPanel(code: string): Promise<void> {
    const scope = replScope.current;
    const { prompt } = replScopeView(scope, workspaceFileRoots());
    if (!nreplConnected()) {
        await startNrepl();
    }
    if (!nreplConnected()) {
        appendToReplPanel(code, { error: 'Could not connect to nREPL.' }, prompt);
        vscode.window.showErrorMessage('Could not connect to nREPL.');
        return;
    }
    try {
        const result = await nreplRequest(panelEvalMessage(code, scope));
        appendToReplPanel(code, result, prompt);
    } catch (err) {
        const msg = err instanceof Error ? err.message : String(err);
        appendToReplPanel(code, { error: `nREPL eval failed: ${msg}` }, prompt);
    }
}

/**
 * Completions for the panel input; never starts a server, and any failure is no completions.
 * `word` is the reply's raw field: the webview resolves it with nreplReplaceStart.
 */
async function completeFromPanel(prefix: string): Promise<{ items: string[]; word?: unknown }> {
    if (!nreplConnected()) return { items: [] };
    try {
        const result = await nreplRequest(panelCompleteMessage(prefix, replScope.current));
        return { items: nreplCompletionItems(result).map((item) => item.label), word: result.word };
    } catch {
        return { items: [] };
    }
}

async function setReplScope(): Promise<void> {
    const roots = workspaceFileRoots();
    const open = vscode.workspace.textDocuments
        .filter((d) => d.languageId === 'lispython')
        .map((d) => nreplFileOf(d))
        .filter((f): f is string => f !== undefined);
    const choices = replScopeChoices(open, replScope.scoped, replScope.current, roots);
    // Labels render $(codicon) syntax; a file name is not markup.
    const items = choices.map((c) => ({
        label: (c.current ? '$(check) ' : '') + c.label.replace(/\$\(/g, '$​('),
        description: c.description,
        detail: c.scope !== undefined && c.label !== c.scope ? c.scope : undefined,
        choice: c,
    }));
    const picked = await vscode.window.showQuickPick(items, {
        placeHolder: 'Scope the REPL panel evaluates and completes in',
        matchOnDescription: true,
        matchOnDetail: true,
    });
    if (!picked) return;
    replScope.current = picked.choice.scope;
    postReplScope();
    showReplPanel();
}

/**
 * Open the REPL panel if needed and reveal it with the input focused: the user asked for it.
 * Editor evals use getOrCreateReplPanel alone, which keeps focus in the editor.
 */
function showReplPanel(): void {
    const panel = getOrCreateReplPanel();
    panel.reveal(panel.viewColumn ?? vscode.ViewColumn.Two, false);
    panel.webview.postMessage({ type: 'focusInput' });
}

function updateNreplStatus(connected: boolean): void {
    if (!nreplStatusItem) {
        nreplStatusItem = vscode.window.createStatusBarItem(
            vscode.StatusBarAlignment.Right, 99
        );
        nreplStatusItem.command = 'lispython.startNrepl';
    }
    if (connected) {
        nreplStatusItem.text = '$(plug) nREPL';
        nreplStatusItem.tooltip = 'LisPython nREPL connected. Click to restart.';
        nreplStatusItem.color = new vscode.ThemeColor('statusBarItem.prominentForeground');
    } else {
        nreplStatusItem.text = '$(debug-disconnect) nREPL';
        nreplStatusItem.tooltip = 'LisPython nREPL disconnected. Click to start.';
        nreplStatusItem.color = undefined;
    }
    nreplStatusItem.show();
}

function nreplConnected(): boolean {
    const sock = nreplConn.socket;
    return sock !== undefined && !sock.destroyed;
}

/** Last focused file-scheme LisPython document; see resolveActiveFile. */
let lastLispyFile: string | undefined;

function trackLispyEditor(editor: vscode.TextEditor | undefined): void {
    const doc = editor?.document;
    if (doc && doc.languageId === 'lispython' && doc.uri.scheme === 'file') {
        lastLispyFile = doc.uri.fsPath;
    }
}

/** Gathers the inputs for chooseNreplHome, which owns the decision. */
function nreplHome(): { activeFile: string | undefined; folder: string | undefined } {
    const uri = vscode.window.activeTextEditor?.document.uri;
    const activeFile = resolveActiveFile(uri && { scheme: uri.scheme, fsPath: uri.fsPath }, lastLispyFile);
    const owner = activeFile === undefined
        ? undefined
        : vscode.workspace.getWorkspaceFolder(vscode.Uri.file(activeFile))?.uri.fsPath;
    const folders = (vscode.workspace.workspaceFolders ?? []).map((f) => f.uri.fsPath);
    return chooseNreplHome(activeFile, owner, folders);
}

/**
 * Connect, then probe the server once for request-id echo. The probe runs after connect()
 * resolves and is not awaited, so a slow or old server never delays or fails the connect.
 */
async function connectNrepl(port: number): Promise<void> {
    await nreplConn.connect(port);
    const sock = nreplConn.socket;
    if (!sock) return;
    void checkServerIdEcho(nreplConn, sock, {
        log: (text) => getNreplOutputChannel().appendLine(text),
        tooOld: (text) => { vscode.window.showErrorMessage(text); },
    });
}

function disconnectNrepl(): Promise<void> {
    nreplConn.disconnect();
    return nreplServer.stop();
}

async function startNrepl(): Promise<void> {
    // A caller joining an in-flight start shares its outcome; the first caller reports it.
    const joined = nreplServer.starting;
    const out = getNreplOutputChannel();
    const lpy = getLpyCommand();
    // Disconnect up front so commands see "not connected" during a restart and join this
    // start instead of sending to the dying server. A joining caller must not: that would
    // cancel the connect the first caller is making.
    if (!joined) nreplConn.disconnect();
    try {
        await nreplServer.start({
            lpy,
            cwd: nreplHome().folder ?? process.cwd(),
            beforeSpawn: () => {
                if (nreplPanel) {
                    nreplPanel.webview.postMessage({ type: 'clear' });
                }
                out.show(true);
                out.appendLine(`Starting nREPL server: ${lpy} --nrepl`);
            },
            onStdout: (text) => out.append(text),
            onStderr: (text) => out.append(text),
            // Status is nreplConn's alone: the server dying closes its socket, which reports it.
            onExit: (code) => out.appendLine(`nREPL server exited (code ${code})`),
            connect: async (port) => {
                await connectNrepl(port);
                out.appendLine(`Connected to nREPL on port ${port}`);
            },
        });
    } catch (err) {
        if (joined || err instanceof NreplConnectCancelled) return;
        const msg = err instanceof Error ? err.message : String(err);
        out.appendLine(msg);
        vscode.window.showErrorMessage(msg);
    }
}

async function connectNreplFromPortFile(): Promise<void> {
    const { activeFile } = nreplHome();
    const folders = (vscode.workspace.workspaceFolders ?? []).map((f) => f.uri.fsPath);
    if (activeFile === undefined && folders.length === 0) {
        vscode.window.showInformationMessage(`Open a folder or file to look for ${NREPL_PORT_FILE}.`);
        return;
    }
    const found = findNreplPortFor(activeFile, folders);
    if (found === undefined) {
        const where = activeFile !== undefined ? path.dirname(activeFile) : folders.join(', ');
        const pick = await vscode.window.showInformationMessage(
            `No valid ${NREPL_PORT_FILE} found at or above ${where}.`, 'Start nREPL Server');
        if (pick) await startNrepl();
        return;
    }
    // Not disconnectNrepl(): that would kill a server this extension spawned, which wrote this very file.
    // nreplConn swaps sockets only once the new one connects, so a stale port leaves a live session intact.
    try {
        await connectNrepl(found.port);
        getNreplOutputChannel().appendLine(`Connected to nREPL on port ${found.port} (from ${found.file})`);
    } catch (err) {
        if (err instanceof NreplConnectCancelled) return;
        const msg = err instanceof Error ? err.message : String(err);
        vscode.window.showErrorMessage(`nREPL on port ${found.port} (from ${found.file}) unreachable: ${msg}`);
    }
}

function nreplEval(code: string, doc: vscode.TextDocument, range: [number, number]): Promise<ReplPanelResult> {
    return nreplRequest(evalMessage(code, doc, range));
}

/** Send an arbitrary JSON request to the nREPL and return the parsed response. */
// eslint-disable-next-line @typescript-eslint/no-explicit-any -- callers read untyped nREPL response fields
function nreplRequest(msg: Record<string, unknown>): Promise<any> {
    const sock = nreplConn.socket;
    if (!sock) return Promise.reject(new Error('nREPL not connected'));
    return nreplRequestOn(sock, msg).then((reply) => {
        // A reply from a replaced connection says nothing about the current server's scopes.
        if (nreplConn.socket === sock) replScope.noteAnswered(msg);
        return reply;
    });
}

/** The editor currently showing an eval result decoration, if any. */
let decoratedEditor: vscode.TextEditor | undefined;

/** The single lifetime policy for the result decoration: every trigger calls this. */
function clearResultDecoration(): void {
    const editor = decoratedEditor;
    decoratedEditor = undefined;
    if (!editor) return;
    try {
        editor.setDecorations(resultDecorationType, []);
        editor.setDecorations(resultHoverDecorationType, []);
    } catch {
        // Editor was disposed; its decorations are already gone.
    }
}

/** Counts evals so only the latest one may decorate, whatever order replies arrive in. */
let evalGeneration = 0;

async function evalAndShow(
    code: string, editor: vscode.TextEditor, range: [number, number], version: number, echo: EditorEcho,
): Promise<void> {
    try {
        const generation = ++evalGeneration;
        clearResultDecoration();
        const result = await nreplEval(code, editor.document, range);
        appendToReplPanel(code, result, undefined, echo);

        // A late reply belongs to the code as it was sent: once the document was edited, another
        // editor took focus or a newer eval started, decorating would pin a stale result.
        if (generation !== evalGeneration
            || editor.document.version !== version
            || vscode.window.activeTextEditor !== editor) return;

        let shown: { inline: string; full?: string } | undefined;
        const isError = Boolean(result.error?.trim());
        if (result.error && isError) {
            // A traceback's exception is its last line.
            const t = inlineResultText(result.error, { pick: 'last' });
            shown = { inline: `Error: ${t.inline}`, full: t.full };
        } else if (result.value?.trim() && result.value !== 'None') {
            shown = inlineResultText(result.value);
        } else if (result[NREPL_STDOUT_FIELD]?.trim()) {
            shown = inlineResultText(result[NREPL_STDOUT_FIELD]);
        } else if (result[NREPL_STDERR_FIELD]?.trim()) {
            shown = inlineResultText(result[NREPL_STDERR_FIELD]);
        }

        if (shown) {
            const { inline, full } = shown;
            const endPos = editor.document.positionAt(range[1]);
            const line = endPos.line;
            const lineEnd = editor.document.lineAt(line).range.end;

            const color = isError
                ? new vscode.ThemeColor('errorForeground')
                : new vscode.ThemeColor('editorInfo.foreground');

            const afterDecoration: vscode.DecorationOptions = {
                range: new vscode.Range(lineEnd, lineEnd),
                renderOptions: {
                    after: {
                        contentText: ` => ${inline}`,
                        color,
                    },
                },
            };
            const hoverDecorations: vscode.DecorationOptions[] = [];
            if (full !== undefined) {
                // lpy-mode lays a multi-line result out as aligned lines under the eval line;
                // VS Code has no stable API for virtual lines (editor insets are proposed-only),
                // so the full value goes in a hover. A zero-width range at the line end is hard
                // to hover, so the hover sits on the evaluated code. Untrusted markdown: no
                // command links, no copy button.
                hoverDecorations.push({
                    range: new vscode.Range(editor.document.positionAt(range[0]), endPos),
                    hoverMessage: new vscode.MarkdownString(markdownCodeBlock(full)),
                });
            }
            // One result decoration at a time, even across editors.
            clearResultDecoration();
            editor.setDecorations(resultDecorationType, [afterDecoration]);
            editor.setDecorations(resultHoverDecorationType, hoverDecorations);
            decoratedEditor = editor;
        }
    } catch (err) {
        const msg = err instanceof Error ? err.message : String(err);
        vscode.window.showErrorMessage(`nREPL eval failed: ${msg}`);
    }
}

// ---------------------------------------------------------------------------
// Load File command
// ---------------------------------------------------------------------------

async function loadFileToRepl(): Promise<void> {
    const editor = vscode.window.activeTextEditor;
    if (!editor || editor.document.languageId !== 'lispython') {
        vscode.window.showErrorMessage('No LisPython file is active.');
        return;
    }

    if (editor.document.isDirty) {
        await editor.document.save();
    }

    const filePath = nreplFileOf(editor.document);
    if (!filePath) {
        vscode.window.showErrorMessage('Save the file to disk before loading it into the nREPL.');
        return;
    }

    // Auto-start nREPL if not connected
    if (!nreplConnected()) {
        await startNrepl();
    }
    if (!nreplConnected()) {
        vscode.window.showErrorMessage('Could not connect to nREPL.');
        return;
    }

    try {
        const result = await nreplRequest({ op: 'load-file', path: filePath });
        appendToReplPanel(`(load-file "${path.basename(filePath)}")`, result);
    } catch (err) {
        const msg = err instanceof Error ? err.message : String(err);
        vscode.window.showErrorMessage(`nREPL load-file failed: ${msg}`);
    }
}

// ---------------------------------------------------------------------------
// Macroexpand command
// ---------------------------------------------------------------------------

async function macroexpand(): Promise<void> {
    const editor = vscode.window.activeTextEditor;
    if (!editor || editor.document.languageId !== 'lispython') {
        vscode.window.showErrorMessage('No LisPython file is active.');
        return;
    }

    const src = editor.document.getText();
    const offset = editor.document.offsetAt(editor.selection.active);

    // Try top-level form first, then fall back to last sexp before cursor
    const range = topLevelSexpAt(src, offset) ?? lastSexpBefore(src, offset);
    if (!range) {
        vscode.window.showInformationMessage('No s-expression at cursor.');
        return;
    }

    const code = src.slice(range[0], range[1]);
    const echo = editorEcho(editor, range[0]);
    flashRange(editor, range);

    // Auto-start nREPL if not connected
    if (!nreplConnected()) {
        await startNrepl();
    }
    if (!nreplConnected()) {
        vscode.window.showErrorMessage('Could not connect to nREPL.');
        return;
    }

    try {
        const result = await nreplRequest(macroexpandMessage(code, editor.document));
        appendToReplPanel(code, {
            value: result.expansion,
            error: result.error,
        }, 'macroexpand', echo);
    } catch (err) {
        const msg = err instanceof Error ? err.message : String(err);
        vscode.window.showErrorMessage(`nREPL macroexpand failed: ${msg}`);
    }
}

// ---------------------------------------------------------------------------
// Completion provider (nREPL-backed)
// ---------------------------------------------------------------------------

/** The nREPL answer for the symbol prefix before the caret, or undefined when there is nothing to offer. */
async function fetchNreplCompletions(
    document: vscode.TextDocument,
    position: vscode.Position,
): Promise<{ items: NreplCompletionItem[]; range: vscode.Range } | undefined> {
    if (!nreplConnected()) return undefined;
    // The text from the document's start through the caret's line: the caret's context (an
    // f-string field, a string still open) is read from the start.
    const line = document.lineAt(position.line);
    const text = document.getText(new vscode.Range(new vscode.Position(0, 0), line.range.end));
    const caret = document.offsetAt(position);
    const offset = symbolPrefixStart(text, caret, wordBoundaryRule());
    if (offset === null) return undefined; // a string's or comment's text
    const start = position.character - (caret - offset);
    const prefix = line.text.slice(start, position.character);
    if (!prefix) return undefined;
    try {
        const result = await nreplRequest(completeMessage(prefix, document));
        const items = nreplCompletionItems(result);
        if (items.length === 0) return undefined;
        // Labels replace only the reply's word (e.g. `nl` of `heapq.nl`), or the whole prefix.
        const replacedStart = nreplReplaceStart(position.character, prefix, result.word);
        return { items, range: new vscode.Range(position.line, replacedStart, position.line, position.character) };
    } catch {
        return undefined;
    }
}

function toVscodeCompletionItems(items: NreplCompletionItem[], range: vscode.Range): vscode.CompletionItem[] {
    return items.map((entry) => {
        const item = new vscode.CompletionItem(
            entry.description !== undefined
                ? { label: entry.label, description: entry.description }
                : entry.label,
            vscode.CompletionItemKind[entry.kind]);
        item.range = range;
        if (entry.filterText !== undefined) item.filterText = entry.filterText;
        return item;
    });
}

/** Standalone nREPL completions; while the LSP client runs, its middleware merges them instead. */
class NreplCompletionProvider implements vscode.CompletionItemProvider {
    async provideCompletionItems(
        document: vscode.TextDocument,
        position: vscode.Position,
    ): Promise<vscode.CompletionList | undefined> {
        if (client?.isRunning()) return undefined;
        const fetched = await fetchNreplCompletions(document, position);
        if (!fetched) return undefined;
        // Same rule as the LSP merge: nREPL items always come as an incomplete list.
        const merged = mergeCompletionResults<vscode.CompletionItem>(
            { status: 'fulfilled', value: undefined },
            fetched.items,
            (entry) => toVscodeCompletionItems([entry], fetched.range)[0]);
        return merged && !Array.isArray(merged)
            ? new vscode.CompletionList(merged.items, merged.isIncomplete)
            : undefined;
    }
}

// ---------------------------------------------------------------------------
// Auto-indent on Enter (bracket-depth aware)
// ---------------------------------------------------------------------------

const SPECIAL_FORMS = new Set([
    'def', 'defn', 'defmacro', 'async-def',
    'if', 'cond', 'conde', 'when', 'unless',
    'while', 'for', 'async-for',
    'do', 'try', 'with', 'async-with',
    'class', 'deco',
    'lambda', 'fn',
    'let', 'match', 'case',
    'except', 'except*', 'finally', 'else',
]);

function calcIndent(text: string): number {
    let inString = false;
    const stack: number[] = [];
    let i = 0;
    const n = text.length;

    while (i < n) {
        const c = text[i];
        if (inString) {
            if (c === '\\') { i += 2; continue; }
            if (c === '"') { inString = false; }
            i++; continue;
        }
        if (c === '"') { inString = true; i++; continue; }
        if (c === ';') { while (i < n && text[i] !== '\n') i++; continue; }

        if (c === '(' || c === '[' || c === '{') {
            const parenCol = colOf(text, i);

            // For [ and {: align to first element
            if (c !== '(') {
                let j = i + 1;
                while (j < n && text[j] === ' ') j++;
                if (j < n && text[j] !== '\n') {
                    stack.push(colOf(text, j));
                } else {
                    stack.push(parenCol + 1);
                }
            } else {
                // For (: special form vs function call
                let j = i + 1;
                while (j < n && text[j] === ' ') j++;
                const opStart = j;
                while (j < n && !' \n\t()[]{}\'"'.includes(text[j])) j++;
                const op = text.slice(opStart, j);

                if (op === '' || SPECIAL_FORMS.has(op)) {
                    stack.push(parenCol + 2);
                } else {
                    let argPos = j;
                    while (argPos < n && text[argPos] === ' ') argPos++;
                    if (argPos < n && text[argPos] !== '\n') {
                        stack.push(colOf(text, argPos));
                    } else {
                        stack.push(parenCol + 2);
                    }
                }
            }
        } else if (c === ')' || c === ']' || c === '}') {
            if (stack.length > 0) stack.pop();
        }
        i++;
    }
    return stack.length > 0 ? stack[stack.length - 1] : 0;
}

function colOf(text: string, pos: number): number {
    const nl = text.lastIndexOf('\n', pos - 1);
    return pos - nl - 1;
}

async function newlineAndIndent(): Promise<void> {
    const editor = vscode.window.activeTextEditor;
    if (!editor) return;
    const pos = editor.selection.active;
    const textBefore = editor.document.getText(new vscode.Range(0, 0, pos.line, pos.character));
    const indent = calcIndent(textBefore);
    const newText = '\n' + ' '.repeat(indent);
    // Consume whitespace after cursor
    const lineText = editor.document.lineAt(pos.line).text;
    let end = pos.character;
    while (end < lineText.length && lineText[end] === ' ') end++;
    await editor.edit((edit) => {
        edit.replace(new vscode.Range(pos.line, pos.character, pos.line, end), newText);
    });
    const newPos = new vscode.Position(pos.line + 1, indent);
    editor.selection = new vscode.Selection(newPos, newPos);
}

async function reindentLines(): Promise<void> {
    const editor = vscode.window.activeTextEditor;
    if (!editor) return;
    const sel = editor.selection;
    const startLine = sel.start.line;
    const endLine = sel.isEmpty ? startLine : sel.end.line;

    await editor.edit((edit) => {
        for (let line = startLine; line <= endLine; line++) {
            const textBefore = editor.document.getText(new vscode.Range(0, 0, line, 0));
            const indent = calcIndent(textBefore);
            const lineObj = editor.document.lineAt(line);
            const oldIndent = lineObj.firstNonWhitespaceCharacterIndex;
            if (oldIndent !== indent) {
                edit.replace(
                    new vscode.Range(line, 0, line, oldIndent),
                    ' '.repeat(indent),
                );
            }
        }
    });
}

// ---------------------------------------------------------------------------
// Activation / deactivation
// ---------------------------------------------------------------------------

export async function activate(context: vscode.ExtensionContext) {
    // Register commands FIRST so they work even if LSP fails to start
    context.subscriptions.push(
        vscode.commands.registerCommand('lispython.selectPythonPath', selectPythonPath),
        vscode.commands.registerCommand('lispython.restartServer', restartLspServer),
        vscode.commands.registerCommand('lispython.runFile', runFile),
        vscode.commands.registerCommand('lispython.startRepl', startRepl),
        vscode.commands.registerCommand('lispython.sendToRepl', sendSelectionToRepl),
        vscode.commands.registerCommand('lispython.sendLastSexp', sendLastSexp),
        vscode.commands.registerCommand('lispython.sendTopLevelForm', sendTopLevelForm),
        vscode.commands.registerCommand('lispython.startNrepl', startNrepl),
        vscode.commands.registerCommand('lispython.connectNrepl', connectNreplFromPortFile),
        vscode.commands.registerCommand('lispython.disconnectNrepl', disconnectNrepl),
        vscode.commands.registerCommand('lispython.loadFileToRepl', loadFileToRepl),
        vscode.commands.registerCommand('lispython.macroexpand', macroexpand),
        vscode.commands.registerCommand('lispython.setReplScope', setReplScope),
        vscode.commands.registerCommand('lispython.showRepl', showReplPanel),
    );

    // Completion provider (nREPL-backed)
    context.subscriptions.push(
        vscode.languages.registerCompletionItemProvider(
            { language: 'lispython', scheme: 'file' },
            new NreplCompletionProvider(),
            '.',
        ),
    );

    // Auto-indent
    context.subscriptions.push(
        vscode.commands.registerCommand('lispython.newlineAndIndent', newlineAndIndent),
        vscode.commands.registerCommand('lispython.reindentLines', reindentLines),
    );

    trackLispyEditor(vscode.window.activeTextEditor);
    context.subscriptions.push(vscode.window.onDidChangeActiveTextEditor(trackLispyEditor));
    context.subscriptions.push(vscode.window.onDidChangeActiveTextEditor(() => clearResultDecoration()));
    context.subscriptions.push(vscode.workspace.onDidChangeTextDocument((e) => {
        if (e.contentChanges.length > 0 && e.document === decoratedEditor?.document) clearResultDecoration();
    }));

    // Status bar
    createStatusBar(context);
    updateNreplStatus(false);
    context.subscriptions.push(nreplStatusItem!);

    // Watch for config changes
    context.subscriptions.push(
        vscode.workspace.onDidChangeConfiguration((e) => {
            if (e.affectsConfiguration('lispython.lsp.pythonPath')) {
                updateStatusBar();
            }
            if (e.affectsConfiguration('lispython.lsp.backend')) {
                // The server reads its backend once, at initialize.
                restartLspServer().catch(showLspStartWarning);
            }
        })
    );

    // Start LSP (don't let failure break activation)
    try {
        await startLspServer();
    } catch (err) {
        await showLspStartWarning(err);
    }
}

export function deactivate(): Thenable<void> | undefined {
    disconnectNrepl();
    nreplStatusItem?.dispose();
    nreplOutputChannel?.dispose();
    // The stop waits its turn on the lifecycle queue, behind a start whose initialize may never
    // answer. Bound that wait so deactivation cannot hang; when it lapses, the extension host's exit
    // closes the server's stdin, which ends it.
    return Promise.race([
        stopLspServer(),
        new Promise<void>((resolve) => setTimeout(resolve, DEACTIVATE_STOP_WAIT_MS).unref()),
    ]);
}

const DEACTIVATE_STOP_WAIT_MS = 3000;
